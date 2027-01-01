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
	"crypto/sha256"
	"encoding/base64"
	"encoding/binary"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"io"
	"math"
	"net/url"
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
	pptxNSPC                     = "http://schemas.microsoft.com/office/powerpoint/2013/main/command"
	pptxMaxSafeFloatInt64        = 9223372036854774784.0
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
		"entr:1":  {kind: "appear", name: "appear"},
		"entr:2":  {kind: "fly", defaultDir: "fromBottom", name: "fly"},
		"entr:3":  {kind: "filter", filter: "blinds", defaultDir: "horizontal", name: "blinds"},
		"entr:4":  {kind: "filter", filter: "box", defaultDir: "in", name: "box"},
		"entr:5":  {kind: "filter", filter: "checkerboard", defaultDir: "across", name: "checkerboard"},
		"entr:6":  {kind: "filter", filter: "circle", defaultDir: "in", name: "circle"},
		"entr:7":  {kind: "fly", defaultDir: "fromBottom", name: "crawl"},
		"entr:8":  {kind: "filter", filter: "diamond", defaultDir: "in", name: "diamond"},
		"entr:9":  {kind: "filter", filter: "dissolve", name: "dissolve"},
		"entr:10": {kind: "filter", filter: "fade", name: "fade"},
		"entr:11": {kind: "appear", name: "flashOnce"},
		"entr:12": {kind: "filter", filter: "plus", defaultDir: "in", name: "plus"},
		"entr:13": {kind: "filter", filter: "fade", name: "random"},
		"entr:14": {kind: "filter", filter: "randombar", defaultDir: "horizontal", name: "randombar"},
		"entr:15": {kind: "fly", defaultDir: "fromBottom", name: "peek"},
		"entr:16": {kind: "filter", filter: "barn", defaultDir: "inVertical", name: "split"},
		"entr:17": {kind: "zoom", name: "stretch"},
		"entr:18": {kind: "filter", filter: "strips", defaultDir: "downLeft", name: "strips"},
		"entr:19": {kind: "filter", filter: "wedge", name: "wedge"},
		"entr:20": {kind: "fly", defaultDir: "fromBottom", name: "spiral"},
		"entr:21": {kind: "filter", filter: "wheel", defaultDir: "1", name: "wheel"},
		"entr:22": {kind: "filter", filter: "wipe", defaultDir: "up", name: "wipe"},
		"entr:23": {kind: "zoom", name: "zoom"},
		"entr:24": {kind: "fly", defaultDir: "fromTop", name: "descend"},
		"entr:25": {kind: "zoom", name: "boomerang"},
		"entr:26": {kind: "fly", defaultDir: "fromBottom", name: "bounce"},
		"entr:27": {kind: "fly", defaultDir: "fromBottom", name: "credits"},
		"entr:28": {kind: "fly", defaultDir: "fromBottom", name: "ellipseMotion"},
		"entr:29": {kind: "fly", defaultDir: "fromBottom", name: "float"},
		"entr:30": {kind: "rot", name: "pinwheel"},
		"entr:31": {kind: "fly", defaultDir: "fromBottom", name: "sling"},
		"entr:32": {kind: "zoom", name: "swivel"},
		"entr:33": {kind: "fly", defaultDir: "fromLeft", name: "whip"},
		"entr:34": {kind: "zoom", name: "fold"},
		"entr:35": {kind: "fly", defaultDir: "fromLeft", name: "glide"},
		"entr:36": {kind: "zoom", name: "expand"},
		"entr:37": {kind: "zoom", name: "flip"},
		"entr:38": {kind: "fly", defaultDir: "fromBottom", name: "ascend"},
		"entr:39": {kind: "fly", defaultDir: "fromBottom", name: "riseUp"},
		"entr:40": {kind: "rot", name: "centerRevolve"},
		"entr:41": {kind: "appear", name: "colorTypewriter"},
		"entr:42": {kind: "zoom", name: "compress"},
		"entr:43": {kind: "fly", defaultDir: "fromBottom", name: "easeIn"},
		"entr:44": {kind: "fly", defaultDir: "fromRight", name: "lightSpeed"},
		"entr:45": {kind: "zoom", name: "magnify"},
		"entr:46": {kind: "rot", name: "spinner"},
		"entr:47": {kind: "zoom", name: "thread"},
		"entr:48": {kind: "fly", defaultDir: "fromBottom", name: "boomerangRise"},
		"entr:49": {kind: "zoom", name: "growAndTurn"},
		"entr:50": {kind: "fly", defaultDir: "fromBottom", name: "curveUp"},
		"entr:51": {kind: "zoom", name: "swivelVertical"},
		"entr:52": {kind: "fly", defaultDir: "fromTop", name: "drop"},
		"entr:53": {kind: "zoom", name: "basicZoom"},
		"entr:54": {kind: "zoom", name: "fadeZoom"},
		"entr:55": {kind: "fly", defaultDir: "fromTop", name: "floatDown"},
		"entr:56": {kind: "zoom", name: "stretchAcross"},
		"exit:1":  {kind: "appear", name: "disappear"},
		"exit:2":  {kind: "fly", defaultDir: "fromBottom", name: "flyOut"},
		"exit:3":  {kind: "filter", filter: "blinds", defaultDir: "horizontal", name: "blinds"},
		"exit:4":  {kind: "filter", filter: "box", defaultDir: "out", name: "box"},
		"exit:5":  {kind: "filter", filter: "checkerboard", defaultDir: "across", name: "checkerboard"},
		"exit:6":  {kind: "filter", filter: "circle", defaultDir: "out", name: "circle"},
		"exit:7":  {kind: "fly", defaultDir: "fromBottom", name: "crawlOut"},
		"exit:8":  {kind: "filter", filter: "diamond", defaultDir: "out", name: "diamond"},
		"exit:9":  {kind: "filter", filter: "dissolve", name: "dissolveOut"},
		"exit:10": {kind: "filter", filter: "fade", name: "fade"},
		"exit:11": {kind: "appear", name: "flashOnce"},
		"exit:12": {kind: "filter", filter: "plus", defaultDir: "out", name: "plus"},
		"exit:13": {kind: "filter", filter: "fade", name: "random"},
		"exit:14": {kind: "filter", filter: "randombar", defaultDir: "horizontal", name: "randombar"},
		"exit:15": {kind: "fly", defaultDir: "fromBottom", name: "peekOut"},
		"exit:16": {kind: "filter", filter: "barn", defaultDir: "outVertical", name: "split"},
		"exit:17": {kind: "zoom", name: "collapse"},
		"exit:18": {kind: "filter", filter: "strips", defaultDir: "downLeft", name: "strips"},
		"exit:19": {kind: "filter", filter: "wedge", name: "wedge"},
		"exit:20": {kind: "fly", defaultDir: "fromBottom", name: "spiralOut"},
		"exit:21": {kind: "filter", filter: "wheel", defaultDir: "1", name: "wheel"},
		"exit:22": {kind: "filter", filter: "wipe", defaultDir: "down", name: "wipe"},
		"exit:23": {kind: "zoom", name: "zoom"},
		"exit:24": {kind: "fly", defaultDir: "fromBottom", name: "descend"},
		"exit:25": {kind: "zoom", name: "boomerang"},
		"exit:26": {kind: "fly", defaultDir: "fromBottom", name: "bounce"},
		"exit:27": {kind: "fly", defaultDir: "fromTop", name: "credits"},
		"exit:28": {kind: "fly", defaultDir: "fromBottom", name: "ellipseMotion"},
		"exit:29": {kind: "fly", defaultDir: "fromBottom", name: "floatOut"},
		"exit:30": {kind: "rot", name: "pinwheel"},
		"exit:31": {kind: "fly", defaultDir: "fromBottom", name: "sling"},
		"exit:32": {kind: "zoom", name: "swivel"},
		"exit:33": {kind: "fly", defaultDir: "fromRight", name: "whip"},
		"exit:34": {kind: "zoom", name: "fold"},
		"exit:35": {kind: "fly", defaultDir: "fromRight", name: "glide"},
		"exit:36": {kind: "zoom", name: "contract"},
		"exit:37": {kind: "zoom", name: "flip"},
		"exit:38": {kind: "fly", defaultDir: "fromTop", name: "ascend"},
		"exit:39": {kind: "fly", defaultDir: "fromBottom", name: "sinkDown"},
		"exit:40": {kind: "rot", name: "centerRevolve"},
		"exit:41": {kind: "appear", name: "colorTypewriter"},
		"exit:42": {kind: "zoom", name: "compress"},
		"exit:43": {kind: "fly", defaultDir: "fromBottom", name: "easeOut"},
		"exit:44": {kind: "fly", defaultDir: "fromLeft", name: "lightSpeed"},
		"exit:45": {kind: "zoom", name: "magnify"},
		"exit:46": {kind: "rot", name: "spinner"},
		"exit:47": {kind: "zoom", name: "thread"},
		"exit:48": {kind: "fly", defaultDir: "fromBottom", name: "boomerangSink"},
		"exit:49": {kind: "zoom", name: "shrinkAndTurn"},
		"exit:50": {kind: "fly", defaultDir: "fromBottom", name: "curveDown"},
		"exit:51": {kind: "zoom", name: "swivelVertical"},
		"exit:52": {kind: "fly", defaultDir: "fromBottom", name: "dropOut"},
		"exit:53": {kind: "zoom", name: "basicZoom"},
		"exit:54": {kind: "zoom", name: "fadeZoom"},
		"exit:55": {kind: "fly", defaultDir: "fromTop", name: "floatUp"},
		"exit:56": {kind: "zoom", name: "collapseAcross"},
		"emph:1":  {kind: "color", attr: "fillcolor", name: "fillColor"},
		"emph:2":  {kind: "opacity", name: "font"},
		"emph:3":  {kind: "color", attr: "style.color", name: "fontColor"},
		"emph:4":  {kind: "scale", name: "fontSize"},
		"emph:5":  {kind: "opacity", name: "fontStyle"},
		"emph:6":  {kind: "scale", name: "growShrink"},
		"emph:7":  {kind: "color", attr: "stroke.color", name: "lineColor"},
		"emph:8":  {kind: "rot", name: "spin"},
		"emph:9":  {kind: "opacity", name: "transparency"},
		"emph:10": {kind: "pulse", name: "boldFlash"},
		"emph:14": {kind: "pulse", name: "blast"},
		"emph:15": {kind: "pulse", name: "boldReveal"},
		"emph:16": {kind: "color", attr: "fillcolor", name: "brushColor"},
		"emph:17": {kind: "color", attr: "style.color", name: "brushUnderline"},
		"emph:18": {kind: "color", attr: "fillcolor", name: "colorBlend"},
		"emph:19": {kind: "color", attr: "fillcolor", name: "complementaryColor"},
		"emph:20": {kind: "color", attr: "style.color", name: "complementaryColor2"},
		"emph:21": {kind: "color", attr: "fillcolor", name: "contrastingColor"},
		"emph:22": {kind: "color", attr: "fillcolor", name: "darken"},
		"emph:23": {kind: "opacity", name: "desaturate"},
		"emph:24": {kind: "pulse", name: "flashBulb"},
		"emph:25": {kind: "opacity", name: "flicker"},
		"emph:26": {kind: "pulse", name: "pulse"},
		"emph:27": {kind: "color", attr: "fillcolor", name: "colorPulse"},
		"emph:28": {kind: "scale", name: "growWithColor"},
		"emph:29": {kind: "color", attr: "fillcolor", name: "lighten"},
		"emph:30": {kind: "pulse", name: "styleEmphasis"},
		"emph:31": {kind: "rot", name: "teeter"},
		"emph:32": {kind: "scale", name: "verticalHighlight"},
		"emph:33": {kind: "pulse", name: "wave"},
		"emph:34": {kind: "opacity", name: "shimmer"},
		"emph:35": {kind: "color", attr: "fillcolor", name: "objectColor"},
		"emph:36": {kind: "color", attr: "style.color", name: "underline"},
		"path:1":  {kind: "path", name: "lineRight", defaultPath: "M 0 0 L 0.25 0 E"},
		"path:2":  {kind: "path", name: "lineDown", defaultPath: "M 0 0 L 0 0.25 E"},
		"path:3":  {kind: "path", name: "lineLeft", defaultPath: "M 0 0 L -0.25 0 E"},
		"path:4":  {kind: "path", name: "lineUp", defaultPath: "M 0 0 L 0 -0.25 E"},
		"path:5":  {kind: "path", name: "diagDownRight", defaultPath: "M 0 0 L 0.25 0.25 E"},
		"path:6":  {kind: "path", name: "diagUpRight", defaultPath: "M 0 0 L 0.25 -0.25 E"},
		"path:7":  {kind: "path", name: "arcDown", defaultPath: "M 0 0 C 0.08 0.18 0.17 0.18 0.25 0 E"},
		"path:8":  {kind: "path", name: "arcUp", defaultPath: "M 0 0 C 0.08 -0.18 0.17 -0.18 0.25 0 E"},
		"path:9":  {kind: "path", name: "arcLeft", defaultPath: "M 0 0 C -0.18 0.08 -0.18 0.17 0 0.25 E"},
		"path:10": {kind: "path", name: "arcRight", defaultPath: "M 0 0 C 0.18 0.08 0.18 0.17 0 0.25 E"},
		"path:11": {kind: "path", name: "turnDown", defaultPath: "M 0 0 L 0.18 0 C 0.25 0 0.25 0.07 0.25 0.14 L 0.25 0.25 E"},
		"path:12": {kind: "path", name: "turnUp", defaultPath: "M 0 0 L 0.18 0 C 0.25 0 0.25 -0.07 0.25 -0.14 L 0.25 -0.25 E"},
		"path:13": {kind: "path", name: "turnDownRight", defaultPath: "M 0 0 L 0 0.18 C 0 0.25 0.07 0.25 0.14 0.25 L 0.25 0.25 E"},
		"path:14": {kind: "path", name: "turnUpRight", defaultPath: "M 0 0 L 0 -0.18 C 0 -0.25 0.07 -0.25 0.14 -0.25 L 0.25 -0.25 E"},
		"path:15": {kind: "path", name: "circle", defaultPath: "M 0 -0.125 C 0.069 -0.125 0.125 -0.069 0.125 0 C 0.125 0.069 0.069 0.125 0 0.125 C -0.069 0.125 -0.125 0.069 -0.125 0 C -0.125 -0.069 -0.069 -0.125 0 -0.125 Z"},
		"path:16": {kind: "path", name: "diamond", defaultPath: "M 0 -0.125 L 0.125 0 L 0 0.125 L -0.125 0 Z"},
		"path:17": {kind: "path", name: "square", defaultPath: "M 0 0 L 0.2 0 L 0.2 0.2 L 0 0.2 Z"},
		"path:18": {kind: "path", name: "triangle", defaultPath: "M 0 0 L 0.125 0.2 L -0.125 0.2 Z"},
		"path:19": {kind: "path", name: "figure8", defaultPath: "M 0 0 C 0.12 -0.12 0.24 0.12 0.12 0.12 C 0 0.12 -0.12 -0.12 -0.12 0 C -0.12 0.12 0 0.12 0 0 Z"},
		"path:20": {kind: "path", name: "sCurve1", defaultPath: "M 0 0 C 0.12 0 0.12 0.25 0.25 0.25 E"},
		"path:21": {kind: "path", name: "sCurve2", defaultPath: "M 0 0 C 0 0.12 0.25 0.12 0.25 0.25 E"},
		"path:22": {kind: "path", name: "sineWave", defaultPath: "M 0 0 C 0.04 -0.1 0.08 0.1 0.125 0 C 0.17 -0.1 0.21 0.1 0.25 0 E"},
		"path:23": {kind: "path", name: "bounceRight", defaultPath: "M 0 0 C 0.04 -0.15 0.08 -0.15 0.12 0 C 0.15 -0.09 0.18 -0.09 0.21 0 C 0.23 -0.04 0.24 -0.04 0.25 0 E"},
		"path:24": {kind: "path", name: "bounceLeft", defaultPath: "M 0 0 C -0.04 -0.15 -0.08 -0.15 -0.12 0 C -0.15 -0.09 -0.18 -0.09 -0.21 0 C -0.23 -0.04 -0.24 -0.04 -0.25 0 E"},
		"path:25": {kind: "path", name: "loopDeLoop", defaultPath: "M 0 0 C 0.15 0 0.15 -0.15 0.08 -0.15 C 0.01 -0.15 0.01 0 0.18 0 L 0.25 0 E"},
		"path:26": {kind: "path", name: "heart", defaultPath: "M 0 0.05 C 0 -0.05 -0.12 -0.05 -0.12 0.04 C -0.12 0.12 0 0.18 0 0.22 C 0 0.18 0.12 0.12 0.12 0.04 C 0.12 -0.05 0 -0.05 0 0.05 Z"},
		"path:27": {kind: "path", name: "star5", defaultPath: "M 0 -0.12 L 0.07 0.10 L -0.11 -0.04 L 0.11 -0.04 L -0.07 0.10 Z"},
		"path:28": {kind: "path", name: "spiralLeft", defaultPath: "M 0 0 C 0.08 -0.08 0.16 0.08 0 0.12 C -0.18 0.12 -0.18 -0.16 0 -0.16 E"},
		"path:29": {kind: "path", name: "spiralRight", defaultPath: "M 0 0 C -0.08 -0.08 -0.16 0.08 0 0.12 C 0.18 0.12 0.18 -0.16 0 -0.16 E"},
		"path:30": {kind: "path", name: "zigzag", defaultPath: "M 0 0 L 0.06 -0.08 L 0.12 0.08 L 0.18 -0.08 L 0.25 0 E"},
	}
	pptxStrictToTransitionalNS = map[string]string{
		"http://purl.oclc.org/ooxml/wordprocessingml/main":              "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
		"http://purl.oclc.org/ooxml/spreadsheetml/main":                 "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
		"http://purl.oclc.org/ooxml/presentationml/main":                "http://schemas.openxmlformats.org/presentationml/2006/main",
		"http://purl.oclc.org/ooxml/drawingml/main":                     "http://schemas.openxmlformats.org/drawingml/2006/main",
		"http://purl.oclc.org/ooxml/drawingml/chart":                    "http://schemas.openxmlformats.org/drawingml/2006/chart",
		"http://purl.oclc.org/ooxml/drawingml/chartDrawing":             "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing",
		"http://purl.oclc.org/ooxml/drawingml/diagram":                  "http://schemas.openxmlformats.org/drawingml/2006/diagram",
		"http://purl.oclc.org/ooxml/drawingml/picture":                  "http://schemas.openxmlformats.org/drawingml/2006/picture",
		"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing":    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
		"http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing":       "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
		"http://purl.oclc.org/ooxml/drawingml/lockedCanvas":             "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
		"http://purl.oclc.org/ooxml/drawingml/compatibility":            "http://schemas.openxmlformats.org/drawingml/2006/compatibility",
		"http://purl.oclc.org/ooxml/officeDocument/relationships":       "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
		"http://purl.oclc.org/ooxml/officeDocument/math":                "http://schemas.openxmlformats.org/officeDocument/2006/math",
		"http://purl.oclc.org/ooxml/officeDocument/extended-properties": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
		"http://purl.oclc.org/ooxml/officeDocument/custom-properties":   "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
		"http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes":      "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
		"http://purl.oclc.org/ooxml/officeDocument/bibliography":        "http://schemas.openxmlformats.org/officeDocument/2006/bibliography",
		"http://purl.oclc.org/ooxml/officeDocument/customXml":           "http://schemas.openxmlformats.org/officeDocument/2006/customXml",
		"http://purl.oclc.org/ooxml/officeDocument/sharedTypes":         "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes",
		"http://purl.oclc.org/ooxml/officeDocument/characteristics":     "http://schemas.openxmlformats.org/officeDocument/2006/characteristics",
		"http://purl.oclc.org/ooxml/schemaLibrary/main":                 "http://schemas.openxmlformats.org/schemaLibrary/2006/main",
	}
)

// pptxAnimPresetSpec 描述单个PowerPoint预设动画的行为类别、预设名、滤镜名称、默认方向、默认路径与目标属性
type pptxAnimPresetSpec struct {
	kind        string
	name        string
	filter      string
	defaultDir  string
	defaultPath string
	attr        string
}

// pptxConnShapeInfo 保存幻灯片中可被连接符锚定形状的最新绝对包围盒与几何变换
type pptxConnShapeInfo struct {
	bounds gfxgo.Rect
	rot    float64
	flipH  bool
	flipV  bool
}

// pptxOPCSink 抽象内存OPC写出器与流式OPC写出器的统一部件及关系写入接口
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
	fullScreen       bool
	isNarration      bool
	endConds         []SlideTimeCond
}

// pptxShapeIDAllocator 为单页、母版或版式分配稳定保真的非冲突ShapeID与OLE spid
type pptxShapeIDAllocator struct {
	used         map[uint32]bool
	reserved     map[uint32]bool
	usedOLEspids map[string]bool
	next         uint32
	nextOLEspid  uint64
}

// pptxCommentAuthorEntry 记录批注写出期间汇总的作者元数据
type pptxCommentAuthorEntry struct {
	id         string
	numID      int
	name       string
	initials   string
	userID     string
	providerID string
	lastIdx    uint32
	clrIdx     int
	hasClrIdx  bool
}

// pptxWriteContext 保存PPTX序列化期间的OPC输出目标、图表、媒体、内嵌表、SmartArt、主题覆盖、字体与批注编号及去重表
type pptxWriteContext struct {
	sink                 pptxOPCSink
	ow                   *opcWriter
	cancelCtx            context.Context
	mediaSeq             int
	chartSeq             int
	chartStyleSeq        int
	embedSeq             int
	diagramSeq           int
	themeOvrSeq          int
	avSeq                int
	fontSeq              int
	rawPartSeq           uint64
	legacyCmtSeq         int
	modernCmtSeq         int
	notesMasterTarget    string
	rootDir              string
	hasRootDir           bool
	hasPreservedPkg      bool
	preservedPkg         *opcPackage
	preservedMediaReady  bool
	preservedMediaByHash map[[32]byte]string
	resolveSlideJump     func(uri string) (string, bool)
	slideIDByNorm        map[string]int64
	origSlideIDToFinal   map[int64]int64
	deadOrigSlideIDs     map[int64]bool
	sectionFirstSlideIDs map[string]string
	mediaPool            *opcMediaPool
	reusedMediaParts     map[string]bool
	preservedRefParts    map[string]bool
	mediaMap             map[[32]byte]string
	avMap                map[[32]byte]string
	fontMap              map[[32]byte]string
	rawPartMap           map[[32]byte]string
	rawPartWritten       map[string]string
	writtenRawParts      map[string]bool
	rawSubRelWritten     map[string]bool
	legacyAuthors        []pptxCommentAuthorEntry
	legacyAuthorIdx      map[string]int
	legacyAuthorUsedIdx  map[int]map[uint32]bool
	nextLegacyAuthorID   int
	modernAuthors        []pptxCommentAuthorEntry
	modernAuthorIDs      map[string]string
	modernAuthorUsedIDs  map[string]bool
	usedModernCommentIDs map[string]bool
	modernCommentGUIDSeq uint64
	wroteLegacyComments  bool
	wroteModernComments  bool
	svgFontCat           *fontCatalog
	svgFontInit          bool
	embeddedFonts        []PresentationEmbeddedFont
	layoutMasterClrMap   map[string]map[string]string
	err                  error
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
	width                    float64
	height                   float64
	sizeType                 string
	notesWidth               float64
	notesHeight              float64
	firstSlideNum            int
	showSpecialPlsOnTitleSld *bool
	rtl                      bool
	strictFirstAndLastChars  *bool
	masterRelIDs             []string
	masterIDs                []int64
	notesMasterRelID         string
	handoutMasterRelID       string
	slideRelIDs              []string
	slideIDs                 []int64
	sections                 []SlideSection
	customShows              []PresentationCustomShow
	defaultTextStyle         *SlideTextStyle
	addPresMedia             func([]byte, string) (string, bool)
	embeddedFontXML          []byte
	prot                     *PresentationProtection
	extLstXML                []byte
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
	slideEntries         []pptxPresSlideEntry
	updateMasters        bool
	masterRelIDs         []string
	masterIDs            []int64
	updateNotesMaster    bool
	notesMasterRelID     string
	updateHandoutMaster  bool
	handoutMasterRelID   string
	updateSections       bool
	sections             []SlideSection
	updateCustShows      bool
	customShows          []PresentationCustomShow
	updateSize           bool
	width                float64
	height               float64
	sizeType             string
	updateNotesSize      bool
	notesWidth           float64
	notesHeight          float64
	updateFirstNum       bool
	firstSlideNum        int
	updateDefaultTxStyle bool
	defaultTextStyle     *SlideTextStyle
	addPresMedia         func([]byte, string) (string, bool)
	updateEmbFonts       bool
	embeddedFontXML      []byte
	updateProt           bool
	prot                 *PresentationProtection
	updateExtLst         bool
	extLstXML            []byte
}

// pptxNotesHandoutWriteOpts 配置备注母版与讲义母版写出时的目标部件路径与默认主主题路径
type pptxNotesHandoutWriteOpts struct {
	notesMasterPart   string
	handoutMasterPart string
	defaultThemePart  string
	reservedThemes    map[string]bool
}

// pptxScaffoldSpec 汇总流式写出器封口时生成基础结构部件所需的完整规格
type pptxScaffoldSpec struct {
	mainCT              string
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
	notesMaster         *SlideNotesMaster
	handoutMaster       *SlideHandoutMaster
	defaultTextStyle    *SlideTextStyle
	presProps           *PresentationProperties
	viewProps           *PresentationViewProperties
	tableStyles         []SlideTableStyleDef
	defaultTableStyleID string
	sections            []SlideSection
	customShows         []PresentationCustomShow
	embeddedFonts       []PresentationEmbeddedFont
	usedRunes           map[rune]bool
	prot                *PresentationProtection
}

// PresentationImportOptions 配置跨演示文稿导入单张幻灯片时的母版、版式与主题视觉策略（UseDestinationTheme为零值false时保留源母版、版式与主题视觉，置true时沿用目标演示文稿主题与母版）
type PresentationImportOptions struct {
	UseDestinationTheme bool
}

// PresentationAppendOptions 配置整份演示文稿追加合并时的母版、版式与主题视觉策略（UseDestinationTheme为零值false时保留源母版、版式与主题视觉，置true时沿用目标演示文稿主题与母版）
type PresentationAppendOptions struct {
	UseDestinationTheme bool
}

// pptxAppendPaddedUint 向字节切片追加指定进制与最小宽度的前导零无符号整数
// 入参: buf 目标字节切片, v 无符号整数值, base 进制(10或16), width 最小字符宽度, upper 是否大写十六进制
// 返回: []byte 追加后的字节切片
func pptxAppendPaddedUint(buf []byte, v uint64, base, width int, upper bool) []byte {
	var tmp [32]byte
	dig := strconv.AppendUint(tmp[:0], v, base)
	if upper {
		for i := range dig {
			if dig[i] >= 'a' && dig[i] <= 'f' {
				dig[i] -= 'a' - 'A'
			}
		}
	}
	for i := len(dig); i < width; i++ {
		buf = append(buf, '0')
	}
	return append(buf, dig...)
}

// pptxFormatFieldGUID 按序号生成确定性字段GUID字符串
// 入参: seq 字段序号
// 返回: string 格式化GUID字符串
func pptxFormatFieldGUID(seq int) string {
	var buf [38]byte
	b := append(buf[:0], "{00000000-0000-0000-0000-"...)
	b = pptxAppendPaddedUint(b, uint64(max(seq, 0)), 10, 12, false)
	b = append(b, '}')
	return string(b)
}

// pptxFormatSectionGUID 生成节标识确定性GUID字符串
// 入参: hi 高段无符号值, lo 低段无符号值
// 返回: string 格式化GUID字符串
func pptxFormatSectionGUID(hi, lo uint64) string {
	var buf [38]byte
	b := append(buf[:0], '{')
	b = pptxAppendPaddedUint(b, hi, 16, 8, true)
	b = append(b, "-5E00-4000-8000-"...)
	b = pptxAppendPaddedUint(b, lo, 16, 12, true)
	b = append(b, '}')
	return string(b)
}

// pptxFormatCommentGUID 按前缀与序号生成现代批注GUID字符串
// 入参: prefix 高位前缀掩码, seq 递增序号
// 返回: string 格式化GUID字符串
func pptxFormatCommentGUID(prefix uint32, seq uint64) string {
	var buf [38]byte
	b := append(buf[:0], '{')
	b = pptxAppendPaddedUint(b, uint64(prefix|uint32((seq>>48)&0x0FFFFFFF)), 16, 8, true)
	b = append(b, '-')
	b = pptxAppendPaddedUint(b, (seq>>32)&0xFFFF, 16, 4, true)
	b = append(b, "-4000-8000-"...)
	b = pptxAppendPaddedUint(b, seq&0xFFFFFFFFFFFF, 16, 12, true)
	b = append(b, '}')
	return string(b)
}

// pptxFormatAuthorGUID 按序号生成现代批注作者GUID字符串
// 入参: seq 递增序号
// 返回: string 格式化GUID字符串
func pptxFormatAuthorGUID(seq uint64) string {
	var buf [38]byte
	b := append(buf[:0], "{A0000000-0000-4000-8000-"...)
	b = pptxAppendPaddedUint(b, seq, 16, 12, true)
	b = append(b, '}')
	return string(b)
}

// pptxFormatHexLower8 将前8字节编码为16位小写十六进制字符串
// 入参: raw 至少8字节的切片
// 返回: string 16位小写十六进制字符串
func pptxFormatHexLower8(raw []byte) string {
	const hexChars = "0123456789abcdef"
	var out [16]byte
	for i := 0; i < 8 && i < len(raw); i++ {
		out[i*2] = hexChars[raw[i]>>4]
		out[i*2+1] = hexChars[raw[i]&0x0F]
	}
	return string(out[:])
}

// NewPresentation 创建默认16:9宽屏(960x540pt)空白演示文稿模型
// 返回: *Presentation 新建演示文稿模型
func NewPresentation() *Presentation {
	return &Presentation{
		Width:            pptxDefaultWidthPt,
		Height:           pptxDefaultHeightPt,
		NotesWidth:       pptxDefaultNotesWidthPt,
		NotesHeight:      pptxDefaultNotesHeightPt,
		FirstSlideNum:    1,
		HasFirstSlideNum: true,
		Properties:       DocumentProperties{Application: "xiaoqidun/ooxgo"},
		Slides:           make([]*Slide, 0, 8),
		directFont:       &pptxDirectFontState{},
	}
}

// pptxIsFinite 判断浮点数是否为有限值（过滤NaN与正负无穷）
// 入参: v 待检测浮点数
// 返回: bool 是否为有限实数
func pptxIsFinite(v float64) bool {
	return !math.IsNaN(v) && !math.IsInf(v, 0)
}

// pptxSafeScaledInt64 将浮点数乘以比例因子后安全四舍五入为int64并过滤NaN/Inf与溢出回绕
// 入参: v 原始浮点数, scale 乘法比例因子
// 返回: int64 安全饱和后的整数结果
func pptxSafeScaledInt64(v, scale float64) int64 {
	if !pptxIsFinite(v) || !pptxIsFinite(scale) {
		return 0
	}
	r := math.Round(v * scale)
	if !pptxIsFinite(r) {
		if math.IsInf(r, 1) || (v*scale > 0) {
			return math.MaxInt64
		}
		if math.IsInf(r, -1) || (v*scale < 0) {
			return math.MinInt64
		}
		return 0
	}
	if r >= pptxMaxSafeFloatInt64 {
		return math.MaxInt64
	}
	if r <= -pptxMaxSafeFloatInt64 {
		return math.MinInt64
	}
	return int64(r)
}

// pptxSafePtToEMU 将磅值安全转换为整数EMU并过滤NaN/Inf与溢出回绕
// 入参: pt 磅值长度
// 返回: int64 安全EMU整数
func pptxSafePtToEMU(pt float64) int64 {
	return pptxSafeScaledInt64(pt, emuPerPt)
}

// pptxSafeNonNegPtToEMU 将非负磅值安全转换为整数EMU（NaN/Inf与负值返回0）
// 入参: pt 磅值长度
// 返回: int64 非负安全EMU整数
func pptxSafeNonNegPtToEMU(pt float64) int64 {
	if !pptxIsFinite(pt) || pt <= 0 {
		return 0
	}
	return pptxSafeScaledInt64(pt, emuPerPt)
}

// pptxSafeAngle60000 将角度值规范到[0,360)并安全转换为DrawingML的1/60000度整数
// 入参: deg 角度值
// 返回: int64 安全DrawingML角度整数
func pptxSafeAngle60000(deg float64) int64 {
	if !pptxIsFinite(deg) {
		return 0
	}
	return pptxSafeScaledInt64(mod360(deg), 60000.0)
}

// pptxSafeClamp01Pct 将[0,1]归一化比例安全转换为[0,100000]百分比整数并过滤NaN/Inf
// 入参: v 归一化比例值
// 返回: int64 [0,100000]范围内的整数百分比
func pptxSafeClamp01Pct(v float64) int64 {
	if !pptxIsFinite(v) {
		return 0
	}
	return int64(math.Round(clamp01(v) * 100000.0))
}

// pptxIsValidXMLNCName 校验字符串是否为严格合法的ASCII XML NCName本地标签名
// 入参: name 待校验标签本地名
// 返回: bool 是否合法
func pptxIsValidXMLNCName(name string) bool {
	if len(name) == 0 {
		return false
	}
	for i := 0; i < len(name); i++ {
		c := name[i]
		isLetter := (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')
		if i == 0 {
			if !isLetter && c != '_' {
				return false
			}
			continue
		}
		if !isLetter && !(c >= '0' && c <= '9') && c != '_' && c != '-' && c != '.' {
			return false
		}
	}
	return true
}

// pptxPartDirPrefix 提取主部件所在的规范化目录前缀（如"ppt/"、"deck/"或根路径""）
// 入参: partPath 主部件OPC路径
// 返回: string 目录前缀（非空时以"/"结尾）
func pptxPartDirPrefix(partPath string) string {
	clean := cleanOPCPartPath(partPath)
	if clean == "" {
		return "ppt/"
	}
	dir := path.Dir(clean)
	if dir == "." || dir == "/" || dir == "" {
		return ""
	}
	return strings.TrimSuffix(dir, "/") + "/"
}

// pptxIsZoomGraphicXML 基于XML元素结构判断原始片段是否包含PowerPoint幻灯片/节/摘要缩放定位(Zoom)节点
// 入参: raw 原始XML字节片段
// 返回: bool 是否为Zoom图形节点
func pptxIsZoomGraphicXML(raw []byte) bool {
	if len(raw) == 0 {
		return false
	}
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "sldZm", "sectionZm", "summaryZm", "sldZmObj", "sectionZmObj", "summaryZmObj", "zmPr", "slideZoom", "sectionZoom", "summaryZoom":
			return true
		}
		if ns := strings.ToLower(sc.namespaceURI()); ns != "" {
			if strings.Contains(ns, "/powerpoint/2016/slidezoom") ||
				strings.Contains(ns, "/powerpoint/2016/sectionzoom") ||
				strings.Contains(ns, "/powerpoint/2016/summaryzoom") {
				return true
			}
		}
	}
	return false
}

// pptxRewriteZoomSlideIDsXML 逐一按每个sldZmObj节点关联关系与原sldId映射重写最终ST_SlideId（支持多目标SummaryZoom与无关系原生SlideZoom）
// 入参: raw 原始Zoom XML字节切片, resolve 目标ST_SlideId解析回调(curID为原sldId，relID为节点内关联r:id，objIdx为0基序号)
// 返回: []byte 更新sldId后的XML字节切片
func pptxRewriteZoomSlideIDsXML(raw []byte, resolve func(curID int64, relID string, objIdx int) (int64, bool)) []byte {
	if len(raw) == 0 || resolve == nil {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	type patchItem struct {
		start int
		end   int
		newID int64
	}
	var patches []patchItem
	objIdx := 0
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("sldZmObj") {
			openStart := sc.tagStart
			openEnd := sc.pos
			curID, _ := parseIntBytes(attrOrEmpty(sc, "sldId"))
			relID := pptxAttrRID(sc)
			if sc.kind == xmlStart {
				body := sc.captureElementXML()
				if relID == "" {
					if rids := pptxExtractRelIDsFromXML(body); len(rids) > 0 {
						relID = rids[0]
					}
				}
			}
			if nextID, ok := resolve(curID, relID, objIdx); ok && nextID >= pptxMinSlideID && nextID <= pptxMaxSlideID && nextID != curID {
				patches = append(patches, patchItem{start: openStart, end: openEnd, newID: nextID})
			}
			objIdx++
		}
	}
	if len(patches) == 0 {
		return raw
	}
	out := make([]byte, 0, len(raw)+len(patches)*8)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor || pt.end > len(raw) {
			continue
		}
		out = append(out, raw[cursor:pt.start]...)
		tag := raw[pt.start:pt.end]
		out = append(out, pptxPatchRootTagAttrs(tag, map[string]string{"sldId": strconv.FormatInt(pt.newID, 10)}, nil)...)
		cursor = pt.end
	}
	out = append(out, raw[cursor:]...)
	return out
}

// pptxRewriteZoomSectionIDXML 将SectionZoom原始XML中sectionZmObj节点的sectionId属性按旧新GUID映射表重写
// 入参: raw 原始Zoom XML字节切片, secIDMap 大写旧GUID到新GUID的映射表
// 返回: []byte 更新sectionId后的XML字节切片
func pptxRewriteZoomSectionIDXML(raw []byte, secIDMap map[string]string) []byte {
	if len(raw) == 0 || len(secIDMap) == 0 {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	type patchItem struct {
		start int
		end   int
		newID string
	}
	var patches []patchItem
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("sectionZmObj") {
			curID := strings.ToUpper(strings.TrimSpace(sc.attrValue("sectionId")))
			if curID == "" {
				continue
			}
			if mapped, ok := secIDMap[curID]; ok && mapped != "" {
				patches = append(patches, patchItem{start: sc.tagStart, end: sc.pos, newID: mapped})
			}
		}
	}
	if len(patches) == 0 {
		return raw
	}
	out := make([]byte, 0, len(raw)+len(patches)*16)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor || pt.end > len(raw) {
			continue
		}
		out = append(out, raw[cursor:pt.start]...)
		tag := raw[pt.start:pt.end]
		out = append(out, pptxPatchRootTagAttrs(tag, map[string]string{"sectionId": pt.newID}, nil)...)
		cursor = pt.end
	}
	out = append(out, raw[cursor:]...)
	return out
}

// pptxExtractZoomSectionIDs 提取Zoom原始XML中所有sectionZmObj/@sectionId列表（去重保留原样）
// 入参: raw 原始Zoom XML字节切片
// 返回: []string sectionId列表
func pptxExtractZoomSectionIDs(raw []byte) []string {
	if len(raw) == 0 {
		return nil
	}
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	var out []string
	seen := make(map[string]bool)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("sectionZmObj") {
			sid := strings.TrimSpace(sc.attrValue("sectionId"))
			up := strings.ToUpper(sid)
			if sid != "" && !seen[up] {
				seen[up] = true
				out = append(out, sid)
			}
		}
	}
	return out
}

// pptxXMLReferencesAnyRID 判断XML片段是否引用了给定集合中的任意关系ID
// 入参: raw 原始XML字节片段, rids 目标关系ID集合
// 返回: bool 是否引用了任意目标关系ID
func pptxXMLReferencesAnyRID(raw []byte, rids map[string]bool) bool {
	if len(raw) == 0 || len(rids) == 0 {
		return false
	}
	for _, id := range pptxExtractRelIDsFromXML(raw) {
		if rids[id] {
			return true
		}
	}
	return false
}

// pptxStripDeadZoomNodesXML 从原始幻灯片XML中精准摘除指向失效页的单个sldZmObj或全部失效的sectionZmObj，保留仍有存活页的SummaryZoom与SectionZoom
// 入参: raw 原始XML字节切片, deadRIDs 待清理的失效幻灯片关系ID集合
// 返回: []byte 清理后的XML字节切片, bool 是否发生了修改
func pptxStripDeadZoomNodesXML(raw []byte, deadRIDs map[string]bool) ([]byte, bool) {
	return pptxStripDeadZoomNodesWithIDsXML(raw, deadRIDs, nil, nil)
}

// pptxStripDeadZoomNodesWithIDsXML 结合失效关系ID、失效ST_SlideId与存活节GUID集合精准摘除失效Zoom子项，避免误删整张SummaryZoom或仍有存活页的SectionZoom
// 入参: raw 原始XML字节切片, deadRIDs 失效幻灯片关系ID集合, deadSlideIDs 失效ST_SlideId集合, aliveSectionIDs 大写存活节GUID集合（非空时对命中节的sectionZmObj免删）
// 返回: []byte 清理后的XML字节切片, bool 是否发生了修改
func pptxStripDeadZoomNodesWithIDsXML(raw []byte, deadRIDs map[string]bool, deadSlideIDs map[int64]bool, aliveSectionIDs map[string]bool) ([]byte, bool) {
	if len(raw) == 0 || (len(deadRIDs) == 0 && len(deadSlideIDs) == 0) || !pptxIsZoomGraphicXML(raw) {
		return raw, false
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	type span struct {
		start int
		end   int
	}
	type editSpan struct {
		start int
		end   int
		repl  []byte
	}
	pruneZoomBlock := func(block []byte) ([]byte, bool, bool) {
		type objInfo struct {
			start int
			end   int
			sid   int64
			secID string
			xml   []byte
			dead  bool
		}
		var sldObjs []objInfo
		var secObjs []objInfo
		var fbItems []objInfo
		inFallback := false
		fbDepth := 0
		inGrpSp := false
		grpDepth := 0
		bsc := acquireXMLScanner(block)
		for bsc.next() {
			switch bsc.kind {
			case xmlStart, xmlSelfClose:
				loc := string(bsc.local)
				if loc == "Fallback" && bsc.kind == xmlStart {
					inFallback = true
					fbDepth = bsc.depth
					continue
				}
				if inFallback && loc == "grpSp" && bsc.kind == xmlStart {
					inGrpSp = true
					grpDepth = bsc.depth
					continue
				}
				if loc == "sldZmObj" {
					st := bsc.tagStart
					sid, _ := parseIntBytes(attrOrEmpty(bsc, "sldId"))
					var elBytes []byte
					if bsc.kind == xmlStart {
						elBytes = bsc.captureElementXML()
					} else {
						elBytes = block[st:bsc.pos]
					}
					dead := (sid > 0 && deadSlideIDs[sid]) || pptxXMLReferencesAnyRID(elBytes, deadRIDs)
					sldObjs = append(sldObjs, objInfo{start: st, end: bsc.pos, sid: sid, xml: elBytes, dead: dead})
					continue
				}
				if loc == "sectionZmObj" {
					st := bsc.tagStart
					secID := strings.ToUpper(strings.TrimSpace(bsc.attrValue("sectionId")))
					var elBytes []byte
					if bsc.kind == xmlStart {
						elBytes = bsc.captureElementXML()
					} else {
						elBytes = block[st:bsc.pos]
					}
					dead := false
					if secID != "" && aliveSectionIDs != nil {
						if !aliveSectionIDs[secID] {
							dead = true
						}
					} else if pptxXMLReferencesAnyRID(elBytes, deadRIDs) {
						hasAliveRel := false
						for _, rid := range pptxExtractRelIDsFromXML(elBytes) {
							if !deadRIDs[rid] {
								hasAliveRel = true
								break
							}
						}
						if !hasAliveRel {
							dead = true
						}
					}
					secObjs = append(secObjs, objInfo{start: st, end: bsc.pos, secID: secID, xml: elBytes, dead: dead})
					continue
				}
				if inFallback && inGrpSp && (loc == "pic" || loc == "sp") {
					st := bsc.tagStart
					var elBytes []byte
					if bsc.kind == xmlStart {
						elBytes = bsc.captureElementXML()
					} else {
						elBytes = block[st:bsc.pos]
					}
					fbItems = append(fbItems, objInfo{start: st, end: bsc.pos, xml: elBytes, dead: pptxXMLReferencesAnyRID(elBytes, deadRIDs)})
				}
			case xmlEnd:
				if inGrpSp && bsc.isLocal("grpSp") && bsc.depth < grpDepth {
					inGrpSp = false
					grpDepth = 0
				}
				if inFallback && bsc.isLocal("Fallback") && bsc.depth < fbDepth {
					inFallback = false
					fbDepth = 0
				}
			}
		}
		releaseXMLScanner(bsc)
		if len(secObjs) > 0 {
			if len(fbItems) == len(secObjs) {
				for i := range secObjs {
					if secObjs[i].secID != "" && aliveSectionIDs != nil && aliveSectionIDs[secObjs[i].secID] {
						secObjs[i].dead = false
						fbItems[i].dead = false
						continue
					}
					if fbItems[i].dead {
						secObjs[i].dead = true
					}
				}
			} else if len(secObjs) == 1 && !secObjs[0].dead && pptxXMLReferencesAnyRID(block, deadRIDs) {
				if secObjs[0].secID != "" && aliveSectionIDs != nil && aliveSectionIDs[secObjs[0].secID] {
					stripped, chg := pptxStripDeadHyperlinkActionsXML(block, deadRIDs)
					return stripped, chg, false
				}
				secObjs[0].dead = true
			}
			alive := 0
			var rm []span
			for _, obj := range secObjs {
				if obj.dead {
					rm = append(rm, span{start: obj.start, end: obj.end})
				} else {
					alive++
				}
			}
			for _, fb := range fbItems {
				if fb.dead {
					rm = append(rm, span{start: fb.start, end: fb.end})
				}
			}
			if len(rm) == 0 {
				return block, false, false
			}
			if alive == 0 {
				return nil, true, true
			}
			sort.Slice(rm, func(i, j int) bool { return rm[i].start < rm[j].start })
			nb := make([]byte, 0, len(block))
			cur := 0
			for _, sp := range rm {
				if sp.start < cur {
					continue
				}
				nb = append(nb, block[cur:sp.start]...)
				cur = sp.end
			}
			nb = append(nb, block[cur:]...)
			return nb, true, false
		}
		if len(sldObjs) > 0 {
			if len(fbItems) == len(sldObjs) {
				for i := range sldObjs {
					if fbItems[i].dead {
						sldObjs[i].dead = true
					} else if sldObjs[i].dead {
						fbItems[i].dead = true
					}
				}
			} else if len(sldObjs) == 1 && !sldObjs[0].dead && pptxXMLReferencesAnyRID(block, deadRIDs) {
				sldObjs[0].dead = true
			}
			alive := 0
			var rm []span
			for _, obj := range sldObjs {
				if obj.dead {
					rm = append(rm, span{start: obj.start, end: obj.end})
				} else {
					alive++
				}
			}
			for _, fb := range fbItems {
				if fb.dead {
					rm = append(rm, span{start: fb.start, end: fb.end})
				}
			}
			if len(rm) == 0 {
				return block, false, false
			}
			if alive == 0 {
				return nil, true, true
			}
			sort.Slice(rm, func(i, j int) bool { return rm[i].start < rm[j].start })
			nb := make([]byte, 0, len(block))
			cur := 0
			for _, sp := range rm {
				if sp.start < cur {
					continue
				}
				nb = append(nb, block[cur:sp.start]...)
				cur = sp.end
			}
			nb = append(nb, block[cur:]...)
			return nb, true, false
		}
		if pptxXMLReferencesAnyRID(block, deadRIDs) {
			return nil, true, true
		}
		return block, false, false
	}
	var edits []editSpan
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		loc := string(sc.local)
		if loc == "AlternateContent" || loc == "pic" || loc == "sp" || loc == "graphicFrame" {
			start := sc.tagStart
			elem := sc.captureElementXML()
			end := sc.pos
			if pptxIsZoomGraphicXML(elem) {
				repl, chg, dropAll := pruneZoomBlock(elem)
				if chg {
					if dropAll {
						edits = append(edits, editSpan{start: start, end: end})
					} else {
						edits = append(edits, editSpan{start: start, end: end, repl: repl})
					}
				}
			}
		}
	}
	if len(edits) == 0 {
		return raw, false
	}
	out := make([]byte, 0, len(raw))
	cursor := 0
	for _, ed := range edits {
		if ed.start < cursor {
			continue
		}
		out = append(out, raw[cursor:ed.start]...)
		if len(ed.repl) > 0 {
			out = append(out, ed.repl...)
		}
		cursor = ed.end
	}
	out = append(out, raw[cursor:]...)
	return out, true
}

// pptxAllocValidSlideID 在ST_SlideId合法范围[256,2147483647]内安全分配不重复的幻灯片ID并防止整数溢出
// 入参: prefer 优先复用的目标ID, next 递增游标指针, used 已占用ID集合
// 返回: int64 合法唯一sldId, error 空间耗尽错误
func pptxAllocValidSlideID(prefer int64, next *int64, used map[int64]bool) (int64, error) {
	if prefer >= pptxMinSlideID && prefer <= pptxMaxSlideID && !used[prefer] {
		used[prefer] = true
		if next != nil && prefer >= *next {
			if prefer < pptxMaxSlideID {
				*next = prefer + 1
			} else {
				*next = pptxMinSlideID
			}
		}
		return prefer, nil
	}
	start := int64(pptxMinSlideID)
	if next != nil && *next >= pptxMinSlideID && *next <= pptxMaxSlideID {
		start = *next
	}
	for cand := start; cand <= pptxMaxSlideID; cand++ {
		if !used[cand] {
			used[cand] = true
			if next != nil {
				if cand < pptxMaxSlideID {
					*next = cand + 1
				} else {
					*next = pptxMinSlideID
				}
			}
			return cand, nil
		}
	}
	for cand := int64(pptxMinSlideID); cand < start; cand++ {
		if !used[cand] {
			used[cand] = true
			if next != nil {
				if cand < pptxMaxSlideID {
					*next = cand + 1
				} else {
					*next = pptxMinSlideID
				}
			}
			return cand, nil
		}
	}
	return 0, fmt.Errorf("%w: exhausted valid ST_SlideId range", ErrOutOfRange)
}

// pptxAllocCustomShowID 分配不与已有PresentationCustomShow冲突的uint32编号并防止MaxUint32回绕重复
// 入参: shows 已有自定义放映切片
// 返回: uint32 新分配的唯一ID, bool 是否分配成功
func pptxAllocCustomShowID(shows []PresentationCustomShow) (uint32, bool) {
	used := make(map[uint32]bool, len(shows))
	var maxID uint32
	for _, cs := range shows {
		used[cs.ID] = true
		if cs.ID > maxID {
			maxID = cs.ID
		}
	}
	if maxID < math.MaxUint32 && !used[maxID+1] {
		return maxID + 1, true
	}
	for cand := uint32(1); cand != 0; cand++ {
		if !used[cand] {
			return cand, true
		}
	}
	if !used[0] {
		return 0, true
	}
	return 0, false
}

// pptxSerializeMathFormulaXML 保真序列化PPTX段落内MathFormula的OMML片段并补齐必要命名空间声明
// 入参: mf 目标数学公式指针
// 返回: []byte 可直接嵌入<a14:m>内的语法合法OMML字节切片
func pptxSerializeMathFormulaXML(mf *MathFormula) []byte {
	if mf == nil {
		return nil
	}
	rn := mf.resolvedNode()
	if len(mf.RawXML) > 0 && rn != nil {
		align := strings.TrimSpace(mf.Align)
		needWrap := mf.Display && (rn.Kind != ommlKindMathPara || (align != "" && (!rn.HasJC || rn.JC != align)))
		if !needWrap {
			trimmed := bytes.TrimSpace(stripUTF8BOM(mf.RawXML))
			if len(trimmed) > 0 {
				return pptxEnsureOMMLNamespaces(trimmed)
			}
		}
		if out, err := mf.MarshalXMLBytes(); err == nil && len(out) > 0 {
			return out
		}
	}
	if rn != nil {
		if mf.Display {
			if out, err := mf.MarshalXMLBytes(); err == nil && len(out) > 0 {
				return out
			}
		}
		return marshalOMMLNode(rn)
	}
	if len(mf.RawXML) > 0 {
		return pptxEnsureOMMLNamespaces(bytes.TrimSpace(stripUTF8BOM(mf.RawXML)))
	}
	return nil
}

// pptxStripDeadHyperlinkActionsXML 从原始XML字节中移除引用已删除关系ID的hlinkClick、hlinkMouseOver与Zoom节点
// 入参: raw 原始XML字节切片, deadRIDs 待清理的失效关系ID集合
// 返回: []byte 清理后的XML字节切片, bool 是否发生了修改
func pptxStripDeadHyperlinkActionsXML(raw []byte, deadRIDs map[string]bool) ([]byte, bool) {
	if len(raw) == 0 || len(deadRIDs) == 0 {
		return raw, false
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	zoomCleaned, zoomChanged := pptxStripDeadZoomNodesXML(raw, deadRIDs)
	raw = zoomCleaned
	type span struct {
		start int
		end   int
	}
	var drops []span
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	dropDepth := 0
	dropStart := -1
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if dropDepth > 0 {
				if sc.kind == xmlStart {
					dropDepth++
				}
				continue
			}
			loc := string(sc.local)
			if loc == "hlinkClick" || loc == "hlinkMouseOver" {
				rid := pptxAttrRID(sc)
				if rid != "" && deadRIDs[rid] {
					if sc.kind == xmlSelfClose {
						drops = append(drops, span{start: sc.tagStart, end: sc.pos})
					} else {
						dropDepth = 1
						dropStart = sc.tagStart
					}
				}
			}
		case xmlEnd:
			if dropDepth > 0 {
				dropDepth--
				if dropDepth == 0 && dropStart >= 0 {
					drops = append(drops, span{start: dropStart, end: sc.pos})
					dropStart = -1
				}
			}
		}
	}
	if len(drops) == 0 {
		return raw, zoomChanged
	}
	out := make([]byte, 0, len(raw))
	cursor := 0
	for _, sp := range drops {
		if sp.start < cursor {
			continue
		}
		out = append(out, raw[cursor:sp.start]...)
		cursor = sp.end
	}
	out = append(out, raw[cursor:]...)
	return out, true
}

// pptxUpdateSlideActionJumpInPlace 按映射回调原地更新或清理单个动作和回退链接中的内部幻灯片跳转URI
// 入参: act 动作结构体指针地址, linkURI 回退超链接字符串指针, remap 内部路径重映射回调（返回空串与false表示已删清理）
func pptxUpdateSlideActionJumpInPlace(act **SlideAction, linkURI *string, remap func(string) (string, bool)) {
	if act != nil && *act != nil && (*act).URI != "" && pptxIsInternalSlideURI((*act).URI) {
		if next, ok := remap((*act).URI); ok && next != "" {
			(*act).URI = next
		} else {
			(*act).URI = ""
			if strings.EqualFold((*act).Action, "ppaction://hlinksldjump") {
				(*act).Action = ""
			}
			if (*act).Action == "" && (*act).Tooltip == "" && (*act).TargetFrame == "" && len((*act).SoundData) == 0 && (*act).SoundName == "" && !(*act).EndSound {
				*act = nil
			}
		}
	}
	if linkURI != nil && *linkURI != "" && pptxIsInternalSlideURI(*linkURI) {
		if next, ok := remap(*linkURI); ok && next != "" {
			*linkURI = next
		} else {
			*linkURI = ""
		}
	}
}

// pptxRewriteZoomRawRelsWithSections 更新或清理Zoom元素中的/slide内部跳转关系并保留仍有存活页的SectionZoom，返回该Zoom元素是否仍应保留
// 入参: el 待处理的幻灯片元素指针, defaultSrcPart 默认源幻灯片路径, remap 内部路径重映射回调, aliveSectionFirstPart 大写存活节GUID到该节首张存活页部件路径的映射（可为nil）
// 返回: bool 该元素是否应保留在幻灯片中
func pptxRewriteZoomRawRelsWithSections(el *SlideElement, defaultSrcPart string, remap func(string) (string, bool), aliveSectionFirstPart map[string]string) bool {
	if el == nil || !pptxIsZoomGraphicXML(el.RawGraphicXML) || len(el.rawRels) == 0 {
		return true
	}
	srcP := el.srcPartPath
	if srcP == "" {
		srcP = defaultSrcPart
	}
	if srcP == "" {
		srcP = "ppt/slides/slide1.xml"
	}
	secIDs := pptxExtractZoomSectionIDs(el.RawGraphicXML)
	var aliveSectionSet map[string]bool
	fallbackSecPart := ""
	if len(aliveSectionFirstPart) > 0 {
		aliveSectionSet = make(map[string]bool, len(aliveSectionFirstPart))
		for k := range aliveSectionFirstPart {
			aliveSectionSet[k] = true
		}
		if len(secIDs) == 1 {
			fallbackSecPart = aliveSectionFirstPart[strings.ToUpper(secIDs[0])]
		}
	}
	deadRIDs := make(map[string]bool)
	keptRels := make([]opcRel, 0, len(el.rawRels))
	hadSlideRel := false
	keptSlideRel := false
	for _, r := range el.rawRels {
		if !strings.EqualFold(r.TargetMode, "External") && pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
			hadSlideRel = true
			absTgt := cleanOPCPartPath(pptxResolveOPCTarget(srcP, r.Target))
			if absTgt == "" {
				absTgt = cleanOPCPartPath(r.Target)
			}
			next, ok := remap(absTgt)
			if (!ok || next == "") && fallbackSecPart != "" {
				next = fallbackSecPart
				ok = true
			}
			if !ok || next == "" {
				deadRIDs[r.ID] = true
				continue
			}
			keptSlideRel = true
			if next != absTgt {
				r.Target = pptxResolveRelativeTarget(srcP, "/"+cleanOPCPartPath(next), "", srcP)
			}
		}
		keptRels = append(keptRels, r)
	}
	if !hadSlideRel || len(deadRIDs) == 0 {
		el.rawRels = keptRels
		return true
	}
	if !keptSlideRel && len(secIDs) == 0 {
		return false
	}
	cleaned, _ := pptxStripDeadZoomNodesWithIDsXML(el.RawGraphicXML, deadRIDs, nil, aliveSectionSet)
	if len(bytes.TrimSpace(cleaned)) == 0 {
		return false
	}
	el.RawGraphicXML = cleaned
	el.rawRels = keptRels
	return true
}

// pptxRewriteSlideElementsJumpsInPlace 递归更新元素指针切片中的内部幻灯片跳转并同步清理失效Zoom元素
// 入参: elems 元素指针切片地址, defaultSrcPart 默认源幻灯片路径, remap 内部路径重映射回调
func pptxRewriteSlideElementsJumpsInPlace(elems *[]*SlideElement, defaultSrcPart string, remap func(string) (string, bool)) {
	pptxRewriteSlideElementsJumpsWithSections(elems, defaultSrcPart, remap, nil)
}

// pptxRewriteSlideElementsJumpsWithSections 递归更新元素指针切片中的内部幻灯片跳转、清理失效Zoom并保留仍有存活页的SectionZoom
// 入参: elems 元素指针切片地址, defaultSrcPart 默认源幻灯片路径, remap 内部路径重映射回调, aliveSectionFirstPart 大写存活节GUID到首张存活页部件路径映射（可为nil）
func pptxRewriteSlideElementsJumpsWithSections(elems *[]*SlideElement, defaultSrcPart string, remap func(string) (string, bool), aliveSectionFirstPart map[string]string) {
	if elems == nil {
		return
	}
	var walkParas func(paras []SlideParagraph)
	walkParas = func(paras []SlideParagraph) {
		for pi := range paras {
			for ri := range paras[pi].Runs {
				r := &paras[pi].Runs[ri]
				pptxUpdateSlideActionJumpInPlace(&r.Action, &r.LinkURI, remap)
				pptxUpdateSlideActionJumpInPlace(&r.HoverAction, nil, remap)
			}
		}
	}
	var walkElem func(el *SlideElement) bool
	walkElem = func(el *SlideElement) bool {
		if el == nil {
			return true
		}
		if !pptxRewriteZoomRawRelsWithSections(el, defaultSrcPart, remap, aliveSectionFirstPart) {
			return false
		}
		pptxUpdateSlideActionJumpInPlace(&el.Action, &el.LinkURI, remap)
		pptxUpdateSlideActionJumpInPlace(&el.HoverAction, nil, remap)
		walkParas(el.Paragraphs)
		if el.Table != nil {
			for ri := range el.Table.Rows {
				for ci := range el.Table.Rows[ri] {
					walkParas(el.Table.Rows[ri][ci].Paragraphs)
				}
			}
		}
		if len(el.Children) > 0 {
			kept := el.Children[:0]
			for i := range el.Children {
				if walkElem(&el.Children[i]) {
					kept = append(kept, el.Children[i])
				}
			}
			clear(el.Children[len(kept):])
			el.Children = kept
		}
		return true
	}
	s := *elems
	kept := s[:0]
	for _, el := range s {
		if walkElem(el) {
			kept = append(kept, el)
		}
	}
	for i := len(kept); i < len(s); i++ {
		s[i] = nil
	}
	*elems = kept
}

// pptxNormalizeInternalSlideURI 校验并规范化内部幻灯片跳转URI（支持ppt/slides/、slides/、../slides/、./与同目录slideN.xml）
// 入参: uri 原始链接或动作URI
// 返回: string 规范化后的路径, string 原始路径前缀形态("../slides"/"./"/""/目录名), bool 是否为合法内部幻灯片URI
func pptxNormalizeInternalSlideURI(uri string) (string, string, bool) {
	trimmed := strings.TrimSpace(uri)
	if trimmed == "" || strings.IndexByte(trimmed, 0) >= 0 || strings.Contains(trimmed, "://") || strings.HasPrefix(strings.ToLower(trimmed), "mailto:") {
		return "", "", false
	}
	if hash := strings.IndexByte(trimmed, '#'); hash >= 0 {
		trimmed = trimmed[:hash]
	}
	if trimmed == "" {
		return "", "", false
	}
	s := strings.ReplaceAll(trimmed, "\\", "/")
	hadDotSlash := strings.HasPrefix(s, "./")
	cleanRel := path.Clean(s)
	lowRel := strings.ToLower(cleanRel)
	if strings.HasPrefix(lowRel, "../slides/") {
		rest := cleanRel[len("../slides/"):]
		if rest == "" || strings.Contains(rest, "/") || rest == "." || rest == ".." || !strings.HasSuffix(strings.ToLower(rest), ".xml") {
			return "", "", false
		}
		return cleanRel, "../slides", true
	}
	clean := cleanOPCPartPath(s)
	if clean == "" {
		return "", "", false
	}
	low := strings.ToLower(clean)
	if !strings.HasSuffix(low, ".xml") {
		return "", "", false
	}
	if strings.HasPrefix(low, "slides/") || strings.Contains(low, "/slides/") {
		return clean, path.Dir(clean), true
	}
	if !strings.Contains(low, "/") && strings.HasPrefix(low, "slide") {
		numStr := strings.TrimSuffix(strings.TrimPrefix(low, "slide"), ".xml")
		if n, err := strconv.Atoi(numStr); err == nil && n > 0 {
			if hadDotSlash {
				return clean, "./", true
			}
			return clean, "", true
		}
	}
	return "", "", false
}

// pptxResolveInternalSlidePartPath 将任意合法内部幻灯片跳转URI（含相对路径）解析为包内规范部件路径
// 入参: uri 内部幻灯片跳转URI, baseDir 演示文稿目录前缀（如"ppt/"）
// 返回: string 包内规范幻灯片部件路径
func pptxResolveInternalSlidePartPath(uri, baseDir string) string {
	clean, style, ok := pptxNormalizeInternalSlideURI(uri)
	if !ok {
		return cleanOPCPartPath(uri)
	}
	if baseDir == "" {
		baseDir = "ppt/"
	}
	switch style {
	case "../slides", "./", "":
		return cleanOPCPartPath(baseDir + "slides/" + path.Base(clean))
	case "slides":
		return cleanOPCPartPath(baseDir + clean)
	default:
		return clean
	}
}

// pptxParseSlideIndexFromURI 从内部幻灯片路径提取1基幻灯片序号（支持"ppt/slides/slide3.xml"、"../slides/slide3.xml"与"slide3.xml"->3）
// 入参: uri 内部幻灯片路径
// 返回: int 1基序号, bool 是否成功提取
func pptxParseSlideIndexFromURI(uri string) (int, bool) {
	clean, _, ok := pptxNormalizeInternalSlideURI(uri)
	if !ok {
		return 0, false
	}
	low := strings.ToLower(clean)
	base := strings.TrimSuffix(path.Base(low), ".xml")
	if !strings.HasPrefix(base, "slide") {
		return 0, false
	}
	n, err := strconv.Atoi(base[5:])
	if err != nil || n <= 0 {
		return 0, false
	}
	return n, true
}

// pptxAppendColorXML 将gfxgo.Color序列化为DrawingML<a:srgbClr>节点
// 入参: buf 目标XML字节缓冲, c 颜色值
// 返回: []byte 追加后的XML字节切片
func pptxAppendColorXML(buf []byte, c gfxgo.Color) []byte {
	buf = append(buf, `<a:srgbClr val="`...)
	buf = append(buf, formatHexRGB(c)...)
	a := float64(c.A)
	if !pptxIsFinite(a) {
		a = 1.0
	}
	if a < 1.0-1e-4 {
		alpha := pptxSafeClamp01Pct(a)
		buf = append(buf, `"><a:alpha val="`...)
		buf = strconv.AppendInt(buf, alpha, 10)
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
	if eff.Blur != nil && pptxIsFinite(eff.Blur.Radius) && eff.Blur.Radius > 0 {
		buf = append(buf, `<a:blur rad="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.Blur.Radius), 10)
		if eff.Blur.Grow != nil {
			if *eff.Blur.Grow {
				buf = append(buf, `" grow="1`...)
			} else {
				buf = append(buf, `" grow="0`...)
			}
		}
		buf = append(buf, `"/>`...)
	}
	if eff.Glow != nil && pptxIsFinite(eff.Glow.Radius) && eff.Glow.Radius > 0 {
		buf = append(buf, `<a:glow rad="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.Glow.Radius), 10)
		buf = append(buf, `">`...)
		buf = pptxAppendColorXML(buf, eff.Glow.Color)
		buf = append(buf, `</a:glow>`...)
	}
	if eff.InnerShadow != nil {
		buf = append(buf, `<a:innerShdw blurRad="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.InnerShadow.Blur), 10)
		buf = append(buf, `" dist="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.InnerShadow.Distance), 10)
		buf = append(buf, `" dir="`...)
		buf = strconv.AppendInt(buf, pptxSafeAngle60000(eff.InnerShadow.Direction), 10)
		buf = append(buf, `">`...)
		buf = pptxAppendColorXML(buf, eff.InnerShadow.Color)
		buf = append(buf, `</a:innerShdw>`...)
	}
	if eff.OuterShadow != nil {
		if eff.OuterShadow.Preset != "" {
			buf = append(buf, `<a:prstShdw prst="`...)
			buf = appendXMLEscaped(buf, eff.OuterShadow.Preset)
			buf = append(buf, `" dist="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.OuterShadow.Distance), 10)
			buf = append(buf, `" dir="`...)
			buf = strconv.AppendInt(buf, pptxSafeAngle60000(eff.OuterShadow.Direction), 10)
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, eff.OuterShadow.Color)
			buf = append(buf, `</a:prstShdw>`...)
		} else {
			buf = append(buf, `<a:outerShdw blurRad="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.OuterShadow.Blur), 10)
			buf = append(buf, `" dist="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.OuterShadow.Distance), 10)
			buf = append(buf, `" dir="`...)
			buf = strconv.AppendInt(buf, pptxSafeAngle60000(eff.OuterShadow.Direction), 10)
			if pptxIsFinite(eff.OuterShadow.ScaleX) && eff.OuterShadow.ScaleX != 0 && eff.OuterShadow.ScaleX != 1 {
				buf = append(buf, `" sx="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.OuterShadow.ScaleX, 100000.0), 10)
			}
			if pptxIsFinite(eff.OuterShadow.ScaleY) && eff.OuterShadow.ScaleY != 0 && eff.OuterShadow.ScaleY != 1 {
				buf = append(buf, `" sy="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.OuterShadow.ScaleY, 100000.0), 10)
			}
			if pptxIsFinite(eff.OuterShadow.SkewX) && eff.OuterShadow.SkewX != 0 {
				buf = append(buf, `" kx="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.OuterShadow.SkewX, 60000.0), 10)
			}
			if pptxIsFinite(eff.OuterShadow.SkewY) && eff.OuterShadow.SkewY != 0 {
				buf = append(buf, `" ky="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.OuterShadow.SkewY, 60000.0), 10)
			}
			if eff.OuterShadow.Align != "" {
				buf = append(buf, `" algn="`...)
				buf = appendXMLEscaped(buf, eff.OuterShadow.Align)
			}
			if eff.OuterShadow.RotateWithShape != nil {
				if *eff.OuterShadow.RotateWithShape {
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
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.Reflection.Blur), 10)
		buf = append(buf, `" stA="`...)
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.Reflection.StartAlpha), 10)
		if pptxIsFinite(eff.Reflection.StartPosition) && eff.Reflection.StartPosition != 0 {
			buf = append(buf, `" stPos="`...)
			buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.Reflection.StartPosition), 10)
		}
		buf = append(buf, `" endA="`...)
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.Reflection.EndAlpha), 10)
		if eff.Reflection.HasEndPosition || (pptxIsFinite(eff.Reflection.EndPosition) && eff.Reflection.EndPosition != 0) {
			buf = append(buf, `" endPos="`...)
			buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.Reflection.EndPosition), 10)
		}
		buf = append(buf, `" dist="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.Reflection.Distance), 10)
		buf = append(buf, `" dir="`...)
		buf = strconv.AppendInt(buf, pptxSafeAngle60000(eff.Reflection.Direction), 10)
		buf = append(buf, `" fadeDir="`...)
		buf = strconv.AppendInt(buf, pptxSafeAngle60000(eff.Reflection.FadeDirection), 10)
		if pptxIsFinite(eff.Reflection.ScaleX) && eff.Reflection.ScaleX != 0 && eff.Reflection.ScaleX != 1 {
			buf = append(buf, `" sx="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Reflection.ScaleX, 100000.0), 10)
		}
		if pptxIsFinite(eff.Reflection.ScaleY) && eff.Reflection.ScaleY != 0 {
			buf = append(buf, `" sy="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Reflection.ScaleY, 100000.0), 10)
		}
		if pptxIsFinite(eff.Reflection.SkewX) && eff.Reflection.SkewX != 0 {
			buf = append(buf, `" kx="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Reflection.SkewX, 60000.0), 10)
		}
		if pptxIsFinite(eff.Reflection.SkewY) && eff.Reflection.SkewY != 0 {
			buf = append(buf, `" ky="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Reflection.SkewY, 60000.0), 10)
		}
		if eff.Reflection.Align != "" {
			buf = append(buf, `" algn="`...)
			buf = appendXMLEscaped(buf, eff.Reflection.Align)
		}
		if eff.Reflection.RotateWithShape != nil {
			if *eff.Reflection.RotateWithShape {
				buf = append(buf, `" rotWithShape="1`...)
			} else {
				buf = append(buf, `" rotWithShape="0`...)
			}
		}
		buf = append(buf, `"/>`...)
	}
	if eff.SoftEdge != nil && pptxIsFinite(eff.SoftEdge.Radius) && eff.SoftEdge.Radius > 0 {
		buf = append(buf, `<a:softEdge rad="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.SoftEdge.Radius), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:effectLst>`...)
}

// pptxIsValidArtisticEffectName 校验Office 2010+艺术滤镜XML元素本地名合法性
// 入参: name 艺术滤镜名称
// 返回: bool 是否为合法artistic*元素名
func pptxIsValidArtisticEffectName(name string) bool {
	if !strings.HasPrefix(name, "artistic") || len(name) <= len("artistic") || !pptxIsValidXMLNCName(name) {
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
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.AlphaBiLevel), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.AlphaCeiling {
		buf = append(buf, `<a:alphaCeiling/>`...)
	}
	if eff.AlphaFloor {
		buf = append(buf, `<a:alphaFloor/>`...)
	}
	if eff.AlphaInvert {
		buf = append(buf, `<a:alphaInv/>`...)
	}
	if eff.HasAlphaModulate {
		buf = append(buf, `<a:alphaModFix amt="`...)
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.AlphaModulateFixed), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasAlphaReplace {
		buf = append(buf, `<a:alphaRepl a="`...)
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.AlphaReplace), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasBiLevel {
		buf = append(buf, `<a:biLevel thresh="`...)
		buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.BiLevel), 10)
		buf = append(buf, `"/>`...)
	}
	if pptxIsFinite(eff.BlurRadius) && eff.BlurRadius > 0 {
		buf = append(buf, `<a:blur rad="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(eff.BlurRadius), 10)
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
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.HSLHue, 60000.0), 10)
		buf = append(buf, `" sat="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.HSLSaturation, 100000.0), 10)
		buf = append(buf, `" lum="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.HSLLuminance, 100000.0), 10)
		buf = append(buf, `"/>`...)
	}
	if (pptxIsFinite(eff.Luminance) && eff.Luminance != 0) || (pptxIsFinite(eff.Contrast) && eff.Contrast != 0) {
		buf = append(buf, `<a:lum bright="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Luminance, 100000.0), 10)
		buf = append(buf, `" contrast="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Contrast, 100000.0), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasTint {
		buf = append(buf, `<a:tint hue="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.TintHue, 60000.0), 10)
		buf = append(buf, `" amt="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.TintAmount, 100000.0), 10)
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
	hasCT := eff.HasColorTemperature && pptxIsFinite(eff.ColorTemperature) && eff.ColorTemperature > 0
	if !eff.HasBrightnessContrast && !eff.HasSaturation && !hasCT && !eff.HasSharpenSoften && !eff.HasBackgroundRemoval && !hasArt {
		return buf
	}
	buf = append(buf, `<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="`...)
	buf = append(buf, pptxNSA14...)
	buf = append(buf, `"><a14:imgLayer>`...)
	if eff.HasBrightnessContrast {
		buf = append(buf, `<a14:imgEffect><a14:brightnessContrast bright="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.Brightness, 100000.0), 10)
		buf = append(buf, `" contrast="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.BrightnessContrast, 100000.0), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasSaturation {
		sat := eff.Saturation
		if !pptxIsFinite(sat) || sat < 0 {
			sat = 0
		}
		buf = append(buf, `<a14:imgEffect><a14:saturation sat="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(sat, 100000.0), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if hasCT {
		buf = append(buf, `<a14:imgEffect><a14:colorTemperature colorTemp="`...)
		buf = strconv.AppendFloat(buf, eff.ColorTemperature, 'f', -1, 64)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasSharpenSoften {
		buf = append(buf, `<a14:imgEffect><a14:sharpenSoften amount="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(eff.SharpenSoften, 100000.0), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasBackgroundRemoval {
		buf = append(buf, `<a14:imgEffect><a14:backgroundRemoval`...)
		if !eff.BackgroundRemovalRect.Empty() {
			l := pptxSafeScaledInt64(eff.BackgroundRemovalRect.Min.X, 100000.0)
			t := pptxSafeScaledInt64(eff.BackgroundRemovalRect.Min.Y, 100000.0)
			r := pptxSafeScaledInt64(1.0-eff.BackgroundRemovalRect.Max.X, 100000.0)
			b := pptxSafeScaledInt64(1.0-eff.BackgroundRemovalRect.Max.Y, 100000.0)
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
		if pptxIsFinite(eff.ArtisticTransparency) && eff.ArtisticTransparency > 0 {
			buf = append(buf, ` trans="`...)
			buf = strconv.AppendInt(buf, pptxSafeClamp01Pct(eff.ArtisticTransparency), 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(eff.ArtisticRadius) && eff.ArtisticRadius > 0 {
			buf = append(buf, ` radius="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticRadius, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if pptxIsFinite(eff.ArtisticAmount) && eff.ArtisticAmount != 0 {
			buf = append(buf, ` detail="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticAmount, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if pptxIsFinite(eff.ArtisticScale) && eff.ArtisticScale > 0 {
			buf = append(buf, ` scaling="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticScale, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if pptxIsFinite(eff.ArtisticCrackSpace) && eff.ArtisticCrackSpace > 0 {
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
	if crop.Empty() || !pptxIsFinite(crop.Min.X) || !pptxIsFinite(crop.Min.Y) || !pptxIsFinite(crop.Max.X) || !pptxIsFinite(crop.Max.Y) {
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
	buf = strconv.AppendInt(buf, pptxSafeScaledInt64(l, 100000.0), 10)
	buf = append(buf, `" t="`...)
	buf = strconv.AppendInt(buf, pptxSafeScaledInt64(t, 100000.0), 10)
	buf = append(buf, `" r="`...)
	buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r, 100000.0), 10)
	buf = append(buf, `" b="`...)
	buf = strconv.AppendInt(buf, pptxSafeScaledInt64(b, 100000.0), 10)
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
		flipMode := strings.ToLower(strings.TrimSpace(paint.GradientFlip))
		buf = append(buf, `<a:gradFill`...)
		if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
			buf = append(buf, ` flip="`...)
			buf = append(buf, flipMode...)
			buf = append(buf, '"')
		}
		if paint.RotateWithShape != nil {
			if *paint.RotateWithShape {
				buf = append(buf, ` rotWithShape="1"`...)
			} else {
				buf = append(buf, ` rotWithShape="0"`...)
			}
		}
		buf = append(buf, `><a:gsLst>`...)
		for _, s := range paint.Stops {
			pos := pptxSafeClamp01Pct(s.Offset)
			buf = append(buf, `<a:gs pos="`...)
			buf = strconv.AppendInt(buf, pos, 10)
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, s.Color)
			buf = append(buf, `</a:gs>`...)
		}
		angDeg := 0.0
		if pptxIsFinite(paint.Start.X) && pptxIsFinite(paint.Start.Y) && pptxIsFinite(paint.End.X) && pptxIsFinite(paint.End.Y) {
			angDeg = math.Atan2(paint.End.Y-paint.Start.Y, paint.End.X-paint.Start.X) * 180.0 / math.Pi
		}
		angVal := pptxSafeAngle60000(angDeg)
		buf = append(buf, `</a:gsLst><a:lin ang="`...)
		buf = strconv.AppendInt(buf, angVal, 10)
		buf = append(buf, `" scaled="1"/>`...)
		refBounds := bounds
		if refBounds.Width() <= 1e-6 || refBounds.Height() <= 1e-6 {
			refBounds = paint.Bounds
		}
		if !paint.TileRect.Empty() && pptxIsFinite(refBounds.Width()) && pptxIsFinite(refBounds.Height()) && refBounds.Width() > 1e-6 && refBounds.Height() > 1e-6 {
			tl := (paint.TileRect.Min.X - refBounds.Min.X) / refBounds.Width()
			tt := (paint.TileRect.Min.Y - refBounds.Min.Y) / refBounds.Height()
			tr := (refBounds.Max.X - paint.TileRect.Max.X) / refBounds.Width()
			tb := (refBounds.Max.Y - paint.TileRect.Max.Y) / refBounds.Height()
			if pptxIsFinite(tl) && pptxIsFinite(tt) && pptxIsFinite(tr) && pptxIsFinite(tb) && (math.Abs(tl) > 1e-4 || math.Abs(tt) > 1e-4 || math.Abs(tr) > 1e-4 || math.Abs(tb) > 1e-4) {
				buf = append(buf, `<a:tileRect l="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tl, 100000.0), 10)
				buf = append(buf, `" t="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tt, 100000.0), 10)
				buf = append(buf, `" r="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tr, 100000.0), 10)
				buf = append(buf, `" b="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tb, 100000.0), 10)
				buf = append(buf, `"/>`...)
			}
		} else if flipMode != "x" && flipMode != "y" && flipMode != "xy" && pptxIsFinite(bounds.Width()) && pptxIsFinite(bounds.Height()) && bounds.Width() > 1e-6 && bounds.Height() > 1e-6 {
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
			if pptxIsFinite(tl) && pptxIsFinite(tr) && pptxIsFinite(tt) && pptxIsFinite(tb) && (tl > 0.01 || tr > 0.01 || tt > 0.01 || tb > 0.01) && tl+tr < 0.99 && tt+tb < 0.99 {
				buf = append(buf, `<a:tileRect l="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tl, 100000.0), 10)
				buf = append(buf, `" t="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tt, 100000.0), 10)
				buf = append(buf, `" r="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tr, 100000.0), 10)
				buf = append(buf, `" b="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tb, 100000.0), 10)
				buf = append(buf, `"/>`...)
			}
		}
		return append(buf, `</a:gradFill>`...)
	case ScenePaintRadial, ScenePaintPathGradient:
		if len(paint.Stops) == 0 {
			return append(buf, `<a:noFill/>`...)
		}
		flipMode := strings.ToLower(strings.TrimSpace(paint.GradientFlip))
		buf = append(buf, `<a:gradFill`...)
		if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
			buf = append(buf, ` flip="`...)
			buf = append(buf, flipMode...)
			buf = append(buf, '"')
		}
		if paint.RotateWithShape != nil {
			if *paint.RotateWithShape {
				buf = append(buf, ` rotWithShape="1"`...)
			} else {
				buf = append(buf, ` rotWithShape="0"`...)
			}
		}
		buf = append(buf, `><a:gsLst>`...)
		for _, s := range paint.Stops {
			pos := pptxSafeClamp01Pct(s.Offset)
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
		refBounds := bounds
		if refBounds.Width() <= 1e-6 || refBounds.Height() <= 1e-6 {
			refBounds = paint.Bounds
		}
		var l, t, r, b int64
		if paint.FillToRect != [4]float64{} {
			l = pptxSafeClamp01Pct(paint.FillToRect[0])
			t = pptxSafeClamp01Pct(paint.FillToRect[1])
			r = pptxSafeClamp01Pct(paint.FillToRect[2])
			b = pptxSafeClamp01Pct(paint.FillToRect[3])
		} else {
			fx, fy := 0.5, 0.5
			if pptxIsFinite(refBounds.Width()) && refBounds.Width() > 0 && pptxIsFinite(paint.Start.X) && pptxIsFinite(refBounds.Min.X) {
				fx = clamp01((paint.Start.X - refBounds.Min.X) / refBounds.Width())
			}
			if pptxIsFinite(refBounds.Height()) && refBounds.Height() > 0 && pptxIsFinite(paint.Start.Y) && pptxIsFinite(refBounds.Min.Y) {
				fy = clamp01((paint.Start.Y - refBounds.Min.Y) / refBounds.Height())
			}
			l = pptxSafeClamp01Pct(fx)
			t = pptxSafeClamp01Pct(fy)
			r = pptxSafeClamp01Pct(1.0 - fx)
			b = pptxSafeClamp01Pct(1.0 - fy)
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
		buf = append(buf, `"/></a:path>`...)
		if !paint.TileRect.Empty() && pptxIsFinite(refBounds.Width()) && pptxIsFinite(refBounds.Height()) && refBounds.Width() > 1e-6 && refBounds.Height() > 1e-6 {
			tl := (paint.TileRect.Min.X - refBounds.Min.X) / refBounds.Width()
			tt := (paint.TileRect.Min.Y - refBounds.Min.Y) / refBounds.Height()
			tr := (refBounds.Max.X - paint.TileRect.Max.X) / refBounds.Width()
			tb := (refBounds.Max.Y - paint.TileRect.Max.Y) / refBounds.Height()
			if pptxIsFinite(tl) && pptxIsFinite(tt) && pptxIsFinite(tr) && pptxIsFinite(tb) && (math.Abs(tl) > 1e-4 || math.Abs(tt) > 1e-4 || math.Abs(tr) > 1e-4 || math.Abs(tb) > 1e-4) {
				buf = append(buf, `<a:tileRect l="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tl, 100000.0), 10)
				buf = append(buf, `" t="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tt, 100000.0), 10)
				buf = append(buf, `" r="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tr, 100000.0), 10)
				buf = append(buf, `" b="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(tb, 100000.0), 10)
				buf = append(buf, `"/>`...)
			}
		}
		return append(buf, `</a:gradFill>`...)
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
		buf = pptxAppendColorXML(buf, paint.BackgroundColor)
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
		if paint.RotateWithShape != nil {
			if *paint.RotateWithShape {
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
			if pptxIsFinite(paint.TileOffsetX) && paint.TileOffsetX != 0 {
				buf = append(buf, ` tx="`...)
				buf = strconv.AppendInt(buf, pptxSafePtToEMU(paint.TileOffsetX), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(paint.TileOffsetY) && paint.TileOffsetY != 0 {
				buf = append(buf, ` ty="`...)
				buf = strconv.AppendInt(buf, pptxSafePtToEMU(paint.TileOffsetY), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(paint.TileScaleX) && paint.TileScaleX > 0 && paint.TileScaleX != 1 {
				buf = append(buf, ` sx="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(paint.TileScaleX, 100000.0), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(paint.TileScaleY) && paint.TileScaleY > 0 && paint.TileScaleY != 1 {
				buf = append(buf, ` sy="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(paint.TileScaleY, 100000.0), 10)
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
	if !pptxIsFinite(w) || w <= 0 {
		w = 0.75
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, ` w="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(w), 10)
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
			d := pptxSafeScaledInt64(st.Dash[i]/w, 100000.0)
			sp := pptxSafeScaledInt64(st.Dash[i+1]/w, 100000.0)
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
		if pptxIsFinite(st.MiterLimit) && st.MiterLimit > 0 {
			lim = pptxSafeScaledInt64(st.MiterLimit, 100000.0)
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
	if len(cg.AdjustHandles) == 0 {
		buf = append(buf, `<a:ahLst/>`...)
	} else {
		buf = append(buf, `<a:ahLst>`...)
		for _, ah := range cg.AdjustHandles {
			if strings.EqualFold(strings.TrimSpace(ah.Kind), "polar") {
				buf = append(buf, `<a:ahPolar`...)
				if ah.GuideRefR != "" {
					buf = append(buf, ` gdRefR="`...)
					buf = appendXMLEscaped(buf, ah.GuideRefR)
					buf = append(buf, '"')
				}
				if ah.MinR != "" {
					buf = append(buf, ` minR="`...)
					buf = appendXMLEscaped(buf, ah.MinR)
					buf = append(buf, '"')
				}
				if ah.MaxR != "" {
					buf = append(buf, ` maxR="`...)
					buf = appendXMLEscaped(buf, ah.MaxR)
					buf = append(buf, '"')
				}
				if ah.GuideRefAngle != "" {
					buf = append(buf, ` gdRefAng="`...)
					buf = appendXMLEscaped(buf, ah.GuideRefAngle)
					buf = append(buf, '"')
				}
				if ah.MinAngle != "" {
					buf = append(buf, ` minAng="`...)
					buf = appendXMLEscaped(buf, ah.MinAngle)
					buf = append(buf, '"')
				}
				if ah.MaxAngle != "" {
					buf = append(buf, ` maxAng="`...)
					buf = appendXMLEscaped(buf, ah.MaxAngle)
					buf = append(buf, '"')
				}
				buf = append(buf, `><a:pos x="`...)
				buf = appendXMLEscaped(buf, ah.PosX)
				buf = append(buf, `" y="`...)
				buf = appendXMLEscaped(buf, ah.PosY)
				buf = append(buf, `"/></a:ahPolar>`...)
			} else {
				buf = append(buf, `<a:ahXY`...)
				if ah.GuideRefX != "" {
					buf = append(buf, ` gdRefX="`...)
					buf = appendXMLEscaped(buf, ah.GuideRefX)
					buf = append(buf, '"')
				}
				if ah.MinX != "" {
					buf = append(buf, ` minX="`...)
					buf = appendXMLEscaped(buf, ah.MinX)
					buf = append(buf, '"')
				}
				if ah.MaxX != "" {
					buf = append(buf, ` maxX="`...)
					buf = appendXMLEscaped(buf, ah.MaxX)
					buf = append(buf, '"')
				}
				if ah.GuideRefY != "" {
					buf = append(buf, ` gdRefY="`...)
					buf = appendXMLEscaped(buf, ah.GuideRefY)
					buf = append(buf, '"')
				}
				if ah.MinY != "" {
					buf = append(buf, ` minY="`...)
					buf = appendXMLEscaped(buf, ah.MinY)
					buf = append(buf, '"')
				}
				if ah.MaxY != "" {
					buf = append(buf, ` maxY="`...)
					buf = appendXMLEscaped(buf, ah.MaxY)
					buf = append(buf, '"')
				}
				buf = append(buf, `><a:pos x="`...)
				buf = appendXMLEscaped(buf, ah.PosX)
				buf = append(buf, `" y="`...)
				buf = appendXMLEscaped(buf, ah.PosY)
				buf = append(buf, `"/></a:ahXY>`...)
			}
		}
		buf = append(buf, `</a:ahLst>`...)
	}
	if len(cg.ConnectionSites) == 0 {
		buf = append(buf, `<a:cxnLst/>`...)
	} else {
		buf = append(buf, `<a:cxnLst>`...)
		for _, cxn := range cg.ConnectionSites {
			buf = append(buf, `<a:cxn ang="`...)
			ang := cxn.Angle
			if ang == "" {
				ang = "0"
			}
			buf = appendXMLEscaped(buf, ang)
			buf = append(buf, `"><a:pos x="`...)
			buf = appendXMLEscaped(buf, cxn.PosX)
			buf = append(buf, `" y="`...)
			buf = appendXMLEscaped(buf, cxn.PosY)
			buf = append(buf, `"/></a:cxn>`...)
		}
		buf = append(buf, `</a:cxnLst>`...)
	}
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
		if pptxIsFinite(p.Width) && p.Width > 0 {
			buf = append(buf, ` w="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.Width, 1.0), 10)
			buf = append(buf, '"')
		} else if pptxIsFinite(wPt) && wPt > 0 {
			buf = append(buf, ` w="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(wPt), 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(p.Height) && p.Height > 0 {
			buf = append(buf, ` h="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.Height, 1.0), 10)
			buf = append(buf, '"')
		} else if pptxIsFinite(hPt) && hPt > 0 {
			buf = append(buf, ` h="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(hPt), 10)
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
				buf = appendXMLEscaped(buf, cmd.WidthRadius)
				buf = append(buf, `" hR="`...)
				buf = appendXMLEscaped(buf, cmd.HeightRadius)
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
	wEMU := pptxSafeNonNegPtToEMU(wPt)
	hEMU := pptxSafeNonNegPtToEMU(hPt)
	if wEMU <= 0 {
		wEMU = max(pptxSafeNonNegPtToEMU(p.Bounds().Width()), 1)
	}
	if hEMU <= 0 {
		hEMU = max(pptxSafeNonNegPtToEMU(p.Bounds().Height()), 1)
	}
	curves := p.ToCurves(0.05)
	buf = append(buf, `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="`...)
	buf = strconv.AppendInt(buf, wEMU, 10)
	buf = append(buf, `" h="`...)
	buf = strconv.AppendInt(buf, hEMU, 10)
	buf = append(buf, `">`...)
	appendPt := func(pt gfxgo.Point) {
		buf = append(buf, `<a:pt x="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(pt.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(pt.Y), 10)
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
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(adjusts[k], 1.0), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:avLst></a:prstGeom>`...)
}

// pptxAppendXfrmXML 序列化DrawingML二维变换节点(<a:xfrm>或<p:xfrm>)
// 入参: buf 目标XML字节缓冲, tag 变换XML标签名, bounds 元素包围盒(pt), rot 顺时针旋转角度(度), flipH 是否水平翻转, flipV 是否垂直翻转, hasCh 是否输出组合子坐标系, chBounds 组合子坐标系包围盒(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendXfrmXML(buf []byte, tag string, bounds gfxgo.Rect, rot float64, flipH, flipV, hasCh bool, chBounds gfxgo.Rect) []byte {
	return pptxAppendXfrmXMLExplicit(buf, tag, bounds, rot, flipH, flipV, false, false, false, hasCh, chBounds)
}

// pptxAppendXfrmXMLExplicit 序列化支持显式归零旋转与显式取消翻转标记的DrawingML二维变换节点
// 入参: buf 目标XML字节缓冲, tag 变换XML标签名, bounds 元素包围盒(pt), rot 顺时针旋转角度(度), flipH/flipV 翻转标记, hasRot/hasFlipH/hasFlipV 显式覆盖标志, hasCh 是否输出组合子坐标系, chBounds 组合子坐标系包围盒(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendXfrmXMLExplicit(buf []byte, tag string, bounds gfxgo.Rect, rot float64, flipH, flipV, hasRot, hasFlipH, hasFlipV, hasCh bool, chBounds gfxgo.Rect) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if (pptxIsFinite(rot) && math.Abs(rot) > 1e-6) || hasRot {
		rv := int64(0)
		if pptxIsFinite(rot) {
			rv = pptxSafeScaledInt64(rot, 60000.0)
		}
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, rv, 10)
		buf = append(buf, '"')
	}
	if flipH {
		buf = append(buf, ` flipH="1"`...)
	} else if hasFlipH {
		buf = append(buf, ` flipH="0"`...)
	}
	if flipV {
		buf = append(buf, ` flipV="1"`...)
	} else if hasFlipV {
		buf = append(buf, ` flipV="0"`...)
	}
	buf = append(buf, `><a:off x="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(bounds.Min.X), 10)
	buf = append(buf, `" y="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(bounds.Min.Y), 10)
	buf = append(buf, `"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(bounds.Width()), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(bounds.Height()), 10)
	buf = append(buf, `"/>`...)
	if hasCh {
		buf = append(buf, `<a:chOff x="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(chBounds.Min.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(chBounds.Min.Y), 10)
		buf = append(buf, `"/><a:chExt cx="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(chBounds.Width()), 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(chBounds.Height()), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAppendShapeStyleRefXML 将形状的<p:style>主题样式引用序列化为标准ECMA-376四项样式引用节点
// 入参: buf 目标XML字节缓冲, ref 形状主题样式引用指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendShapeStyleRefXML(buf []byte, ref *SlideShapeStyleRef) []byte {
	if ref == nil {
		return buf
	}
	if ref.LineRef == nil && ref.FillRef == nil && ref.EffectRef == nil && ref.FontRef == nil {
		return buf
	}
	appendRefColor := func(dst []byte, item *SlideStyleRefItem) []byte {
		if item != nil && item.SchemeColor != "" {
			dst = append(dst, `<a:schemeClr val="`...)
			dst = appendXMLEscaped(dst, item.SchemeColor)
			return append(dst, `"/>`...)
		}
		if item != nil && item.Color != nil {
			return pptxAppendColorXML(dst, *item.Color)
		}
		return append(dst, `<a:scrgbClr r="0" g="0" b="0"/>`...)
	}
	appendNumRef := func(dst []byte, tag string, item *SlideStyleRefItem) []byte {
		idx := 0
		if item != nil && item.Index >= 0 {
			idx = item.Index
		}
		dst = append(dst, '<')
		dst = append(dst, tag...)
		dst = append(dst, ` idx="`...)
		dst = strconv.AppendInt(dst, int64(idx), 10)
		dst = append(dst, `">`...)
		dst = appendRefColor(dst, item)
		dst = append(dst, `</`...)
		dst = append(dst, tag...)
		return append(dst, '>')
	}
	buf = append(buf, `<p:style>`...)
	buf = appendNumRef(buf, "a:lnRef", ref.LineRef)
	buf = appendNumRef(buf, "a:fillRef", ref.FillRef)
	buf = appendNumRef(buf, "a:effectRef", ref.EffectRef)
	fontIdx := "minor"
	if ref.FontRef != nil && ref.FontRef.FontIndex != "" {
		fontIdx = ref.FontRef.FontIndex
	}
	buf = append(buf, `<a:fontRef idx="`...)
	buf = appendXMLEscaped(buf, fontIdx)
	buf = append(buf, `">`...)
	buf = appendRefColor(buf, ref.FontRef)
	return append(buf, `</a:fontRef></p:style>`...)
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
	case "just", "justify":
		return "just"
	case "dist":
		return "dist"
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
		case "dottedHeavy":
			return "dottedHeavy"
		case "dashed", "dash":
			return "dash"
		case "dashedHeavy", "dashHeavy":
			return "dashHeavy"
		case "dashLong":
			return "dashLong"
		case "dashLongHeavy":
			return "dashLongHeavy"
		case "dotDash":
			return "dotDash"
		case "dashDotHeavy", "dotDashHeavy":
			return "dotDashHeavy"
		case "dotDotDash":
			return "dotDotDash"
		case "dashDotDotHeavy", "dotDotDashHeavy":
			return "dotDotDashHeavy"
		case "wave", "wavy":
			return "wavy"
		case "wavyHeavy":
			return "wavyHeavy"
		case "wavyDouble", "wavyDbl":
			return "wavyDbl"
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
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(adjusts[k], 1.0), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:avLst></a:prstTxWarp>`...)
}

// pptxAppendBodyPrXML 将文本框排版属性（含竖排、旋转、正立、分栏、艺术字变形、溢出控制与自动缩放）序列化为<a:bodyPr>节点
// 入参: buf 目标XML字节缓冲, el 幻灯片元素模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendBodyPrXML(buf []byte, el SlideElement) []byte {
	buf = append(buf, `<a:bodyPr`...)
	if el.TextWrap != nil {
		if *el.TextWrap {
			buf = append(buf, ` wrap="square"`...)
		} else {
			buf = append(buf, ` wrap="none"`...)
		}
	} else if el.Placeholder == "" && el.PlaceholderIndex == "" {
		buf = append(buf, ` wrap="square"`...)
	}
	buf = append(buf, ` lIns="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.TextPadding[3]), 10)
	buf = append(buf, `" tIns="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.TextPadding[0]), 10)
	buf = append(buf, `" rIns="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.TextPadding[1]), 10)
	buf = append(buf, `" bIns="`...)
	buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.TextPadding[2]), 10)
	buf = append(buf, `" anchor="`...)
	buf = append(buf, pptxVAlignToDML(el.TextVerticalAlign)...)
	buf = append(buf, '"')
	if el.TextDirection != "" && el.TextDirection != "horz" {
		buf = append(buf, ` vert="`...)
		buf = appendXMLEscaped(buf, el.TextDirection)
		buf = append(buf, '"')
	}
	if pptxIsFinite(el.TextRotation) && math.Abs(el.TextRotation) > 1e-6 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(el.TextRotation, 60000.0), 10)
		buf = append(buf, '"')
	}
	if el.TextUpright {
		buf = append(buf, ` upright="1"`...)
	}
	if el.TextVerticalOverflow != "" {
		buf = append(buf, ` vertOverflow="`...)
		buf = appendXMLEscaped(buf, el.TextVerticalOverflow)
		buf = append(buf, '"')
	}
	if el.TextHorizontalOverflow != "" {
		buf = append(buf, ` horzOverflow="`...)
		buf = appendXMLEscaped(buf, el.TextHorizontalOverflow)
		buf = append(buf, '"')
	}
	if el.TextSpaceFirstLastParagraph != nil {
		if *el.TextSpaceFirstLastParagraph {
			buf = append(buf, ` spcFirstLastPara="1"`...)
		} else {
			buf = append(buf, ` spcFirstLastPara="0"`...)
		}
	}
	if el.TextRTLColumns {
		buf = append(buf, ` rtlCol="1"`...)
	}
	if el.TextFromWordArt {
		buf = append(buf, ` fromWordArt="1"`...)
	}
	if el.TextCompatibleLineSpacing {
		buf = append(buf, ` compatLnSpc="1"`...)
	}
	if el.TextForceAntiAlias {
		buf = append(buf, ` forceAA="1"`...)
	}
	if el.TextAnchorCenter {
		buf = append(buf, ` anchorCtr="1"`...)
	}
	if el.TextColumnCount > 1 {
		buf = append(buf, ` numCol="`...)
		buf = strconv.AppendInt(buf, int64(el.TextColumnCount), 10)
		buf = append(buf, '"')
		if pptxIsFinite(el.TextColumnSpacing) && el.TextColumnSpacing > 0 {
			buf = append(buf, ` spcCol="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(el.TextColumnSpacing), 10)
			buf = append(buf, '"')
		}
	}
	hasWarp := el.TextWarp != ""
	hasAutoFit := el.TextAutoFit == "none" || el.TextAutoFit == "norm" || el.TextAutoFit == "shape"
	has3D := el.TextScene3D != nil || el.TextShape3D != nil
	hasFlat := el.TextFlatZ != nil
	if !hasWarp && !hasAutoFit && !has3D && !hasFlat {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	if hasWarp {
		buf = pptxAppendWarpXML(buf, el.TextWarp, el.TextWarpAdjusts)
	}
	switch el.TextAutoFit {
	case "none":
		buf = append(buf, `<a:noAutofit/>`...)
	case "norm":
		buf = append(buf, `<a:normAutofit`...)
		if pptxIsFinite(el.TextFontScale) && el.TextFontScale > 0 && math.Abs(el.TextFontScale-1.0) > 1e-4 {
			fs := pptxSafeScaledInt64(el.TextFontScale, 100000.0)
			if fs < 1000 {
				fs = 1000
			} else if fs > 100000 {
				fs = 100000
			}
			buf = append(buf, ` fontScale="`...)
			buf = strconv.AppendInt(buf, fs, 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(el.TextLineSpacingReduction) && el.TextLineSpacingReduction > 0 {
			buf = append(buf, ` lnSpcReduction="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(el.TextLineSpacingReduction, 100000.0), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	case "shape":
		buf = append(buf, `<a:spAutoFit/>`...)
	}
	buf = appendDML3DXML(buf, el.TextScene3D, el.TextShape3D)
	if hasFlat {
		buf = append(buf, `<a:flatTx z="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(*el.TextFlatZ), 10)
		buf = append(buf, `"/>`...)
	}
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
	if pptxIsFinite(cell.TextRotation) && math.Abs(cell.TextRotation) > 1e-6 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(cell.TextRotation, 60000.0), 10)
		buf = append(buf, '"')
	}
	if cell.TextUpright {
		buf = append(buf, ` upright="1"`...)
	}
	if cell.TextVerticalOverflow != "" {
		buf = append(buf, ` vertOverflow="`...)
		buf = appendXMLEscaped(buf, cell.TextVerticalOverflow)
		buf = append(buf, '"')
	}
	if cell.TextColumnCount > 1 {
		buf = append(buf, ` numCol="`...)
		buf = strconv.AppendInt(buf, int64(cell.TextColumnCount), 10)
		buf = append(buf, '"')
		if pptxIsFinite(cell.TextColumnSpacing) && cell.TextColumnSpacing > 0 {
			buf = append(buf, ` spcCol="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(cell.TextColumnSpacing), 10)
			buf = append(buf, '"')
		}
	}
	switch cell.TextAutoFit {
	case "none":
		return append(buf, `><a:noAutofit/></a:bodyPr>`...)
	case "norm":
		buf = append(buf, `><a:normAutofit`...)
		if pptxIsFinite(cell.TextFontScale) && cell.TextFontScale > 0 && math.Abs(cell.TextFontScale-1.0) > 1e-4 {
			fs := pptxSafeScaledInt64(cell.TextFontScale, 100000.0)
			if fs < 1000 {
				fs = 1000
			} else if fs > 100000 {
				fs = 100000
			}
			buf = append(buf, ` fontScale="`...)
			buf = strconv.AppendInt(buf, fs, 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(cell.TextLineSpacingReduction) && cell.TextLineSpacingReduction > 0 {
			buf = append(buf, ` lnSpcReduction="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(cell.TextLineSpacingReduction, 100000.0), 10)
			buf = append(buf, '"')
		}
		return append(buf, `/></a:bodyPr>`...)
	case "shape":
		return append(buf, `><a:spAutoFit/></a:bodyPr>`...)
	default:
		return append(buf, `/>`...)
	}
}

// pptxIsInternalSlideURI 判断目标URI是否指向演示文稿内部幻灯片部件路径（兼容非ppt/主路径、../slides/与同目录相对slideN.xml）
// 入参: uri 目标链接URI或路径
// 返回: bool 是否为内部幻灯片路径
func pptxIsInternalSlideURI(uri string) bool {
	_, _, ok := pptxNormalizeInternalSlideURI(uri)
	return ok
}

// pptxAppendActionXML 将SlideAction或回退LinkURI序列化为<a:hlinkClick>或<a:hlinkMouseOver>（自动补齐ppaction://hlinksldjump并在内部跳转失效时安全清理）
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
		isInternalSlide := pptxIsInternalSlideURI(eff.URI)
		if addLink != nil {
			rid = addLink(eff.URI)
		}
		if isInternalSlide && rid == "" {
			if strings.EqualFold(eff.Action, "ppaction://hlinksldjump") || eff.Action == "" {
				eff.Action = ""
			}
		} else if eff.Action == "" && isInternalSlide {
			eff.Action = "ppaction://hlinksldjump"
		}
	} else if eff.Action == "" && strings.HasPrefix(strings.ToLower(eff.URI), "ppaction://") {
		eff.Action = eff.URI
	}
	if rid == "" && eff.Action == "" && eff.Tooltip == "" && eff.TargetFrame == "" && len(eff.SoundData) == 0 && eff.SoundName == "" && !eff.EndSound {
		return buf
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
	if pptxIsFinite(r.FontSize) && r.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r.FontSize, 100.0), 10)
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
	if pptxIsFinite(r.Baseline) && math.Abs(r.Baseline) > 1e-5 {
		buf = append(buf, ` baseline="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r.Baseline, 100000.0), 10)
		buf = append(buf, '"')
	}
	if pptxIsFinite(r.CharSpacing) && math.Abs(r.CharSpacing) > 1e-5 {
		buf = append(buf, ` spc="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r.CharSpacing, 100.0), 10)
		buf = append(buf, '"')
	}
	if pptxIsFinite(r.Kern) && r.Kern > 0 {
		buf = append(buf, ` kern="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r.Kern, 100.0), 10)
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
		if pptxIsFinite(p.IndentLeft) && p.IndentLeft != 0 {
			buf = append(buf, ` marL="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(p.IndentLeft), 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(p.IndentRight) && p.IndentRight != 0 {
			buf = append(buf, ` marR="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(p.IndentRight), 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(p.FirstLine) && p.FirstLine != 0 {
			buf = append(buf, ` indent="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(p.FirstLine), 10)
			buf = append(buf, '"')
		}
		if pptxIsFinite(p.DefaultTabSize) && p.DefaultTabSize > 0 {
			buf = append(buf, ` defTabSz="`...)
			buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(p.DefaultTabSize), 10)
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
		if pptxIsFinite(p.LineSpacingPt) && p.LineSpacingPt > 0 {
			buf = append(buf, `<a:lnSpc><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.LineSpacingPt, 100.0), 10)
			buf = append(buf, `"/></a:lnSpc>`...)
		} else if pptxIsFinite(p.LineSpacing) && p.LineSpacing > 0 {
			buf = append(buf, `<a:lnSpc><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.LineSpacing, 100000.0), 10)
			buf = append(buf, `"/></a:lnSpc>`...)
		}
		if pptxIsFinite(p.SpaceBeforePct) && p.SpaceBeforePct > 0 && (p.SpaceBefore == 0 || math.Abs(p.SpaceBefore-p.spaceBeforeSnap) < 1e-4) {
			buf = append(buf, `<a:spcBef><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.SpaceBeforePct, 100000.0), 10)
			buf = append(buf, `"/></a:spcBef>`...)
		} else if pptxIsFinite(p.SpaceBefore) && p.SpaceBefore > 0 {
			buf = append(buf, `<a:spcBef><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.SpaceBefore, 100.0), 10)
			buf = append(buf, `"/></a:spcBef>`...)
		}
		if pptxIsFinite(p.SpaceAfterPct) && p.SpaceAfterPct > 0 && (p.SpaceAfter == 0 || math.Abs(p.SpaceAfter-p.spaceAfterSnap) < 1e-4) {
			buf = append(buf, `<a:spcAft><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.SpaceAfterPct, 100000.0), 10)
			buf = append(buf, `"/></a:spcAft>`...)
		} else if pptxIsFinite(p.SpaceAfter) && p.SpaceAfter > 0 {
			buf = append(buf, `<a:spcAft><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.SpaceAfter, 100.0), 10)
			buf = append(buf, `"/></a:spcAft>`...)
		}
		hasBullet := !p.BulletNone && (p.BulletAutoType != "" || p.Bullet != "" || len(p.BulletImage) > 0)
		if hasBullet {
			if p.BulletColor != nil && p.BulletColor.A > 0 {
				buf = append(buf, `<a:buClr>`...)
				buf = pptxAppendColorXML(buf, *p.BulletColor)
				buf = append(buf, `</a:buClr>`...)
			}
			if pptxIsFinite(p.BulletSizePt) && p.BulletSizePt > 0 {
				buf = append(buf, `<a:buSzPts val="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.BulletSizePt, 100.0), 10)
				buf = append(buf, `"/>`...)
			} else if pptxIsFinite(p.BulletSizePct) && p.BulletSizePct > 0 {
				buf = append(buf, `<a:buSzPct val="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.BulletSizePct, 100000.0), 10)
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
				if (p.BulletStartAt > 1 && (!sameSeq || p.BulletStartAt != prevAutoStart[lvl])) || p.BulletStartAt == 1 {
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
				buf = strconv.AppendInt(buf, pptxSafePtToEMU(ts.Pos), 10)
				buf = append(buf, `" algn="`...)
				buf = appendXMLEscaped(buf, al)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</a:tabLst>`...)
		}
		buf = append(buf, `</a:pPr>`...)
		for _, r := range p.Runs {
			if r.Math != nil {
				mathXML := pptxSerializeMathFormulaXML(r.Math)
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
					fid = pptxFormatFieldGUID(fieldSeq)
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
		if (pptxIsFinite(p.EndParaFontSize) && p.EndParaFontSize > 0) || p.EndParaFontFamily != "" {
			buf = append(buf, `<a:endParaRPr`...)
			if pptxIsFinite(p.EndParaFontSize) && p.EndParaFontSize > 0 {
				buf = append(buf, ` sz="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(p.EndParaFontSize, 100.0), 10)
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
		sink:                sink,
		ow:                  ow,
		reusedMediaParts:    make(map[string]bool),
		mediaMap:            make(map[[32]byte]string),
		avMap:               make(map[[32]byte]string),
		fontMap:             make(map[[32]byte]string),
		rawPartMap:          make(map[[32]byte]string),
		rawSubRelWritten:    make(map[string]bool),
		legacyAuthorIdx:     make(map[string]int),
		modernAuthorIDs:     make(map[string]string),
		modernAuthorUsedIDs: make(map[string]bool),
	}
}

// newPPTXShapeIDAllocator 预扫描单页元素树初始化稳定保真的ShapeID分配器（安全处理MaxUint32边界并防冲突）
// 入参: elems 元素指针切片, extra 附加值元素切片
// 返回: *pptxShapeIDAllocator 初始化后的ShapeID分配器
func newPPTXShapeIDAllocator(elems []*SlideElement, extra []SlideElement) *pptxShapeIDAllocator {
	alloc := &pptxShapeIDAllocator{
		used:         map[uint32]bool{1: true},
		reserved:     map[uint32]bool{1: true},
		usedOLEspids: make(map[string]bool),
		next:         2,
		nextOLEspid:  1026,
	}
	var scan func(el SlideElement)
	scan = func(el SlideElement) {
		if el.ShapeID >= 2 {
			alloc.reserved[el.ShapeID] = true
			if el.ShapeID < math.MaxUint32 && el.ShapeID+1 > alloc.next {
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

// pptxAllocShapeID 优先沿用元素原非零无冲突ShapeID并在新增或冲突时安全防回绕分配新ID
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
		if prefer < math.MaxUint32 && prefer+1 > alloc.next {
			alloc.next = prefer + 1
		}
		return prefer
	}
	cand := alloc.next
	if cand < 2 {
		cand = 2
	}
	for i := 0; i < 1<<20; i++ {
		if cand >= 2 && !alloc.used[cand] && !alloc.reserved[cand] {
			alloc.used[cand] = true
			if cand < math.MaxUint32 {
				alloc.next = cand + 1
			} else {
				alloc.next = 2
			}
			return cand
		}
		if cand == math.MaxUint32 {
			cand = 2
		} else {
			cand++
		}
	}
	for cand = 2; ; cand++ {
		if !alloc.used[cand] {
			alloc.used[cand] = true
			if cand < math.MaxUint32 {
				alloc.next = cand + 1
			} else {
				alloc.next = 2
			}
			return cand
		}
		if cand == math.MaxUint32 {
			break
		}
	}
	return 2
}

// pptxWriteSmartArtToSink 将自包含SmartArtParts写入内存或流式OPC容器并统一复用ctx.pptxAllocMedia媒体去重池
// 入参: ctx PPTX写出状态, parts 自包含SmartArt资源包指针, drRID 预先分配好的drawing关系ID（可选，用于写入前同步更新dataModelExt/@relId）
// 返回: string data路径, string layout路径, string quickStyle路径, string colors路径, string drawing路径
func pptxWriteSmartArtToSink(ctx *pptxWriteContext, parts *SmartArtParts, drRID string) (dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget string) {
	return pptxWriteSmartArtToSinkWithRel(ctx, parts, drRID, nil)
}

// pptxWriteSmartArtToSinkWithRel 先写出SmartArt部件并在drawing部件写成功后延迟注册drawing关系以防失败残留悬空关系，且按XML关系属性精确绑定媒体图片
// 入参: ctx PPTX写出状态, parts 自包含SmartArt资源包指针, drRID 预先分配好的drawing关系ID（可选）, allocDrawingRel 延迟注册drawing关系回调（可选）
// 返回: string data路径, string layout路径, string quickStyle路径, string colors路径, string drawing路径
func pptxWriteSmartArtToSinkWithRel(ctx *pptxWriteContext, parts *SmartArtParts, drRID string, allocDrawingRel func(drawingTarget string) string) (dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget string) {
	if ctx == nil || ctx.sink == nil || parts == nil {
		return "", "", "", "", ""
	}
	baseDir := ctx.baseDir()
	ctx.diagramSeq++
	numStr := strconv.Itoa(ctx.diagramSeq)
	if len(parts.LayoutXML) > 0 {
		layoutTarget = baseDir + "diagrams/layout" + numStr + ".xml"
		if err := ctx.sink.addPart(layoutTarget, smartArtCTLayout, bytes.Clone(parts.LayoutXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.QuickStyleXML) > 0 {
		styleTarget = baseDir + "diagrams/quickStyle" + numStr + ".xml"
		if err := ctx.sink.addPart(styleTarget, smartArtCTQuickStyle, bytes.Clone(parts.QuickStyleXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.ColorXML) > 0 {
		colorTarget = baseDir + "diagrams/colors" + numStr + ".xml"
		if err := ctx.sink.addPart(colorTarget, smartArtCTColors, bytes.Clone(parts.ColorXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.DrawingXML) > 0 {
		drawingTarget = baseDir + "diagrams/drawing" + numStr + ".xml"
		if err := ctx.sink.addPart(drawingTarget, smartArtCTDrawing, bytes.Clone(parts.DrawingXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
		if drRID == "" && allocDrawingRel != nil {
			drRID = allocDrawingRel(drawingTarget)
		}
	}
	dataXML := parts.DataXML
	if drRID != "" && len(dataXML) > 0 {
		dataXML = pptxRewriteDataModelDrawingRelID(dataXML, drRID)
	}
	if len(dataXML) > 0 {
		dataTarget = baseDir + "diagrams/data" + numStr + ".xml"
		if err := ctx.sink.addPart(dataTarget, smartArtCTData, bytes.Clone(dataXML)); err != nil {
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
		keyToPart := make(map[string]string, len(imgKeys))
		for _, k := range imgKeys {
			imgData := parts.Images[k]
			if len(imgData) == 0 {
				continue
			}
			ext, _ := smartArtMediaContentType(k, imgData)
			if mp, ok := ctx.pptxAllocMediaPart(imgData, ext); ok {
				keyToPart[k] = mp
			}
		}
		drawingRelSet := make(map[string]bool)
		if drawingTarget != "" {
			for _, id := range pptxExtractRelIDsFromXML(parts.DrawingXML) {
				drawingRelSet[id] = true
			}
		}
		dataRelSet := make(map[string]bool)
		if dataTarget != "" {
			for _, id := range pptxExtractRelIDsFromXML(dataXML) {
				dataRelSet[id] = true
			}
		}
		relIDs := make([]string, 0, len(parts.ImageRels))
		for rid := range parts.ImageRels {
			relIDs = append(relIDs, rid)
		}
		sort.Strings(relIDs)
		for _, rid := range relIDs {
			mediaPart := keyToPart[parts.ImageRels[rid]]
			if mediaPart == "" {
				continue
			}
			bound := false
			if drawingTarget != "" && drawingRelSet[rid] {
				relTarget := pptxResolveRelativeTarget(drawingTarget, "/"+mediaPart, "", drawingTarget)
				ctx.sink.addPartRel(drawingTarget, rid, relTypeImage, relTarget, "")
				bound = true
			}
			if dataTarget != "" && dataRelSet[rid] {
				relTarget := pptxResolveRelativeTarget(dataTarget, "/"+mediaPart, "", dataTarget)
				ctx.sink.addPartRel(dataTarget, rid, relTypeImage, relTarget, "")
				bound = true
			}
			if !bound {
				if drawingTarget != "" {
					relTarget := pptxResolveRelativeTarget(drawingTarget, "/"+mediaPart, "", drawingTarget)
					ctx.sink.addPartRel(drawingTarget, rid, relTypeImage, relTarget, "")
				}
				if dataTarget != "" {
					relTarget := pptxResolveRelativeTarget(dataTarget, "/"+mediaPart, "", dataTarget)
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
	dataXML = bytes.TrimPrefix(dataXML, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(dataXML)
	defer releaseXMLScanner(sc)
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
	partsCopy := cloneSmartArtParts(el.SmartArt)
	baseDir := ctx.baseDir()
	slideRef := baseDir + "slides/slide1.xml"
	allocDrawingRel := func(drPart string) string {
		return addSlideRel(relTypeDiagramDrawing, pptxResolveRelativeTarget(slideRef, "/"+cleanOPCPartPath(drPart), "", slideRef))
	}
	dataTgt, layoutTgt, styleTgt, colorTgt, _ := pptxWriteSmartArtToSinkWithRel(ctx, partsCopy, "", allocDrawingRel)
	if dataTgt == "" && layoutTgt == "" && styleTgt == "" && colorTgt == "" {
		return buf
	}
	dmRID, loRID, qsRID, csRID := "", "", "", ""
	if dataTgt != "" {
		dmRID = addSlideRel(relTypeDiagramData, pptxResolveRelativeTarget(slideRef, "/"+cleanOPCPartPath(dataTgt), "", slideRef))
	}
	if layoutTgt != "" {
		loRID = addSlideRel(relTypeDiagramLayout, pptxResolveRelativeTarget(slideRef, "/"+cleanOPCPartPath(layoutTgt), "", slideRef))
	}
	if styleTgt != "" {
		qsRID = addSlideRel(relTypeDiagramQuickStyle, pptxResolveRelativeTarget(slideRef, "/"+cleanOPCPartPath(styleTgt), "", slideRef))
	}
	if colorTgt != "" {
		csRID = addSlideRel(relTypeDiagramColors, pptxResolveRelativeTarget(slideRef, "/"+cleanOPCPartPath(colorTgt), "", slideRef))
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
	if el.Placeholder != "" || el.PlaceholderIndex != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIndex != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIndex)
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
	extractSuffixUint := func(base, prefix string) uint64 {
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
		v, err := strconv.ParseUint(rest[:end], 10, 64)
		if err != nil {
			return 0
		}
		return v
	}
	extractTrailingUint := func(base string) uint64 {
		end := len(base)
		start := end
		for start > 0 && base[start-1] >= '0' && base[start-1] <= '9' {
			start--
		}
		if start == end {
			return 0
		}
		v, err := strconv.ParseUint(base[start:end], 10, 64)
		if err != nil {
			return 0
		}
		return v
	}
	baseDirLow := strings.ToLower(ctx.baseDir())
	relSub := func(low string) string {
		if baseDirLow != "" && strings.HasPrefix(low, baseDirLow) {
			return low[len(baseDirLow):]
		}
		if strings.HasPrefix(low, "ppt/") {
			return low[4:]
		}
		return low
	}
	for _, p := range srcPkg.listParts() {
		low := strings.ToLower(cleanOPCPartPath(p))
		sub := relSub(low)
		base := strings.TrimSuffix(path.Base(low), path.Ext(low))
		if strings.HasPrefix(base, "rawpart") {
			if n := extractSuffixUint(base, "rawpart"); n > ctx.rawPartSeq && n < math.MaxUint64-1024 {
				ctx.rawPartSeq = n
			}
		}
		if strings.HasPrefix(sub, "embeddings/") || strings.HasPrefix(sub, "activex/") || strings.HasPrefix(sub, "controlprops/") || strings.HasPrefix(sub, "model3d/") {
			if n := extractTrailingUint(base); n > ctx.rawPartSeq && n < math.MaxUint64-1024 {
				ctx.rawPartSeq = n
			}
		}
		switch {
		case strings.HasPrefix(sub, "media/image"):
			if n := extractSuffixNum(base, "image"); n > ctx.mediaSeq {
				ctx.mediaSeq = n
			}
		case strings.HasPrefix(sub, "media/media"):
			if n := extractSuffixNum(base, "media"); n > ctx.avSeq {
				ctx.avSeq = n
			}
		case strings.HasPrefix(sub, "media/caption"):
			if n := extractSuffixNum(base, "caption"); n > ctx.avSeq {
				ctx.avSeq = n
			}
		case strings.HasPrefix(sub, "charts/chartex"):
			if n := extractSuffixNum(base, "chartex"); n > ctx.chartSeq {
				ctx.chartSeq = n
			}
		case strings.HasPrefix(sub, "charts/chart"):
			if n := extractSuffixNum(base, "chart"); n > ctx.chartSeq {
				ctx.chartSeq = n
			}
		case strings.HasPrefix(sub, "charts/style"):
			if n := extractSuffixNum(base, "style"); n > ctx.chartStyleSeq {
				ctx.chartStyleSeq = n
			}
		case strings.HasPrefix(sub, "charts/colors"):
			if n := extractSuffixNum(base, "colors"); n > ctx.chartStyleSeq {
				ctx.chartStyleSeq = n
			}
		case strings.HasPrefix(sub, "embeddings/microsoft_excel_worksheet"):
			if n := extractSuffixNum(base, "microsoft_excel_worksheet"); n > ctx.embedSeq {
				ctx.embedSeq = n
			}
		case strings.HasPrefix(sub, "diagrams/data"):
			if n := extractSuffixNum(base, "data"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(sub, "diagrams/layout"):
			if n := extractSuffixNum(base, "layout"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(sub, "diagrams/drawing"):
			if n := extractSuffixNum(base, "drawing"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(sub, "diagrams/quickstyle"):
			if n := extractSuffixNum(base, "quickstyle"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(sub, "diagrams/colors"):
			if n := extractSuffixNum(base, "colors"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(sub, "theme/themeoverride"):
			if n := extractSuffixNum(base, "themeoverride"); n > ctx.themeOvrSeq {
				ctx.themeOvrSeq = n
			}
		case strings.HasPrefix(sub, "fonts/font"):
			if n := extractSuffixNum(base, "font"); n > ctx.fontSeq {
				ctx.fontSeq = n
			}
		case strings.HasPrefix(sub, "comments/comment"):
			if n := extractSuffixNum(base, "comment"); n > ctx.legacyCmtSeq {
				ctx.legacyCmtSeq = n
			}
		case strings.HasPrefix(sub, "comments/moderncomment"):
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
	if el.Placeholder != "" || el.PlaceholderIndex != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIndex != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIndex)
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

// pptxRewriteRawGraphicXML 重写保留的SmartArt或OLE原始<p:graphicFrame>中的形状ID与重映射rId引用（支持任意关系前缀与单双引号）
// 入参: raw 原始图形框架XML字节, shapeID 新分配的形状编号（为0时保留原始有效ID）, ridMap 旧关系ID到新关系ID的映射表
// 返回: []byte 重写后的XML字节切片
func pptxRewriteRawGraphicXML(raw []byte, shapeID uint32, ridMap map[string]string) []byte {
	return pptxRewriteRawGraphicXMLWithAlloc(raw, shapeID, nil, ridMap)
}

// pptxRewriteRawGraphicXMLWithAlloc 重写保留的SmartArt或OLE原始XML中的外层与内嵌形状ID、去重OLE spid及任意前缀单双引号关系ID
// 入参: raw 原始XML字节, shapeID 新分配的外层形状编号（为0时保留原始有效ID）, idAlloc 可选形状ID与OLE spid去重分配器, ridMap 旧关系ID到新关系ID的映射表
// 返回: []byte 重写后的XML字节切片
func pptxRewriteRawGraphicXMLWithAlloc(raw []byte, shapeID uint32, idAlloc *pptxShapeIDAllocator, ridMap map[string]string) []byte {
	if len(raw) == 0 {
		return nil
	}
	out := make([]byte, 0, len(raw)+32)
	pos := 0
	replacedShapeID := false
	xmlDepth := 0
	type acIDFrame struct {
		acDepth              int
		branchDepth          int
		topShapeIDAssigned   bool
		branchFirstCNvPrSeen bool
		branchUsed           map[uint32]bool
		blockAllocated       map[uint32]bool
		blockMapping         map[uint32]uint32
	}
	var acStack []acIDFrame
	var nsStack []map[string]string
	lookupNS := func(pfx string) (string, bool) {
		for i := len(nsStack) - 1; i >= 0; i-- {
			if uri, ok := nsStack[i][pfx]; ok {
				return uri, true
			}
		}
		return "", false
	}
	isMCEElement := func(tagName []byte, wantLocal string) bool {
		if !bytes.Equal(xmlLocalNameBytes(tagName), []byte(wantLocal)) {
			return false
		}
		ci := bytes.IndexByte(tagName, ':')
		if ci < 0 {
			return true
		}
		pfx := string(tagName[:ci])
		if uri, bound := lookupNS(pfx); bound {
			return uri == pptxNSMC
		}
		return pfx == "mc"
	}
	isRelLocal := func(local string) bool {
		switch local {
		case "id", "embed", "link", "dm", "lo", "qs", "cs", "pict", "blip", "href":
			return true
		default:
			return false
		}
	}
	allocUniqueOLEspid := func(cur string) string {
		if idAlloc == nil {
			return cur
		}
		if idAlloc.usedOLEspids == nil {
			idAlloc.usedOLEspids = make(map[string]bool)
		}
		if cur != "" && !idAlloc.usedOLEspids[cur] {
			idAlloc.usedOLEspids[cur] = true
			return cur
		}
		if idAlloc.nextOLEspid < 1026 {
			idAlloc.nextOLEspid = 1026
		}
		for {
			cand := "_x0000_s" + strconv.FormatUint(idAlloc.nextOLEspid, 10)
			idAlloc.nextOLEspid++
			if !idAlloc.usedOLEspids[cand] {
				idAlloc.usedOLEspids[cand] = true
				return cand
			}
		}
	}
	for pos < len(raw) {
		lt := bytes.IndexByte(raw[pos:], '<')
		if lt < 0 {
			out = append(out, raw[pos:]...)
			break
		}
		out = append(out, raw[pos:pos+lt]...)
		tagStart := pos + lt
		if tagStart+4 <= len(raw) && bytes.Equal(raw[tagStart:tagStart+4], []byte("<!--")) {
			end := bytes.Index(raw[tagStart+4:], []byte("-->"))
			if end < 0 {
				out = append(out, raw[tagStart:]...)
				break
			}
			out = append(out, raw[tagStart:tagStart+4+end+3]...)
			pos = tagStart + 4 + end + 3
			continue
		}
		if tagStart+9 <= len(raw) && bytes.Equal(raw[tagStart:tagStart+9], []byte("<![CDATA[")) {
			end := bytes.Index(raw[tagStart+9:], []byte("]]>"))
			if end < 0 {
				out = append(out, raw[tagStart:]...)
				break
			}
			out = append(out, raw[tagStart:tagStart+9+end+3]...)
			pos = tagStart + 9 + end + 3
			continue
		}
		if tagStart+2 <= len(raw) && raw[tagStart+1] == '?' {
			end := bytes.Index(raw[tagStart+2:], []byte("?>"))
			if end < 0 {
				out = append(out, raw[tagStart:]...)
				break
			}
			out = append(out, raw[tagStart:tagStart+2+end+2]...)
			pos = tagStart + 2 + end + 2
			continue
		}
		gt := -1
		var inQuote byte
		for scan := tagStart + 1; scan < len(raw); scan++ {
			b := raw[scan]
			if inQuote != 0 {
				if b == inQuote {
					inQuote = 0
				}
				continue
			}
			if b == '"' || b == '\'' {
				inQuote = b
			} else if b == '>' {
				gt = scan - tagStart
				break
			}
		}
		if gt < 0 {
			out = append(out, raw[tagStart:]...)
			break
		}
		tag := raw[tagStart : tagStart+gt+1]
		pos = tagStart + gt + 1
		if len(tag) < 3 || tag[1] == '!' || tag[1] == '?' {
			out = append(out, tag...)
			continue
		}
		if tag[1] == '/' {
			if xmlDepth > 0 {
				xmlDepth--
			}
			if len(nsStack) > 0 {
				nsStack = nsStack[:len(nsStack)-1]
			}
			if len(acStack) > 0 {
				top := &acStack[len(acStack)-1]
				if top.branchDepth > 0 && xmlDepth < top.branchDepth {
					top.branchDepth = 0
					top.branchUsed = nil
					top.branchFirstCNvPrSeen = false
				}
				if xmlDepth < top.acDepth {
					done := *top
					acStack = acStack[:len(acStack)-1]
					if len(acStack) > 0 {
						parent := &acStack[len(acStack)-1]
						if parent.branchDepth > 0 {
							if parent.branchUsed == nil {
								parent.branchUsed = make(map[uint32]bool, len(done.blockAllocated))
							}
							for id := range done.blockAllocated {
								parent.branchUsed[id] = true
								parent.blockAllocated[id] = true
							}
						}
					}
				}
			}
			out = append(out, tag...)
			continue
		}
		selfClose := len(tag) >= 2 && tag[len(tag)-2] == '/'
		p := 1
		for p < len(tag)-1 && !isXMLSpace(tag[p]) && tag[p] != '/' && tag[p] != '>' {
			p++
		}
		rawTagName := tag[1:p]
		localTag := string(xmlLocalNameBytes(rawTagName))
		type attrEdit struct {
			valStart int
			valEnd   int
			repl     string
		}
		var scope map[string]string
		type parsedAttr struct {
			name     string
			valStart int
			valEnd   int
		}
		var attrs []parsedAttr
		for p < len(tag)-1 {
			for p < len(tag)-1 && isXMLSpace(tag[p]) {
				p++
			}
			if p >= len(tag)-1 || tag[p] == '/' || tag[p] == '>' {
				break
			}
			anStart := p
			for p < len(tag)-1 && !isXMLSpace(tag[p]) && tag[p] != '=' && tag[p] != '/' && tag[p] != '>' {
				p++
			}
			anEnd := p
			for p < len(tag)-1 && isXMLSpace(tag[p]) {
				p++
			}
			if p >= len(tag)-1 || tag[p] != '=' {
				continue
			}
			p++
			for p < len(tag)-1 && isXMLSpace(tag[p]) {
				p++
			}
			if p >= len(tag)-1 || (tag[p] != '"' && tag[p] != '\'') {
				continue
			}
			q := tag[p]
			p++
			valStart := p
			qRel := bytes.IndexByte(tag[p:], q)
			if qRel < 0 {
				break
			}
			valEnd := valStart + qRel
			p = valEnd + 1
			name := string(tag[anStart:anEnd])
			if strings.HasPrefix(name, "xmlns:") {
				pfx := name[6:]
				if pfx != "" {
					if scope == nil {
						scope = make(map[string]string)
					}
					scope[pfx] = decodeXMLText(tag[valStart:valEnd])
				}
			}
			attrs = append(attrs, parsedAttr{name: name, valStart: valStart, valEnd: valEnd})
		}
		nsStack = append(nsStack, scope)
		xmlDepth++
		if !selfClose {
			if isMCEElement(rawTagName, "AlternateContent") {
				acStack = append(acStack, acIDFrame{
					acDepth:        xmlDepth,
					blockAllocated: make(map[uint32]bool),
					blockMapping:   make(map[uint32]uint32),
				})
			} else if len(acStack) > 0 && acStack[len(acStack)-1].branchDepth == 0 && (isMCEElement(rawTagName, "Choice") || isMCEElement(rawTagName, "Fallback")) {
				top := &acStack[len(acStack)-1]
				top.branchDepth = xmlDepth
				top.branchUsed = make(map[uint32]bool)
				top.branchFirstCNvPrSeen = false
			}
		}
		var edits []attrEdit
		for _, a := range attrs {
			if localTag == "cNvPr" && a.name == "id" {
				curVal := strings.TrimSpace(string(tag[a.valStart:a.valEnd]))
				parsedID, perr := strconv.ParseUint(curVal, 10, 32)
				var activeAC *acIDFrame
				if len(acStack) > 0 && acStack[len(acStack)-1].branchDepth > 0 {
					activeAC = &acStack[len(acStack)-1]
				}
				if activeAC != nil {
					if shapeID > 0 && !activeAC.branchFirstCNvPrSeen && (!replacedShapeID || activeAC.topShapeIDAssigned) {
						activeAC.branchFirstCNvPrSeen = true
						activeAC.topShapeIDAssigned = true
						replacedShapeID = true
						activeAC.branchUsed[shapeID] = true
						activeAC.blockAllocated[shapeID] = true
						if perr == nil && parsedID >= 2 {
							activeAC.blockMapping[uint32(parsedID)] = shapeID
						}
						if perr != nil || uint32(parsedID) != shapeID {
							edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(shapeID), 10)})
						}
						continue
					}
					activeAC.branchFirstCNvPrSeen = true
					if idAlloc != nil {
						if perr == nil && parsedID >= 2 {
							orig := uint32(parsedID)
							if mapped, ok := activeAC.blockMapping[orig]; ok && !activeAC.branchUsed[mapped] {
								activeAC.branchUsed[mapped] = true
								if mapped != orig {
									edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(mapped), 10)})
								}
								continue
							}
							if activeAC.blockAllocated[orig] && !activeAC.branchUsed[orig] {
								activeAC.branchUsed[orig] = true
								continue
							}
							if !idAlloc.used[orig] {
								idAlloc.used[orig] = true
								activeAC.branchUsed[orig] = true
								activeAC.blockAllocated[orig] = true
								activeAC.blockMapping[orig] = orig
								continue
							}
							newInnerID := pptxAllocShapeID(idAlloc, 0)
							wasBranchDup := activeAC.branchUsed[orig]
							activeAC.branchUsed[newInnerID] = true
							activeAC.blockAllocated[newInnerID] = true
							if !wasBranchDup {
								if _, exists := activeAC.blockMapping[orig]; !exists {
									activeAC.blockMapping[orig] = newInnerID
								}
							}
							edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(newInnerID), 10)})
						} else {
							newInnerID := pptxAllocShapeID(idAlloc, 0)
							activeAC.branchUsed[newInnerID] = true
							activeAC.blockAllocated[newInnerID] = true
							edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(newInnerID), 10)})
						}
					}
					continue
				}
				if shapeID > 0 && !replacedShapeID {
					edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(shapeID), 10)})
					replacedShapeID = true
					continue
				}
				if idAlloc != nil {
					if perr != nil || parsedID < 2 || idAlloc.used[uint32(parsedID)] {
						newInnerID := pptxAllocShapeID(idAlloc, 0)
						edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: strconv.FormatUint(uint64(newInnerID), 10)})
					} else {
						idAlloc.used[uint32(parsedID)] = true
					}
				}
				continue
			}
			if localTag == "oleObj" && a.name == "spid" && idAlloc != nil {
				curSpid := decodeXMLText(tag[a.valStart:a.valEnd])
				newSpid := allocUniqueOLEspid(curSpid)
				if newSpid != curSpid {
					edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: newSpid})
				}
				continue
			}
			if len(ridMap) > 0 {
				if ci := strings.IndexByte(a.name, ':'); ci > 0 {
					pfx := a.name[:ci]
					loc := a.name[ci+1:]
					if pfx != "xmlns" && pfx != "xml" {
						isRel := false
						if uri, bound := lookupNS(pfx); bound {
							isRel = uri == pptxNSR || uri == pptxNSRStrict
						} else if pfx == "r" || isRelLocal(loc) {
							isRel = true
						}
						if isRel {
							oldRID := decodeXMLText(tag[a.valStart:a.valEnd])
							if newRID, ok := ridMap[oldRID]; ok {
								edits = append(edits, attrEdit{valStart: a.valStart, valEnd: a.valEnd, repl: newRID})
							}
						}
					}
				}
			}
		}
		if selfClose {
			if xmlDepth > 0 {
				xmlDepth--
			}
			if len(nsStack) > 0 {
				nsStack = nsStack[:len(nsStack)-1]
			}
		}
		if len(edits) == 0 {
			out = append(out, tag...)
			continue
		}
		cur := 0
		for _, ed := range edits {
			if ed.valStart < cur {
				continue
			}
			out = append(out, tag[cur:ed.valStart]...)
			out = appendXMLEscaped(out, ed.repl)
			cur = ed.valEnd
		}
		out = append(out, tag[cur:]...)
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

// pptxAppendMediaXML 将音视频媒体元素序列化为标准<p:pic>封面与<a:audioFile>/<a:videoFile>/<p14:media>引用节点（含裁剪、淡入淡出、书签、字幕与进阶时间轴属性）
// 入参: buf 目标XML字节缓冲, el 媒体元素模型, shapeID 形状唯一编号, name 形状名称, ctx PPTX写出状态, addLink 注册超链接并返回关系ID的回调, addSound 注册动作音效回调, addMedia 注册封面图片并返回关系ID的回调, addAVMedia 注册音视频部件并返回链接与嵌入关系ID的回调, addSlideRel 注册幻灯片局部关系回调, timings 收集媒体时间轴播放配置的切片指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendMediaXML(buf []byte, el SlideElement, shapeID uint32, name string, ctx *pptxWriteContext, addLink func(string) string, addSound func([]byte, string) (string, bool), addMedia func([]byte, string) (string, bool), addAVMedia func(*SlideMedia) (string, string, bool), addSlideRel func(relType, target string) string, timings *[]pptxWriteMediaTiming) []byte {
	if el.Media == nil || (len(el.Media.Data) == 0 && strings.TrimSpace(el.Media.ExternalURI) == "") || addAVMedia == nil {
		return buf
	}
	linkRID, embedRID, ok := addAVMedia(el.Media)
	if !ok {
		return buf
	}
	isExternal := len(el.Media.Data) == 0 && strings.TrimSpace(el.Media.ExternalURI) != ""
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
	if isExternal {
		buf = append(buf, `" r:link="`...)
	} else {
		buf = append(buf, `" r:embed="`...)
	}
	buf = appendXMLEscaped(buf, embedRID)
	var capNodes []byte
	if len(el.Media.Captions) > 0 && ctx != nil && ctx.sink != nil && addSlideRel != nil {
		for _, cp := range el.Media.Captions {
			if len(cp.Data) == 0 {
				continue
			}
			cfmt := strings.TrimPrefix(strings.ToLower(strings.TrimSpace(cp.Format)), ".")
			if cfmt == "" {
				if bytes.Contains(bytes.ToLower(cp.Data), []byte("<tt")) {
					cfmt = "ttml"
				} else {
					cfmt = "vtt"
				}
			}
			ext := "vtt"
			ct := pptxCTWebVTT
			if cfmt == "ttml" || cfmt == "xml" {
				ext = "ttml"
				ct = pptxCTTTML
			}
			var fileName, partName string
			for {
				ctx.avSeq++
				fileName = "caption" + strconv.Itoa(ctx.avSeq) + "." + ext
				partName = ctx.baseDir() + "media/" + fileName
				if !(ctx.hasPreservedPkg && ctx.preservedPkg != nil && ctx.preservedPkg.hasPart(partName)) {
					break
				}
			}
			ctx.sink.setDefaultContentType(ext, ct)
			if err := ctx.sink.addPart(partName, "", cp.Data); err != nil {
				ctx.err = err
				break
			}
			capRID := addSlideRel(pptxRelTypeMediaTrack, "../media/"+fileName)
			capNodes = append(capNodes, `<p173:track id="`...)
			capNodes = append(capNodes, generateOPCItemUUID()...)
			capNodes = append(capNodes, `" label="`...)
			capNodes = appendXMLEscaped(capNodes, cp.Label)
			capNodes = append(capNodes, '"')
			if cp.Lang != "" {
				capNodes = append(capNodes, ` lang="`...)
				capNodes = appendXMLEscaped(capNodes, cp.Lang)
				capNodes = append(capNodes, '"')
			}
			capNodes = append(capNodes, ` r:embed="`...)
			capNodes = appendXMLEscaped(capNodes, capRID)
			capNodes = append(capNodes, `"/>`...)
		}
	}
	hasTrim := el.Media.TrimStartMs > 0 || el.Media.TrimEndMs > 0
	hasFade := el.Media.FadeInMs > 0 || el.Media.FadeOutMs > 0
	hasBmk := len(el.Media.Bookmarks) > 0
	hasTracks := len(capNodes) > 0
	if hasTrim || hasFade || hasBmk || hasTracks {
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
		if hasBmk {
			buf = append(buf, `<p14:bmkLst>`...)
			for _, bm := range el.Media.Bookmarks {
				tMs := bm.TimeMs
				if tMs < 0 {
					tMs = 0
				}
				buf = append(buf, `<p14:bmk name="`...)
				buf = appendXMLEscaped(buf, bm.Name)
				buf = append(buf, `" time="`...)
				buf = strconv.AppendInt(buf, int64(tMs), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</p14:bmkLst>`...)
		}
		if hasTracks {
			buf = append(buf, `<p14:extLst><p:ext uri="`...)
			buf = append(buf, pptxTracksInfoExtURI...)
			buf = append(buf, `"><p173:tracksInfo xmlns:p173="`...)
			buf = append(buf, pptxNSP173...)
			buf = append(buf, `" displayLoc="media"><p173:trackLst>`...)
			buf = append(buf, capNodes...)
			buf = append(buf, `</p173:trackLst></p173:tracksInfo></p:ext></p14:extLst>`...)
		}
		buf = append(buf, `</p14:media>`...)
	} else {
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</p:ext>`...)
	buf = append(buf, `</p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="`...)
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
	if el.CustomGeometry != nil {
		buf = pptxAppendCustomGeometryXML(buf, el.CustomGeometry, el.Bounds.Width(), el.Bounds.Height())
	} else if el.CustomPath != nil && !el.CustomPath.Empty() {
		buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
	} else {
		buf = pptxAppendPresetGeomXML(buf, el.PresetGeometry, el.AdjustValues)
	}
	if el.Stroke != nil {
		buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", el.Stroke, gfxgo.RectXYWH(0, 0, el.Bounds.Width(), el.Bounds.Height()), addMedia)
	}
	buf = pptxAppendEffectsXML(buf, el.Effects)
	buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
	if timings != nil {
		var endConds []SlideTimeCond
		if len(el.Media.EndConds) > 0 {
			endConds = append([]SlideTimeCond(nil), el.Media.EndConds...)
		}
		*timings = append(*timings, pptxWriteMediaTiming{
			shapeID:          shapeID,
			kind:             kind,
			autoPlay:         el.Media.AutoPlay,
			loop:             el.Media.Loop,
			hasVolume:        el.Media.Volume > 0,
			volume:           el.Media.Volume,
			playAcrossSlides: el.Media.PlayAcrossSlides,
			hideDuringShow:   el.Media.HideDuringShow,
			fullScreen:       el.Media.FullScreen,
			isNarration:      el.Media.IsNarration,
			endConds:         endConds,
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
		name = "Element " + strconv.FormatUint(uint64(shapeID), 10)
	}
	if len(el.RawGraphicXML) > 0 && pptxIsModernACGraphic(el.RawGraphicXML) && el.Kind != "smartart" {
		rawXML := el.RawGraphicXML
		rels := el.rawRels
		if pptxIsZoomGraphicXML(rawXML) && ctx != nil && (ctx.resolveSlideJump != nil || len(ctx.origSlideIDToFinal) > 0 || len(ctx.deadOrigSlideIDs) > 0) {
			deadZoomRIDs := make(map[string]bool)
			keptZoomRels := make([]opcRel, 0, len(rels))
			slideRIDToFinalID := make(map[string]int64, len(rels))
			orderedFinalIDs := make([]int64, 0, len(rels))
			hadSlideRel := false
			keptSlideRel := false
			srcP := el.srcPartPath
			if srcP == "" {
				srcP = ctx.baseDir() + "slides/slide1.xml"
			}
			secIDs := pptxExtractZoomSectionIDs(rawXML)
			var aliveSectionMap map[string]bool
			fallbackSectionTarget := ""
			if len(ctx.sectionFirstSlideIDs) > 0 {
				aliveSectionMap = make(map[string]bool, len(ctx.sectionFirstSlideIDs))
				for k := range ctx.sectionFirstSlideIDs {
					aliveSectionMap[k] = true
				}
				if len(secIDs) == 1 {
					fallbackSectionTarget = ctx.sectionFirstSlideIDs[strings.ToUpper(secIDs[0])]
				}
			}
			if ctx.resolveSlideJump != nil && len(rels) > 0 {
				for _, r := range rels {
					if !strings.EqualFold(r.TargetMode, "External") && pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
						hadSlideRel = true
						absTgt := cleanOPCPartPath(pptxResolveOPCTarget(srcP, r.Target))
						if absTgt == "" {
							absTgt = cleanOPCPartPath(r.Target)
						}
						mapped, ok := ctx.resolveSlideJump(absTgt)
						if (!ok || mapped == "") && fallbackSectionTarget != "" {
							mapped = fallbackSectionTarget
							ok = true
							r.Target = pptxResolveRelativeTarget(srcP, "/"+cleanOPCPartPath(mapped), "", srcP)
						}
						if !ok || mapped == "" {
							deadZoomRIDs[r.ID] = true
							continue
						}
						if ctx.slideIDByNorm != nil {
							if sid, sok := ctx.slideIDByNorm[normalizeOPCPartName(mapped)]; sok && sid >= pptxMinSlideID {
								slideRIDToFinalID[r.ID] = sid
								orderedFinalIDs = append(orderedFinalIDs, sid)
							}
						}
						keptSlideRel = true
					}
					keptZoomRels = append(keptZoomRels, r)
				}
			} else {
				keptZoomRels = rels
			}
			if (hadSlideRel && len(deadZoomRIDs) > 0) || len(ctx.deadOrigSlideIDs) > 0 {
				if hadSlideRel && !keptSlideRel && len(secIDs) == 0 {
					return buf
				}
				stripped, strippedChg := pptxStripDeadZoomNodesWithIDsXML(rawXML, deadZoomRIDs, ctx.deadOrigSlideIDs, aliveSectionMap)
				if strippedChg {
					rawXML = stripped
				}
				if len(bytes.TrimSpace(rawXML)) == 0 {
					return buf
				}
				if hadSlideRel && len(deadZoomRIDs) > 0 {
					refSet := make(map[string]bool)
					for _, id := range pptxExtractRelIDsFromXML(rawXML) {
						refSet[id] = true
					}
					filtered := make([]opcRel, 0, len(keptZoomRels))
					for _, r := range keptZoomRels {
						if !deadZoomRIDs[r.ID] && (len(refSet) == 0 || refSet[r.ID]) {
							filtered = append(filtered, r)
						}
					}
					rels = filtered
				}
			}
			rawXML = pptxRewriteZoomSlideIDsXML(rawXML, func(curID int64, relID string, objIdx int) (int64, bool) {
				if relID != "" {
					if sid, ok := slideRIDToFinalID[relID]; ok && sid >= pptxMinSlideID {
						return sid, true
					}
				}
				if curID >= pptxMinSlideID && ctx.origSlideIDToFinal != nil {
					if sid, ok := ctx.origSlideIDToFinal[curID]; ok && sid >= pptxMinSlideID {
						return sid, true
					}
				}
				if objIdx >= 0 && objIdx < len(orderedFinalIDs) {
					return orderedFinalIDs[objIdx], true
				}
				if len(orderedFinalIDs) == 1 && !hadSlideRel {
					return orderedFinalIDs[0], true
				}
				if !hadSlideRel && curID >= pptxMinSlideID && ctx.resolveSlideJump != nil && ctx.slideIDByNorm != nil {
					guessNum := curID - pptxMinSlideID + 1
					if guessNum >= 1 {
						guessPart := ctx.baseDir() + "slides/slide" + strconv.FormatInt(guessNum, 10) + ".xml"
						if mapped, ok := ctx.resolveSlideJump(guessPart); ok && mapped != "" {
							if sid, sok := ctx.slideIDByNorm[normalizeOPCPartName(mapped)]; sok && sid >= pptxMinSlideID {
								return sid, true
							}
						}
					}
				}
				return 0, false
			})
		}
		ridMap := make(map[string]string, len(rels))
		if addRawRel != nil {
			for _, r := range rels {
				if r.ID != "" {
					newRID := addRawRel(el.srcPartPath, r, el.rawParts)
					if newRID == "" {
						if ctx != nil && ctx.err == nil {
							ctx.err = fmt.Errorf("%w: failed to resolve raw relationship %q (%s)", ErrInvalidReference, r.Target, r.ID)
						}
						return buf
					}
					ridMap[r.ID] = newRID
				}
			}
		}
		return append(buf, pptxRewriteRawGraphicXMLWithAlloc(rawXML, shapeID, idAlloc, ridMap)...)
	}
	appendElemExt := func(dst []byte) []byte {
		if len(el.extLstXML) == 0 {
			return dst
		}
		rawExt := el.extLstXML
		if addRawRel != nil && len(el.rawRels) > 0 {
			ridMap := make(map[string]string, len(el.rawRels))
			for _, r := range el.rawRels {
				if r.ID != "" {
					newRID := addRawRel(el.srcPartPath, r, el.rawParts)
					if newRID == "" {
						if ctx != nil && ctx.err == nil {
							ctx.err = fmt.Errorf("%w: failed to resolve element ext relationship %q (%s)", ErrInvalidReference, r.Target, r.ID)
						}
						return dst
					}
					ridMap[r.ID] = newRID
				}
			}
			rawExt = pptxRewriteRawGraphicXML(rawExt, 0, ridMap)
		}
		dst = append(dst, `<p:extLst>`...)
		dst = append(dst, rawExt...)
		return append(dst, `</p:extLst>`...)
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
		buf = appendDML3DXML(buf, el.Scene3D, nil)
		buf = append(buf, `</p:grpSpPr>`...)
		for _, ch := range el.Children {
			buf = pptxAppendElementXML(buf, ch, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, timings)
		}
		buf = appendElemExt(buf)
		return append(buf, `</p:grpSp>`...)
	case "chart":
		return pptxAppendChartXML(buf, el, shapeID, name, addLink, addSound, addChart)
	case "media":
		return pptxAppendMediaXML(buf, el, shapeID, name, ctx, addLink, addSound, addMedia, addAVMedia, addSlideRel, timings)
	case "smartart":
		if el.SmartArt != nil && ctx != nil && addSlideRel != nil {
			return pptxAppendSmartArtXML(buf, el, shapeID, name, ctx, addLink, addSound, addSlideRel)
		}
		if len(el.RawGraphicXML) > 0 {
			ridMap := make(map[string]string, len(el.rawRels))
			if addRawRel != nil {
				for _, r := range el.rawRels {
					if r.ID != "" {
						newRID := addRawRel(el.srcPartPath, r, el.rawParts)
						if newRID == "" {
							if ctx != nil && ctx.err == nil {
								ctx.err = fmt.Errorf("%w: failed to resolve smartart relationship %q (%s)", ErrInvalidReference, r.Target, r.ID)
							}
							return buf
						}
						ridMap[r.ID] = newRID
					}
				}
			}
			return append(buf, pptxRewriteRawGraphicXMLWithAlloc(el.RawGraphicXML, shapeID, idAlloc, ridMap)...)
		}
		return buf
	case "ole", "graphicFrame":
		if len(el.RawGraphicXML) > 0 {
			ridMap := make(map[string]string, len(el.rawRels))
			if addRawRel != nil {
				for _, r := range el.rawRels {
					if r.ID != "" {
						newRID := addRawRel(el.srcPartPath, r, el.rawParts)
						if newRID == "" {
							if ctx != nil && ctx.err == nil {
								ctx.err = fmt.Errorf("%w: failed to resolve graphicFrame relationship %q (%s)", ErrInvalidReference, r.Target, r.ID)
							}
							return buf
						}
						ridMap[r.ID] = newRID
					}
				}
			}
			return append(buf, pptxRewriteRawGraphicXMLWithAlloc(el.RawGraphicXML, shapeID, idAlloc, ridMap)...)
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
			if len(el.FallbackImageData) > 0 {
				fbExt, _ := detectMediaExtAndMIME(el.FallbackImageData, el.FallbackImageFormat)
				if fbExt != "svg" {
					rasterData = el.FallbackImageData
					rasterFmt = el.FallbackImageFormat
				}
			}
			if len(rasterData) == 0 {
				detExt, _ := detectMediaExtAndMIME(el.ImageData, el.ImageFormat)
				if len(el.ImageData) > 0 && detExt != "svg" {
					rasterData = el.ImageData
					rasterFmt = el.ImageFormat
				} else if pngBytes, _, _, berr := buildSVGBlipFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height()); berr == nil && len(pngBytes) > 0 {
					rasterData = pngBytes
					rasterFmt = "png"
				} else if pngBytes, ok := rasterizeSVGToFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height(), ctx.ensureSVGFonts()); ok {
					rasterData = pngBytes
					rasterFmt = "png"
				} else {
					rasterData = pptxDefaultPosterBytes()
					rasterFmt = "png"
				}
			}
		} else if len(el.ImageData) > 0 {
			detExt, _ := detectMediaExtAndMIME(el.ImageData, el.ImageFormat)
			if detExt == "svg" {
				svgData = el.ImageData
				if pngBytes, _, _, berr := buildSVGBlipFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height()); berr == nil && len(pngBytes) > 0 {
					rasterData = pngBytes
					rasterFmt = "png"
				} else if pngBytes, ok := rasterizeSVGToFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height(), ctx.ensureSVGFonts()); ok {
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
		if el.Placeholder != "" || el.PlaceholderIndex != "" {
			buf = append(buf, `<p:nvPr><p:ph`...)
			if el.Placeholder != "" {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, el.Placeholder)
				buf = append(buf, '"')
			}
			if el.PlaceholderIndex != "" {
				buf = append(buf, ` idx="`...)
				buf = appendXMLEscaped(buf, el.PlaceholderIndex)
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
			if len(imgExt) > 0 {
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
			} else if svgRID != "" {
				buf = appendSVGBlipExtXML(buf, svgRID)
			}
			buf = append(buf, `</a:blip>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		buf = pptxAppendSrcRectXML(buf, el.Crop)
		if el.ImageTile {
			buf = append(buf, `<a:tile`...)
			if pptxIsFinite(el.ImageTileOffsetX) && el.ImageTileOffsetX != 0 {
				buf = append(buf, ` tx="`...)
				buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.ImageTileOffsetX), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(el.ImageTileOffsetY) && el.ImageTileOffsetY != 0 {
				buf = append(buf, ` ty="`...)
				buf = strconv.AppendInt(buf, pptxSafePtToEMU(el.ImageTileOffsetY), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(el.ImageTileScaleX) && el.ImageTileScaleX > 0 && el.ImageTileScaleX != 1 {
				buf = append(buf, ` sx="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(el.ImageTileScaleX, 100000.0), 10)
				buf = append(buf, '"')
			}
			if pptxIsFinite(el.ImageTileScaleY) && el.ImageTileScaleY > 0 && el.ImageTileScaleY != 1 {
				buf = append(buf, ` sy="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(el.ImageTileScaleY, 100000.0), 10)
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
		} else if !el.ImageFillRect.Empty() && pptxIsFinite(el.ImageFillRect.Min.X) && pptxIsFinite(el.ImageFillRect.Min.Y) && pptxIsFinite(el.ImageFillRect.Max.X) && pptxIsFinite(el.ImageFillRect.Max.Y) {
			l := pptxSafeScaledInt64(el.ImageFillRect.Min.X, 100000.0)
			t := pptxSafeScaledInt64(el.ImageFillRect.Min.Y, 100000.0)
			r := pptxSafeScaledInt64(1.0-el.ImageFillRect.Max.X, 100000.0)
			b := pptxSafeScaledInt64(1.0-el.ImageFillRect.Max.Y, 100000.0)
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
		buf = pptxAppendXfrmXMLExplicit(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, el.HasExplicitRotation, el.HasExplicitFlipH, el.HasExplicitFlipV, false, gfxgo.Rect{})
		if el.CustomGeometry != nil {
			buf = pptxAppendCustomGeometryXML(buf, el.CustomGeometry, el.Bounds.Width(), el.Bounds.Height())
		} else if el.CustomPath != nil && !el.CustomPath.Empty() {
			buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
		} else {
			buf = pptxAppendPresetGeomXML(buf, el.PresetGeometry, el.AdjustValues)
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
		buf = append(buf, `</p:spPr>`...)
		buf = pptxAppendShapeStyleRefXML(buf, el.StyleRef)
		buf = appendElemExt(buf)
		return append(buf, `</p:pic>`...)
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
			if el.StartConnectionID != 0 || el.EndConnectionID != 0 {
				buf = append(buf, `<p:cNvCxnSpPr>`...)
				if el.StartConnectionID != 0 {
					buf = append(buf, `<a:stCxn id="`...)
					buf = strconv.AppendUint(buf, uint64(el.StartConnectionID), 10)
					buf = append(buf, `" idx="`...)
					buf = strconv.AppendInt(buf, int64(el.StartConnectionIndex), 10)
					buf = append(buf, `"/>`...)
				}
				if el.EndConnectionID != 0 {
					buf = append(buf, `<a:endCxn id="`...)
					buf = strconv.AppendUint(buf, uint64(el.EndConnectionID), 10)
					buf = append(buf, `" idx="`...)
					buf = strconv.AppendInt(buf, int64(el.EndConnectionIndex), 10)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>`...)
			} else {
				buf = append(buf, `<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>`...)
			}
			buf = pptxAppendXfrmXMLExplicit(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, el.HasExplicitRotation, el.HasExplicitFlipH, el.HasExplicitFlipV, false, gfxgo.Rect{})
			if el.CustomGeometry != nil {
				buf = pptxAppendCustomGeometryXML(buf, el.CustomGeometry, el.Bounds.Width(), el.Bounds.Height())
			} else if el.CustomPath != nil && !el.CustomPath.Empty() {
				buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
			} else {
				preset := el.PresetGeometry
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
			buf = append(buf, `</p:spPr>`...)
			buf = pptxAppendShapeStyleRefXML(buf, el.StyleRef)
			buf = appendElemExt(buf)
			return append(buf, `</p:cxnSp>`...)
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
		if el.Placeholder != "" || el.PlaceholderIndex != "" {
			buf = append(buf, `<p:nvPr><p:ph`...)
			if el.Placeholder != "" {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, el.Placeholder)
				buf = append(buf, '"')
			}
			if el.PlaceholderIndex != "" {
				buf = append(buf, ` idx="`...)
				buf = appendXMLEscaped(buf, el.PlaceholderIndex)
				buf = append(buf, '"')
			}
			buf = append(buf, `/></p:nvPr>`...)
		} else {
			buf = append(buf, `<p:nvPr/>`...)
		}
		buf = append(buf, `</p:nvSpPr><p:spPr>`...)
		isPH := el.Placeholder != "" || el.PlaceholderIndex != ""
		if !isPH || !el.Bounds.Empty() || math.Abs(el.Rotation) > 1e-6 || el.FlipH || el.FlipV || el.HasExplicitRotation || el.HasExplicitFlipH || el.HasExplicitFlipV {
			buf = pptxAppendXfrmXMLExplicit(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, el.HasExplicitRotation, el.HasExplicitFlipH, el.HasExplicitFlipV, false, gfxgo.Rect{})
		}
		if el.CustomGeometry != nil {
			buf = pptxAppendCustomGeometryXML(buf, el.CustomGeometry, el.Bounds.Width(), el.Bounds.Height())
		} else if el.CustomPath != nil && !el.CustomPath.Empty() {
			buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
		} else if !isPH || el.PresetGeometry != "" || len(el.AdjustValues) > 0 {
			buf = pptxAppendPresetGeomXML(buf, el.PresetGeometry, el.AdjustValues)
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
		buf = append(buf, `</p:spPr>`...)
		buf = pptxAppendShapeStyleRefXML(buf, el.StyleRef)
		buf = append(buf, `<p:txBody>`...)
		buf = pptxAppendBodyPrXML(buf, el)
		if el.ListStyle != nil {
			buf = pptxAppendTextStyleXMLWithMedia(buf, "a:lstStyle", el.ListStyle, `<a:lstStyle/>`, addMedia)
		} else {
			buf = append(buf, `<a:lstStyle/>`...)
		}
		buf = pptxAppendParagraphsXML(buf, el.Paragraphs, addLink, addMedia, addSound)
		buf = append(buf, `</p:txBody>`...)
		buf = appendElemExt(buf)
		return append(buf, `</p:sp>`...)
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
	return a.Kind == b.Kind && a.Color == b.Color && a.BackgroundColor == b.BackgroundColor && a.Pattern == b.Pattern && len(a.Stops) == len(b.Stops)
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
	if el.Placeholder != "" || el.PlaceholderIndex != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIndex != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIndex)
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
	hasTblPrChild := hasTblBg || tbl.Effects != nil || tbl.InlineStyle != nil || tbl.StyleID != ""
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
		if tbl.InlineStyle != nil {
			buf = appendInlineTableStyleXML(buf, *tbl.InlineStyle)
		} else if tbl.StyleID != "" {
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
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(colWidths[c]), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</a:tblGrid>`...)
	hasStyle := tbl.StyleID != "" || tbl.InlineStyle != nil
	for r := 0; r < nRows; r++ {
		buf = append(buf, `<a:tr h="`...)
		buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(rowHeights[r]), 10)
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
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(pad[3]), 10)
			buf = append(buf, `" marR="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(pad[1]), 10)
			buf = append(buf, `" marT="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(pad[0]), 10)
			buf = append(buf, `" marB="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(pad[2]), 10)
			buf = append(buf, `" anchor="`...)
			buf = append(buf, pptxVAlignToDML(cell.TextVerticalAlign)...)
			buf = append(buf, '"')
			if cell.TextAnchorCenter {
				buf = append(buf, ` anchorCtr="1"`...)
			}
			if cell.TextDirection != "" && cell.TextDirection != "horz" {
				buf = append(buf, ` vert="`...)
				buf = appendXMLEscaped(buf, cell.TextDirection)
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
			fillModified := cell.Fill != nil && cell.Fill.A > 0 && !pptxColorPtrEqual(cell.Fill, cell.fillSnap)
			paintUnchanged := cell.fillPaintSnap != nil && pptxScenePaintSame(cell.FillPaint, cell.fillPaintSnap)
			hasConcreteFill := (cell.FillPaint != nil && cell.FillPaint.Kind != ScenePaintNone) || (cell.Fill != nil && cell.Fill.A > 0)
			explicitNoFill := (cell.NoFill && !fillModified && (!hasConcreteFill || (cell.fillFromStyle && pptxScenePaintSame(cell.FillPaint, cell.fillFromStyleSnap)))) || (!hasConcreteFill && cell.FillPaint != nil && cell.FillPaint.Kind == ScenePaintNone)
			skipFill := !explicitNoFill && !fillModified && hasStyle && cell.fillFromStyle && pptxScenePaintSame(cell.FillPaint, cell.fillFromStyleSnap) && (cell.Fill == nil || (cell.fillFromStyleSnap != nil && cell.fillFromStyleSnap.Kind == ScenePaintSolid && *cell.Fill == cell.fillFromStyleSnap.Color))
			if explicitNoFill {
				buf = append(buf, `<a:noFill/>`...)
			} else if !skipFill {
				preferSolidFill := cell.Fill != nil && cell.Fill.A > 0 && (cell.FillPaint == nil || cell.FillPaint.Kind == ScenePaintNone || (fillModified && paintUnchanged) || (cell.fillPaintSnap == nil && cell.FillPaint.Kind == ScenePaintSolid && cell.FillPaint.Color != *cell.Fill))
				if preferSolidFill {
					buf = append(buf, `<a:solidFill>`...)
					buf = pptxAppendColorXML(buf, *cell.Fill)
					buf = append(buf, `</a:solidFill>`...)
				} else if cell.FillPaint != nil && cell.FillPaint.Kind != ScenePaintNone {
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

// pptxResolveProtectionHash 从PresentationProtection解析或现算标准ECMA-376修改保护哈希且绝不忽略错误
// 入参: prot 演示文稿修改保护配置
// 返回: ProtectionHash 保护哈希结构体, bool 是否包含有效修改保护, error 哈希计算错误
func pptxResolveProtectionHash(prot *PresentationProtection) (ProtectionHash, bool, error) {
	if prot == nil {
		return ProtectionHash{}, false, nil
	}
	if len(prot.Hash.Hash) > 0 {
		return prot.Hash, true, nil
	}
	if len(prot.Password) == 0 {
		return ProtectionHash{}, false, nil
	}
	pw := bytes.Clone(prot.Password)
	defer clear(pw)
	ph, err := hashProtectionPassword(pw, prot.Hash.Algorithm, prot.Hash.SpinCount)
	if err != nil {
		return ProtectionHash{}, false, err
	}
	return ph, true, nil
}

// pptxAppendModifyVerifierXMLChecked 将修改保护哈希序列化为<p:modifyVerifier>节点并返回哈希计算错误
// 入参: buf 目标XML字节缓冲, prot 演示文稿修改保护配置
// 返回: []byte 追加后的XML字节切片, error 哈希计算错误
func pptxAppendModifyVerifierXMLChecked(buf []byte, prot *PresentationProtection) ([]byte, error) {
	ph, ok, err := pptxResolveProtectionHash(prot)
	if err != nil {
		return buf, err
	}
	if !ok || len(ph.Hash) == 0 {
		return buf, nil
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
	return append(buf, `"/>`...), nil
}

// pptxBuildCustShowLstXML 按自定义放映列表与幻灯片关系ID切片构造<p:custShowLst>节点
// 入参: pfx 主命名空间前缀, shows 自定义放映方案列表, slideRelIDs 幻灯片关系ID列表
// 返回: []byte <p:custShowLst>节点字节切片
func pptxBuildCustShowLstXML(pfx string, shows []PresentationCustomShow, slideRelIDs []string) []byte {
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
			name = "Custom Show " + strconv.Itoa(i+1)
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
			id = pptxFormatSectionGUID(uint64(i+1), uint64(i+1))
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

// pptxBuildPresentationXMLWithSpecChecked 按完整规格构造ppt/presentation.xml字节并向上返回修改保护哈希计算错误
// 入参: spec 演示文稿主部件写出规格
// 返回: []byte presentation.xml字节切片, error 修改保护哈希错误
func pptxBuildPresentationXMLWithSpecChecked(spec pptxPresWriteSpec) ([]byte, error) {
	wPt := spec.width
	if !pptxIsFinite(wPt) || wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := spec.height
	if !pptxIsFinite(hPt) || hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := spec.notesWidth
	if !pptxIsFinite(notesW) || notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := spec.notesHeight
	if !pptxIsFinite(notesH) || notesH <= 0 {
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
	buf = append(buf, '"')
	buf = pptxAppendNeededElemsNSXML(buf, nil, nil, spec.extLstXML)
	buf = append(buf, ` saveSubsetFonts="1"`...)
	if len(spec.embeddedFontXML) > 0 {
		buf = append(buf, ` embedTrueTypeFonts="1"`...)
	}
	if spec.firstSlideNum >= 0 && spec.firstSlideNum != 1 {
		buf = append(buf, ` firstSlideNum="`...)
		buf = strconv.AppendInt(buf, int64(spec.firstSlideNum), 10)
		buf = append(buf, '"')
	}
	if spec.showSpecialPlsOnTitleSld != nil && !*spec.showSpecialPlsOnTitleSld {
		buf = append(buf, ` showSpecialPlsOnTitleSld="0"`...)
	}
	if spec.rtl {
		buf = append(buf, ` rtl="1"`...)
	}
	if spec.strictFirstAndLastChars != nil && !*spec.strictFirstAndLastChars {
		buf = append(buf, ` strictFirstAndLastChars="0"`...)
	}
	buf = append(buf, `><p:sldMasterIdLst>`...)
	for i, mrid := range masterRIDs {
		mid := int64(2147483648) + int64(i)*1024
		if i < len(spec.masterIDs) && spec.masterIDs[i] >= 2147483648 {
			mid = spec.masterIDs[i]
		}
		buf = append(buf, `<p:sldMasterId id="`...)
		buf = strconv.AppendInt(buf, mid, 10)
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
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(wPt), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(hPt), 10)
	if spec.sizeType != "" {
		buf = append(buf, `" type="`...)
		buf = appendXMLEscaped(buf, spec.sizeType)
	}
	buf = append(buf, `"/><p:notesSz cx="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(notesW), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, pptxSafeNonNegPtToEMU(notesH), 10)
	buf = append(buf, `"/>`...)
	if len(spec.embeddedFontXML) > 0 {
		buf = append(buf, spec.embeddedFontXML...)
	}
	if csXML := pptxBuildCustShowLstXML("p:", spec.customShows, spec.slideRelIDs); len(csXML) > 0 {
		buf = append(buf, csXML...)
	}
	buf = pptxAppendTextStyleXMLWithMedia(buf, "p:defaultTextStyle", spec.defaultTextStyle, pptxDefaultTextStyleXML, spec.addPresMedia)
	var perr error
	buf, perr = pptxAppendModifyVerifierXMLChecked(buf, spec.prot)
	if perr != nil {
		return nil, perr
	}
	secExt := pptxBuildSectionLstExtXML("p:", spec.sections, slideIDs)
	if len(secExt) > 0 || len(spec.extLstXML) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, secExt...)
		buf = append(buf, spec.extLstXML...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:presentation>`...), nil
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

// pptxHasThemeColorOverride 判断主题覆盖模型是否显式设置了任意配色槽或配色方案名
// 入参: c 主题配色方案
// 返回: bool 是否包含配色覆盖
func pptxHasThemeColorOverride(c ThemeColorScheme) bool {
	return c.Name != "" || c.Dark1.A > 0 || c.Light1.A > 0 || c.Dark2.A > 0 || c.Light2.A > 0 ||
		c.Accent1.A > 0 || c.Accent2.A > 0 || c.Accent3.A > 0 || c.Accent4.A > 0 || c.Accent5.A > 0 || c.Accent6.A > 0 ||
		c.Hyperlink.A > 0 || c.FollowedHyperlink.A > 0
}

// pptxHasThemeFontOverride 判断主题覆盖模型是否显式设置了任意字体槽或字体方案名
// 入参: f 主题字体方案
// 返回: bool 是否包含字体覆盖
func pptxHasThemeFontOverride(f ThemeFontScheme) bool {
	return f.Name != "" || f.Major.Latin != "" || f.Major.EastAsia != "" || f.Major.ComplexScript != "" || len(f.Major.Scripts) > 0 ||
		f.Minor.Latin != "" || f.Minor.EastAsia != "" || f.Minor.ComplexScript != "" || len(f.Minor.Scripts) > 0
}

// pptxBuildThemeOverrideXML 将版式或幻灯片级主题覆盖模型按需序列化为标准<a:themeOverride>部件字节（单侧覆盖时不强行写入未覆盖的节以保持继承）
// 入参: theme 主题覆盖模型
// 返回: []byte themeOverrideK.xml字节切片
func pptxBuildThemeOverrideXML(theme *Theme) []byte {
	if theme == nil {
		return nil
	}
	hasColors := pptxHasThemeColorOverride(theme.Colors)
	hasFonts := pptxHasThemeFontOverride(theme.Fonts)
	hasFmt := theme.FormatScheme != nil
	if !hasColors && !hasFonts && !hasFmt {
		return nil
	}
	cp := pptxFillThemeDefaults(theme)
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:themeOverride xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `">`...)
	if hasColors {
		buf = append(buf, buildThemeColorSchemeXML("a", cp.Colors)...)
	}
	if hasFonts {
		buf = append(buf, buildThemeFontSchemeXML("a", cp.Fonts)...)
	}
	if hasFmt && cp.FormatScheme != nil {
		buf = append(buf, buildThemeFmtSchemeXML("a", cp.FormatScheme)...)
	}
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

// pptxAppendHFXML 将SlideHeaderFooter序列化为<p:hf>页眉页脚显隐节点
// 入参: buf 目标XML字节缓冲, hf 页眉页脚显隐配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendHFXML(buf []byte, hf *SlideHeaderFooter) []byte {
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
	return pptxAppendClrMapXMLWithBase(buf, tag, clrMap, nil)
}

// pptxAppendClrMapXMLWithBase 按母版基准色表继承缺省槽位并将颜色映射表序列化为<p:clrMap>或<a:overrideClrMapping>节点
// 入参: buf 目标XML字节缓冲, tag 节点标签名, clrMap 覆盖或目标颜色槽位映射表, baseClrMap 母版基准颜色槽位映射表
// 返回: []byte 追加后的XML字节切片
func pptxAppendClrMapXMLWithBase(buf []byte, tag string, clrMap, baseClrMap map[string]string) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	for _, k := range pptxClrMapAttrOrder {
		v := ""
		if clrMap != nil {
			v = clrMap[k]
		}
		if v == "" && baseClrMap != nil {
			v = baseClrMap[k]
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

// pptxAppendTextLevelStyleXMLWithMedia 将完整大纲层级样式（含百分比段距、固定行距、项目符号尺寸/起始号/图片、制表位、RTL与字符描边/效果）序列化为XML节点
// 入参: buf 目标XML字节缓冲, tag 层级标签名, ls 层级样式配置, addMedia 可选注册图片项目符号回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTextLevelStyleXMLWithMedia(buf []byte, tag string, ls *SlideTextLevelStyle, addMedia func([]byte, string) (string, bool)) []byte {
	if ls == nil {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if pptxIsFinite(ls.IndentLeft) && ls.IndentLeft != 0 {
		buf = append(buf, ` marL="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(ls.IndentLeft), 10)
		buf = append(buf, '"')
	}
	if pptxIsFinite(ls.IndentRight) && ls.IndentRight != 0 {
		buf = append(buf, ` marR="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(ls.IndentRight), 10)
		buf = append(buf, '"')
	}
	if pptxIsFinite(ls.FirstLine) && ls.FirstLine != 0 {
		buf = append(buf, ` indent="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(ls.FirstLine), 10)
		buf = append(buf, '"')
	}
	if al := pptxAlignToDML(ls.Align); al != "" {
		buf = append(buf, ` algn="`...)
		buf = append(buf, al...)
		buf = append(buf, '"')
	}
	if ls.RTL != nil {
		if *ls.RTL {
			buf = append(buf, ` rtl="1"`...)
		} else {
			buf = append(buf, ` rtl="0"`...)
		}
	}
	if ls.FontAlign != "" {
		buf = append(buf, ` fontAlgn="`...)
		buf = appendXMLEscaped(buf, ls.FontAlign)
		buf = append(buf, '"')
	}
	buf = append(buf, `>`...)
	if pptxIsFinite(ls.LineSpacingPt) && ls.LineSpacingPt > 0 {
		buf = append(buf, `<a:lnSpc><a:spcPts val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.LineSpacingPt, 100.0), 10)
		buf = append(buf, `"/></a:lnSpc>`...)
	} else if pptxIsFinite(ls.LineSpacing) && ls.LineSpacing > 0 {
		buf = append(buf, `<a:lnSpc><a:spcPct val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.LineSpacing, 100000.0), 10)
		buf = append(buf, `"/></a:lnSpc>`...)
	}
	if pptxIsFinite(ls.SpaceBeforePct) && ls.SpaceBeforePct > 0 {
		buf = append(buf, `<a:spcBef><a:spcPct val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.SpaceBeforePct, 100000.0), 10)
		buf = append(buf, `"/></a:spcBef>`...)
	} else if pptxIsFinite(ls.SpaceBefore) && ls.SpaceBefore > 0 {
		buf = append(buf, `<a:spcBef><a:spcPts val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.SpaceBefore, 100.0), 10)
		buf = append(buf, `"/></a:spcBef>`...)
	}
	if pptxIsFinite(ls.SpaceAfterPct) && ls.SpaceAfterPct > 0 {
		buf = append(buf, `<a:spcAft><a:spcPct val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.SpaceAfterPct, 100000.0), 10)
		buf = append(buf, `"/></a:spcAft>`...)
	} else if pptxIsFinite(ls.SpaceAfter) && ls.SpaceAfter > 0 {
		buf = append(buf, `<a:spcAft><a:spcPts val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.SpaceAfter, 100.0), 10)
		buf = append(buf, `"/></a:spcAft>`...)
	}
	if ls.BulletColor != nil {
		buf = append(buf, `<a:buClr>`...)
		buf = pptxAppendColorXML(buf, *ls.BulletColor)
		buf = append(buf, `</a:buClr>`...)
	}
	if pptxIsFinite(ls.BulletSizePt) && ls.BulletSizePt > 0 {
		buf = append(buf, `<a:buSzPts val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.BulletSizePt, 100.0), 10)
		buf = append(buf, `"/>`...)
	} else if pptxIsFinite(ls.BulletSizePct) && ls.BulletSizePct > 0 {
		buf = append(buf, `<a:buSzPct val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.BulletSizePct, 100000.0), 10)
		buf = append(buf, `"/>`...)
	}
	if ls.BulletFont != "" {
		buf = append(buf, `<a:buFont typeface="`...)
		buf = appendXMLEscaped(buf, ls.BulletFont)
		buf = append(buf, `"/>`...)
	}
	if ls.BulletNone {
		buf = append(buf, `<a:buNone/>`...)
	} else if len(ls.BulletImage) > 0 && addMedia != nil {
		if rid, ok := addMedia(ls.BulletImage, ls.BulletImageFormat); ok && rid != "" {
			buf = append(buf, `<a:buBlip><a:blip r:embed="`...)
			buf = appendXMLEscaped(buf, rid)
			buf = append(buf, `"/></a:buBlip>`...)
		}
	} else if ls.BulletAutoType != "" {
		buf = append(buf, `<a:buAutoNum type="`...)
		buf = appendXMLEscaped(buf, ls.BulletAutoType)
		buf = append(buf, '"')
		if ls.BulletStartAt > 1 {
			buf = append(buf, ` startAt="`...)
			buf = strconv.AppendInt(buf, int64(ls.BulletStartAt), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	} else if ls.Bullet != "" {
		buf = append(buf, `<a:buChar char="`...)
		buf = appendXMLEscaped(buf, ls.Bullet)
		buf = append(buf, `"/>`...)
	}
	if len(ls.TabStops) > 0 {
		buf = append(buf, `<a:tabLst>`...)
		for _, ts := range ls.TabStops {
			buf = append(buf, `<a:tab pos="`...)
			buf = strconv.AppendInt(buf, pptxSafePtToEMU(ts.Pos), 10)
			if ts.Align != "" {
				buf = append(buf, `" algn="`...)
				buf = appendXMLEscaped(buf, ts.Align)
			}
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</a:tabLst>`...)
	}
	buf = append(buf, `<a:defRPr`...)
	if pptxIsFinite(ls.FontSize) && ls.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.FontSize, 100.0), 10)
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
	if ls.UnderlineStyle != "" {
		buf = append(buf, ` u="`...)
		buf = appendXMLEscaped(buf, ls.UnderlineStyle)
		buf = append(buf, '"')
	} else if ls.Underline != nil {
		if *ls.Underline {
			buf = append(buf, ` u="sng"`...)
		} else {
			buf = append(buf, ` u="none"`...)
		}
	}
	if ls.DoubleStrike != nil && *ls.DoubleStrike {
		buf = append(buf, ` strike="dblStrike"`...)
	} else if ls.Strikeout != nil {
		if *ls.Strikeout {
			buf = append(buf, ` strike="sngStrike"`...)
		} else {
			buf = append(buf, ` strike="noStrike"`...)
		}
	}
	if ls.Cap != "" {
		buf = append(buf, ` cap="`...)
		buf = appendXMLEscaped(buf, ls.Cap)
		buf = append(buf, '"')
	}
	if pptxIsFinite(ls.CharSpacing) && ls.CharSpacing != 0 {
		buf = append(buf, ` spc="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ls.CharSpacing, 100.0), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `>`...)
	if ls.Stroke != nil {
		buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", ls.Stroke, gfxgo.RectXYWH(0, 0, 100, 100), addMedia)
	}
	if ls.SchemeColor != "" {
		buf = append(buf, `<a:solidFill><a:schemeClr val="`...)
		buf = appendXMLEscaped(buf, ls.SchemeColor)
		buf = append(buf, `"/></a:solidFill>`...)
	} else if ls.Color != nil {
		buf = append(buf, `<a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *ls.Color)
		buf = append(buf, `</a:solidFill>`...)
	}
	if ls.Effects != nil {
		buf = pptxAppendEffectsXML(buf, ls.Effects)
	}
	if ls.UnderlineColor != nil {
		buf = append(buf, `<a:uFill><a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *ls.UnderlineColor)
		buf = append(buf, `</a:solidFill></a:uFill>`...)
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

// pptxAppendTextStyleXMLWithMedia 将SlideTextStyle（支持图片项目符号媒体注册）序列化为指定标签的文本样式容器节点
// 入参: buf 目标XML字节缓冲, tag 样式容器标签名, ts 文本样式链配置, fallback 默认回退XML片段, addMedia 可选注册图片项目符号回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTextStyleXMLWithMedia(buf []byte, tag string, ts *SlideTextStyle, fallback string, addMedia func([]byte, string) (string, bool)) []byte {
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
		buf = pptxAppendTextLevelStyleXMLWithMedia(buf, "a:defPPr", ts.Default, addMedia)
	}
	for i, lv := range ts.Levels {
		if lv != nil {
			buf = pptxAppendTextLevelStyleXMLWithMedia(buf, "a:lvl"+strconv.Itoa(i+1)+"pPr", lv, addMedia)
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
	if tr.AdvanceAfterMs > 0 || (tr.HasAdvanceAfter && tr.AdvanceAfterMs == 0) {
		buf = append(buf, ` advTm="`...)
		buf = strconv.AppendInt(buf, int64(tr.AdvanceAfterMs), 10)
		buf = append(buf, '"')
	}
	return buf
}

// pptxAppendTransitionSoundXML 将幻灯片切换音效序列化为<p:sndAc><p:stSnd>或<p:sndAc><p:endSnd/>节点
// 入参: buf 目标XML字节缓冲, tr 幻灯片切换配置, addSound 注册音频返回关系ID回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTransitionSoundXML(buf []byte, tr *SlideTransition, addSound func([]byte, string) (string, bool)) []byte {
	if tr == nil {
		return buf
	}
	if len(tr.SoundData) > 0 && addSound != nil {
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
	if tr.EndSound {
		return append(buf, `<p:sndAc><p:endSnd/></p:sndAc>`...)
	}
	return buf
}

// pptxAppendTransitionXML 将SlideTransition序列化为标准<p:transition>或含p14/p15/p159平滑Morph及切换音效的mc:AlternateContent节点
// 入参: buf 目标XML字节缓冲, tr 幻灯片切换配置, addSound 注册切换音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTransitionXML(buf []byte, tr *SlideTransition, addSound func([]byte, string) (string, bool)) []byte {
	if tr == nil {
		return buf
	}
	if len(tr.RawXML) > 0 && tr.rawSnap != "" && len(tr.SoundData) == 0 && tr.soundRID == "" && len(pptxExtractRelIDsFromXML(tr.RawXML)) == 0 && pptxTransitionSignature(tr) == tr.rawSnap {
		return append(buf, tr.RawXML...)
	}
	sndXML := pptxAppendTransitionSoundXML(nil, tr, addSound)
	typ := strings.TrimSpace(tr.Type)
	if strings.EqualFold(typ, "prstTrans") || strings.EqualFold(typ, "p15:prstTrans") {
		prst := strings.TrimSpace(tr.Preset)
		if prst == "" {
			prst = strings.TrimSpace(tr.Direction)
		}
		if prst == "" {
			prst = "pageCurlDouble"
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
		buf = append(buf, pptxNSMC...)
		buf = append(buf, `"><mc:Choice xmlns:p15="`...)
		buf = append(buf, pptxNSP15...)
		if tr.DurationMs > 0 {
			buf = append(buf, `" xmlns:p14="`...)
			buf = append(buf, pptxNSP14...)
			buf = append(buf, `" Requires="p15 p14"><p:transition`...)
		} else {
			buf = append(buf, `" Requires="p15"><p:transition`...)
		}
		buf = pptxAppendTransitionAttrs(buf, tr, true)
		buf = append(buf, `><p15:prstTrans prst="`...)
		buf = appendXMLEscaped(buf, prst)
		buf = append(buf, `"/>`...)
		buf = append(buf, sndXML...)
		buf = append(buf, `</p:transition></mc:Choice><mc:Fallback><p:transition`...)
		buf = pptxAppendTransitionAttrs(buf, tr, false)
		buf = append(buf, `><p:fade/>`...)
		buf = append(buf, sndXML...)
		return append(buf, `</p:transition></mc:Fallback></mc:AlternateContent>`...)
	}
	if strings.EqualFold(typ, "morph") {
		opt := tr.MorphOption
		if opt == "" {
			opt = "byObject"
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
		buf = append(buf, pptxNSMC...)
		buf = append(buf, `"><mc:Choice xmlns:p159="`...)
		buf = append(buf, pptxNSP159...)
		if tr.DurationMs > 0 {
			buf = append(buf, `" xmlns:p14="`...)
			buf = append(buf, pptxNSP14...)
			buf = append(buf, `" Requires="p159 p14"><p:transition`...)
		} else {
			buf = append(buf, `" Requires="p159"><p:transition`...)
		}
		buf = pptxAppendTransitionAttrs(buf, tr, true)
		buf = append(buf, `><p159:morph option="`...)
		buf = appendXMLEscaped(buf, opt)
		buf = append(buf, `"/>`...)
		buf = append(buf, sndXML...)
		buf = append(buf, `</p:transition></mc:Choice><mc:Fallback><p:transition`...)
		buf = pptxAppendTransitionAttrs(buf, tr, false)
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
		if tr.ThroughBlack != nil {
			if *tr.ThroughBlack {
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
	if typ != "" && !pptxIsValidXMLNCName(typ) {
		typ = ""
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
		buf = append(buf, typ...)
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
			if tr.SplitDirection != "" {
				buf = append(buf, ` dir="`...)
				buf = appendXMLEscaped(buf, tr.SplitDirection)
				buf = append(buf, '"')
			}
		case "zoom":
			zdir := tr.ZoomDirection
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
		if tr.ThroughBlack != nil {
			if *tr.ThroughBlack {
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

// pptxResolveAnimSubtypeAndDir 依据Direction与PresetSubtype解析标准PowerPoint presetSubtype位掩码与方向参数名
// 入参: anim 动画配置, filter 滤镜类型, defDir 默认方向
// 返回: int presetSubtype整数码, string 规范滤镜/方向标识
func pptxResolveAnimSubtypeAndDir(anim SlideAnimation, filter, defDir string) (int, string) {
	sub := anim.PresetSubtype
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
	acc := 0.0
	if pptxIsFinite(anim.Accel) {
		acc = clamp01(anim.Accel)
	}
	dec := 0.0
	if pptxIsFinite(anim.Decel) {
		dec = clamp01(anim.Decel)
	}
	if acc+dec > 1.0 {
		sum := acc + dec
		acc /= sum
		dec /= sum
	}
	accI := pptxSafeClamp01Pct(acc)
	decI := pptxSafeClamp01Pct(dec)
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

// pptxAppendAnimTargetXML 写出动画目标<p:tgtEl><p:spTgt .../></p:tgtEl>并支持图表/SmartArt子目标与文本段落范围
// 入参: buf 目标XML字节缓冲, anim 动画配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendAnimTargetXML(buf []byte, anim SlideAnimation) []byte {
	buf = append(buf, `<p:tgtEl><p:spTgt spid="`...)
	buf = strconv.AppendUint(buf, uint64(anim.TargetShapeID), 10)
	subType := strings.ToLower(strings.TrimSpace(anim.SubTargetType))
	switch subType {
	case "olechartel":
		bld := strings.TrimSpace(anim.SubTargetBuild)
		if bld == "" {
			bld = "allAtOnce"
		}
		buf = append(buf, `"><p:oleChartEl type="`...)
		buf = appendXMLEscaped(buf, bld)
		buf = append(buf, '"')
		if anim.SubTargetLevel > 0 {
			buf = append(buf, ` lvl="`...)
			buf = strconv.AppendInt(buf, int64(anim.SubTargetLevel), 10)
			buf = append(buf, '"')
		}
		return append(buf, `/></p:spTgt></p:tgtEl>`...)
	case "dgm":
		buf = append(buf, `"><p:graphicEl><a:dgm`...)
		if anim.SubTargetID != "" {
			buf = append(buf, ` id="`...)
			buf = appendXMLEscaped(buf, anim.SubTargetID)
			buf = append(buf, '"')
		}
		if anim.SubTargetBuild != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, anim.SubTargetBuild)
			buf = append(buf, '"')
		}
		return append(buf, `/></p:graphicEl></p:spTgt></p:tgtEl>`...)
	case "graphicel", "chart":
		bld := strings.TrimSpace(anim.SubTargetBuild)
		if bld == "" {
			bld = "allPts"
		}
		buf = append(buf, `"><p:graphicEl><a:chart`...)
		if anim.SubTargetSeriesIndex != nil {
			buf = append(buf, ` seriesIdx="`...)
			buf = strconv.AppendInt(buf, int64(*anim.SubTargetSeriesIndex), 10)
			buf = append(buf, '"')
		}
		if anim.SubTargetCategoryIndex != nil {
			buf = append(buf, ` categoryIdx="`...)
			buf = strconv.AppendInt(buf, int64(*anim.SubTargetCategoryIndex), 10)
			buf = append(buf, '"')
		} else if anim.SubTargetSeriesIndex == nil && anim.SubTargetLevel != 0 {
			buf = append(buf, ` categoryIdx="`...)
			buf = strconv.AppendInt(buf, int64(anim.SubTargetLevel), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, ` bldStep="`...)
		buf = appendXMLEscaped(buf, bld)
		return append(buf, `"/></p:graphicEl></p:spTgt></p:tgtEl>`...)
	case "bg":
		return append(buf, `"><p:bg/></p:spTgt></p:tgtEl>`...)
	}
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

// pptxFindXMLTagAttrValueRange 在单个XML起始或自闭合标签字节内查找指定属性值的精确起止偏移（兼容单双引号与空白）
// 入参: tag 单个XML标签完整字节切片, attrName 目标属性名
// 返回: int 值起始偏移, int 值结束偏移, bool 是否命中该属性
func pptxFindXMLTagAttrValueRange(tag []byte, attrName string) (int, int, bool) {
	n := len(tag)
	i := 0
	if i < n && tag[i] == '<' {
		i++
	}
	for i < n && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
		i++
	}
	for i < n {
		for i < n && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
			i++
		}
		if i >= n || tag[i] == '/' || tag[i] == '>' {
			break
		}
		nameStart := i
		for i < n && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '=' && tag[i] != '/' && tag[i] != '>' {
			i++
		}
		nameEnd := i
		for i < n && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
			i++
		}
		if i >= n || tag[i] != '=' {
			continue
		}
		i++
		for i < n && (tag[i] == ' ' || tag[i] == '\t' || tag[i] == '\r' || tag[i] == '\n') {
			i++
		}
		if i >= n {
			break
		}
		if tag[i] == '"' || tag[i] == '\'' {
			quote := tag[i]
			valStart := i + 1
			i++
			for i < n && tag[i] != quote {
				i++
			}
			if i >= n {
				break
			}
			valEnd := i
			i++
			if string(tag[nameStart:nameEnd]) == attrName {
				return valStart, valEnd, true
			}
			continue
		}
		for i < n && tag[i] != ' ' && tag[i] != '\t' && tag[i] != '\r' && tag[i] != '\n' && tag[i] != '/' && tag[i] != '>' {
			i++
		}
	}
	return 0, 0, false
}

// pptxScanTimingParCTnIDs 为保留的原始<p:par>XML片段内的全部<p:cTn id="...">预分配唯一新ID并记录到共享映射表
// 入参: raw 原始<p:par>XML字节, nextID 唯一时间节点ID计数器指针, sharedMap 跨节点共享旧ID到新ID映射表
func pptxScanTimingParCTnIDs(raw []byte, nextID *int, sharedMap map[string]string) {
	if len(raw) == 0 || nextID == nil || sharedMap == nil {
		return
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("cTn") {
			continue
		}
		vs, ve, ok := pptxFindXMLTagAttrValueRange(raw[sc.tagStart:sc.pos], "id")
		if !ok {
			continue
		}
		oldID := string(raw[sc.tagStart+vs : sc.tagStart+ve])
		if oldID != "" {
			if _, exists := sharedMap[oldID]; !exists {
				sharedMap[oldID] = strconv.Itoa(*nextID)
				*nextID++
			}
		}
	}
}

// pptxReindexTimingParIDsWithMap 结合可选跨节点共享ID映射表重编<p:cTn id="...">并同步重映射所有<p:tn val="...">引用
// 入参: raw 原始<p:par>XML字节, nextID 唯一时间节点ID计数器指针, sharedMap 可选跨节点旧ID到新ID映射表
// 返回: []byte 重编ID与引用后的XML字节
func pptxReindexTimingParIDsWithMap(raw []byte, nextID *int, sharedMap map[string]string) []byte {
	if len(raw) == 0 || nextID == nil {
		return raw
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	type attrRep struct {
		start int
		end   int
		val   string
	}
	var reps []attrRep
	idMap := make(map[string]string, len(sharedMap)+8)
	for k, v := range sharedMap {
		idMap[k] = v
	}
	usedShared := make(map[string]bool)
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("cTn") {
			continue
		}
		vs, ve, ok := pptxFindXMLTagAttrValueRange(raw[sc.tagStart:sc.pos], "id")
		if !ok {
			continue
		}
		absStart := sc.tagStart + vs
		absEnd := sc.tagStart + ve
		oldID := string(raw[absStart:absEnd])
		var newID string
		if oldID != "" && sharedMap != nil {
			if mapped, exists := sharedMap[oldID]; exists && !usedShared[oldID] {
				newID = mapped
				usedShared[oldID] = true
			}
		}
		if newID == "" {
			newID = strconv.Itoa(*nextID)
			*nextID++
			if oldID != "" {
				idMap[oldID] = newID
			}
		}
		reps = append(reps, attrRep{start: absStart, end: absEnd, val: newID})
	}
	if len(reps) == 0 && len(idMap) == 0 {
		return raw
	}
	if len(idMap) > 0 {
		sc2 := acquireXMLScanner(raw)
		defer releaseXMLScanner(sc2)
		for sc2.next() {
			if (sc2.kind != xmlStart && sc2.kind != xmlSelfClose) || !sc2.isLocal("tn") {
				continue
			}
			vs, ve, ok := pptxFindXMLTagAttrValueRange(raw[sc2.tagStart:sc2.pos], "val")
			if !ok {
				continue
			}
			absStart := sc2.tagStart + vs
			absEnd := sc2.tagStart + ve
			oldRef := string(raw[absStart:absEnd])
			if newID, exists := idMap[oldRef]; exists {
				reps = append(reps, attrRep{start: absStart, end: absEnd, val: newID})
			}
		}
	}
	if len(reps) == 0 {
		return raw
	}
	sort.Slice(reps, func(i, j int) bool {
		return reps[i].start < reps[j].start
	})
	out := make([]byte, 0, len(raw)+32)
	cursor := 0
	for _, r := range reps {
		if r.start < cursor || r.end > len(raw) {
			continue
		}
		out = append(out, raw[cursor:r.start]...)
		out = append(out, r.val...)
		cursor = r.end
	}
	return append(out, raw[cursor:]...)
}

// pptxTimingParIsInnerEffect 判断捕获的原始<p:par>XML是否属于内层效果节点（需由外层与中层<p:par>包裹）
// 入参: raw 原始<p:par>XML字节
// 返回: bool 是否为内层效果<p:par>
func pptxTimingParIsInnerEffect(raw []byte) bool {
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("cTn") {
			if sc.attrValue("presetClass") != "" || sc.attrValue("presetID") != "" {
				return true
			}
			nt := sc.attrValue("nodeType")
			return nt == "clickEffect" || nt == "withEffect" || nt == "afterEffect"
		}
	}
	return false
}

// pptxAppendTimeCondXML 将单个结构化时间触发或终止条件序列化为<p:cond>节点（支持onMediaBookmark与p14:bmkTgt）
// 入参: buf 目标XML字节缓冲, c 时间条件结构体
// 返回: []byte 追加后的XML字节切片
func pptxAppendTimeCondXML(buf []byte, c SlideTimeCond) []byte {
	buf = append(buf, `<p:cond`...)
	if c.Event != "" {
		buf = append(buf, ` evt="`...)
		buf = appendXMLEscaped(buf, c.Event)
		buf = append(buf, '"')
	}
	if c.DelayIndefinite {
		buf = append(buf, ` delay="indefinite"`...)
	} else if c.DelayMs > 0 || c.Event == "" {
		buf = append(buf, ` delay="`...)
		buf = strconv.AppendInt(buf, int64(max(c.DelayMs, 0)), 10)
		buf = append(buf, '"')
	} else {
		buf = append(buf, ` delay="0"`...)
	}
	hasTarget := c.MediaBookmark != "" || c.TargetShapeID > 0 || c.TargetTimeNodeID > 0 || c.TargetSlide
	if !hasTarget {
		return append(buf, `/>`...)
	}
	buf = append(buf, `>`...)
	if c.TargetTimeNodeID > 0 {
		buf = append(buf, `<p:tn val="`...)
		buf = strconv.AppendInt(buf, int64(c.TargetTimeNodeID), 10)
		buf = append(buf, `"/>`...)
	} else if c.MediaBookmark != "" {
		buf = append(buf, `<p:tgtEl><p14:bmkTgt name="`...)
		buf = appendXMLEscaped(buf, c.MediaBookmark)
		buf = append(buf, `"/></p:tgtEl>`...)
	} else if c.TargetShapeID > 0 {
		buf = append(buf, `<p:tgtEl><p:spTgt spid="`...)
		buf = strconv.AppendUint(buf, uint64(c.TargetShapeID), 10)
		buf = append(buf, `"/></p:tgtEl>`...)
	} else if c.TargetSlide {
		buf = append(buf, `<p:tgtEl><p:sldTgt/></p:tgtEl>`...)
	}
	return append(buf, `</p:cond>`...)
}

// pptxAppendBuildEntryXML 将单条SlideBuildEntry序列化为<p:bldP>/<p:bldDgm>/<p:bldOleChart>/<p:bldGraphic>节点
// 入参: buf 目标XML字节缓冲, entry 构建配置项
// 返回: []byte 追加后的XML字节切片
func pptxAppendBuildEntryXML(buf []byte, entry SlideBuildEntry) []byte {
	if entry.ShapeID == 0 {
		return buf
	}
	switch strings.ToLower(strings.TrimSpace(entry.Kind)) {
	case "blddgm", "dgm":
		bld := entry.Build
		if bld == "" {
			bld = "whole"
		}
		buf = append(buf, `<p:bldDgm spid="`...)
		buf = strconv.AppendUint(buf, uint64(entry.ShapeID), 10)
		buf = append(buf, `" grpId="`...)
		buf = strconv.AppendUint(buf, uint64(entry.GroupID), 10)
		buf = append(buf, `" bld="`...)
		buf = appendXMLEscaped(buf, bld)
		return append(buf, `"/>`...)
	case "bldolechart", "olechart":
		bld := entry.Build
		if bld == "" {
			bld = "allAtOnce"
		}
		buf = append(buf, `<p:bldOleChart spid="`...)
		buf = strconv.AppendUint(buf, uint64(entry.ShapeID), 10)
		buf = append(buf, `" grpId="`...)
		buf = strconv.AppendUint(buf, uint64(entry.GroupID), 10)
		buf = append(buf, `" bld="`...)
		buf = appendXMLEscaped(buf, bld)
		buf = append(buf, '"')
		if entry.AnimateBackground != nil {
			if *entry.AnimateBackground {
				buf = append(buf, ` animBg="1"`...)
			} else {
				buf = append(buf, ` animBg="0"`...)
			}
		}
		return append(buf, `/>`...)
	case "bldgraphic", "graphic":
		buf = append(buf, `<p:bldGraphic spid="`...)
		buf = strconv.AppendUint(buf, uint64(entry.ShapeID), 10)
		buf = append(buf, `" grpId="`...)
		buf = strconv.AppendUint(buf, uint64(entry.GroupID), 10)
		buf = append(buf, '"')
		if entry.AnimateBackground != nil {
			if *entry.AnimateBackground {
				buf = append(buf, ` animBg="1"`...)
			} else {
				buf = append(buf, ` animBg="0"`...)
			}
		}
		buf = append(buf, `>`...)
		if entry.SubBuild != "" && !strings.EqualFold(entry.SubBuild, "asOne") {
			buf = append(buf, `<p:bldSub><a:bldChart bld="`...)
			buf = appendXMLEscaped(buf, entry.SubBuild)
			buf = append(buf, `"/></p:bldSub>`...)
		} else {
			buf = append(buf, `<p:bldAsOne/>`...)
		}
		return append(buf, `</p:bldGraphic>`...)
	default:
		buildAttr := "p"
		switch strings.ToLower(strings.TrimSpace(entry.Build)) {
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
		buf = strconv.AppendUint(buf, uint64(entry.ShapeID), 10)
		buf = append(buf, `" grpId="`...)
		buf = strconv.AppendUint(buf, uint64(entry.GroupID), 10)
		buf = append(buf, `" build="`...)
		buf = appendXMLEscaped(buf, buildAttr)
		buf = append(buf, '"')
		if entry.BuildLevel > 0 {
			buf = append(buf, ` bldLvl="`...)
			buf = strconv.AppendInt(buf, int64(entry.BuildLevel), 10)
			buf = append(buf, '"')
		}
		if entry.AnimateBackground != nil {
			if *entry.AnimateBackground {
				buf = append(buf, ` animBg="1"`...)
			} else {
				buf = append(buf, ` animBg="0"`...)
			}
		} else {
			buf = append(buf, ` animBg="1"`...)
		}
		if entry.Reverse {
			buf = append(buf, ` rev="1"`...)
		}
		if entry.HasAutoAdvance {
			buf = append(buf, ` advAuto="`...)
			buf = strconv.AppendInt(buf, int64(max(entry.AutoAdvanceMs, 0)), 10)
			buf = append(buf, '"')
		}
		return append(buf, `/>`...)
	}
}

// pptxAppendStructuredAnimInnerParXML 将单个结构化SlideAnimation序列化为内层效果<p:par>或<p:excl>节点供并发与顺序时间组复用
// 入参: buf 目标XML字节缓冲, anim 结构化动画配置, nextID 唯一时间节点ID计数器指针, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendStructuredAnimInnerParXML(buf []byte, anim SlideAnimation, nextID *int, addSound func([]byte, string) (string, bool)) []byte {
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
	clrSpc := strings.TrimSpace(anim.ColorSpace)
	clrDir := strings.TrimSpace(anim.ColorDirection)
	hasColorAnim := anim.TargetColor != nil || anim.TargetSchemeColor != "" || anim.FromColor != nil || anim.FromSchemeColor != "" || anim.ByColor != nil || clrSpc != "" || clrDir != ""
	presetID := anim.PresetID
	if presetID <= 0 {
		switch pClass {
		case "emph":
			if anim.ByX != 0 || anim.ByY != 0 {
				presetID = 6
			} else if anim.Angle != 0 {
				presetID = 8
			} else if hasColorAnim {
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
			} else if hasColorAnim {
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
	switch strings.ToLower(strings.TrimSpace(anim.Trigger)) {
	case "withprev", "witheffect":
		nodeType = "withEffect"
	case "afterprev", "aftereffect":
		nodeType = "afterEffect"
	}
	dur := anim.DurationMs
	if dur <= 0 {
		dur = 500
	}
	delay := anim.DelayMs
	if delay < 0 {
		delay = 0
	}
	effID := *nextID
	*nextID++
	containerTag := "p:par"
	if anim.Exclusive {
		containerTag = "p:excl"
	}
	buf = append(buf, '<')
	buf = append(buf, containerTag...)
	buf = append(buf, `><p:cTn id="`...)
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
	if len(anim.EndConds) > 0 {
		buf = append(buf, `<p:endCondLst>`...)
		for _, ec := range anim.EndConds {
			buf = pptxAppendTimeCondXML(buf, ec)
		}
		buf = append(buf, `</p:endCondLst>`...)
	}
	blLower := strings.ToLower(strings.TrimSpace(anim.BuildLevel))
	if blLower == "byword" || blLower == "word" || blLower == "byletter" || blLower == "letter" {
		itType := "wd"
		if blLower == "byletter" || blLower == "letter" {
			itType = "lt"
		}
		pct := anim.IterateDelayPct
		if !pptxIsFinite(pct) || pct <= 0 {
			pct = 10.0
		}
		buf = append(buf, `<p:iterate type="`...)
		buf = append(buf, itType...)
		buf = append(buf, `"><p:tmPct val="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(pct, 1000.0), 10)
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
	appendAnimColorVal := func(tag string, clr *gfxgo.Color, scheme string) {
		if clr == nil && scheme == "" {
			return
		}
		buf = append(buf, '<')
		buf = append(buf, tag...)
		buf = append(buf, '>')
		if scheme != "" {
			buf = append(buf, `<a:schemeClr val="`...)
			buf = appendXMLEscaped(buf, scheme)
			buf = append(buf, `"/>`...)
		} else if clr != nil {
			buf = pptxAppendColorXML(buf, *clr)
		}
		buf = append(buf, `</`...)
		buf = append(buf, tag...)
		buf = append(buf, '>')
	}
	if pClass == "entr" {
		appendVisibilitySet("visible", 0)
	}
	topTrack := SlideAnimationTrack{
		AttrName:  anim.AttrName,
		CalcMode:  anim.CalcMode,
		ValueType: anim.ValueType,
		Keyframes: anim.Keyframes,
	}
	var effTracks []SlideAnimationTrack
	if len(anim.Tracks) > 0 {
		effTracks = append([]SlideAnimationTrack(nil), anim.Tracks...)
		if anim.origTracksSig != "" && pptxAnimTracksSignature(anim.Tracks) == anim.origTracksSig && pptxAnimTrackSignature(topTrack) != anim.origTopTrackSig {
			if len(topTrack.Keyframes) == 0 && len(effTracks) == 1 {
				effTracks = nil
			} else {
				effTracks[0] = topTrack
			}
		}
	} else if len(anim.Keyframes) > 0 {
		effTracks = []SlideAnimationTrack{topTrack}
	}
	hasExplicitPath := pClass == "path" || strings.TrimSpace(anim.PathData) != ""
	dirChanged := anim.origDirKey != "" && pptxAnimDirectionKey(anim) != anim.origDirKey
	tracksChanged := anim.origTracksSig == "" || pptxAnimTracksSignature(effTracks) != anim.origTracksSig
	preferPresetDir := dirChanged && !tracksChanged && (spec.kind == "fly" || spec.kind == "filter" || spec.kind == "wheel")
	if anim.CommandType != "" || anim.Command != "" {
		cmdID := *nextID
		*nextID++
		ct := anim.CommandType
		if ct == "" {
			ct = "call"
		}
		buf = append(buf, `<p:cmd type="`...)
		buf = appendXMLEscaped(buf, ct)
		if anim.Command != "" {
			buf = append(buf, `" cmd="`...)
			buf = appendXMLEscaped(buf, anim.Command)
		}
		buf = append(buf, `"><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(cmdID), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `</p:cBhvr></p:cmd>`...)
	} else if hasExplicitPath {
		behID := *nextID
		*nextID++
		pathStr := anim.PathData
		if pathStr == "" {
			pathStr = spec.defaultPath
		}
		if pathStr == "" {
			pathStr = "M 0 0 L 0.25 0 E"
		}
		origin := anim.MotionOrigin
		if origin == "" {
			origin = "layout"
		}
		editMode := anim.MotionPathEditMode
		if editMode == "" {
			editMode = "relative"
		}
		buf = append(buf, `<p:animMotion origin="`...)
		buf = appendXMLEscaped(buf, origin)
		buf = append(buf, `" path="`...)
		buf = appendXMLEscaped(buf, pathStr)
		buf = append(buf, `" pathEditMode="`...)
		buf = appendXMLEscaped(buf, editMode)
		buf = append(buf, '"')
		if pptxIsFinite(anim.MotionRelAngle) && math.Abs(anim.MotionRelAngle) > 1e-6 {
			buf = append(buf, ` rAng="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.MotionRelAngle, 60000.0), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(behID), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `</p:cBhvr></p:animMotion>`...)
	} else if len(effTracks) > 0 && !preferPresetDir {
		for _, tr := range effTracks {
			if len(tr.Keyframes) == 0 && tr.AttrName == "" {
				continue
			}
			aid := *nextID
			*nextID++
			cm := tr.CalcMode
			if cm == "" {
				cm = "lin"
			}
			vt := tr.ValueType
			if vt == "" {
				vt = "num"
			}
			attr := tr.AttrName
			if attr == "" {
				attr = "style.opacity"
			}
			buf = append(buf, `<p:anim calcmode="`...)
			buf = appendXMLEscaped(buf, cm)
			buf = append(buf, `" valueType="`...)
			buf = appendXMLEscaped(buf, vt)
			buf = append(buf, `"><p:cBhvr additive="base"><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(aid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `<p:attrNameLst><p:attrName>`...)
			buf = appendXMLEscaped(buf, attr)
			buf = append(buf, `</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>`...)
			for _, kf := range tr.Keyframes {
				tm := kf.Time
				if tm == "" {
					tm = "0"
				}
				buf = append(buf, `<p:tav tm="`...)
				buf = appendXMLEscaped(buf, tm)
				buf = append(buf, '"')
				if kf.Formula != "" {
					buf = append(buf, ` fmla="`...)
					buf = appendXMLEscaped(buf, kf.Formula)
					buf = append(buf, '"')
				}
				buf = append(buf, `><p:val>`...)
				switch strings.ToLower(strings.TrimSpace(kf.ValueType)) {
				case "flt":
					buf = append(buf, `<p:fltVal val="`...)
					buf = appendXMLEscaped(buf, kf.Value)
					buf = append(buf, `"/>`...)
				case "int":
					buf = append(buf, `<p:intVal val="`...)
					buf = appendXMLEscaped(buf, kf.Value)
					buf = append(buf, `"/>`...)
				case "bool":
					buf = append(buf, `<p:boolVal val="`...)
					buf = appendXMLEscaped(buf, kf.Value)
					buf = append(buf, `"/>`...)
				case "clr":
					if kf.SchemeColor != "" {
						buf = append(buf, `<p:clrVal><a:schemeClr val="`...)
						buf = appendXMLEscaped(buf, kf.SchemeColor)
						buf = append(buf, `"/></p:clrVal>`...)
					} else {
						hexVal := strings.TrimPrefix(strings.TrimSpace(kf.Value), "#")
						if hexVal == "" {
							hexVal = "000000"
						}
						buf = append(buf, `<p:clrVal><a:srgbClr val="`...)
						buf = appendXMLEscaped(buf, hexVal)
						buf = append(buf, `"/></p:clrVal>`...)
					}
				default:
					buf = append(buf, `<p:strVal val="`...)
					buf = appendXMLEscaped(buf, kf.Value)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</p:val></p:tav>`...)
			}
			buf = append(buf, `</p:tavLst></p:anim>`...)
		}
	} else if anim.Filter != "" && !preferPresetDir && spec.kind != "color" && !hasColorAnim {
		behID := *nextID
		*nextID++
		trDir := anim.Transition
		if trDir == "" {
			trDir = "in"
			if pClass == "exit" {
				trDir = "out"
			}
		}
		buf = append(buf, `<p:animEffect transition="`...)
		buf = appendXMLEscaped(buf, trDir)
		buf = append(buf, `" filter="`...)
		buf = appendXMLEscaped(buf, anim.Filter)
		buf = append(buf, `"><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(behID), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `</p:cBhvr></p:animEffect>`...)
	} else if spec.kind == "color" || hasColorAnim {
		cid := *nextID
		*nextID++
		attr := anim.AttrName
		if attr == "" {
			attr = spec.attr
		}
		if attr == "" {
			attr = "fillcolor"
		}
		effClrSpc := clrSpc
		if effClrSpc == "" {
			effClrSpc = "rgb"
		}
		buf = append(buf, `<p:animClr clrSpc="`...)
		buf = appendXMLEscaped(buf, effClrSpc)
		buf = append(buf, '"')
		if clrDir != "" {
			buf = append(buf, ` dir="`...)
			buf = appendXMLEscaped(buf, clrDir)
			buf = append(buf, '"')
		}
		buf = append(buf, `><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(cid), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `<p:attrNameLst><p:attrName>`...)
		buf = appendXMLEscaped(buf, attr)
		buf = append(buf, `</p:attrName></p:attrNameLst></p:cBhvr>`...)
		if anim.ByColor != nil {
			if strings.EqualFold(effClrSpc, "hsl") {
				buf = append(buf, `<p:by><p:hsl h="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[0], 60000.0), 10)
				buf = append(buf, `" s="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[1], 100000.0), 10)
				buf = append(buf, `" l="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[2], 100000.0), 10)
				buf = append(buf, `"/></p:by>`...)
			} else {
				buf = append(buf, `<p:by><p:rgb r="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[0], 100000.0), 10)
				buf = append(buf, `" g="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[1], 100000.0), 10)
				buf = append(buf, `" b="`...)
				buf = strconv.AppendInt(buf, pptxSafeScaledInt64(anim.ByColor[2], 100000.0), 10)
				buf = append(buf, `"/></p:by>`...)
			}
		}
		appendAnimColorVal("p:from", anim.FromColor, anim.FromSchemeColor)
		if anim.TargetColor != nil || anim.TargetSchemeColor != "" {
			appendAnimColorVal("p:to", anim.TargetColor, anim.TargetSchemeColor)
		} else if anim.ByColor == nil {
			defClr := rgb8Color(0xED, 0x7D, 0x31)
			appendAnimColorVal("p:to", &defClr, "")
		}
		buf = append(buf, `</p:animClr>`...)
	} else {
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
			if !pptxIsFinite(bx) {
				bx = 0
			}
			if !pptxIsFinite(by) {
				by = 0
			}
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
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(bx, 100000.0), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(by, 100000.0), 10)
			buf = append(buf, `"/></p:animScale>`...)
		case "rot":
			rid := *nextID
			*nextID++
			ang := anim.Angle
			if !pptxIsFinite(ang) || ang == 0 {
				ang = 360.0
			}
			buf = append(buf, `<p:animRot by="`...)
			buf = strconv.AppendInt(buf, pptxSafeScaledInt64(ang, 60000.0), 10)
			buf = append(buf, `"><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(rid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr></p:animRot>`...)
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
		buf = append(buf, `<p:set><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(dimID), 10)
		buf = append(buf, `" dur="1" fill="hold"><p:stCondLst><p:cond delay="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `"/></p:stCondLst></p:cTn>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `<p:attrNameLst><p:attrName>fillcolor</p:attrName></p:attrNameLst></p:cBhvr><p:to>`...)
		if anim.DimSchemeColor != "" {
			appendAnimColorVal("p:clrVal", nil, anim.DimSchemeColor)
		} else {
			dc := rgb8Color(0xA6, 0xA6, 0xA6)
			if anim.DimColor != nil {
				dc = *anim.DimColor
			}
			appendAnimColorVal("p:clrVal", &dc, "")
		}
		buf = append(buf, `</p:to></p:set>`...)
	}
	if len(anim.SoundData) > 0 && addSound != nil {
		sndFmt := strings.TrimPrefix(path.Ext(anim.SoundName), ".")
		if sndRID, ok := addSound(anim.SoundData, sndFmt); ok {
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
	buf = append(buf, `</p:childTnLst></p:cTn></`...)
	buf = append(buf, containerTag...)
	return append(buf, '>')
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

// pptxAppendMediaNodeXML 将单个音视频媒体节点序列化为<p:audio>或<p:video>及其<p:cMediaNode>（含全屏与自定义结束条件）
// 入参: buf 目标XML字节缓冲, it 媒体时间轴配置, nextID 唯一时间节点ID计数器指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendMediaNodeXML(buf []byte, it pptxWriteMediaTiming, nextID *int) []byte {
	tag := "p:video"
	if it.kind == "audio" {
		tag = "p:audio"
	}
	mediaID := *nextID
	*nextID++
	vol := int64(80000)
	if it.hasVolume {
		vol = pptxSafeClamp01Pct(it.volume)
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if tag == "p:audio" && it.isNarration {
		buf = append(buf, ` isNarration="1"`...)
	}
	if tag == "p:video" && it.fullScreen {
		buf = append(buf, ` fullScrn="1"`...)
	}
	buf = append(buf, `><p:cMediaNode vol="`...)
	buf = strconv.AppendInt(buf, vol, 10)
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
	if len(it.endConds) > 0 {
		buf = append(buf, `<p:endCondLst>`...)
		for _, ec := range it.endConds {
			buf = pptxAppendTimeCondXML(buf, ec)
		}
		buf = append(buf, `</p:endCondLst>`...)
	} else if !it.playAcrossSlides {
		buf = append(buf, `<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>`...)
	}
	buf = append(buf, `</p:cTn><p:tgtEl><p:spTgt spid="`...)
	buf = strconv.AppendUint(buf, uint64(it.shapeID), 10)
	buf = append(buf, `"/></p:tgtEl></p:cMediaNode></`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAppendTimingXMLWithRaw 合并序列化结构化对象动画、构建列表与未修改动画的原始<p:par>XML以实现部分修改无损保留
// 入参: buf 目标XML字节缓冲, anims 结构化对象动画列表, buildList 显式构建配置列表, items 媒体时间轴播放配置列表, timingRels 源时间轴关系列表, timingParts 源时间轴自包含部件映射, srcPart 源幻灯片路径, addRawRel 注册关系回调, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTimingXMLWithRaw(buf []byte, anims []SlideAnimation, buildList []SlideBuildEntry, items []pptxWriteMediaTiming, timingRels []opcRel, timingParts map[string]OPCPart, srcPart string, addRawRel func(string, opcRel, map[string]OPCPart) string, addSound func([]byte, string) (string, bool)) []byte {
	if len(anims) == 0 && len(buildList) == 0 && len(items) == 0 {
		return buf
	}
	var mainAnims []SlideAnimation
	var trigOrder []uint32
	trigGroups := make(map[uint32][]SlideAnimation)
	var bmkOrder []string
	bmkGroups := make(map[string][]SlideAnimation)
	for _, a := range anims {
		if a.TriggerBookmark != "" || strings.EqualFold(strings.TrimSpace(a.TriggerEvent), "onMediaBookmark") {
			bmk := a.TriggerBookmark
			if bmk == "" {
				bmk = "bookmark"
			}
			if _, ok := bmkGroups[bmk]; !ok {
				bmkOrder = append(bmkOrder, bmk)
			}
			bmkGroups[bmk] = append(bmkGroups[bmk], a)
		} else if a.TriggerShapeID > 0 {
			if _, ok := trigGroups[a.TriggerShapeID]; !ok {
				trigOrder = append(trigOrder, a.TriggerShapeID)
			}
			trigGroups[a.TriggerShapeID] = append(trigGroups[a.TriggerShapeID], a)
		} else {
			mainAnims = append(mainAnims, a)
		}
	}
	type preparedAnim struct {
		anim        SlideAnimation
		rawRemapped []byte
		rawIsInner  bool
		hasRaw      bool
	}
	prepareList := func(list []SlideAnimation) []preparedAnim {
		res := make([]preparedAnim, len(list))
		for i, a := range list {
			item := preparedAnim{anim: a}
			if len(a.rawParXML) > 0 && a.origSnap != "" && pptxSingleAnimationSignature(a) == a.origSnap {
				if remapped, ok := pptxRemapTimingRawXMLChecked(a.rawParXML, timingRels, timingParts, srcPart, addRawRel); ok {
					item.rawRemapped = remapped
					item.rawIsInner = pptxTimingParIsInnerEffect(remapped)
					item.hasRaw = true
				}
			}
			res[i] = item
		}
		return res
	}
	mainPrep := prepareList(mainAnims)
	trigPreps := make(map[uint32][]preparedAnim, len(trigOrder))
	for _, tid := range trigOrder {
		trigPreps[tid] = prepareList(trigGroups[tid])
	}
	bmkPreps := make(map[string][]preparedAnim, len(bmkOrder))
	for _, bmk := range bmkOrder {
		bmkPreps[bmk] = prepareList(bmkGroups[bmk])
	}
	sharedRawIDMap := make(map[string]string)
	nextID := 2
	seqID := nextID
	nextID++
	prescanNext := 1000000 + len(anims)*64
	for _, it := range mainPrep {
		if it.hasRaw {
			pptxScanTimingParCTnIDs(it.rawRemapped, &prescanNext, sharedRawIDMap)
		}
	}
	for _, tid := range trigOrder {
		for _, it := range trigPreps[tid] {
			if it.hasRaw {
				pptxScanTimingParCTnIDs(it.rawRemapped, &prescanNext, sharedRawIDMap)
			}
		}
	}
	for _, bmk := range bmkOrder {
		for _, it := range bmkPreps[bmk] {
			if it.hasRaw {
				pptxScanTimingParCTnIDs(it.rawRemapped, &prescanNext, sharedRawIDMap)
			}
		}
	}
	appendGroupedAnims := func(dst []byte, items []preparedAnim, idPtr *int) []byte {
		outerOpen := false
		midOpen := false
		closeMid := func() {
			if midOpen {
				dst = append(dst, `</p:childTnLst></p:cTn></p:par>`...)
				midOpen = false
			}
		}
		closeOuter := func() {
			closeMid()
			if outerOpen {
				dst = append(dst, `</p:childTnLst></p:cTn></p:par>`...)
				outerOpen = false
			}
		}
		openOuter := func(delay string) {
			oid := *idPtr
			*idPtr++
			dst = append(dst, `<p:par><p:cTn id="`...)
			dst = strconv.AppendInt(dst, int64(oid), 10)
			dst = append(dst, `" fill="hold"><p:stCondLst><p:cond delay="`...)
			dst = append(dst, delay...)
			dst = append(dst, `"/></p:stCondLst><p:childTnLst>`...)
			outerOpen = true
		}
		openMid := func() {
			mid := *idPtr
			*idPtr++
			dst = append(dst, `<p:par><p:cTn id="`...)
			dst = strconv.AppendInt(dst, int64(mid), 10)
			dst = append(dst, `" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`...)
			midOpen = true
		}
		for _, it := range items {
			if it.hasRaw && !it.rawIsInner {
				closeOuter()
				dst = append(dst, pptxReindexTimingParIDsWithMap(it.rawRemapped, idPtr, sharedRawIDMap)...)
				continue
			}
			if !it.hasRaw && it.anim.TargetShapeID == 0 {
				continue
			}
			trig := strings.ToLower(strings.TrimSpace(it.anim.Trigger))
			switch trig {
			case "withprev", "witheffect":
				if !outerOpen {
					openOuter("0")
				}
				if !midOpen {
					openMid()
				}
			case "afterprev", "aftereffect":
				if !outerOpen {
					openOuter("0")
				}
				closeMid()
				openMid()
			default:
				closeOuter()
				openOuter("indefinite")
				openMid()
			}
			if it.hasRaw {
				dst = append(dst, pptxReindexTimingParIDsWithMap(it.rawRemapped, idPtr, sharedRawIDMap)...)
			} else {
				dst = pptxAppendStructuredAnimInnerParXML(dst, it.anim, idPtr, addSound)
			}
		}
		closeOuter()
		return dst
	}
	buf = append(buf, `<p:timing xmlns:p14="`...)
	buf = append(buf, pptxNSP14...)
	buf = append(buf, `"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>`...)
	buf = append(buf, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(seqID), 10)
	buf = append(buf, `" dur="indefinite" nodeType="mainSeq"`...)
	if len(mainPrep) > 0 || len(items) > 0 {
		buf = append(buf, `><p:childTnLst>`...)
		buf = appendGroupedAnims(buf, mainPrep, &nextID)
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
		buf = appendGroupedAnims(buf, trigPreps[trigID], &nextID)
		buf = append(buf, `</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="`...)
		buf = strconv.AppendUint(buf, uint64(trigID), 10)
		buf = append(buf, `"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`...)
	}
	for _, bmk := range bmkOrder {
		bSeqID := nextID
		nextID++
		buf = append(buf, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(bSeqID), 10)
		buf = append(buf, `" restart="whenNotActive" fill="hold" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onMediaBookmark" delay="0"><p:tgtEl><p14:bmkTgt name="`...)
		buf = appendXMLEscaped(buf, bmk)
		buf = append(buf, `"/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst>`...)
		buf = appendGroupedAnims(buf, bmkPreps[bmk], &nextID)
		buf = append(buf, `</p:childTnLst></p:cTn></p:seq>`...)
	}
	if nextID < prescanNext {
		nextID = prescanNext
	}
	for _, it := range items {
		buf = pptxAppendMediaNodeXML(buf, it, &nextID)
	}
	buf = append(buf, `</p:childTnLst></p:cTn></p:par></p:tnLst>`...)
	allBuilds := make([]SlideBuildEntry, 0, len(buildList)+len(anims))
	seenBld := make(map[string]bool)
	for _, be := range buildList {
		if be.ShapeID == 0 {
			continue
		}
		k := strings.ToLower(be.Kind) + ":" + strconv.FormatUint(uint64(be.ShapeID), 10) + ":" + strconv.FormatUint(uint64(be.GroupID), 10)
		if seenBld[k] {
			continue
		}
		seenBld[k] = true
		allBuilds = append(allBuilds, be)
	}
	for _, a := range anims {
		if a.TargetShapeID == 0 {
			continue
		}
		hasBld := strings.TrimSpace(a.BuildLevel) != "" || a.BuildParagraphLevel > 0 || a.ReverseOrder || a.HasAutoAdvance || a.AnimateBackground != nil
		if !hasBld {
			continue
		}
		kind := "bldP"
		subBuild := ""
		switch strings.ToLower(strings.TrimSpace(a.SubTargetType)) {
		case "dgm":
			kind = "bldDgm"
		case "olechartel":
			kind = "bldOleChart"
		case "graphicel", "chart":
			kind = "bldGraphic"
			subBuild = a.SubTargetBuild
		}
		k := strings.ToLower(kind) + ":" + strconv.FormatUint(uint64(a.TargetShapeID), 10) + ":" + strconv.FormatUint(uint64(a.BuildGroupID), 10)
		if seenBld[k] {
			continue
		}
		seenBld[k] = true
		bldStr := a.BuildLevel
		if bldStr == "" {
			bldStr = a.SubTargetBuild
		}
		allBuilds = append(allBuilds, SlideBuildEntry{
			Kind:              kind,
			ShapeID:           a.TargetShapeID,
			GroupID:           a.BuildGroupID,
			Build:             bldStr,
			BuildLevel:        a.BuildParagraphLevel,
			AnimateBackground: a.AnimateBackground,
			Reverse:           a.ReverseOrder,
			AutoAdvanceMs:     a.AutoAdvanceMs,
			HasAutoAdvance:    a.HasAutoAdvance,
			SubBuild:          subBuild,
		})
	}
	if len(allBuilds) > 0 {
		buf = append(buf, `<p:bldLst>`...)
		for _, entry := range allBuilds {
			buf = pptxAppendBuildEntryXML(buf, entry)
		}
		buf = append(buf, `</p:bldLst>`...)
	}
	return append(buf, `</p:timing>`...)
}

// pptxRemapTimingRawXMLChecked 重映射原始<p:timing>XML片段内引用的音效或外部关系ID，若存在无法解析的悬空关系则返回false
// 入参: raw 原始<p:timing>XML字节, rels 关联的原始关系列表, parts 关联的自包含部件映射, srcPart 源幻灯片部件路径, addRawRel 注册关系回调
// 返回: []byte 关系重映射后的<p:timing>XML字节, bool 全部关系ID是否均已成功解析
func pptxRemapTimingRawXMLChecked(raw []byte, rels []opcRel, parts map[string]OPCPart, srcPart string, addRawRel func(string, opcRel, map[string]OPCPart) string) ([]byte, bool) {
	if len(raw) == 0 {
		return raw, true
	}
	referenced := pptxExtractRelIDsFromXML(raw)
	if len(referenced) == 0 {
		return raw, true
	}
	if len(rels) == 0 || addRawRel == nil {
		return nil, false
	}
	byID := make(map[string]opcRel, len(rels))
	for _, r := range rels {
		if r.ID != "" {
			byID[r.ID] = r
		}
	}
	ridMap := make(map[string]string, len(referenced))
	for _, oldID := range referenced {
		r, exists := byID[oldID]
		if !exists {
			return nil, false
		}
		newID := addRawRel(srcPart, r, parts)
		if newID == "" {
			return nil, false
		}
		ridMap[oldID] = newID
	}
	return pptxRewriteRawGraphicXML(raw, 0, ridMap), true
}

// pptxInjectMediaIntoTimingRawXML 在保留原始<p:timing>对象动画的基础上同步新增、修改与删除的音视频媒体节点
// 入参: raw 原始<p:timing>XML字节, items 当前幻灯片全部音视频时间轴配置
// 返回: []byte 同步后的<p:timing>XML字节（全为空时返回nil）, bool 是否成功同步
func pptxInjectMediaIntoTimingRawXML(raw []byte, items []pptxWriteMediaTiming) ([]byte, bool) {
	if len(raw) == 0 {
		return raw, true
	}
	raw = bytes.TrimPrefix(raw, []byte{0xEF, 0xBB, 0xBF})
	type rawSpan struct {
		start int
		end   int
	}
	type rawMediaNode struct {
		start            int
		end              int
		depth            int
		stCondDepth      int
		kind             string
		spid             uint32
		autoPlay         bool
		loop             bool
		hasVolume        bool
		volume           float64
		playAcrossSlides bool
		hideDuringShow   bool
		fullScreen       bool
		isNarration      bool
		endCondCount     int
	}
	type rawMainPar struct {
		start       int
		end         int
		depth       int
		isMediaCall bool
		spids       map[uint32]bool
	}
	maxID := 2
	var mediaNodes []rawMediaNode
	var mediaStack []rawMediaNode
	var mainPars []rawMainPar
	var curPar *rawMainPar
	depth := 0
	mainSeqDepth := -1
	mainSeqChildDepth := -1
	hasInteractiveSeq := false
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "cTn" {
				if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(id) > maxID {
					maxID = int(id)
				}
				nt := sc.attrValue("nodeType")
				if nt == "mainSeq" && mainSeqDepth < 0 && sc.kind == xmlStart {
					mainSeqDepth = depth + 1
				} else if nt == "interactiveSeq" {
					hasInteractiveSeq = true
				}
			}
			if loc == "childTnLst" && sc.kind == xmlStart && mainSeqDepth > 0 && depth == mainSeqDepth && mainSeqChildDepth < 0 {
				mainSeqChildDepth = depth + 1
			}
			if loc == "par" && sc.kind == xmlStart && mainSeqChildDepth > 0 && depth == mainSeqChildDepth && curPar == nil {
				mainPars = append(mainPars, rawMainPar{
					start: sc.tagStart,
					depth: depth + 1,
					spids: make(map[uint32]bool),
				})
				curPar = &mainPars[len(mainPars)-1]
			}
			if curPar != nil {
				if loc == "cTn" && strings.EqualFold(sc.attrValue("presetClass"), "mediacall") {
					curPar.isMediaCall = true
				} else if loc == "cmd" {
					cmdStr := strings.ToLower(strings.TrimSpace(sc.attrValue("cmd")))
					if strings.HasPrefix(cmdStr, "play") || strings.HasPrefix(cmdStr, "pause") || strings.HasPrefix(cmdStr, "stop") || strings.HasPrefix(cmdStr, "togglepause") {
						curPar.isMediaCall = true
					}
				} else if loc == "spTgt" {
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						curPar.spids[spid] = true
					}
				}
			}
			if loc == "audio" || loc == "video" {
				if sc.kind == xmlStart {
					mediaStack = append(mediaStack, rawMediaNode{
						start:       sc.tagStart,
						depth:       depth + 1,
						kind:        loc,
						fullScreen:  loc == "video" && parseXMLBoolAttr(sc.attrValue("fullScrn")),
						isNarration: loc == "audio" && parseXMLBoolAttr(sc.attrValue("isNarration")),
					})
				}
			} else if len(mediaStack) > 0 {
				top := &mediaStack[len(mediaStack)-1]
				switch loc {
				case "cMediaNode":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "vol")); ok {
						top.hasVolume = true
						top.volume = clamp01(v / 100000.0)
					}
					if sws, ok := sc.attrString("showWhenStopped"); ok && !parseXMLBoolAttr(sws) {
						top.hideDuringShow = true
					}
					if ns, ok := parseIntBytes(attrOrEmpty(sc, "numSld")); ok && ns > 1 {
						top.playAcrossSlides = true
					}
				case "stCondLst":
					if sc.kind == xmlStart && top.stCondDepth == 0 {
						top.stCondDepth = depth + 1
					}
				case "cTn":
					if rc := sc.attrValue("repeatCount"); strings.EqualFold(rc, "indefinite") {
						top.loop = true
					}
					if nt := sc.attrValue("nodeType"); nt == "withEffect" || nt == "afterEffect" {
						top.autoPlay = true
					}
				case "cond":
					if top.stCondDepth > 0 && sc.attrValue("evt") == "" && sc.attrValue("delay") == "0" {
						top.autoPlay = true
					}
				case "spTgt":
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						top.spid = spid
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if len(mediaStack) > 0 {
				top := &mediaStack[len(mediaStack)-1]
				if top.stCondDepth > 0 && depth == top.stCondDepth {
					top.stCondDepth = 0
				}
				if top.depth == depth && (sc.isLocal("audio") || sc.isLocal("video")) {
					top.end = sc.pos
					if top.spid > 0 {
						mediaNodes = append(mediaNodes, *top)
					}
					mediaStack = mediaStack[:len(mediaStack)-1]
				}
			}
			if curPar != nil && depth == curPar.depth && sc.isLocal("par") {
				curPar.end = sc.pos
				curPar = nil
			}
			if depth == mainSeqChildDepth && sc.isLocal("childTnLst") {
				mainSeqChildDepth = -1
			}
			if depth == mainSeqDepth && sc.isLocal("cTn") {
				mainSeqDepth = -1
			}
			depth--
		}
	}
	rawBySpid := make(map[uint32]rawMediaNode, len(mediaNodes))
	for _, mn := range mediaNodes {
		rawBySpid[mn.spid] = mn
	}
	curBySpid := make(map[uint32]pptxWriteMediaTiming, len(items))
	for _, it := range items {
		curBySpid[it.shapeID] = it
	}
	effVol := func(hasVol bool, vol float64) float64 {
		if hasVol {
			return clamp01(vol)
		}
		return 0.8
	}
	removeSpids := make(map[uint32]bool)
	for spid := range rawBySpid {
		if _, ok := curBySpid[spid]; !ok {
			removeSpids[spid] = true
		}
	}
	var toAdd []pptxWriteMediaTiming
	for _, it := range items {
		rm, exists := rawBySpid[it.shapeID]
		if !exists {
			toAdd = append(toAdd, it)
			continue
		}
		same := rm.kind == it.kind &&
			rm.autoPlay == it.autoPlay &&
			rm.loop == it.loop &&
			rm.playAcrossSlides == it.playAcrossSlides &&
			rm.hideDuringShow == it.hideDuringShow &&
			rm.fullScreen == it.fullScreen &&
			rm.isNarration == it.isNarration &&
			len(it.endConds) == 0 &&
			math.Abs(effVol(rm.hasVolume, rm.volume)-effVol(it.hasVolume, it.volume)) <= 1e-4
		if !same {
			removeSpids[it.shapeID] = true
			toAdd = append(toAdd, it)
		}
	}
	if len(removeSpids) == 0 && len(toAdd) == 0 {
		return raw, true
	}
	baseRaw := raw
	keptMainPars := 0
	keptMediaNodes := 0
	if len(removeSpids) > 0 {
		var delSpans []rawSpan
		for _, mn := range mediaNodes {
			if removeSpids[mn.spid] && mn.end > mn.start {
				delSpans = append(delSpans, rawSpan{start: mn.start, end: mn.end})
			} else {
				keptMediaNodes++
			}
		}
		for _, mp := range mainPars {
			shouldDrop := false
			if mp.isMediaCall && len(mp.spids) > 0 && mp.end > mp.start {
				allRemoved := true
				for spid := range mp.spids {
					if !removeSpids[spid] {
						allRemoved = false
						break
					}
				}
				shouldDrop = allRemoved
			}
			if shouldDrop {
				delSpans = append(delSpans, rawSpan{start: mp.start, end: mp.end})
			} else {
				keptMainPars++
			}
		}
		if len(delSpans) > 0 {
			sort.Slice(delSpans, func(i, j int) bool {
				if delSpans[i].start != delSpans[j].start {
					return delSpans[i].start < delSpans[j].start
				}
				return delSpans[i].end < delSpans[j].end
			})
			cleaned := make([]byte, 0, len(raw))
			cursor := 0
			for _, sp := range delSpans {
				if sp.start < cursor {
					if sp.end > cursor {
						cursor = sp.end
					}
					continue
				}
				cleaned = append(cleaned, raw[cursor:sp.start]...)
				cursor = sp.end
			}
			cleaned = append(cleaned, raw[cursor:]...)
			type emptyLstFrame struct {
				start    int
				hasChild bool
			}
			var emptyFrames []emptyLstFrame
			var emptySpans []rawSpan
			scEmpty := acquireXMLScanner(cleaned)
			defer releaseXMLScanner(scEmpty)
			for scEmpty.next() {
				switch scEmpty.kind {
				case xmlStart:
					if len(emptyFrames) > 0 {
						emptyFrames[len(emptyFrames)-1].hasChild = true
					}
					if scEmpty.isLocal("childTnLst") {
						emptyFrames = append(emptyFrames, emptyLstFrame{start: scEmpty.tagStart})
					}
				case xmlSelfClose:
					if scEmpty.isLocal("childTnLst") {
						emptySpans = append(emptySpans, rawSpan{start: scEmpty.tagStart, end: scEmpty.pos})
					} else if len(emptyFrames) > 0 {
						emptyFrames[len(emptyFrames)-1].hasChild = true
					}
				case xmlEnd:
					if scEmpty.isLocal("childTnLst") && len(emptyFrames) > 0 {
						top := emptyFrames[len(emptyFrames)-1]
						emptyFrames = emptyFrames[:len(emptyFrames)-1]
						if !top.hasChild {
							emptySpans = append(emptySpans, rawSpan{start: top.start, end: scEmpty.pos})
						}
					}
				}
			}
			if len(emptySpans) > 0 {
				sort.Slice(emptySpans, func(i, j int) bool {
					if emptySpans[i].start != emptySpans[j].start {
						return emptySpans[i].start < emptySpans[j].start
					}
					return emptySpans[i].end < emptySpans[j].end
				})
				pruned := make([]byte, 0, len(cleaned))
				pCur := 0
				for _, sp := range emptySpans {
					if sp.start < pCur {
						if sp.end > pCur {
							pCur = sp.end
						}
						continue
					}
					pruned = append(pruned, cleaned[pCur:sp.start]...)
					pCur = sp.end
				}
				pruned = append(pruned, cleaned[pCur:]...)
				cleaned = pruned
			}
			baseRaw = cleaned
		}
	} else {
		keptMainPars = len(mainPars)
		keptMediaNodes = len(mediaNodes)
	}
	if len(toAdd) == 0 {
		if keptMainPars == 0 && keptMediaNodes == 0 && !hasInteractiveSeq {
			return nil, true
		}
		return baseRaw, true
	}
	mainSeqClose := -1
	mainSeqSelfStart := -1
	mainSeqSelfEnd := -1
	mainSeqSelfTag := ""
	mainSeqOpenTag := ""
	mainSeqCTnClose := -1
	mainSeqSubTnStart := -1
	mainSeqFound := false
	tmRootClose := -1
	sc2 := acquireXMLScanner(baseRaw)
	defer releaseXMLScanner(sc2)
	depth2 := 0
	tmRootDepth := -1
	mainSeqDepth2 := -1
	for sc2.next() {
		switch sc2.kind {
		case xmlStart:
			depth2++
			if sc2.isLocal("cTn") {
				nt := sc2.attrValue("nodeType")
				if nt == "tmRoot" && tmRootDepth < 0 {
					tmRootDepth = depth2
				} else if nt == "mainSeq" && !mainSeqFound {
					mainSeqFound = true
					mainSeqDepth2 = depth2
					mainSeqOpenTag = string(sc2.rawName)
				}
			} else if mainSeqDepth2 > 0 && depth2 == mainSeqDepth2+1 && sc2.isLocal("subTnLst") && mainSeqSubTnStart < 0 {
				mainSeqSubTnStart = sc2.tagStart
			}
		case xmlSelfClose:
			if sc2.isLocal("cTn") && !mainSeqFound && sc2.attrValue("nodeType") == "mainSeq" {
				mainSeqFound = true
				mainSeqSelfStart = sc2.tagStart
				mainSeqSelfEnd = sc2.pos
				mainSeqSelfTag = string(sc2.rawName)
			} else if mainSeqDepth2 > 0 && depth2 == mainSeqDepth2 && sc2.isLocal("subTnLst") && mainSeqSubTnStart < 0 {
				mainSeqSubTnStart = sc2.tagStart
			}
		case xmlEnd:
			if sc2.isLocal("childTnLst") {
				if mainSeqDepth2 > 0 && depth2 == mainSeqDepth2+1 && mainSeqClose < 0 {
					mainSeqClose = sc2.tagStart
				} else if tmRootDepth > 0 && depth2 == tmRootDepth+1 {
					tmRootClose = sc2.tagStart
				}
			}
			if depth2 == mainSeqDepth2 {
				mainSeqCTnClose = sc2.tagStart
				mainSeqDepth2 = -1
			}
			if depth2 == tmRootDepth {
				tmRootDepth = -1
			}
			depth2--
		}
	}
	if tmRootClose < 0 {
		return nil, false
	}
	nextID := maxID + 1
	var seqAdd []byte
	for _, it := range toAdd {
		seqAdd = pptxAppendMediaPlaySeqParXML(seqAdd, it, &nextID)
	}
	var mediaAdd []byte
	for _, it := range toAdd {
		mediaAdd = pptxAppendMediaNodeXML(mediaAdd, it, &nextID)
	}
	tagPrefix := func(rawTag string) string {
		if idx := strings.IndexByte(rawTag, ':'); idx >= 0 {
			return rawTag[:idx+1]
		}
		return ""
	}
	mainPatchStart := -1
	mainPatchEnd := -1
	var mainPatchRepl []byte
	if mainSeqClose >= 0 && mainSeqClose < tmRootClose {
		mainPatchStart = mainSeqClose
		mainPatchEnd = mainSeqClose
		mainPatchRepl = seqAdd
	} else if mainSeqSelfStart >= 0 && mainSeqSelfEnd <= tmRootClose {
		slashPos := mainSeqSelfEnd - 1
		for slashPos > mainSeqSelfStart && baseRaw[slashPos] != '/' {
			slashPos--
		}
		if slashPos > mainSeqSelfStart {
			pfx := tagPrefix(mainSeqSelfTag)
			mainPatchStart = slashPos
			mainPatchEnd = mainSeqSelfEnd
			mainPatchRepl = make([]byte, 0, len(seqAdd)+len(pfx)*2+len(mainSeqSelfTag)+32)
			mainPatchRepl = append(mainPatchRepl, '>', '<')
			mainPatchRepl = append(mainPatchRepl, pfx...)
			mainPatchRepl = append(mainPatchRepl, "childTnLst>"...)
			mainPatchRepl = append(mainPatchRepl, seqAdd...)
			mainPatchRepl = append(mainPatchRepl, "</"...)
			mainPatchRepl = append(mainPatchRepl, pfx...)
			mainPatchRepl = append(mainPatchRepl, "childTnLst></"...)
			mainPatchRepl = append(mainPatchRepl, mainSeqSelfTag...)
			mainPatchRepl = append(mainPatchRepl, '>')
		}
	} else if mainSeqCTnClose >= 0 && mainSeqCTnClose < tmRootClose {
		insPos := mainSeqCTnClose
		if mainSeqSubTnStart >= 0 && mainSeqSubTnStart < mainSeqCTnClose {
			insPos = mainSeqSubTnStart
		}
		pfx := tagPrefix(mainSeqOpenTag)
		mainPatchStart = insPos
		mainPatchEnd = insPos
		mainPatchRepl = make([]byte, 0, len(seqAdd)+len(pfx)*2+28)
		mainPatchRepl = append(mainPatchRepl, '<')
		mainPatchRepl = append(mainPatchRepl, pfx...)
		mainPatchRepl = append(mainPatchRepl, "childTnLst>"...)
		mainPatchRepl = append(mainPatchRepl, seqAdd...)
		mainPatchRepl = append(mainPatchRepl, "</"...)
		mainPatchRepl = append(mainPatchRepl, pfx...)
		mainPatchRepl = append(mainPatchRepl, "childTnLst>"...)
	}
	out := make([]byte, 0, len(baseRaw)+len(mainPatchRepl)+len(mediaAdd))
	if mainPatchStart >= 0 && mainPatchEnd <= tmRootClose {
		out = append(out, baseRaw[:mainPatchStart]...)
		out = append(out, mainPatchRepl...)
		out = append(out, baseRaw[mainPatchEnd:tmRootClose]...)
		out = append(out, mediaAdd...)
		out = append(out, baseRaw[tmRootClose:]...)
		return out, true
	}
	out = append(out, baseRaw[:tmRootClose]...)
	out = append(out, mediaAdd...)
	out = append(out, baseRaw[tmRootClose:]...)
	return out, true
}

// pptxBuildMergedTimingXML 合并输出对象动画、保留原始TimingRawXML与音视频媒体播放节点
// 入参: buf 目标XML字节缓冲, slide 幻灯片模型, mediaTimings 音视频媒体播放列表, addRawRel 注册动画关系回调, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxBuildMergedTimingXML(buf []byte, slide Slide, mediaTimings []pptxWriteMediaTiming, addRawRel func(string, opcRel, map[string]OPCPart) string, addSound func([]byte, string) (string, bool)) []byte {
	animSig := pptxAnimationsSignature(slide.Animations)
	animsModified := ((len(slide.Animations) > 0 || len(slide.BuildList) > 0) && len(slide.TimingRawXML) == 0) || animSig != slide.origAnimSnap
	if animsModified {
		return pptxAppendTimingXMLWithRaw(buf, slide.Animations, slide.BuildList, mediaTimings, slide.timingRels, slide.timingParts, slide.srcPartPath, addRawRel, addSound)
	}
	if len(slide.TimingRawXML) > 0 {
		if remapped, rok := pptxRemapTimingRawXMLChecked(slide.TimingRawXML, slide.timingRels, slide.timingParts, slide.srcPartPath, addRawRel); rok {
			if merged, ok := pptxInjectMediaIntoTimingRawXML(remapped, mediaTimings); ok {
				if len(merged) == 0 {
					return buf
				}
				return append(buf, merged...)
			}
		}
		return pptxAppendTimingXMLWithRaw(buf, slide.Animations, slide.BuildList, mediaTimings, slide.timingRels, slide.timingParts, slide.srcPartPath, addRawRel, addSound)
	}
	if len(slide.Animations) > 0 || len(slide.BuildList) > 0 || len(mediaTimings) > 0 {
		return pptxAppendTimingXMLWithRaw(buf, slide.Animations, slide.BuildList, mediaTimings, slide.timingRels, slide.timingParts, slide.srcPartPath, addRawRel, addSound)
	}
	return buf
}

// pptxMediaExtAndCT 依据显式格式（支持MIME与扩展名规范化）或音视频字节魔数返回合法文件扩展名与MIME内容类型
// 入参: kind 媒体类别(audio或video), format 显式声明格式或MIME类型, data 媒体原始字节
// 返回: string 合法纯净文件扩展名, string MIME内容类型
func pptxMediaExtAndCT(kind, format string, data []byte) (string, string) {
	raw := strings.ToLower(strings.TrimSpace(format))
	if semi := strings.IndexByte(raw, ';'); semi >= 0 {
		raw = strings.TrimSpace(raw[:semi])
	}
	f := ""
	explicitMIME := ""
	switch raw {
	case "audio/mpeg", "audio/mp3":
		f = "mp3"
	case "audio/wav", "audio/x-wav", "audio/wave", "audio/vnd.wave":
		f = "wav"
	case "audio/mp4", "audio/x-m4a", "audio/m4a":
		f = "m4a"
	case "audio/aac", "audio/x-aac":
		f = "aac"
	case "audio/ogg", "application/ogg":
		f = "ogg"
	case "audio/flac", "audio/x-flac":
		f = "flac"
	case "audio/x-ms-wma", "audio/wma":
		f = "wma"
	case "audio/webm":
		return "webm", "audio/webm"
	case "video/mp4":
		f = "mp4"
	case "video/webm":
		f = "webm"
	case "video/quicktime":
		f = "mov"
	case "video/x-msvideo", "video/avi":
		f = "avi"
	case "video/x-ms-wmv", "video/wmv":
		f = "wmv"
	case "video/x-matroska":
		f = "mkv"
	case "video/mpeg":
		f = "mpg"
	case "video/ogg":
		return "ogv", "video/ogg"
	default:
		if strings.HasPrefix(raw, "audio/") || strings.HasPrefix(raw, "video/") {
			explicitMIME = raw
			sub := raw[6:]
			sub = strings.TrimPrefix(sub, "x-")
			var clean strings.Builder
			for i := 0; i < len(sub); i++ {
				ch := sub[i]
				if (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') {
					clean.WriteByte(ch)
				}
			}
			f = clean.String()
		} else {
			cand := strings.TrimPrefix(raw, ".")
			if !strings.ContainsAny(cand, `/\`) && !strings.Contains(cand, "..") {
				var clean strings.Builder
				for i := 0; i < len(cand); i++ {
					ch := cand[i]
					if (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') {
						clean.WriteByte(ch)
					}
				}
				f = clean.String()
			}
		}
	}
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
		if strings.EqualFold(kind, "audio") {
			return "webm", "audio/webm"
		}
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
		if explicitMIME != "" {
			return f, explicitMIME
		}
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

// pptxBuildLegacyCommentAuthorsXML 构造ppt/commentAuthors.xml传统批注作者表XML并输出准确的lastIdx
// 入参: authors 传统批注作者元数据列表
// 返回: []byte commentAuthors.xml字节切片
func pptxBuildLegacyCommentAuthorsXML(authors []pptxCommentAuthorEntry) []byte {
	buf := make([]byte, 0, 256+len(authors)*96)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmAuthorLst xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `">`...)
	for i, a := range authors {
		clrIdx := i % 8
		if a.hasClrIdx {
			clrIdx = a.clrIdx
		}
		buf = append(buf, `<p:cmAuthor id="`...)
		buf = strconv.AppendInt(buf, int64(a.numID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, a.name)
		buf = append(buf, `" initials="`...)
		buf = appendXMLEscaped(buf, a.initials)
		buf = append(buf, `" lastIdx="`...)
		buf = strconv.AppendUint(buf, uint64(a.lastIdx), 10)
		buf = append(buf, `" clrIdx="`...)
		buf = strconv.AppendInt(buf, int64(clrIdx), 10)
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

// pptxParseLegacyCommentIdx 校验传统批注idx是否为合法无符号非负整数
// 入参: raw 原始批注ID字符串
// 返回: uint32 解析出的非负整数, bool 是否合法
func pptxParseLegacyCommentIdx(raw string) (uint32, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return 0, false
	}
	for i := 0; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return 0, false
		}
	}
	v, err := strconv.ParseUint(s, 10, 32)
	if err != nil {
		return 0, false
	}
	return uint32(v), true
}

// pptxBuildLegacyCommentsXML 构造单页ppt/comments/commentK.xml传统批注XML并校验idx与同步维护作者lastIdx
// 入参: ctx PPTX写出状态, comments 传统批注列表
// 返回: []byte 传统批注XML字节切片
func pptxBuildLegacyCommentsXML(ctx *pptxWriteContext, comments []SlideComment) []byte {
	buf := make([]byte, 0, 256+len(comments)*160)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmLst xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `">`...)
	for _, c := range comments {
		aid := ctx.pptxRegisterLegacyAuthor(c.Author, c.Initials)
		dt := pptxNormalizeCommentDateTime(c.Date)
		idxVal := ctx.pptxAllocLegacyCommentIdx(aid, c.ID)
		buf = append(buf, `<p:cm authorId="`...)
		buf = strconv.AppendInt(buf, int64(aid), 10)
		buf = append(buf, `" dt="`...)
		buf = appendXMLEscaped(buf, dt)
		buf = append(buf, `" idx="`...)
		buf = strconv.AppendUint(buf, uint64(idxVal), 10)
		buf = append(buf, `"><p:pos x="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(c.Position.X, 8.0), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(c.Position.Y, 8.0), 10)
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
		uid := a.userID
		if uid == "" {
			uid = a.name
		}
		pid := a.providerID
		if pid == "" {
			pid = "None"
		}
		buf = append(buf, `<p188:author id="`...)
		buf = appendXMLEscaped(buf, a.id)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, a.name)
		buf = append(buf, `" initials="`...)
		buf = appendXMLEscaped(buf, a.initials)
		buf = append(buf, `" userId="`...)
		buf = appendXMLEscaped(buf, uid)
		buf = append(buf, `" providerId="`...)
		buf = appendXMLEscaped(buf, pid)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</p188:authorLst>`...)
}

// pptxAppendCommentRunPrXML 序列化现代批注单Run的<a:rPr>字符样式节点
// 入参: buf 目标XML字节缓冲, r 文本Run模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendCommentRunPrXML(buf []byte, r SlideRun) []byte {
	buf = append(buf, `<a:rPr`...)
	if pptxIsFinite(r.FontSize) && r.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(r.FontSize, 100.0), 10)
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
	mentionByToken := make(map[string]SlideCommentMention, len(c.Mentions))
	mentionByName := make(map[string]SlideCommentMention, len(c.Mentions))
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

// pptxPatchRawCommentAnchorSldID 更新原始现代批注锚点XML中的sldId与cId以保障幻灯片重排后锚点有效
// 入参: raw 原始pc:*MkLst字节, sldID 目标真实sldId, cID 目标CreationID字符串
// 返回: []byte 更新后的锚点XML字节
func pptxPatchRawCommentAnchorSldID(raw []byte, sldID int64, cID string) []byte {
	out := bytes.Clone(raw)
	if idx := bytes.Index(out, []byte(`sldId="`)); idx >= 0 {
		valStart := idx + 7
		if valEnd := bytes.IndexByte(out[valStart:], '"'); valEnd >= 0 {
			var next []byte
			next = append(next, out[:valStart]...)
			next = strconv.AppendInt(next, sldID, 10)
			next = append(next, out[valStart+valEnd:]...)
			out = next
		}
	}
	if cID != "" {
		if idx := bytes.Index(out, []byte(`cId="`)); idx >= 0 {
			valStart := idx + 5
			if valEnd := bytes.IndexByte(out[valStart:], '"'); valEnd >= 0 {
				var next []byte
				next = append(next, out[:valStart]...)
				next = appendXMLEscaped(next, cID)
				next = append(next, out[valStart+valEnd:]...)
				out = next
			}
		}
	}
	return out
}

// pptxResolveSlideCreationID 计算单张幻灯片与其现代批注共享的合法uint32格式creationId确保两者严格一致
// 入参: slide 幻灯片模型, slideNum 1基幻灯片序号, modernCmts 本页现代批注列表
// 返回: string 统一的uint32 creationId字符串
func pptxResolveSlideCreationID(slide Slide, slideNum int, modernCmts []SlideComment) string {
	for _, c := range modernCmts {
		if cid := strings.TrimSpace(c.CreationID); cid != "" {
			if _, err := strconv.ParseUint(cid, 10, 32); err == nil {
				return cid
			}
		}
	}
	if cid := strings.TrimSpace(slide.creationID); cid != "" {
		if _, err := strconv.ParseUint(cid, 10, 32); err == nil {
			return cid
		}
	}
	return strconv.FormatUint(uint64(387212800+max(slideNum, 1)), 10)
}

// pptxBuildModernCommentsXML 构造符合MS-PPTX规范的单页Office 365现代线程批注(p188:cmLst)XML并完整保留作者元数据、统一CreationID、全局唯一GUID、顶层ParentID、回复Status与锚点命名空间
// 入参: ctx PPTX写出状态, slideNum 1基幻灯片序号, realSlideID 真实分配的p:sldId/@id（<=0时回退256+slideNum-1）, slideCreationID 与slide.xml共享的creationId, comments 现代线程批注列表
// 返回: []byte 现代批注XML字节切片
func pptxBuildModernCommentsXML(ctx *pptxWriteContext, slideNum int, realSlideID int64, slideCreationID string, comments []SlideComment) []byte {
	buf := make([]byte, 0, 512+len(comments)*256)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:cmLst xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p188="`...)
	buf = append(buf, pptxNSP188...)
	buf = append(buf, `" xmlns:pc="`...)
	buf = append(buf, pptxNSPC...)
	buf = append(buf, '"')
	extraAnchorNS := make(map[string]bool)
	for _, c := range comments {
		if len(c.rawAnchorXML) > 0 {
			pptxScanUndeclaredNSPrefixes(c.rawAnchorXML, extraAnchorNS)
		}
	}
	delete(extraAnchorNS, "p188")
	delete(extraAnchorNS, "pc")
	if len(extraAnchorNS) > 0 {
		buf = pptxAppendKnownNSPrefixesXML(buf, extraAnchorNS, nil)
	}
	buf = append(buf, '>')
	sldID := realSlideID
	if sldID < pptxMinSlideID {
		sldID = int64(pptxMinSlideID + max(slideNum-1, 0))
	}
	cIDStr := strings.TrimSpace(slideCreationID)
	if cIDStr == "" {
		cIDStr = strconv.FormatUint(uint64(387212800+max(slideNum, 1)), 10)
	}
	idRemap := make(map[string]string, len(comments))
	assignedIDs := make([]string, len(comments))
	for i, c := range comments {
		cid := ctx.pptxAllocUniqueModernCommentID(c.ID, false)
		assignedIDs[i] = cid
		if orig := strings.TrimSpace(c.ID); orig != "" {
			idRemap[strings.ToUpper(orig)] = cid
		}
	}
	for i, c := range comments {
		aid := ctx.pptxRegisterModernAuthorWithMeta(c.Author, c.Initials, c.AuthorID, c.UserID, c.ProviderID)
		cid := assignedIDs[i]
		dt := pptxNormalizeCommentDateTime(c.Date)
		status := c.Status
		if status == "" {
			status = "active"
		}
		parentID := strings.TrimSpace(c.ParentID)
		if parentID != "" {
			if mapped, ok := idRemap[strings.ToUpper(parentID)]; ok {
				parentID = mapped
			}
		}
		buf = append(buf, `<p188:cm id="`...)
		buf = appendXMLEscaped(buf, cid)
		buf = append(buf, `" authorId="`...)
		buf = appendXMLEscaped(buf, aid)
		buf = append(buf, `" created="`...)
		buf = appendXMLEscaped(buf, dt)
		buf = append(buf, `" status="`...)
		buf = appendXMLEscaped(buf, status)
		if parentID != "" {
			buf = append(buf, `" parentCmId="`...)
			buf = appendXMLEscaped(buf, parentID)
		}
		buf = append(buf, `">`...)
		if len(c.rawAnchorXML) > 0 && (c.origAnchorSnap == "" || pptxCommentAnchorSignature(c) == c.origAnchorSnap) {
			buf = append(buf, pptxPatchRawCommentAnchorSldID(c.rawAnchorXML, sldID, cIDStr)...)
		} else if c.HasTableAnchor {
			buf = append(buf, `<pc:tcMkLst xmlns:pc="`...)
			buf = append(buf, pptxNSPC...)
			buf = append(buf, `"><pc:docMk/><pc:sldMk cId="`...)
			buf = appendXMLEscaped(buf, cIDStr)
			buf = append(buf, `" sldId="`...)
			buf = strconv.AppendInt(buf, sldID, 10)
			buf = append(buf, `"/>`...)
			if c.AnchorShapeID >= 2 {
				buf = append(buf, `<pc:spMk id="`...)
				buf = strconv.AppendUint(buf, uint64(c.AnchorShapeID), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `<pc:tcMk row="`...)
			buf = strconv.AppendInt(buf, int64(max(c.AnchorTableRow, 0)), 10)
			buf = append(buf, `" col="`...)
			buf = strconv.AppendInt(buf, int64(max(c.AnchorTableCol, 0)), 10)
			buf = append(buf, `"/>`...)
			if c.HasTextAnchor {
				buf = append(buf, `<pc:txMk cp="`...)
				buf = strconv.AppendInt(buf, int64(max(c.AnchorTextStart, 0)), 10)
				buf = append(buf, `" len="`...)
				buf = strconv.AppendInt(buf, int64(max(c.AnchorTextLen, 0)), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</pc:tcMkLst>`...)
		} else if c.HasTextAnchor {
			buf = append(buf, `<pc:txMkLst xmlns:pc="`...)
			buf = append(buf, pptxNSPC...)
			buf = append(buf, `"><pc:docMk/><pc:sldMk cId="`...)
			buf = appendXMLEscaped(buf, cIDStr)
			buf = append(buf, `" sldId="`...)
			buf = strconv.AppendInt(buf, sldID, 10)
			buf = append(buf, `"/>`...)
			if c.AnchorShapeID >= 2 {
				buf = append(buf, `<pc:spMk id="`...)
				buf = strconv.AppendUint(buf, uint64(c.AnchorShapeID), 10)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `<pc:txMk cp="`...)
			buf = strconv.AppendInt(buf, int64(max(c.AnchorTextStart, 0)), 10)
			buf = append(buf, `" len="`...)
			buf = strconv.AppendInt(buf, int64(max(c.AnchorTextLen, 0)), 10)
			buf = append(buf, `"/></pc:txMkLst>`...)
		} else if c.AnchorShapeID >= 2 {
			buf = append(buf, `<pc:spMkLst xmlns:pc="`...)
			buf = append(buf, pptxNSPC...)
			buf = append(buf, `"><pc:docMk/><pc:sldMk cId="`...)
			buf = appendXMLEscaped(buf, cIDStr)
			buf = append(buf, `" sldId="`...)
			buf = strconv.AppendInt(buf, sldID, 10)
			buf = append(buf, `"/><pc:spMk id="`...)
			buf = strconv.AppendUint(buf, uint64(c.AnchorShapeID), 10)
			buf = append(buf, `"/></pc:spMkLst>`...)
		} else {
			buf = append(buf, `<pc:sldMkLst xmlns:pc="`...)
			buf = append(buf, pptxNSPC...)
			buf = append(buf, `"><pc:docMk/><pc:sldMk cId="`...)
			buf = appendXMLEscaped(buf, cIDStr)
			buf = append(buf, `" sldId="`...)
			buf = strconv.AppendInt(buf, sldID, 10)
			buf = append(buf, `"/></pc:sldMkLst>`...)
		}
		buf = append(buf, `<p188:pos x="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(c.Position.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(c.Position.Y), 10)
		buf = append(buf, `"/>`...)
		if len(c.Replies) > 0 {
			buf = append(buf, `<p188:replyLst>`...)
			for _, rep := range c.Replies {
				raid := ctx.pptxRegisterModernAuthorWithMeta(rep.Author, rep.Initials, rep.AuthorID, rep.UserID, rep.ProviderID)
				rcid := ctx.pptxAllocUniqueModernCommentID(rep.ID, true)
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
				if rep.Status != "" {
					buf = append(buf, `" status="`...)
					buf = appendXMLEscaped(buf, rep.Status)
				}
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

// pptxWrapEOT 自动检测明文TTF/OTF字体并按W3C EOT v2.2规范封装容器头、UTF-16LE族名与XOR 0x50混淆载荷（已是EOT时原样返回）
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

// pptxCollectPresentationRunes 收集演示文稿全部幻灯片（含备注、批注、图表、SmartArt与项目符号）、母版、版式及备注/讲义母版中的文本用字集合
// 入参: slides 幻灯片指针列表, masters 母版指针列表, notesMaster 备注母版指针, handoutMaster 讲义母版指针
// 返回: map[rune]bool 用字集合
func pptxCollectPresentationRunes(slides []*Slide, masters []*SlideMaster, notesMaster *SlideNotesMaster, handoutMaster *SlideHandoutMaster) map[rune]bool {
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
		for _, ph := range m.Placeholders {
			pptxCollectSingleElementRunes(ph, used)
		}
		for i := range m.Elements {
			pptxCollectSingleElementRunes(&m.Elements[i], used)
		}
		for _, lay := range m.Layouts {
			if lay == nil {
				continue
			}
			for _, ph := range lay.Placeholders {
				pptxCollectSingleElementRunes(ph, used)
			}
			for i := range lay.Elements {
				pptxCollectSingleElementRunes(&lay.Elements[i], used)
			}
		}
	}
	if notesMaster != nil {
		for _, ph := range notesMaster.Placeholders {
			pptxCollectSingleElementRunes(ph, used)
		}
		for i := range notesMaster.Elements {
			pptxCollectSingleElementRunes(&notesMaster.Elements[i], used)
		}
	}
	if handoutMaster != nil {
		for _, ph := range handoutMaster.Placeholders {
			pptxCollectSingleElementRunes(ph, used)
		}
		for i := range handoutMaster.Elements {
			pptxCollectSingleElementRunes(&handoutMaster.Elements[i], used)
		}
	}
	return used
}

// pptxWriteEmbeddedFonts 将Presentation.EmbeddedFonts按需子集裁剪、封装为EOT v2.2容器并按SHA-256去重写入ppt/fonts/，返回<p:embeddedFontLst>节点字节
// 入参: ctx PPTX写出状态, presPart 演示文稿主部件路径, fonts 内嵌字体列表, usedRunes 用字集合, allocPresRID 分配主部件关系ID的回调
// 返回: []byte 内嵌字体列表XML字节切片, error 部件写出错误
func pptxWriteEmbeddedFonts(ctx *pptxWriteContext, presPart string, fonts []PresentationEmbeddedFont, usedRunes map[rune]bool, allocPresRID func() string) ([]byte, error) {
	return pptxWriteEmbeddedFontsWithFamilies(ctx, presPart, fonts, nil, usedRunes, allocPresRID)
}

// pptxWriteEmbeddedFontsWithFamilies 基于统一字体子集化与混淆服务按字族精确子集化（支持EOT解包二次子集化、TTC真实faceIndex与GSUB闭包）并写入ppt/fonts/
// 入参: ctx PPTX写出状态, presPart 演示文稿主部件路径, fonts 内嵌字体列表, usedByFamily 按字族分组的用字映射, fallbackRunes 回退全局用字集合, allocPresRID 分配主部件关系ID的回调
// 返回: []byte 内嵌字体列表XML字节切片, error 部件写出错误
func pptxWriteEmbeddedFontsWithFamilies(ctx *pptxWriteContext, presPart string, fonts []PresentationEmbeddedFont, usedByFamily map[string]map[rune]bool, fallbackRunes map[rune]bool, allocPresRID func() string) ([]byte, error) {
	if len(fonts) == 0 || ctx == nil || ctx.sink == nil {
		return nil, nil
	}
	type fontEntry struct {
		family string
		styles [4]string
	}
	styleIdx := func(st string) int {
		norm := strings.ToLower(strings.TrimSpace(st))
		compact := strings.NewReplacer(" ", "", "_", "", "-", "").Replace(norm)
		switch compact {
		case "bold":
			return 1
		case "italic", "oblique":
			return 2
		case "bolditalic", "italicbold", "boldoblique", "obliquebold":
			return 3
		default:
			hasBold := strings.Contains(compact, "bold")
			hasItalic := strings.Contains(compact, "italic") || strings.Contains(compact, "oblique")
			switch {
			case hasBold && hasItalic:
				return 3
			case hasBold:
				return 1
			case hasItalic:
				return 2
			default:
				return 0
			}
		}
	}
	embedCtx := ctx.cancelCtx
	if embedCtx == nil {
		embedCtx = context.Background()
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
		targetRunes := fontEmbedLookupFamilyRunes(usedByFamily, f.Family, fallbackRunes)
		payload := f.Data
		if sub, serr := SubsetFontForEmbed(embedCtx, f.Data, targetRunes, FontEmbedOptions{
			Family:         f.Family,
			Style:          f.Style,
			Format:         FontEmbedEOT,
			XORCompressEOT: true,
			DisableSubset:  !(f.Subset && len(targetRunes) > 0),
		}); serr == nil && sub != nil && len(sub.Data) > 0 {
			payload = sub.Data
		} else if embedCtx.Err() != nil {
			ctx.err = embedCtx.Err()
			return nil, embedCtx.Err()
		} else {
			payload = pptxWrapEOT(f.Data, f.Family)
		}
		sum := sha256.Sum256(payload)
		relTarget, exists := ctx.fontMap[sum]
		if !exists {
			ctx.fontSeq++
			fileName := "font" + strconv.Itoa(ctx.fontSeq) + ".fntdata"
			partName := ctx.baseDir() + "fonts/" + fileName
			ctx.sink.setDefaultContentType("fntdata", pptxCTFontData)
			if err := ctx.sink.addPart(partName, pptxCTFontData, payload); err != nil {
				ctx.err = err
				return nil, err
			}
			relTarget = pptxResolveRelativeTarget(presPart, "/"+partName, "", presPart)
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
		if pptxIsInternalSlideURI(uri) {
			resolvedURI := pptxResolveInternalSlidePartPath(uri, ctx.baseDir())
			if ctx.resolveSlideJump != nil {
				nextURI, ok := ctx.resolveSlideJump(uri)
				if !ok || nextURI == "" {
					return ""
				}
				resolvedURI = cleanOPCPartPath(nextURI)
			}
			if rid, ok := linkRels[resolvedURI]; ok {
				return rid
			}
			rid := allocRID()
			linkRels[resolvedURI] = rid
			relTarget := pptxResolveRelativeTarget(partPath, "/"+resolvedURI, "", partPath)
			ctx.sink.addPartRel(partPath, rid, pptxRelTypeSlide, relTarget, "")
			return rid
		}
		if rid, ok := linkRels[uri]; ok {
			return rid
		}
		rid := allocRID()
		linkRels[uri] = rid
		ctx.sink.addPartRel(partPath, rid, relTypeHyperlink, uri, "External")
		return rid
	}
	addSound := func(data []byte, format string) (string, bool) {
		if ctx == nil || ctx.sink == nil || len(data) == 0 {
			return "", false
		}
		partName, ok := ctx.pptxAllocAVMediaPart("audio", data, format)
		if !ok {
			return "", false
		}
		target := pptxResolveRelativeTarget(partPath, "/"+partName, "", partPath)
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
		partName, relType, isEx, ok := ctx.pptxAllocChartPart(chart)
		if !ok {
			return "", "", false, false
		}
		target := pptxResolveRelativeTarget(partPath, "/"+partName, "", partPath)
		rid := allocRID()
		ctx.sink.addPartRel(partPath, rid, relType, target, "")
		fbRID := ""
		if isEx {
			if fbChart := chartBuildExFallbackChart(chart); fbChart != nil {
				if fbPart, fbRelType, _, fbOK := ctx.pptxAllocChartPart(fbChart); fbOK {
					fbTarget := pptxResolveRelativeTarget(partPath, "/"+fbPart, "", partPath)
					fbRID = allocRID()
					ctx.sink.addPartRel(partPath, fbRID, fbRelType, fbTarget, "")
				}
			}
		}
		return rid, fbRID, isEx, true
	}
	addAVMedia := func(m *SlideMedia) (string, string, bool) {
		if ctx == nil || ctx.sink == nil || m == nil {
			return "", "", false
		}
		kind := strings.ToLower(strings.TrimSpace(m.Kind))
		if kind != "audio" {
			kind = "video"
		}
		extURI := strings.TrimSpace(m.ExternalURI)
		if len(m.Data) == 0 {
			if extURI == "" {
				return "", "", false
			}
			cacheKey := "ext|" + kind + "|" + extURI
			if pair, exists := avRels[cacheKey]; exists {
				return pair[0], pair[1], true
			}
			linkRID := allocRID()
			embedRID := allocRID()
			relType := pptxRelTypeVideo
			if kind == "audio" {
				relType = pptxRelTypeAudio
			}
			ctx.sink.addPartRel(partPath, linkRID, relType, extURI, "External")
			ctx.sink.addPartRel(partPath, embedRID, pptxRelTypeMedia, extURI, "External")
			avRels[cacheKey] = [2]string{linkRID, embedRID}
			return linkRID, embedRID, true
		}
		partName, ok := ctx.pptxAllocAVMediaPart(kind, m.Data, m.Format)
		if !ok {
			return "", "", false
		}
		target := pptxResolveRelativeTarget(partPath, "/"+partName, "", partPath)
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
		if !strings.EqualFold(rel.TargetMode, "External") && pptxRelMatches(rel.Type, pptxRelTypeSlide, "/slide") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if absOrig == "" {
				absOrig = cleanOPCPartPath(rel.Target)
			}
			if ctx.resolveSlideJump != nil {
				mapped, ok := ctx.resolveSlideJump(absOrig)
				if !ok || mapped == "" {
					return ""
				}
				relTarget = pptxResolveRelativeTarget(partPath, "/"+cleanOPCPartPath(mapped), "", partPath)
			} else if absOrig != "" {
				relTarget = pptxResolveRelativeTarget(partPath, "/"+absOrig, "", partPath)
			}
		} else if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
				origKey := absOrig
				if origKey == "" {
					origKey = cleanOPCPartPath(partData.Path)
				}
				if written, wok := ctx.pptxAllocRawPart(origKey, partData.ContentType, partData.Data); wok {
					relTarget = pptxResolveRelativeTarget(partPath, "/"+written, "", partPath)
				} else {
					return ""
				}
			}
		}
		if relTarget == "" {
			if !strings.EqualFold(rel.TargetMode, "External") {
				absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
				if ctx.hasPreservedPkg && ctx.preservedPkg != nil && absOrig != "" && ctx.preservedPkg.hasPart(absOrig) {
					ctx.recordPreservedRef(absOrig)
					relTarget = pptxResolveRelativeTarget(partPath, "/"+absOrig, "", partPath)
				} else {
					return ""
				}
			} else {
				relTarget = rel.Target
			}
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

// pptxAppendGuidesExtXML 将SlideGuide切片序列化为PowerPoint 2013+彩色参考线<p:ext>扩展节点
// 入参: buf 目标XML字节缓冲, guides 参考线列表
// 返回: []byte 追加后的XML字节切片
func pptxAppendGuidesExtXML(buf []byte, guides []SlideGuide) []byte {
	if len(guides) == 0 {
		return buf
	}
	buf = append(buf, `<p:ext uri="`...)
	buf = append(buf, pptxGuideExtURI...)
	buf = append(buf, `"><p15:sldGuideLst xmlns:p15="`...)
	buf = append(buf, pptxNSP15...)
	buf = append(buf, `">`...)
	for i, g := range guides {
		id := g.ID
		if id == 0 {
			id = uint32(i + 1)
		}
		buf = append(buf, `<p15:guide id="`...)
		buf = strconv.AppendUint(buf, uint64(id), 10)
		if strings.EqualFold(g.Orientation, "horz") {
			buf = append(buf, `" orient="horz`...)
		}
		buf = append(buf, `" pos="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(g.Position, 8.0), 10)
		if g.Color != nil {
			buf = append(buf, `"><p15:clr>`...)
			buf = pptxAppendColorXML(buf, *g.Color)
			buf = append(buf, `</p15:clr></p15:guide>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
	}
	return append(buf, `</p15:sldGuideLst></p:ext>`...)
}

// pptxAppendGuideLstXML 将SlideGuide切片序列化为ECMA-376标准<p:guideLst>参考线节点
// 入参: buf 目标XML字节缓冲, guides 参考线列表
// 返回: []byte 追加后的XML字节切片
func pptxAppendGuideLstXML(buf []byte, guides []SlideGuide) []byte {
	if len(guides) == 0 {
		return buf
	}
	buf = append(buf, `<p:guideLst>`...)
	for _, g := range guides {
		buf = append(buf, `<p:guide`...)
		if strings.EqualFold(g.Orientation, "horz") {
			buf = append(buf, ` orient="horz"`...)
		}
		buf = append(buf, ` pos="`...)
		buf = strconv.AppendInt(buf, pptxSafeScaledInt64(g.Position, 8.0), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</p:guideLst>`...)
}

// pptxRewritePartExtXML 对未知扩展XML片段执行源部件关系重映射与依赖部件转存
// 入参: rawExt 原始<p:ext>扩展片段切片, srcPart 源OPC部件路径, extRels 扩展片段关联关系列表, extParts 扩展片段关联原始部件表, addRawRel 注册原始关系回调
// 返回: []byte 关系重映射后的扩展片段字节切片
func pptxRewritePartExtXML(rawExt []byte, srcPart string, extRels []opcRel, extParts map[string]OPCPart, addRawRel func(string, opcRel, map[string]OPCPart) string) []byte {
	if len(rawExt) == 0 || len(extRels) == 0 || addRawRel == nil {
		return rawExt
	}
	referenced := pptxExtractRelIDsFromXML(rawExt)
	if len(referenced) == 0 {
		return rawExt
	}
	byID := make(map[string]opcRel, len(extRels))
	for _, r := range extRels {
		if r.ID != "" {
			byID[r.ID] = r
		}
	}
	ridMap := make(map[string]string, len(referenced))
	for _, id := range referenced {
		if r, ok := byID[id]; ok {
			if newRID := addRawRel(srcPart, r, extParts); newRID != "" {
				ridMap[id] = newRID
			}
		}
	}
	if len(ridMap) == 0 {
		return rawExt
	}
	return pptxRewriteRawGraphicXML(rawExt, 0, ridMap)
}

// pptxAppendKnownNSPrefixesXML 按需向XML根元素补齐标准Office与PowerPoint扩展命名空间声明（优先使用源文档保留的URI）
// 入参: buf 目标XML字节缓冲, needed 需要声明的前缀集合, origRootNS 可选源文档根命名空间映射
// 返回: []byte 追加命名空间声明后的XML字节切片
func pptxAppendKnownNSPrefixesXML(buf []byte, needed map[string]bool, origRootNS map[string]string) []byte {
	if len(needed) == 0 {
		return buf
	}
	knownNS := [][2]string{
		{"mc", pptxNSMC},
		{"v", "urn:schemas-microsoft-com:vml"},
		{"o", "urn:schemas-microsoft-com:office:office"},
		{"a14", pptxNSA14},
		{"a15", "http://schemas.microsoft.com/office/drawing/2012/main"},
		{"a16", "http://schemas.microsoft.com/office/drawing/2014/main"},
		{"a1611", "http://schemas.microsoft.com/office/drawing/2016/11/main"},
		{"a18", "http://schemas.microsoft.com/office/drawing/2018/main"},
		{"asvg", pptxNSASVG},
		{"am3d", pptxNSAM3D},
		{"aanim", "http://schemas.microsoft.com/office/drawing/2018/animation"},
		{"a3danim", "http://schemas.microsoft.com/office/drawing/2018/animation/model3d"},
		{"aink", "http://schemas.microsoft.com/office/drawing/2016/ink"},
		{"inkml", "http://www.w3.org/2003/InkML"},
		{"msink", "http://schemas.microsoft.com/ink/2010/main"},
		{"adec", "http://schemas.microsoft.com/office/drawing/2017/decorative"},
		{"aclsh", "http://schemas.microsoft.com/office/drawing/2016/clash"},
		{"ahyp", "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"},
		{"ask", "http://schemas.microsoft.com/office/drawing/2018/sketchyshapes"},
		{"p14", pptxNSP14},
		{"p15", pptxNSP15},
		{"p159", pptxNSP159},
		{"p16", pptxNSP16},
		{"p166", pptxNSP166},
		{"pslz", pptxNSSlideZoom},
		{"psez", pptxNSSectionZoom},
		{"psuz", pptxNSSummaryZoom},
		{"p173", pptxNSP173},
		{"p1710", "http://schemas.microsoft.com/office/powerpoint/2017/10/main"},
		{"p184", "http://schemas.microsoft.com/office/powerpoint/2018/4/main"},
		{"p188", pptxNSP188},
		{"p1912", "http://schemas.microsoft.com/office/powerpoint/2019/12/main"},
		{"p202", "http://schemas.microsoft.com/office/powerpoint/2020/02/main"},
		{"p216", "http://schemas.microsoft.com/office/powerpoint/2021/06/main"},
		{"p223", "http://schemas.microsoft.com/office/powerpoint/2022/03/main"},
		{"p228", "http://schemas.microsoft.com/office/powerpoint/2022/08/main"},
		{"p232", "http://schemas.microsoft.com/office/powerpoint/2023/02/main"},
		{"pc", pptxNSPC},
		{"c", pptxNSC},
		{"c14", "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"},
		{"c15", "http://schemas.microsoft.com/office/drawing/2012/chart"},
		{"c16", "http://schemas.microsoft.com/office/drawing/2014/chart"},
		{"cx", "http://schemas.microsoft.com/office/drawing/2014/chartex"},
		{"cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"},
		{"cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex"},
		{"cx3", "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex"},
		{"cx4", "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex"},
		{"cx5", "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex"},
		{"cx6", "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex"},
		{"cx7", "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex"},
		{"cx8", "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex"},
		{"dgm", "http://schemas.openxmlformats.org/drawingml/2006/diagram"},
		{"dsp", "http://schemas.microsoft.com/office/drawing/2008/diagram"},
		{"m", "http://schemas.openxmlformats.org/officeDocument/2006/math"},
	}
	emitted := make(map[string]bool, len(needed))
	for _, kv := range knownNS {
		if needed[kv[0]] {
			uri := kv[1]
			if origRootNS != nil && origRootNS[kv[0]] != "" {
				uri = origRootNS[kv[0]]
			}
			buf = append(buf, ` xmlns:`...)
			buf = append(buf, kv[0]...)
			buf = append(buf, `="`...)
			buf = appendXMLEscaped(buf, uri)
			buf = append(buf, '"')
			emitted[kv[0]] = true
		}
	}
	if len(origRootNS) > 0 {
		var extraKeys []string
		for pfx := range needed {
			if !emitted[pfx] && origRootNS[pfx] != "" {
				extraKeys = append(extraKeys, pfx)
			}
		}
		sort.Strings(extraKeys)
		for _, pfx := range extraKeys {
			buf = append(buf, ` xmlns:`...)
			buf = append(buf, pfx...)
			buf = append(buf, `="`...)
			buf = appendXMLEscaped(buf, origRootNS[pfx])
			buf = append(buf, '"')
		}
	}
	return buf
}

// pptxAppendNeededElemsNSXML 扫描元素树与附加原始XML片段并向根元素补齐所需的全部外部命名空间声明
// 入参: buf 目标XML字节缓冲, phs 指针元素切片, elems 值元素切片, extras 附加原始XML片段切片
// 返回: []byte 追加命名空间声明后的XML字节切片
func pptxAppendNeededElemsNSXML(buf []byte, phs []*SlideElement, elems []SlideElement, extras ...[]byte) []byte {
	return pptxAppendNeededElemsNSXMLWithRoot(buf, phs, elems, nil, extras...)
}

// pptxAppendNeededElemsNSXMLWithRoot 携带源文档根命名空间表向根元素补齐所需的全部外部命名空间声明
// 入参: buf 目标XML字节缓冲, phs 指针元素切片, elems 值元素切片, origRootNS 源文档根命名空间映射, extras 附加原始XML片段切片
// 返回: []byte 追加命名空间声明后的XML字节切片
func pptxAppendNeededElemsNSXMLWithRoot(buf []byte, phs []*SlideElement, elems []SlideElement, origRootNS map[string]string, extras ...[]byte) []byte {
	needed := make(map[string]bool)
	for _, ex := range extras {
		if len(ex) > 0 {
			pptxScanUndeclaredNSPrefixes(ex, needed)
		}
	}
	var scanElems func(pList []*SlideElement, vList []SlideElement)
	scanElems = func(pList []*SlideElement, vList []SlideElement) {
		for _, el := range pList {
			if el == nil {
				continue
			}
			if len(el.RawGraphicXML) > 0 {
				pptxScanUndeclaredNSPrefixes(el.RawGraphicXML, needed)
			}
			if len(el.extLstXML) > 0 {
				pptxScanUndeclaredNSPrefixes(el.extLstXML, needed)
			}
			if len(el.Children) > 0 {
				scanElems(nil, el.Children)
			}
		}
		for i := range vList {
			if len(vList[i].RawGraphicXML) > 0 {
				pptxScanUndeclaredNSPrefixes(vList[i].RawGraphicXML, needed)
			}
			if len(vList[i].extLstXML) > 0 {
				pptxScanUndeclaredNSPrefixes(vList[i].extLstXML, needed)
			}
			if len(vList[i].Children) > 0 {
				scanElems(nil, vList[i].Children)
			}
		}
	}
	scanElems(phs, elems)
	return pptxAppendKnownNSPrefixesXML(buf, needed, origRootNS)
}

// pptxMakePartRawRelAdder 为母版或版式部件构造带去重的原始关系重映射回调
// 入参: ctx PPTX写出状态, partPath 目标部件路径, nextRID 局部关系计数器指针
// 返回: 注册原始关系并返回新关系ID的回调函数
func pptxMakePartRawRelAdder(ctx *pptxWriteContext, partPath string, nextRID *int) func(string, opcRel, map[string]OPCPart) string {
	rawRelMap := make(map[string]string)
	return func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
		if ctx == nil || ctx.sink == nil {
			return rel.ID
		}
		if srcPart == "" {
			srcPart = partPath
		}
		var relTarget string
		if !strings.EqualFold(rel.TargetMode, "External") && pptxRelMatches(rel.Type, pptxRelTypeSlide, "/slide") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if absOrig == "" {
				absOrig = cleanOPCPartPath(rel.Target)
			}
			if ctx.resolveSlideJump != nil {
				mapped, ok := ctx.resolveSlideJump(absOrig)
				if !ok || mapped == "" {
					return ""
				}
				relTarget = pptxResolveRelativeTarget(partPath, "/"+cleanOPCPartPath(mapped), "", partPath)
			} else if absOrig != "" {
				relTarget = pptxResolveRelativeTarget(partPath, "/"+absOrig, "", partPath)
			}
		} else if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
				origKey := absOrig
				if origKey == "" {
					origKey = cleanOPCPartPath(partData.Path)
				}
				if written, wok := ctx.pptxAllocRawPart(origKey, partData.ContentType, partData.Data); wok {
					relTarget = pptxResolveRelativeTarget(partPath, "/"+written, "", partPath)
				} else {
					return ""
				}
			}
		}
		if relTarget == "" {
			if !strings.EqualFold(rel.TargetMode, "External") {
				absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
				if ctx.hasPreservedPkg && ctx.preservedPkg != nil && absOrig != "" && ctx.preservedPkg.hasPart(absOrig) {
					ctx.recordPreservedRef(absOrig)
					relTarget = pptxResolveRelativeTarget(partPath, "/"+absOrig, "", partPath)
				} else {
					return ""
				}
			} else {
				relTarget = rel.Target
			}
		}
		key := rel.Type + "|" + relTarget + "|" + rel.TargetMode
		if existing, ok := rawRelMap[key]; ok {
			return existing
		}
		rid := "rId" + strconv.Itoa(*nextRID)
		*nextRID++
		rawRelMap[key] = rid
		ctx.sink.addPartRel(partPath, rid, rel.Type, relTarget, rel.TargetMode)
		return rid
	}
}

// pptxBuildCustomSlideMasterXML 按SlideMaster完整模型构造ppt/slideMasters/slideMasterM.xml（含背景、装饰元素、占位符、颜色映射、页眉页脚、参考线、未知扩展与文本样式链）
// 入参: m 幻灯片母版模型, masterPart 目标母版OPC部件路径, ctx PPTX写出状态, nextRID 母版关系编号计数器指针, layoutRIDs 关联版式关系ID列表, layoutIDBase 起始版式ID基数, pageBounds 幻灯片页面包围盒(pt), addMasterMedia 注册母版图片回调
// 返回: []byte slideMasterM.xml字节切片
func pptxBuildCustomSlideMasterXML(m *SlideMaster, masterPart string, ctx *pptxWriteContext, nextRID *int, layoutRIDs []string, layoutIDBase int64, pageBounds gfxgo.Rect, addMasterMedia func([]byte, string) (string, bool)) []byte {
	if layoutIDBase < 2147483649 {
		layoutIDBase = 2147483649
	}
	var cSldExt, rootExt []byte
	if m != nil {
		addRawRel := pptxMakePartRawRelAdder(ctx, masterPart, nextRID)
		if len(m.cSldExtLstXML) > 0 {
			cSldExt = pptxRewritePartExtXML(m.cSldExtLstXML, m.partPath, m.extRels, m.extParts, addRawRel)
		}
		if len(m.extLstXML) > 0 {
			rootExt = pptxRewritePartExtXML(m.extLstXML, m.partPath, m.extRels, m.extParts, addRawRel)
		}
	}
	buf := make([]byte, 0, len(pptxSlideMaster1XML)+512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	if m != nil {
		buf = pptxAppendNeededElemsNSXML(buf, m.Placeholders, m.Elements, cSldExt, rootExt)
	}
	buf = append(buf, `><p:cSld`...)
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
	} else if m != nil && m.Background != nil && m.Background.Kind == ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr><a:noFill/><a:effectLst/></p:bgPr></p:bg>`...)
	} else if m != nil && m.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, m.BackgroundRef)
	} else {
		buf = append(buf, `<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`...)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if m != nil && (len(m.Placeholders) > 0 || len(m.Elements) > 0) {
		buf = pptxAppendPartElementsXML(buf, masterPart, m.Placeholders, m.Elements, ctx, nextRID, addMasterMedia)
	}
	buf = append(buf, `</p:spTree>`...)
	if m != nil && (len(m.Guides) > 0 || len(cSldExt) > 0) {
		buf = append(buf, `<p:extLst>`...)
		buf = pptxAppendGuidesExtXML(buf, m.Guides)
		buf = append(buf, cSldExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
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
		if m.Transition != nil {
			buf = pptxAppendTransitionXML(buf, m.Transition, nil)
		}
		if len(m.Animations) > 0 || len(m.BuildList) > 0 {
			buf = pptxAppendTimingXMLWithRaw(buf, m.Animations, m.BuildList, nil, nil, nil, "", nil, nil)
		}
		buf = pptxAppendHFXML(buf, m.HeaderFooter)
	}
	buf = append(buf, `<p:txStyles>`...)
	if m != nil {
		buf = pptxAppendTextStyleXMLWithMedia(buf, "p:titleStyle", m.TitleStyle, pptxMasterTitleStyleXML, addMasterMedia)
		buf = pptxAppendTextStyleXMLWithMedia(buf, "p:bodyStyle", m.BodyStyle, pptxMasterBodyStyleXML, addMasterMedia)
		buf = pptxAppendTextStyleXMLWithMedia(buf, "p:otherStyle", m.OtherStyle, pptxMasterOtherStyleXML, addMasterMedia)
	} else {
		buf = append(buf, pptxMasterTitleStyleXML...)
		buf = append(buf, pptxMasterBodyStyleXML...)
		buf = append(buf, pptxMasterOtherStyleXML...)
	}
	buf = append(buf, `</p:txStyles>`...)
	if len(rootExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, rootExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:sldMaster>`...)
}

// pptxBuildCustomSlideLayoutXML 按SlideLayout完整模型构造ppt/slideLayouts/slideLayoutL.xml（不无条件切断颜色映射继承链并保留参考线与未知扩展）
// 入参: ly 幻灯片版式模型, layoutPart 目标版式OPC部件路径, ctx PPTX写出状态, nextRID 版式关系编号计数器指针, pageBounds 幻灯片页面包围盒(pt), addLayoutMedia 注册版式图片回调, masterClrMap 所属母版颜色映射表
// 返回: []byte slideLayoutL.xml字节切片
func pptxBuildCustomSlideLayoutXML(ly *SlideLayout, layoutPart string, ctx *pptxWriteContext, nextRID *int, pageBounds gfxgo.Rect, addLayoutMedia func([]byte, string) (string, bool), masterClrMap map[string]string) []byte {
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
	addRawRel := pptxMakePartRawRelAdder(ctx, layoutPart, nextRID)
	var cSldExt, rootExt []byte
	if len(ly.cSldExtLstXML) > 0 {
		cSldExt = pptxRewritePartExtXML(ly.cSldExtLstXML, ly.partPath, ly.extRels, ly.extParts, addRawRel)
	}
	if len(ly.extLstXML) > 0 {
		rootExt = pptxRewritePartExtXML(ly.extLstXML, ly.partPath, ly.extRels, ly.extParts, addRawRel)
	}
	buf := make([]byte, 0, len(pptxSlideLayout1XML)+512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	buf = pptxAppendNeededElemsNSXML(buf, ly.Placeholders, ly.Elements, cSldExt, rootExt)
	buf = append(buf, ` type="`...)
	buf = appendXMLEscaped(buf, lType)
	if ly.MatchingName != "" {
		buf = append(buf, `" matchingName="`...)
		buf = appendXMLEscaped(buf, ly.MatchingName)
	}
	buf = append(buf, `" preserve="1"`...)
	if ly.ShowMasterShapes != nil {
		if *ly.ShowMasterShapes {
			buf = append(buf, ` showMasterSp="1"`...)
		} else {
			buf = append(buf, ` showMasterSp="0"`...)
		}
	}
	if ly.ShowMasterPlaceholderAnimations != nil {
		if *ly.ShowMasterPlaceholderAnimations {
			buf = append(buf, ` showMasterPhAnim="1"`...)
		} else {
			buf = append(buf, ` showMasterPhAnim="0"`...)
		}
	}
	if ly.UserDrawn != nil {
		if *ly.UserDrawn {
			buf = append(buf, ` userDrawn="1"`...)
		} else {
			buf = append(buf, ` userDrawn="0"`...)
		}
	}
	buf = append(buf, `><p:cSld name="`...)
	buf = appendXMLEscaped(buf, lName)
	buf = append(buf, `">`...)
	if ly.Background != nil && ly.Background.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, ly.Background, pageBounds, addLayoutMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	} else if ly.Background != nil && ly.Background.Kind == ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr><a:noFill/><a:effectLst/></p:bgPr></p:bg>`...)
	} else if ly.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, ly.BackgroundRef)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if len(ly.Placeholders) > 0 || len(ly.Elements) > 0 {
		buf = pptxAppendPartElementsXML(buf, layoutPart, ly.Placeholders, ly.Elements, ctx, nextRID, addLayoutMedia)
	}
	buf = append(buf, `</p:spTree>`...)
	if len(ly.Guides) > 0 || len(cSldExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = pptxAppendGuidesExtXML(buf, ly.Guides)
		buf = append(buf, cSldExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
	if len(ly.ColorMapOverride) > 0 {
		buf = append(buf, `<p:clrMapOvr>`...)
		buf = pptxAppendClrMapXMLWithBase(buf, "a:overrideClrMapping", ly.ColorMapOverride, masterClrMap)
		buf = append(buf, `</p:clrMapOvr>`...)
	} else if ly.ResetColorMap {
		buf = append(buf, `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`...)
	}
	if ly.Transition != nil {
		buf = pptxAppendTransitionXML(buf, ly.Transition, nil)
	}
	if len(ly.Animations) > 0 || len(ly.BuildList) > 0 {
		buf = pptxAppendTimingXMLWithRaw(buf, ly.Animations, ly.BuildList, nil, nil, nil, "", nil, nil)
	}
	buf = pptxAppendHFXML(buf, ly.HeaderFooter)
	if len(rootExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, rootExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:sldLayout>`...)
}

// pptxBuildNotesMasterXML 按SlideNotesMaster模型构造ppt/notesMasters/notesMaster1.xml字节切片
// 入参: nm 备注母版模型, partPath 目标部件路径, ctx PPTX写出状态, nextRID 局部关系计数器指针, notesBounds 备注页包围盒(pt), addMedia 注册图片回调
// 返回: []byte notesMaster1.xml字节切片
func pptxBuildNotesMasterXML(nm *SlideNotesMaster, partPath string, ctx *pptxWriteContext, nextRID *int, notesBounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	var cSldExt, rootExt []byte
	if nm != nil {
		addRawRel := pptxMakePartRawRelAdder(ctx, partPath, nextRID)
		if len(nm.cSldExtLstXML) > 0 {
			cSldExt = pptxRewritePartExtXML(nm.cSldExtLstXML, nm.partPath, nm.extRels, nm.extParts, addRawRel)
		}
		if len(nm.extLstXML) > 0 {
			rootExt = pptxRewritePartExtXML(nm.extLstXML, nm.partPath, nm.extRels, nm.extParts, addRawRel)
		}
	}
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notesMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	if nm != nil {
		buf = pptxAppendNeededElemsNSXML(buf, nm.Placeholders, nm.Elements, cSldExt, rootExt)
	}
	buf = append(buf, `><p:cSld>`...)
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
	buf = append(buf, `</p:spTree>`...)
	if len(cSldExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, cSldExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
	if nm != nil && len(nm.ColorMap) > 0 {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", nm.ColorMap)
	} else {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", pptxDefaultClrMap)
	}
	if nm != nil {
		buf = pptxAppendHFXML(buf, nm.HeaderFooter)
		if nm.NotesStyle != nil {
			buf = pptxAppendTextStyleXMLWithMedia(buf, "p:notesStyle", nm.NotesStyle, "", addMedia)
		}
	}
	if len(rootExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, rootExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:notesMaster>`...)
}

// pptxBuildHandoutMasterXML 按SlideHandoutMaster模型构造ppt/handoutMasters/handoutMaster1.xml字节切片
// 入参: hm 讲义母版模型, partPath 目标部件路径, ctx PPTX写出状态, nextRID 局部关系计数器指针, notesBounds 讲义页包围盒(pt), addMedia 注册图片回调
// 返回: []byte handoutMaster1.xml字节切片
func pptxBuildHandoutMasterXML(hm *SlideHandoutMaster, partPath string, ctx *pptxWriteContext, nextRID *int, notesBounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	var cSldExt, rootExt []byte
	if hm != nil {
		addRawRel := pptxMakePartRawRelAdder(ctx, partPath, nextRID)
		if len(hm.cSldExtLstXML) > 0 {
			cSldExt = pptxRewritePartExtXML(hm.cSldExtLstXML, hm.partPath, hm.extRels, hm.extParts, addRawRel)
		}
		if len(hm.extLstXML) > 0 {
			rootExt = pptxRewritePartExtXML(hm.extLstXML, hm.partPath, hm.extRels, hm.extParts, addRawRel)
		}
	}
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:handoutMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	if hm != nil {
		buf = pptxAppendNeededElemsNSXML(buf, hm.Placeholders, hm.Elements, cSldExt, rootExt)
	}
	buf = append(buf, `><p:cSld>`...)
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
	buf = append(buf, `</p:spTree>`...)
	if len(cSldExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, cSldExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
	if hm != nil && len(hm.ColorMap) > 0 {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", hm.ColorMap)
	} else {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", pptxDefaultClrMap)
	}
	if hm != nil {
		buf = pptxAppendHFXML(buf, hm.HeaderFooter)
	}
	if len(rootExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, rootExt...)
		buf = append(buf, `</p:extLst>`...)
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
	hasPrn := pp.PrintWhat != "" || pp.PrintColorMode != "" || pp.FrameSlides != nil || pp.PrintHiddenSlides != nil || pp.ScaleToFitPaper != nil
	if !hasShow && !hasPrn {
		return []byte(pptxPresPropsXML)
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `">`...)
	if hasPrn {
		buf = append(buf, `<p:prnPr`...)
		if pp.PrintWhat != "" {
			buf = append(buf, ` prnWhat="`...)
			buf = appendXMLEscaped(buf, pp.PrintWhat)
			buf = append(buf, '"')
		}
		if pp.PrintColorMode != "" {
			buf = append(buf, ` clrMode="`...)
			buf = appendXMLEscaped(buf, pp.PrintColorMode)
			buf = append(buf, '"')
		}
		if pp.FrameSlides != nil {
			if *pp.FrameSlides {
				buf = append(buf, ` frameSlides="1"`...)
			} else {
				buf = append(buf, ` frameSlides="0"`...)
			}
		}
		if pp.PrintHiddenSlides != nil {
			if *pp.PrintHiddenSlides {
				buf = append(buf, ` hiddenSlides="1"`...)
			} else {
				buf = append(buf, ` hiddenSlides="0"`...)
			}
		}
		if pp.ScaleToFitPaper != nil {
			if *pp.ScaleToFitPaper {
				buf = append(buf, ` scaleToFitPaper="1"`...)
			} else {
				buf = append(buf, ` scaleToFitPaper="0"`...)
			}
		}
		buf = append(buf, `/>`...)
	}
	if hasShow {
		buf = append(buf, `<p:showPr`...)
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
		case "custom", "customshow":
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
		buf = append(buf, `</p:showPr>`...)
	}
	return append(buf, `</p:presentationPr>`...)
}

// pptxBuildViewPropsXML 按PresentationViewProperties模型构造ppt/viewProps.xml字节切片（含普通参考线、彩色参考线与未知扩展）
// 入参: vp 视图属性模型
// 返回: []byte viewProps.xml字节切片
func pptxBuildViewPropsXML(vp *PresentationViewProperties) []byte {
	if vp == nil {
		return []byte(pptxViewPropsXML)
	}
	var stdGuides, extGuides []SlideGuide
	for _, g := range vp.Guides {
		if g.Color != nil || g.ID > 0 {
			extGuides = append(extGuides, g)
		} else {
			stdGuides = append(stdGuides, g)
		}
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	buf = pptxAppendNeededElemsNSXML(buf, nil, nil, vp.extLstXML)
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
	buf = append(buf, `" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>`...)
	buf = pptxAppendGuideLstXML(buf, stdGuides)
	buf = append(buf, `</p:cSldViewPr></p:slideViewPr>`...)
	if vp.NotesViewScale > 0 {
		buf = append(buf, `<p:notesViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="`...)
		buf = strconv.AppendInt(buf, int64(vp.NotesViewScale), 10)
		buf = append(buf, `" d="100"/><a:sy n="`...)
		buf = strconv.AppendInt(buf, int64(vp.NotesViewScale), 10)
		buf = append(buf, `" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:notesViewPr>`...)
	}
	gx := int64(72008)
	gy := int64(72008)
	if pptxIsFinite(vp.GridSpacingX) && vp.GridSpacingX > 0 {
		gx = pptxSafeNonNegPtToEMU(vp.GridSpacingX)
	}
	if pptxIsFinite(vp.GridSpacingY) && vp.GridSpacingY > 0 {
		gy = pptxSafeNonNegPtToEMU(vp.GridSpacingY)
	}
	buf = append(buf, `<p:gridSpacing cx="`...)
	buf = strconv.AppendInt(buf, gx, 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, gy, 10)
	buf = append(buf, `"/>`...)
	if len(extGuides) > 0 || len(vp.extLstXML) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = pptxAppendGuidesExtXML(buf, extGuides)
		buf = append(buf, vp.extLstXML...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:viewPr>`...)
}

// pptxBuildTableStylesBytes 按自定义表样式切片与默认GUID构造ppt/tableStyles.xml字节切片
// 入参: styles 自定义表样式列表, defaultID 默认表格样式GUID
// 返回: []byte tableStyles.xml字节切片
func pptxBuildTableStylesBytes(styles []SlideTableStyleDef, defaultID string) []byte {
	if len(styles) == 0 && defaultID == "" {
		return []byte(pptxTableStylesXML)
	}
	b, err := MarshalSlideTableStylesXML(styles, defaultID)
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
	sc := acquireXMLScanner(raw)
	defer releaseXMLScanner(sc)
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

// pptxAppendNeededSlideNSXML 依据幻灯片透传的ControlsXML、Transition.RawXML、TimingRawXML、未知扩展及元素RawGraphicXML向<p:sld>根元素补齐所需命名空间声明
// 入参: buf 目标XML字节缓冲, slide 幻灯片模型
// 返回: []byte 追加命名空间声明后的XML字节切片
func pptxAppendNeededSlideNSXML(buf []byte, slide Slide) []byte {
	var transRaw []byte
	if slide.Transition != nil {
		transRaw = slide.Transition.RawXML
	}
	return pptxAppendNeededElemsNSXMLWithRoot(buf, slide.Elements, nil, slide.rootNS, slide.ControlsXML, transRaw, slide.TimingRawXML, slide.cSldExtLstXML, slide.extLstXML)
}

// pptxControlsSubTreeFingerprint 计算ActiveX等控件部件的递归子关系与次级二进制部件内容指纹，避免内容相同但子.bin不同的控件错误去重
// 入参: origPartPath 源控件部件路径, subRels 控件子关系映射表, parts 控件自包含部件表
// 返回: string 子关系树内容指纹字符串
func pptxControlsSubTreeFingerprint(origPartPath string, subRels map[string][]opcRel, parts map[string]OPCPart) string {
	if len(subRels) == 0 {
		return ""
	}
	lookupSub := func(partPath string) []opcRel {
		norm := normalizeOPCPartName(partPath)
		if rels, ok := subRels[norm]; ok {
			return rels
		}
		for k, rels := range subRels {
			if normalizeOPCPartName(k) == norm {
				return rels
			}
		}
		return nil
	}
	visited := make(map[string]bool)
	var sb strings.Builder
	var walk func(cur string)
	walk = func(cur string) {
		norm := normalizeOPCPartName(cur)
		if norm == "" || visited[norm] {
			return
		}
		visited[norm] = true
		rels := lookupSub(cur)
		if len(rels) == 0 {
			return
		}
		sorted := append([]opcRel(nil), rels...)
		sort.Slice(sorted, func(i, j int) bool {
			return sorted[i].ID < sorted[j].ID
		})
		for _, r := range sorted {
			sb.WriteString(r.ID)
			sb.WriteByte('|')
			sb.WriteString(r.Type)
			sb.WriteByte('|')
			sb.WriteString(r.TargetMode)
			sb.WriteByte('|')
			if strings.EqualFold(r.TargetMode, "External") {
				sb.WriteString(r.Target)
				sb.WriteByte(';')
				continue
			}
			absChild := cleanOPCPartPath(pptxResolveOPCTarget(cur, r.Target))
			if partData, ok := pptxLookupRawPart(parts, absChild, r.ID); ok && len(partData.Data) > 0 {
				sum := sha256.Sum256(partData.Data)
				sb.WriteString(partData.ContentType)
				sb.WriteByte(':')
				sb.WriteString(pptxFormatHexLower8(sum[:8]))
				sb.WriteByte('(')
				walk(absChild)
				sb.WriteByte(')')
			} else {
				sb.WriteString(absChild)
			}
			sb.WriteByte(';')
		}
	}
	walk(origPartPath)
	return sb.String()
}

// pptxWriteSlidePartExt 按默认幻灯片路径、presentation关系ID与目标版式路径将单张幻灯片写入目标OPC输出目标
// 入参: ctx PPTX写出状态, slide 待写出的幻灯片模型, slideNum 1基幻灯片序号, realSlideID 真实分配的sldId, presPart 演示文稿主部件路径, slideRID 幻灯片关系ID, layoutTarget 相对版式目标路径, pageBounds 幻灯片页面包围盒(pt)
// 返回: error 参数或部件写出错误
func pptxWriteSlidePartExt(ctx *pptxWriteContext, slide Slide, slideNum int, realSlideID int64, presPart, slideRID, layoutTarget string, pageBounds gfxgo.Rect) error {
	baseDir := "ppt/"
	if ctx != nil {
		baseDir = ctx.baseDir()
	}
	slidePart := baseDir + "slides/slide" + strconv.Itoa(slideNum) + ".xml"
	notesPart := baseDir + "notesSlides/notesSlide" + strconv.Itoa(slideNum) + ".xml"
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
	baseDir := ctx.baseDir()
	if slidePart == "" {
		slidePart = baseDir + "slides/slide" + strconv.Itoa(slideNum) + ".xml"
	}
	if notesPart == "" {
		notesPart = baseDir + "notesSlides/notesSlide" + strconv.Itoa(slideNum) + ".xml"
	}
	if layoutTarget == "" {
		layoutTarget = pptxResolveRelativeTarget(slidePart, "/"+baseDir+"slideLayouts/slideLayout1.xml", "", slidePart)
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
		if pptxIsInternalSlideURI(uri) {
			resolvedURI := pptxResolveInternalSlidePartPath(uri, ctx.baseDir())
			if ctx.resolveSlideJump != nil {
				nextURI, ok := ctx.resolveSlideJump(uri)
				if !ok || nextURI == "" {
					return ""
				}
				resolvedURI = cleanOPCPartPath(nextURI)
			}
			if rid, ok := linkRels[resolvedURI]; ok {
				return rid
			}
			rid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			linkRels[resolvedURI] = rid
			relTarget := pptxResolveRelativeTarget(slidePart, "/"+resolvedURI, "", slidePart)
			ctx.sink.addPartRel(slidePart, rid, pptxRelTypeSlide, relTarget, "")
			return rid
		}
		if rid, ok := linkRels[uri]; ok {
			return rid
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		linkRels[uri] = rid
		ctx.sink.addPartRel(slidePart, rid, relTypeHyperlink, uri, "External")
		return rid
	}
	addMedia := func(data []byte, format string) (string, bool) {
		partName, ok := ctx.pptxAllocMediaPart(data, format)
		if !ok {
			return "", false
		}
		target := pptxResolveRelativeTarget(slidePart, "/"+partName, "", slidePart)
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
		partName, ok := ctx.pptxAllocAVMediaPart("audio", data, format)
		if !ok {
			return "", false
		}
		target := pptxResolveRelativeTarget(slidePart, "/"+partName, "", slidePart)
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
		partName, relType, isEx, ok := ctx.pptxAllocChartPart(chart)
		if !ok {
			return "", "", false, false
		}
		target := pptxResolveRelativeTarget(slidePart, "/"+partName, "", slidePart)
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		ctx.sink.addPartRel(slidePart, rid, relType, target, "")
		fbRID := ""
		if isEx {
			if fbChart := chartBuildExFallbackChart(chart); fbChart != nil {
				if fbPart, fbRelType, _, fbOK := ctx.pptxAllocChartPart(fbChart); fbOK {
					fbTarget := pptxResolveRelativeTarget(slidePart, "/"+fbPart, "", slidePart)
					fbRID = "rId" + strconv.Itoa(nextRID)
					nextRID++
					ctx.sink.addPartRel(slidePart, fbRID, fbRelType, fbTarget, "")
				}
			}
		}
		return rid, fbRID, isEx, true
	}
	addAVMedia := func(m *SlideMedia) (string, string, bool) {
		if m == nil {
			return "", "", false
		}
		kind := strings.ToLower(strings.TrimSpace(m.Kind))
		if kind != "audio" {
			kind = "video"
		}
		extURI := strings.TrimSpace(m.ExternalURI)
		if len(m.Data) == 0 {
			if extURI == "" {
				return "", "", false
			}
			cacheKey := "ext|" + kind + "|" + extURI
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
			ctx.sink.addPartRel(slidePart, linkRID, relType, extURI, "External")
			ctx.sink.addPartRel(slidePart, embedRID, pptxRelTypeMedia, extURI, "External")
			avRels[cacheKey] = [2]string{linkRID, embedRID}
			return linkRID, embedRID, true
		}
		partName, ok := ctx.pptxAllocAVMediaPart(kind, m.Data, m.Format)
		if !ok {
			return "", "", false
		}
		target := pptxResolveRelativeTarget(slidePart, "/"+partName, "", slidePart)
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
	addRawRelWithSig := func(srcPart string, rel opcRel, rawParts map[string]OPCPart, subRelSig string) string {
		if srcPart == "" {
			srcPart = slide.srcPartPath
		}
		if srcPart == "" {
			srcPart = slidePart
		}
		var relTarget string
		if !strings.EqualFold(rel.TargetMode, "External") && pptxRelMatches(rel.Type, pptxRelTypeSlide, "/slide") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if absOrig == "" {
				absOrig = cleanOPCPartPath(rel.Target)
			}
			if ctx.resolveSlideJump != nil {
				mapped, ok := ctx.resolveSlideJump(absOrig)
				if !ok || mapped == "" {
					return ""
				}
				relTarget = pptxResolveRelativeTarget(slidePart, "/"+cleanOPCPartPath(mapped), "", slidePart)
			} else if absOrig != "" {
				relTarget = pptxResolveRelativeTarget(slidePart, "/"+absOrig, "", slidePart)
			}
		} else if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
				origKey := absOrig
				if origKey == "" {
					origKey = cleanOPCPartPath(partData.Path)
				}
				if written, wok := ctx.pptxAllocRawPartWithSig(origKey, partData.ContentType, partData.Data, subRelSig); wok {
					relTarget = pptxResolveRelativeTarget(slidePart, "/"+written, "", slidePart)
				} else {
					return ""
				}
			}
		}
		if relTarget == "" {
			if !strings.EqualFold(rel.TargetMode, "External") {
				absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
				if ctx.hasPreservedPkg && ctx.preservedPkg != nil && absOrig != "" && ctx.preservedPkg.hasPart(absOrig) {
					ctx.recordPreservedRef(absOrig)
					relTarget = pptxResolveRelativeTarget(slidePart, "/"+absOrig, "", slidePart)
				} else {
					return ""
				}
			} else {
				relTarget = rel.Target
			}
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
	addRawRel := func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
		return addRawRelWithSig(srcPart, rel, rawParts, "")
	}
	addSlideRel := func(relType, target string) string {
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		ctx.sink.addPartRel(slidePart, rid, relType, target, "")
		return rid
	}
	if slide.ThemeOverride != nil {
		if ovrXML := pptxBuildThemeOverrideXML(slide.ThemeOverride); len(ovrXML) > 0 {
			ovrPart := ctx.allocThemeOverridePart()
			if err := ctx.sink.addPart(ovrPart, pptxCTThemeOverride, ovrXML); err != nil {
				ctx.err = err
				return err
			}
			relOvr := pptxResolveRelativeTarget(slidePart, "/"+ovrPart, "", slidePart)
			addSlideRel(relTypeThemeOverride, relOvr)
		}
	}
	if slide.Notes != "" || len(slide.NotesParagraphs) > 0 || len(slide.NotesElements) > 0 || (slide.NotesBackground != nil && slide.NotesBackground.Kind != ScenePaintNone) || len(slide.notesRawXML) > 0 {
		nrid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		relNotesTarget := pptxResolveRelativeTarget(slidePart, "/"+cleanOPCPartPath(notesPart), "", slidePart)
		ctx.sink.addPartRel(slidePart, nrid, relTypeNotesSlide, relNotesTarget, "")
		notesNextRID := 1
		allocNotesRID := func() string {
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			return rid
		}
		notesSlideRID := allocNotesRID()
		relBackSlide := pptxResolveRelativeTarget(notesPart, "/"+cleanOPCPartPath(slidePart), "", notesPart)
		ctx.sink.addPartRel(notesPart, notesSlideRID, pptxRelTypeSlide, relBackSlide, "")
		notesMasterRID := ""
		if ctx.notesMasterTarget != "" {
			notesMasterRID = allocNotesRID()
			relNM := pptxResolveRelativeTarget(notesPart, "/"+cleanOPCPartPath(ctx.notesMasterTarget), "", notesPart)
			ctx.sink.addPartRel(notesPart, notesMasterRID, pptxRelTypeNotesMaster, relNM, "")
		}
		notesLinkRels := make(map[string]string)
		notesSoundRels := make(map[string]string)
		notesMediaRels := make(map[string]string)
		notesAVRels := make(map[string][2]string)
		notesRawRelMap := make(map[string]string)
		addNotesLink := func(uri string) string {
			if pptxIsInternalSlideURI(uri) {
				resolvedURI := pptxResolveInternalSlidePartPath(uri, ctx.baseDir())
				if ctx.resolveSlideJump != nil {
					nextURI, ok := ctx.resolveSlideJump(uri)
					if !ok || nextURI == "" {
						return ""
					}
					resolvedURI = cleanOPCPartPath(nextURI)
				}
				if rid, ok := notesLinkRels[resolvedURI]; ok {
					return rid
				}
				rid := "rId" + strconv.Itoa(notesNextRID)
				notesNextRID++
				notesLinkRels[resolvedURI] = rid
				relTarget := pptxResolveRelativeTarget(notesPart, "/"+resolvedURI, "", notesPart)
				ctx.sink.addPartRel(notesPart, rid, pptxRelTypeSlide, relTarget, "")
				return rid
			}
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
			partName, ok := ctx.pptxAllocAVMediaPart("audio", data, format)
			if !ok {
				return "", false
			}
			target := pptxResolveRelativeTarget(notesPart, "/"+partName, "", notesPart)
			if rid, exists := notesSoundRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			notesSoundRels[target] = rid
			ctx.sink.addPartRel(notesPart, rid, pptxRelTypeAudio, target, "")
			return rid, true
		}
		addNotesMedia := func(data []byte, format string) (string, bool) {
			partName, ok := ctx.pptxAllocMediaPart(data, format)
			if !ok {
				return "", false
			}
			target := pptxResolveRelativeTarget(notesPart, "/"+partName, "", notesPart)
			if rid, exists := notesMediaRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			notesMediaRels[target] = rid
			ctx.sink.addPartRel(notesPart, rid, relTypeImage, target, "")
			return rid, true
		}
		addNotesChart := func(chart *Chart) (string, string, bool, bool) {
			partName, relType, isEx, ok := ctx.pptxAllocChartPart(chart)
			if !ok {
				return "", "", false, false
			}
			target := pptxResolveRelativeTarget(notesPart, "/"+partName, "", notesPart)
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			ctx.sink.addPartRel(notesPart, rid, relType, target, "")
			fbRID := ""
			if isEx {
				if fbChart := chartBuildExFallbackChart(chart); fbChart != nil {
					if fbPart, fbRelType, _, fbOK := ctx.pptxAllocChartPart(fbChart); fbOK {
						fbTarget := pptxResolveRelativeTarget(notesPart, "/"+fbPart, "", notesPart)
						fbRID = "rId" + strconv.Itoa(notesNextRID)
						notesNextRID++
						ctx.sink.addPartRel(notesPart, fbRID, fbRelType, fbTarget, "")
					}
				}
			}
			return rid, fbRID, isEx, true
		}
		addNotesAVMedia := func(m *SlideMedia) (string, string, bool) {
			if m == nil {
				return "", "", false
			}
			kind := strings.ToLower(strings.TrimSpace(m.Kind))
			if kind != "audio" {
				kind = "video"
			}
			extURI := strings.TrimSpace(m.ExternalURI)
			if len(m.Data) == 0 {
				if extURI == "" {
					return "", "", false
				}
				cacheKey := "ext|" + kind + "|" + extURI
				if pair, exists := notesAVRels[cacheKey]; exists {
					return pair[0], pair[1], true
				}
				linkRID := "rId" + strconv.Itoa(notesNextRID)
				notesNextRID++
				embedRID := "rId" + strconv.Itoa(notesNextRID)
				notesNextRID++
				relType := pptxRelTypeVideo
				if kind == "audio" {
					relType = pptxRelTypeAudio
				}
				ctx.sink.addPartRel(notesPart, linkRID, relType, extURI, "External")
				ctx.sink.addPartRel(notesPart, embedRID, pptxRelTypeMedia, extURI, "External")
				notesAVRels[cacheKey] = [2]string{linkRID, embedRID}
				return linkRID, embedRID, true
			}
			partName, ok := ctx.pptxAllocAVMediaPart(kind, m.Data, m.Format)
			if !ok {
				return "", "", false
			}
			target := pptxResolveRelativeTarget(notesPart, "/"+partName, "", notesPart)
			cacheKey := kind + "|" + target
			if pair, exists := notesAVRels[cacheKey]; exists {
				return pair[0], pair[1], true
			}
			linkRID := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			embedRID := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			relType := pptxRelTypeVideo
			if kind == "audio" {
				relType = pptxRelTypeAudio
			}
			ctx.sink.addPartRel(notesPart, linkRID, relType, target, "")
			ctx.sink.addPartRel(notesPart, embedRID, pptxRelTypeMedia, target, "")
			notesAVRels[cacheKey] = [2]string{linkRID, embedRID}
			return linkRID, embedRID, true
		}
		addNotesRawRel := func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
			if srcPart == "" {
				srcPart = slide.notesPartPath
			}
			if srcPart == "" {
				srcPart = notesPart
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
						relTarget = pptxResolveRelativeTarget(notesPart, "/"+written, "", notesPart)
					}
				}
			}
			if relTarget == "" {
				if !strings.EqualFold(rel.TargetMode, "External") {
					absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
					if ctx.hasPreservedPkg && ctx.preservedPkg != nil && absOrig != "" && ctx.preservedPkg.hasPart(absOrig) {
						ctx.recordPreservedRef(absOrig)
						relTarget = pptxResolveRelativeTarget(notesPart, "/"+absOrig, "", notesPart)
					} else {
						return ""
					}
				} else {
					relTarget = rel.Target
				}
			}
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
		addNotesSlideRel := func(relType, target string) string {
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			ctx.sink.addPartRel(notesPart, rid, relType, target, "")
			return rid
		}
		notesBounds := gfxgo.RectXYWH(0, 0, pptxDefaultNotesWidthPt, pptxDefaultNotesHeightPt)
		notesData := pptxBuildNotesSlideXMLFullWithRIDs(slide, ctx, notesBounds, notesSlideRID, notesMasterRID, addNotesLink, addNotesSound, addNotesMedia, addNotesChart, addNotesAVMedia, addNotesRawRel, addNotesSlideRel)
		if err := ctx.sink.addPart(notesPart, pptxCTNotesSlide, notesData); err != nil {
			ctx.err = err
			return err
		}
	}
	modernCmtRID := ""
	slideCreationID := ""
	if len(slide.Comments) > 0 {
		var legacyCmts []SlideComment
		var modernCmts []SlideComment
		for _, c := range slide.Comments {
			if c.Threaded || len(c.Replies) > 0 || c.Status != "" || c.ParentID != "" || c.AnchorShapeID > 0 || c.HasTextAnchor || c.HasTableAnchor || c.UserID != "" || c.ProviderID != "" || c.CreationID != "" || len(c.Paragraphs) > 0 || len(c.Mentions) > 0 {
				modernCmts = append(modernCmts, c)
			} else {
				legacyCmts = append(legacyCmts, c)
			}
		}
		if len(legacyCmts) > 0 {
			ctx.wroteLegacyComments = true
			ctx.legacyCmtSeq++
			cmtFile := "comment" + strconv.Itoa(ctx.legacyCmtSeq) + ".xml"
			cmtPart := baseDir + "comments/" + cmtFile
			crid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			ctx.sink.addPartRel(slidePart, crid, pptxRelTypeComments, pptxResolveRelativeTarget(slidePart, "/"+cmtPart, "", slidePart), "")
			if err := ctx.sink.addPart(cmtPart, pptxCTComments, pptxBuildLegacyCommentsXML(ctx, legacyCmts)); err != nil {
				ctx.err = err
				return err
			}
		}
		if len(modernCmts) > 0 {
			ctx.wroteModernComments = true
			ctx.modernCmtSeq++
			cmtFile := "modernComment" + strconv.Itoa(ctx.modernCmtSeq) + ".xml"
			cmtPart := baseDir + "comments/" + cmtFile
			crid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			modernCmtRID = crid
			slideCreationID = pptxResolveSlideCreationID(slide, slideNum, modernCmts)
			ctx.sink.addPartRel(slidePart, crid, pptxRelTypeModernComments, pptxResolveRelativeTarget(slidePart, "/"+cmtPart, "", slidePart), "")
			if err := ctx.sink.addPart(cmtPart, pptxCTModernComments, pptxBuildModernCommentsXML(ctx, slideNum, realSlideID, slideCreationID, modernCmts)); err != nil {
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
	if slide.ShowMasterPlaceholderAnimations != nil {
		if *slide.ShowMasterPlaceholderAnimations {
			buf = append(buf, ` showMasterPhAnim="1"`...)
		} else {
			buf = append(buf, ` showMasterPhAnim="0"`...)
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
	} else if bgPaint != nil && bgPaint.Kind == ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr><a:noFill/>`...)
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
		lookupCtrlSubRels := func(partPath string) []opcRel {
			norm := normalizeOPCPartName(partPath)
			if rels, ok := slide.controlsSubRels[norm]; ok {
				return rels
			}
			for k, rels := range slide.controlsSubRels {
				if normalizeOPCPartName(k) == norm {
					return rels
				}
			}
			return nil
		}
		var writeCtrlSubTree func(origPartPath, writtenPartPath string) error
		writeCtrlSubTree = func(origPartPath, writtenPartPath string) error {
			normOrig := normalizeOPCPartName(origPartPath)
			visitKey := normOrig + "\x00" + normalizeOPCPartName(writtenPartPath)
			if writtenCtrlSub[visitKey] {
				return nil
			}
			writtenCtrlSub[visitKey] = true
			for _, sr := range lookupCtrlSubRels(origPartPath) {
				targetRel := sr.Target
				if !strings.EqualFold(sr.TargetMode, "External") {
					absChild := cleanOPCPartPath(pptxResolveOPCTarget(origPartPath, sr.Target))
					childSig := pptxControlsSubTreeFingerprint(absChild, slide.controlsSubRels, slide.controlsParts)
					if childPart, ok := pptxLookupRawPart(slide.controlsParts, absChild, sr.ID); ok && len(childPart.Data) > 0 {
						writtenChild, wok := ctx.pptxAllocRawPartWithSig(absChild, childPart.ContentType, childPart.Data, childSig)
						if !wok {
							if ctx.err != nil {
								return ctx.err
							}
							return fmt.Errorf("%w: failed to write control sub-part %q", ErrInvalidReference, absChild)
						}
						targetRel = pptxResolveRelativeTarget(writtenPartPath, "/"+writtenChild, "", writtenPartPath)
						if err := writeCtrlSubTree(absChild, writtenChild); err != nil {
							return err
						}
					} else if ctx.hasPreservedPkg && ctx.preservedPkg != nil && absChild != "" && ctx.preservedPkg.hasPart(absChild) {
						ctx.recordPreservedRef(absChild)
						targetRel = pptxResolveRelativeTarget(writtenPartPath, "/"+absChild, "", writtenPartPath)
					} else {
						return fmt.Errorf("%w: missing control sub-part %q (%s)", ErrInvalidReference, sr.Target, sr.ID)
					}
				}
				subRelKey := normalizeOPCPartName(writtenPartPath) + "\x00" + sr.ID
				if !ctx.rawSubRelWritten[subRelKey] {
					ctx.rawSubRelWritten[subRelKey] = true
					ctx.sink.addPartRel(writtenPartPath, sr.ID, sr.Type, targetRel, sr.TargetMode)
				}
			}
			return nil
		}
		for _, r := range slide.controlsRels {
			if r.ID == "" {
				continue
			}
			srcP := slide.srcPartPath
			if srcP == "" {
				srcP = slidePart
			}
			absOrig := ""
			subSig := ""
			if !strings.EqualFold(r.TargetMode, "External") {
				absOrig = cleanOPCPartPath(pptxResolveOPCTarget(srcP, r.Target))
				subSig = pptxControlsSubTreeFingerprint(absOrig, slide.controlsSubRels, slide.controlsParts)
			}
			newRID := addRawRelWithSig(slide.srcPartPath, r, slide.controlsParts, subSig)
			if newRID == "" {
				if ctx.err == nil {
					ctx.err = fmt.Errorf("%w: failed to resolve control relationship %q (%s)", ErrInvalidReference, r.Target, r.ID)
				}
				return ctx.err
			}
			ctrlRIDMap[r.ID] = newRID
			if absOrig != "" {
				if writtenPath, ok := ctx.rawPartWritten[normalizeOPCPartName(absOrig)]; ok && writtenPath != "" {
					if err := writeCtrlSubTree(absOrig, writtenPath); err != nil {
						ctx.err = err
						return err
					}
				}
			}
		}
		buf = append(buf, pptxRewriteRawGraphicXML(slide.ControlsXML, 0, ctrlRIDMap)...)
	}
	cSldExt := pptxRewritePartExtXML(slide.cSldExtLstXML, slide.srcPartPath, slide.extRels, slide.extParts, addRawRel)
	if modernCmtRID != "" || len(slide.Guides) > 0 || len(cSldExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		if modernCmtRID != "" {
			buf = append(buf, `<p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="`...)
			buf = append(buf, pptxNSP14...)
			buf = append(buf, `" val="`...)
			buf = appendXMLEscaped(buf, slideCreationID)
			buf = append(buf, `"/></p:ext>`...)
		}
		buf = pptxAppendGuidesExtXML(buf, slide.Guides)
		buf = append(buf, cSldExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
	if len(slide.ColorMapOverride) > 0 {
		var masterClrMap map[string]string
		if ctx != nil && len(ctx.layoutMasterClrMap) > 0 && layoutTarget != "" {
			layoutAbs := normalizeOPCPartName(pptxResolveOPCTarget(slidePart, layoutTarget))
			masterClrMap = ctx.layoutMasterClrMap[layoutAbs]
		}
		buf = append(buf, `<p:clrMapOvr>`...)
		buf = pptxAppendClrMapXMLWithBase(buf, "a:overrideClrMapping", slide.ColorMapOverride, masterClrMap)
		buf = append(buf, `</p:clrMapOvr>`...)
	} else if slide.ResetColorMap {
		buf = append(buf, `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`...)
	}
	buf = pptxAppendTransitionXML(buf, slide.Transition, addSound)
	buf = pptxBuildMergedTimingXML(buf, slide, timings, addRawRel, addSound)
	rootExt := pptxRewritePartExtXML(slide.extLstXML, slide.srcPartPath, slide.extRels, slide.extParts, addRawRel)
	if modernCmtRID != "" || len(rootExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		if modernCmtRID != "" {
			buf = append(buf, `<p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="`...)
			buf = append(buf, pptxNSP188...)
			buf = append(buf, `" r:id="`...)
			buf = appendXMLEscaped(buf, modernCmtRID)
			buf = append(buf, `"/></p:ext>`...)
		}
		buf = append(buf, rootExt...)
		buf = append(buf, `</p:extLst>`...)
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
	baseDir := ctx.baseDir()
	if len(ctx.legacyAuthors) > 0 {
		part := baseDir + "commentAuthors.xml"
		if err := ctx.sink.addPart(part, pptxCTCommentAuthors, pptxBuildLegacyCommentAuthorsXML(ctx.legacyAuthors)); err != nil {
			ctx.err = err
			return err
		}
		ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeCommentAuthors, pptxResolveRelativeTarget(presPart, "/"+part, "", presPart), "")
	}
	if len(ctx.modernAuthors) > 0 {
		part := baseDir + "authors.xml"
		if err := ctx.sink.addPart(part, pptxCTModernAuthors, pptxBuildModernAuthorsXML(ctx.modernAuthors)); err != nil {
			ctx.err = err
			return err
		}
		ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeModernAuthors, pptxResolveRelativeTarget(presPart, "/"+part, "", presPart), "")
	}
	return nil
}

// pptxWriteMastersAndLayoutsToSink 将多母版、各母版独立主题、各版式及版式主题覆盖写入OPC输出目标并返回母版关系ID、无碰撞母版ID、版式路径映射与主主题路径
// 入参: ctx PPTX写出状态, presPart 主部件路径, masters 母版列表, defaultTheme 默认主题, pageBounds 页面包围盒(pt), allocPresRID 分配主部件关系ID回调, reservedThemes 需避让的保留主题规范路径集合
// 返回: []string 母版关系ID列表, []int64 母版全局唯一ID列表, map[*SlideLayout]string 版式指针到部件路径映射, map[string]string 版式名/旧路径到部件路径映射, string 默认首个版式路径, string 实际写出的主主题部件路径, int 已分配最大主题序号, error 写出错误
func pptxWriteMastersAndLayoutsToSink(ctx *pptxWriteContext, presPart string, masters []*SlideMaster, defaultTheme *Theme, pageBounds gfxgo.Rect, allocPresRID func() string, reservedThemes map[string]bool) ([]string, []int64, map[*SlideLayout]string, map[string]string, string, string, int, error) {
	baseDir := ctx.baseDir()
	layoutPathByPtr := make(map[*SlideLayout]string)
	layoutPathByName := make(map[string]string)
	defaultLayoutPath := baseDir + "slideLayouts/slideLayout1.xml"
	themeSeq := 0
	allocThemePart := func() string {
		for {
			themeSeq++
			cand := baseDir + "theme/theme" + strconv.Itoa(themeSeq) + ".xml"
			if len(reservedThemes) == 0 || !reservedThemes[normalizeOPCPartName(cand)] {
				return cand
			}
		}
	}
	validMasters := make([]*SlideMaster, 0, len(masters))
	for _, m := range masters {
		if m != nil {
			validMasters = append(validMasters, m)
		}
	}
	mainThemePart := allocThemePart()
	mainTheme := defaultTheme
	if mainTheme == nil && len(validMasters) > 0 && validMasters[0].Theme != nil {
		mainTheme = validMasters[0].Theme
	}
	if err := ctx.sink.addPart(mainThemePart, pptxCTTheme, pptxMarshalThemeBytes(mainTheme)); err != nil {
		ctx.err = err
		return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
	}
	themeRID := allocPresRID()
	ctx.sink.addPartRel(presPart, themeRID, relTypeTheme, pptxResolveRelativeTarget(presPart, "/"+mainThemePart, "", presPart), "")
	var masterRelIDs []string
	var masterIDs []int64
	if len(validMasters) == 0 {
		mPart := baseDir + "slideMasters/slideMaster1.xml"
		lPart := baseDir + "slideLayouts/slideLayout1.xml"
		mrid := allocPresRID()
		masterRelIDs = append(masterRelIDs, mrid)
		masterIDs = append(masterIDs, 2147483648)
		ctx.sink.addPartRel(presPart, mrid, pptxRelTypeSlideMaster, pptxResolveRelativeTarget(presPart, "/"+mPart, "", presPart), "")
		if err := ctx.sink.addPart(mPart, pptxCTSlideMaster, []byte(pptxSlideMaster1XML)); err != nil {
			ctx.err = err
			return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
		}
		ctx.sink.addPartRel(mPart, "rId1", pptxRelTypeSlideLayout, pptxResolveRelativeTarget(mPart, "/"+lPart, "", mPart), "")
		ctx.sink.addPartRel(mPart, "rId2", relTypeTheme, pptxResolveRelativeTarget(mPart, "/"+mainThemePart, "", mPart), "")
		if err := ctx.sink.addPart(lPart, pptxCTSlideLayout, []byte(pptxSlideLayout1XML)); err != nil {
			ctx.err = err
			return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
		}
		ctx.sink.addPartRel(lPart, "rId1", pptxRelTypeSlideMaster, pptxResolveRelativeTarget(lPart, "/"+mPart, "", lPart), "")
		return masterRelIDs, masterIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, mainThemePart, themeSeq, nil
	}
	layoutSeq := 0
	nextMasterLayoutID := int64(2147483648)
	for _, m := range validMasters {
		masterNum := len(masterRelIDs) + 1
		masterPart := baseDir + "slideMasters/slideMaster" + strconv.Itoa(masterNum) + ".xml"
		mrid := allocPresRID()
		masterRelIDs = append(masterRelIDs, mrid)
		masterID := nextMasterLayoutID
		nextMasterLayoutID++
		masterIDs = append(masterIDs, masterID)
		ctx.sink.addPartRel(presPart, mrid, pptxRelTypeSlideMaster, pptxResolveRelativeTarget(presPart, "/"+masterPart, "", presPart), "")
		mNextRID := 1
		validLayouts := make([]*SlideLayout, 0, len(m.Layouts))
		for _, ly := range m.Layouts {
			if ly != nil {
				validLayouts = append(validLayouts, ly)
			}
		}
		if len(validLayouts) == 0 {
			validLayouts = []*SlideLayout{{Name: "Blank", Type: "blank"}}
		}
		layoutIDBase := nextMasterLayoutID
		nextMasterLayoutID += int64(len(validLayouts))
		layoutRIDs := make([]string, 0, len(validLayouts))
		for _, ly := range validLayouts {
			layoutSeq++
			lyPart := baseDir + "slideLayouts/slideLayout" + strconv.Itoa(layoutSeq) + ".xml"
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
				pathKey := strings.ToLower(cleanOPCPartPath(ly.partPath))
				if _, exists := layoutPathByName[pathKey]; !exists {
					layoutPathByName[pathKey] = lyPart
				}
				if ly.Name != "" {
					scopedKey := pathKey + "|name:" + strings.ToLower(ly.Name)
					if _, exists := layoutPathByName[scopedKey]; !exists {
						layoutPathByName[scopedKey] = lyPart
					}
				}
				if m.partPath != "" {
					masterScopedKey := strings.ToLower(cleanOPCPartPath(m.partPath)) + "|" + pathKey
					if _, exists := layoutPathByName[masterScopedKey]; !exists {
						layoutPathByName[masterScopedKey] = lyPart
					}
				}
			}
			lrid := "rId" + strconv.Itoa(mNextRID)
			mNextRID++
			layoutRIDs = append(layoutRIDs, lrid)
			ctx.sink.addPartRel(masterPart, lrid, pptxRelTypeSlideLayout, pptxResolveRelativeTarget(masterPart, "/"+lyPart, "", masterPart), "")
			ctx.sink.addPartRel(lyPart, "rId1", pptxRelTypeSlideMaster, pptxResolveRelativeTarget(lyPart, "/"+masterPart, "", lyPart), "")
			lyNextRID := 2
			if ly.ThemeOverride != nil {
				if ovrXML := pptxBuildThemeOverrideXML(ly.ThemeOverride); len(ovrXML) > 0 {
					ovrPart := ctx.allocThemeOverridePart()
					if err := ctx.sink.addPart(ovrPart, pptxCTThemeOverride, ovrXML); err != nil {
						ctx.err = err
						return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
					}
					ctx.sink.addPartRel(lyPart, "rId"+strconv.Itoa(lyNextRID), relTypeThemeOverride, pptxResolveRelativeTarget(lyPart, "/"+ovrPart, "", lyPart), "")
					lyNextRID++
				}
			}
			lyMediaRels := make(map[string]string)
			addLyMedia := func(data []byte, format string) (string, bool) {
				partName, ok := ctx.pptxAllocMediaPart(data, format)
				if !ok {
					return "", false
				}
				target := pptxResolveRelativeTarget(lyPart, "/"+partName, "", lyPart)
				if rid, exists := lyMediaRels[target]; exists {
					return rid, true
				}
				rid := "rId" + strconv.Itoa(lyNextRID)
				lyNextRID++
				lyMediaRels[target] = rid
				ctx.sink.addPartRel(lyPart, rid, relTypeImage, target, "")
				return rid, true
			}
			if ctx.layoutMasterClrMap == nil {
				ctx.layoutMasterClrMap = make(map[string]map[string]string)
			}
			ctx.layoutMasterClrMap[normalizeOPCPartName(lyPart)] = m.ColorMap
			lyXML := pptxBuildCustomSlideLayoutXML(ly, lyPart, ctx, &lyNextRID, pageBounds, addLyMedia, m.ColorMap)
			if ctx.err != nil {
				return nil, nil, nil, nil, "", mainThemePart, themeSeq, ctx.err
			}
			if err := ctx.sink.addPart(lyPart, pptxCTSlideLayout, lyXML); err != nil {
				ctx.err = err
				return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
			}
		}
		themeTarget := pptxResolveRelativeTarget(masterPart, "/"+mainThemePart, "", masterPart)
		if masterNum == 1 && m.Theme != nil && defaultTheme != nil && pptxThemeFingerprint(m.Theme) != pptxThemeFingerprint(defaultTheme) {
			themePart := allocThemePart()
			if err := ctx.sink.addPart(themePart, pptxCTTheme, pptxMarshalThemeBytes(m.Theme)); err != nil {
				ctx.err = err
				return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
			}
			themeTarget = pptxResolveRelativeTarget(masterPart, "/"+themePart, "", masterPart)
		} else if masterNum > 1 {
			mTheme := m.Theme
			if mTheme == nil {
				mTheme = mainTheme
			}
			themePart := allocThemePart()
			if err := ctx.sink.addPart(themePart, pptxCTTheme, pptxMarshalThemeBytes(mTheme)); err != nil {
				ctx.err = err
				return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
			}
			themeTarget = pptxResolveRelativeTarget(masterPart, "/"+themePart, "", masterPart)
		}
		themeMasterRID := "rId" + strconv.Itoa(mNextRID)
		mNextRID++
		ctx.sink.addPartRel(masterPart, themeMasterRID, relTypeTheme, themeTarget, "")
		mMediaRels := make(map[string]string)
		addMMedia := func(data []byte, format string) (string, bool) {
			partName, ok := ctx.pptxAllocMediaPart(data, format)
			if !ok {
				return "", false
			}
			target := pptxResolveRelativeTarget(masterPart, "/"+partName, "", masterPart)
			if rid, exists := mMediaRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(mNextRID)
			mNextRID++
			mMediaRels[target] = rid
			ctx.sink.addPartRel(masterPart, rid, relTypeImage, target, "")
			return rid, true
		}
		mXML := pptxBuildCustomSlideMasterXML(m, masterPart, ctx, &mNextRID, layoutRIDs, layoutIDBase, pageBounds, addMMedia)
		if ctx.err != nil {
			return nil, nil, nil, nil, "", mainThemePart, themeSeq, ctx.err
		}
		if err := ctx.sink.addPart(masterPart, pptxCTSlideMaster, mXML); err != nil {
			ctx.err = err
			return nil, nil, nil, nil, "", mainThemePart, themeSeq, err
		}
	}
	return masterRelIDs, masterIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, mainThemePart, themeSeq, nil
}

// pptxWriteNotesAndHandoutMastersToSink 将备注母版与讲义母版及其独立主题写入OPC输出目标
// 入参: ctx PPTX写出状态, presPart 主部件路径, nm 备注母版模型, hm 讲义母版模型, notesBounds 备注/讲义页面包围盒(pt), themeSeq 主题序号指针, allocPresRID 分配主部件关系ID回调, opts 目标部件与默认主主题路径选项
// 返回: string 备注母版关系ID, string 讲义母版关系ID, error 写出错误
func pptxWriteNotesAndHandoutMastersToSink(ctx *pptxWriteContext, presPart string, nm *SlideNotesMaster, hm *SlideHandoutMaster, notesBounds gfxgo.Rect, themeSeq *int, allocPresRID func() string, opts pptxNotesHandoutWriteOpts) (string, string, error) {
	baseDir := ctx.baseDir()
	nmRID := ""
	hmRID := ""
	defThemePart := cleanOPCPartPath(opts.defaultThemePart)
	if defThemePart == "" {
		defThemePart = baseDir + "theme/theme1.xml"
	}
	allocNHThemePart := func() string {
		for {
			*themeSeq++
			cand := baseDir + "theme/theme" + strconv.Itoa(*themeSeq) + ".xml"
			if len(opts.reservedThemes) == 0 || !opts.reservedThemes[normalizeOPCPartName(cand)] {
				return cand
			}
		}
	}
	if nm != nil {
		nmPart := cleanOPCPartPath(opts.notesMasterPart)
		if nmPart == "" {
			nmPart = baseDir + "notesMasters/notesMaster1.xml"
		}
		nmRID = allocPresRID()
		ctx.sink.addPartRel(presPart, nmRID, pptxRelTypeNotesMaster, pptxResolveRelativeTarget(presPart, "/"+nmPart, "", presPart), "")
		ctx.notesMasterTarget = nmPart
		nmNextRID := 1
		themeTarget := pptxResolveRelativeTarget(nmPart, "/"+defThemePart, "", nmPart)
		if nm.Theme != nil {
			tp := allocNHThemePart()
			if err := ctx.sink.addPart(tp, pptxCTTheme, pptxMarshalThemeBytes(nm.Theme)); err != nil {
				ctx.err = err
				return "", "", err
			}
			themeTarget = pptxResolveRelativeTarget(nmPart, "/"+tp, "", nmPart)
		}
		ctx.sink.addPartRel(nmPart, "rId"+strconv.Itoa(nmNextRID), relTypeTheme, themeTarget, "")
		nmNextRID++
		nmMediaRels := make(map[string]string)
		addNMMedia := func(data []byte, format string) (string, bool) {
			partName, ok := ctx.pptxAllocMediaPart(data, format)
			if !ok {
				return "", false
			}
			target := pptxResolveRelativeTarget(nmPart, "/"+partName, "", nmPart)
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
		hmPart := cleanOPCPartPath(opts.handoutMasterPart)
		if hmPart == "" {
			hmPart = baseDir + "handoutMasters/handoutMaster1.xml"
		}
		hmRID = allocPresRID()
		ctx.sink.addPartRel(presPart, hmRID, pptxRelTypeHandoutMaster, pptxResolveRelativeTarget(presPart, "/"+hmPart, "", presPart), "")
		hmNextRID := 1
		themeTarget := pptxResolveRelativeTarget(hmPart, "/"+defThemePart, "", hmPart)
		if hm.Theme != nil {
			tp := allocNHThemePart()
			if err := ctx.sink.addPart(tp, pptxCTTheme, pptxMarshalThemeBytes(hm.Theme)); err != nil {
				ctx.err = err
				return "", "", err
			}
			themeTarget = pptxResolveRelativeTarget(hmPart, "/"+tp, "", hmPart)
		}
		ctx.sink.addPartRel(hmPart, "rId"+strconv.Itoa(hmNextRID), relTypeTheme, themeTarget, "")
		hmNextRID++
		hmMediaRels := make(map[string]string)
		addHMMedia := func(data []byte, format string) (string, bool) {
			partName, ok := ctx.pptxAllocMediaPart(data, format)
			if !ok {
				return "", false
			}
			target := pptxResolveRelativeTarget(hmPart, "/"+partName, "", hmPart)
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
	if !pptxIsFinite(wPt) || wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := spec.height
	if !pptxIsFinite(hPt) || hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := spec.notesWidth
	if !pptxIsFinite(notesW) || notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := spec.notesHeight
	if !pptxIsFinite(notesH) || notesH <= 0 {
		notesH = pptxDefaultNotesHeightPt
	}
	pageBounds := gfxgo.RectXYWH(0, 0, wPt, hPt)
	notesBounds := gfxgo.RectXYWH(0, 0, notesW, notesH)
	baseDir := ctx.baseDir()
	presPart := baseDir + "presentation.xml"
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
	masterRelIDs, masterIDs, _, _, _, mainThemePart, themeSeq, err := pptxWriteMastersAndLayoutsToSink(ctx, presPart, spec.masters, spec.theme, pageBounds, allocPresRID, nil)
	if err != nil {
		return err
	}
	nmRID, hmRID, err := pptxWriteNotesAndHandoutMastersToSink(ctx, presPart, spec.notesMaster, spec.handoutMaster, notesBounds, &themeSeq, allocPresRID, pptxNotesHandoutWriteOpts{defaultThemePart: mainThemePart})
	if err != nil {
		return err
	}
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypePresProps, "presProps.xml", "")
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeViewProps, "viewProps.xml", "")
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeTableStyles, "tableStyles.xml", "")
	if err := ctx.sink.addPart(baseDir+"presProps.xml", pptxCTPresProps, pptxBuildPresPropsXML(spec.presProps)); err != nil {
		ctx.err = err
		return err
	}
	if err := ctx.sink.addPart(baseDir+"viewProps.xml", pptxCTViewProps, pptxBuildViewPropsXML(spec.viewProps)); err != nil {
		ctx.err = err
		return err
	}
	if err := ctx.sink.addPart(baseDir+"tableStyles.xml", pptxCTTableStyles, pptxBuildTableStylesBytes(spec.tableStyles, spec.defaultTableStyleID)); err != nil {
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
	presMediaRels := make(map[string]string)
	addPresMedia := func(data []byte, format string) (string, bool) {
		partName, ok := ctx.pptxAllocMediaPart(data, format)
		if !ok {
			return "", false
		}
		relTarget := pptxResolveRelativeTarget(presPart, "/"+partName, "", presPart)
		if rid, exists := presMediaRels[relTarget]; exists {
			return rid, true
		}
		rid := allocPresRID()
		presMediaRels[relTarget] = rid
		ctx.sink.addPartRel(presPart, rid, relTypeImage, relTarget, "")
		return rid, true
	}
	presXML, err := pptxBuildPresentationXMLWithSpecChecked(pptxPresWriteSpec{
		width:              wPt,
		height:             hPt,
		sizeType:           spec.sizeType,
		notesWidth:         notesW,
		notesHeight:        notesH,
		firstSlideNum:      spec.firstSlideNum,
		masterRelIDs:       masterRelIDs,
		masterIDs:          masterIDs,
		notesMasterRelID:   nmRID,
		handoutMasterRelID: hmRID,
		slideRelIDs:        slideRelIDs,
		sections:           spec.sections,
		customShows:        spec.customShows,
		defaultTextStyle:   spec.defaultTextStyle,
		addPresMedia:       addPresMedia,
		embeddedFontXML:    embFontXML,
		prot:               spec.prot,
	})
	if err != nil {
		ctx.err = err
		return err
	}
	mainCT := spec.mainCT
	if mainCT == "" {
		mainCT = ctPPTMain
	}
	if err := ctx.sink.addPart(presPart, mainCT, presXML); err != nil {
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

// pptxReplaceParagraphRuns 对段落内多个Run执行跨Run边界精确替换并保留首Run字符格式、零字节Math/域Run及清除命中Math旧RawXML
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
	isZeroSpecial := func(i int) bool {
		return spans[i].start == spans[i].end && (runs[i].Math != nil || runs[i].FieldType != "")
	}
	findRunIdx := func(bytePos int) int {
		for _, sp := range spans {
			if bytePos >= sp.start && bytePos < sp.end {
				return sp.idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx      int
		text        string
		replaced    bool
		keepSpecial bool
	}
	var pieces []piece
	nextSpecial := 0
	emitSpecialsUpTo := func(bytePos int, inclusive bool) {
		for nextSpecial < len(spans) {
			if spans[nextSpecial].start > bytePos || (!inclusive && spans[nextSpecial].start >= bytePos) {
				break
			}
			if isZeroSpecial(nextSpecial) {
				pieces = append(pieces, piece{runIdx: nextSpecial, keepSpecial: true})
			}
			nextSpecial++
		}
	}
	count := 0
	pos := 0
	appendSliceRange := func(a, b int) {
		for a < b {
			emitSpecialsUpTo(a, true)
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
			emitSpecialsUpTo(pos, true)
			ri := findRunIdx(pos)
			if rep := replacements[matchedKey]; rep != "" {
				pieces = append(pieces, piece{runIdx: ri, text: rep, replaced: true})
			}
			pos += len(matchedKey)
			emitSpecialsUpTo(pos, false)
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
	emitSpecialsUpTo(len(full), true)
	merged := make([]SlideRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	mergedSpecial := make([]bool, 0, len(pieces))
	for _, pc := range pieces {
		if pc.keepSpecial {
			merged = append(merged, runs[pc.runIdx])
			mergedSrc = append(mergedSrc, pc.runIdx)
			mergedSpecial = append(mergedSpecial, true)
			continue
		}
		if len(merged) > 0 && !mergedSpecial[len(mergedSpecial)-1] && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			if pc.replaced && merged[len(merged)-1].Math != nil {
				merged[len(merged)-1].Math = &MathFormula{Display: merged[len(merged)-1].Math.Display, Align: merged[len(merged)-1].Math.Align}
			}
			continue
		}
		r := runs[pc.runIdx]
		r.Text = pc.text
		if pc.replaced && r.Math != nil {
			r.Math = &MathFormula{Display: r.Math.Display, Align: r.Math.Align}
		}
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
		mergedSpecial = append(mergedSpecial, false)
	}
	if len(merged) == 0 && len(runs) > 0 {
		empty := runs[0]
		empty.Text = ""
		if empty.Math != nil {
			empty.Math = &MathFormula{Display: empty.Math.Display, Align: empty.Math.Align}
		}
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

// pptxResolveOPCTarget 将源部件路径与相对或绝对OPC目标解析为规范化包内路径（支持%XX URL解码与#fragment剥离）
// 入参: srcPart 源OPC部件路径, target 相对或绝对目标路径
// 返回: string 规范化后的包内路径
func pptxResolveOPCTarget(srcPart, target string) string {
	if target == "" {
		return ""
	}
	if frag := strings.IndexByte(target, '#'); frag >= 0 {
		target = target[:frag]
	}
	if target == "" {
		return ""
	}
	if strings.ContainsRune(target, '\\') {
		target = strings.ReplaceAll(target, "\\", "/")
	}
	if strings.ContainsRune(target, '%') {
		if unesc, err := url.PathUnescape(target); err == nil {
			target = unesc
		}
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

// pptxFindChartTextWithMatcher 在图表标题、坐标轴标题、系列名称与分类标签中使用自定义匹配函数查找匹配文本片段
// 入参: ch 图表模型指针, match 文本匹配判定函数, slideIdx 0基幻灯片索引, elemIdx 0基元素索引, out 追加命中结果的切片指针
func pptxFindChartTextWithMatcher(ch *Chart, match func(string) bool, slideIdx, elemIdx int, out *[]SlideTextMatch) {
	if ch == nil || match == nil {
		return
	}
	pIdx := 0
	check := func(txt string) {
		if txt != "" && match(txt) {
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

// pptxFindElementTextWithMatcher 递归在形状、文本框、表格单元格、SmartArt与组合子元素中使用自定义匹配函数查找匹配文本片段
// 入参: el 待搜索幻灯片元素指针, match 文本匹配判定函数, slideIdx 0基幻灯片索引, elemIdx 0基元素索引, out 追加命中结果的切片指针
func pptxFindElementTextWithMatcher(el *SlideElement, match func(string) bool, slideIdx, elemIdx int, out *[]SlideTextMatch) {
	if el == nil || match == nil {
		return
	}
	for pi, para := range el.Paragraphs {
		plain := pptxParagraphPlainText(para)
		if plain != "" && match(plain) {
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
				if line != "" && match(line) {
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
		pptxFindChartTextWithMatcher(el.Chart, match, slideIdx, elemIdx, out)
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
						if plain != "" && match(plain) {
							*out = append(*out, SlideTextMatch{
								SlideIndex:     slideIdx,
								ElementIndex:   elemIdx,
								ParagraphIndex: pi,
								Text:           plain,
							})
						}
					}
				} else if cell.Text != "" && match(cell.Text) {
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
		pptxFindElementTextWithMatcher(&el.Children[i], match, slideIdx, elemIdx, out)
	}
}

// pptxFindElementText 递归在形状、文本框、表格单元格、SmartArt与组合子元素中查找匹配文本片段
// 入参: el 待搜索幻灯片元素指针, query 搜索关键字, slideIdx 0基幻灯片索引, elemIdx 0基元素索引, out 追加命中结果的切片指针
func pptxFindElementText(el *SlideElement, query string, slideIdx, elemIdx int, out *[]SlideTextMatch) {
	if query == "" {
		return
	}
	pptxFindElementTextWithMatcher(el, func(s string) bool { return strings.Contains(s, query) }, slideIdx, elemIdx, out)
}

// pptxFindSlideTextWithMatcher 在单张幻灯片全部元素与演讲者备注中使用自定义匹配函数查找匹配文本片段
// 入参: s 待搜索幻灯片指针, slideIdx 0基幻灯片索引, match 文本匹配判定函数, out 追加命中结果的切片指针
func pptxFindSlideTextWithMatcher(s *Slide, slideIdx int, match func(string) bool, out *[]SlideTextMatch) {
	if s == nil || match == nil {
		return
	}
	for ei, el := range s.Elements {
		if el != nil {
			pptxFindElementTextWithMatcher(el, match, slideIdx, ei, out)
		}
	}
	if len(s.NotesParagraphs) > 0 {
		for pi, para := range s.NotesParagraphs {
			plain := pptxParagraphPlainText(para)
			if plain != "" && match(plain) {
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
			if line != "" && match(line) {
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

// pptxFindSlideText 在单张幻灯片全部元素与演讲者备注中查找匹配文本片段
// 入参: s 待搜索幻灯片指针, slideIdx 0基幻灯片索引, query 搜索关键字, out 追加命中结果的切片指针
func pptxFindSlideText(s *Slide, slideIdx int, query string, out *[]SlideTextMatch) {
	if query == "" {
		return
	}
	pptxFindSlideTextWithMatcher(s, slideIdx, func(str string) bool { return strings.Contains(str, query) }, out)
}

// pptxReplacePlainTextRegexp 在原完整字符串上按正则执行非重叠替换并支持捕获组展开与^/\A/\b锚点语义
// 入参: text 待替换原始文本, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: string 替换后的文本, int 替换命中次数
func pptxReplacePlainTextRegexp(text string, re *regexp.Regexp, repl string) (string, int) {
	if text == "" || re == nil {
		return text, 0
	}
	all := re.FindAllStringSubmatchIndex(text, -1)
	if len(all) == 0 {
		return text, 0
	}
	var sb strings.Builder
	count := 0
	lastCopy := 0
	for _, sub := range all {
		if len(sub) < 2 {
			continue
		}
		matchStart := sub[0]
		matchEnd := sub[1]
		if matchEnd <= matchStart || matchStart < lastCopy {
			continue
		}
		if count == 0 {
			sb.Grow(len(text))
		}
		sb.WriteString(text[lastCopy:matchStart])
		sb.Write(re.ExpandString(nil, repl, text, sub))
		count++
		lastCopy = matchEnd
	}
	if count == 0 {
		return text, 0
	}
	sb.WriteString(text[lastCopy:])
	return sb.String(), count
}

// pptxReplaceParagraphRunsRegexp 对段落内多个Run执行跨Run边界正则替换并保留首Run字符格式、零字节Math/域Run、锚点语义与清除命中Math旧RawXML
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
	all := re.FindAllStringSubmatchIndex(full, -1)
	if len(all) == 0 {
		return runs, 0
	}
	isZeroSpecial := func(i int) bool {
		return spans[i].start == spans[i].end && (runs[i].Math != nil || runs[i].FieldType != "")
	}
	findRunIdx := func(bytePos int) int {
		for _, sp := range spans {
			if bytePos >= sp.start && bytePos < sp.end {
				return sp.idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx      int
		text        string
		replaced    bool
		keepSpecial bool
	}
	var pieces []piece
	nextSpecial := 0
	emitSpecialsUpTo := func(bytePos int, inclusive bool) {
		for nextSpecial < len(spans) {
			if spans[nextSpecial].start > bytePos || (!inclusive && spans[nextSpecial].start >= bytePos) {
				break
			}
			if isZeroSpecial(nextSpecial) {
				pieces = append(pieces, piece{runIdx: nextSpecial, keepSpecial: true})
			}
			nextSpecial++
		}
	}
	appendSliceRange := func(a, b int) {
		for a < b {
			emitSpecialsUpTo(a, true)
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
	for _, sub := range all {
		if len(sub) < 2 {
			continue
		}
		matchStart := sub[0]
		matchEnd := sub[1]
		if matchEnd <= matchStart || matchStart < lastCopy {
			continue
		}
		if matchStart > lastCopy {
			appendSliceRange(lastCopy, matchStart)
		}
		emitSpecialsUpTo(matchStart, true)
		ri := findRunIdx(matchStart)
		if val := string(re.ExpandString(nil, repl, full, sub)); val != "" {
			pieces = append(pieces, piece{runIdx: ri, text: val, replaced: true})
		}
		count++
		emitSpecialsUpTo(matchEnd, false)
		lastCopy = matchEnd
	}
	if count == 0 {
		return runs, 0
	}
	if lastCopy < len(full) {
		appendSliceRange(lastCopy, len(full))
	}
	emitSpecialsUpTo(len(full), true)
	merged := make([]SlideRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	mergedSpecial := make([]bool, 0, len(pieces))
	for _, pc := range pieces {
		if pc.keepSpecial {
			merged = append(merged, runs[pc.runIdx])
			mergedSrc = append(mergedSrc, pc.runIdx)
			mergedSpecial = append(mergedSpecial, true)
			continue
		}
		if len(merged) > 0 && !mergedSpecial[len(mergedSpecial)-1] && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			if pc.replaced && merged[len(merged)-1].Math != nil {
				merged[len(merged)-1].Math = &MathFormula{Display: merged[len(merged)-1].Math.Display, Align: merged[len(merged)-1].Math.Align}
			}
			continue
		}
		r := runs[pc.runIdx]
		r.Text = pc.text
		if pc.replaced && r.Math != nil {
			r.Math = &MathFormula{Display: r.Math.Display, Align: r.Math.Align}
		}
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
		mergedSpecial = append(mergedSpecial, false)
	}
	if len(merged) == 0 && len(runs) > 0 {
		empty := runs[0]
		empty.Text = ""
		if empty.Math != nil {
			empty.Math = &MathFormula{Display: empty.Math.Display, Align: empty.Math.Align}
		}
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
		total += replaceSmartArtTextRegexp(el.SmartArt, re, repl)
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
	rawXML = bytes.TrimPrefix(rawXML, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(rawXML)
	defer releaseXMLScanner(sc)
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

// pptxBuildNotesSlideXMLRichWithPartsAndRIDs 使用统一rId分配隔离外围原图与正文段落并重映射slide/notesMaster关系构造notesSlideN.xml
// 入参: notes 演讲者备注纯文本, paras 演讲者备注富文本段落列表, notesSnap 解析时备注纯文本快照, notesRawXML 源备注页原始XML, notesRawRels 源备注页原始关系列表, notesRawParts 源备注页自包含内部部件映射, notesSrcPart 源备注页部件路径, slideRID 本次分配的slide关系ID, notesMasterRID 本次分配的notesMaster关系ID, addLink 注册备注超链接回调, addSound 注册备注动作音效回调, addNotesRawRel 重映射原备注图形关系回调
// 返回: []byte notesSlideN.xml字节切片
func pptxBuildNotesSlideXMLRichWithPartsAndRIDs(notes string, paras []SlideParagraph, notesSnap string, notesRawXML []byte, notesRawRels []opcRel, notesRawParts map[string]OPCPart, notesSrcPart, slideRID, notesMasterRID string, addLink func(string) string, addSound func([]byte, string) (string, bool), addNotesRawRel func(string, opcRel, map[string]OPCPart) string) []byte {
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
		sentinel := []byte("<!--OOXGO_NOTES_BODY_SENTINEL-->")
		if skeleton, ok := pptxPatchNotesBodyInRawXML(bytes.Clone(notesRawXML), sentinel); ok {
			relByID := make(map[string]opcRel, len(notesRawRels))
			for _, r := range notesRawRels {
				if r.ID != "" {
					relByID[r.ID] = r
				}
			}
			outerRIDs := pptxExtractRelIDsFromXML(skeleton)
			ridMap := make(map[string]string, len(outerRIDs))
			validRaw := true
			for _, oldID := range outerRIDs {
				r, exists := relByID[oldID]
				if !exists {
					validRaw = false
					break
				}
				if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
					if slideRID != "" {
						ridMap[oldID] = slideRID
					}
					continue
				}
				if pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") {
					if notesMasterRID == "" {
						validRaw = false
						break
					}
					ridMap[oldID] = notesMasterRID
					continue
				}
				if addNotesRawRel == nil {
					validRaw = false
					break
				}
				newID := addNotesRawRel(notesSrcPart, r, notesRawParts)
				if newID == "" {
					validRaw = false
					break
				}
				ridMap[oldID] = newID
			}
			if validRaw {
				if len(ridMap) > 0 {
					skeleton = pptxRewriteRawGraphicXML(skeleton, 0, ridMap)
				}
				return bytes.Replace(skeleton, sentinel, parasBuf, 1)
			}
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

// pptxBuildNotesSlideXMLFullWithRIDs 携带真实slide与notesMaster关系ID构造支持NotesElements与原版式保真的notesSlideN.xml
// 入参: slide 幻灯片模型, ctx PPTX写出状态, notesBounds 备注页包围盒(pt), slideRID 本次分配的slide关系ID, notesMasterRID 本次分配的notesMaster关系ID, addLink 注册超链接回调, addSound 注册动作音效回调, addMedia 注册图片回调, addChart 注册图表回调, addAVMedia 注册音视频回调, addNotesRawRel 重映射原备注图形关系回调, addSlideRel 注册部件关系回调
// 返回: []byte notesSlideN.xml字节切片
func pptxBuildNotesSlideXMLFullWithRIDs(slide Slide, ctx *pptxWriteContext, notesBounds gfxgo.Rect, slideRID, notesMasterRID string, addLink func(string) string, addSound func([]byte, string) (string, bool), addMedia func([]byte, string) (string, bool), addChart func(*Chart) (string, string, bool, bool), addAVMedia func(*SlideMedia) (string, string, bool), addNotesRawRel func(string, opcRel, map[string]OPCPart) string, addSlideRel func(string, string) string) []byte {
	customModified := false
	if slide.hasNotesCustomSnap {
		curElemsSnap, curBgSnap := pptxNotesCustomSnapshot(slide.NotesElements, slide.NotesBackground)
		customModified = curElemsSnap != slide.notesElemsSnap || curBgSnap != slide.notesBgSnap
	} else {
		customModified = len(slide.NotesElements) > 0 || (slide.NotesBackground != nil && slide.NotesBackground.Kind != ScenePaintNone)
	}
	if !customModified && len(slide.notesRawXML) > 0 {
		return pptxBuildNotesSlideXMLRichWithPartsAndRIDs(slide.Notes, slide.NotesParagraphs, slide.notesSnap, slide.notesRawXML, slide.notesRawRels, slide.notesRawParts, slide.notesPartPath, slideRID, notesMasterRID, addLink, addSound, addNotesRawRel)
	}
	if len(slide.NotesElements) == 0 && (slide.NotesBackground == nil || slide.NotesBackground.Kind == ScenePaintNone) {
		return pptxBuildNotesSlideXMLRichWithPartsAndRIDs(slide.Notes, slide.NotesParagraphs, slide.notesSnap, nil, nil, nil, slide.notesPartPath, slideRID, notesMasterRID, addLink, addSound, addNotesRawRel)
	}
	useRich := len(slide.NotesParagraphs) > 0 && (slide.Notes == "" || slide.Notes == slide.notesSnap || pptxParagraphsPlainText(slide.NotesParagraphs) == slide.Notes)
	var bodyParas []SlideParagraph
	if useRich {
		bodyParas = slide.NotesParagraphs
	} else if slide.Notes != "" {
		lines := strings.Split(slide.Notes, "\n")
		bodyParas = make([]SlideParagraph, len(lines))
		for i, line := range lines {
			if line != "" {
				bodyParas[i] = SlideParagraph{Runs: []SlideRun{{Text: line}}}
			}
		}
	}
	hasSldImg := false
	hasBody := false
	hasSldNum := false
	for _, nel := range slide.NotesElements {
		if nel == nil {
			continue
		}
		switch strings.ToLower(strings.TrimSpace(nel.Placeholder)) {
		case "sldimg":
			hasSldImg = true
		case "body":
			hasBody = true
		case "sldnum":
			hasSldNum = true
		}
	}
	buf := make([]byte, 0, 1024+len(slide.NotesElements)*512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	buf = pptxAppendNeededElemsNSXML(buf, slide.NotesElements, nil)
	buf = append(buf, `><p:cSld>`...)
	if slide.NotesBackground != nil && slide.NotesBackground.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, slide.NotesBackground, notesBounds, addMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	idAlloc := newPPTXShapeIDAllocator(slide.NotesElements, nil)
	if !hasSldImg {
		sid := pptxAllocShapeID(idAlloc, 2)
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(sid), 10)
		buf = append(buf, `" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>`...)
	}
	if !hasBody {
		bid := pptxAllocShapeID(idAlloc, 3)
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(bid), 10)
		buf = append(buf, `" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>`...)
		if len(bodyParas) > 0 {
			buf = pptxAppendParagraphsXML(buf, bodyParas, addLink, nil, addSound)
		} else {
			buf = append(buf, `<a:p><a:endParaRPr/></a:p>`...)
		}
		buf = append(buf, `</p:txBody></p:sp>`...)
	}
	bodySynced := false
	for _, nel := range slide.NotesElements {
		if nel == nil {
			continue
		}
		elCopy := *nel
		if !bodySynced && strings.EqualFold(strings.TrimSpace(elCopy.Placeholder), "body") {
			if slide.Notes != "" || len(slide.NotesParagraphs) > 0 {
				if len(bodyParas) > 0 {
					elCopy.Paragraphs = bodyParas
				}
			} else if len(elCopy.Paragraphs) == 0 {
				elCopy.Paragraphs = nil
			}
			bodySynced = true
		}
		buf = pptxAppendElementXML(buf, elCopy, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addNotesRawRel, addSlideRel, nil)
	}
	if !hasSldNum {
		nid := pptxAllocShapeID(idAlloc, 4)
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(nid), 10)
		buf = append(buf, `" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="10"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:rPr smtClean="0"/><a:t>‹#›</a:t></a:fld><a:endParaRPr/></a:p></p:txBody></p:sp>`...)
	}
	return append(buf, `</p:spTree></p:cSld></p:notes>`...)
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
			sc := acquireXMLScanner(data)
			defer releaseXMLScanner(sc)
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
					entry := pptxCommentAuthorEntry{
						numID:    numID,
						name:     name,
						initials: initials,
					}
					if li, lok := pptxParseLegacyCommentIdx(sc.attrValue("lastIdx")); lok {
						entry.lastIdx = li
					}
					if ci, cok := parseIntBytes(attrOrEmpty(sc, "clrIdx")); cok && ci >= 0 {
						entry.clrIdx = int(ci)
						entry.hasClrIdx = true
					}
					ctx.legacyAuthors = append(ctx.legacyAuthors, entry)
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
			sc := acquireXMLScanner(data)
			defer releaseXMLScanner(sc)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("author") {
					aid := sc.attrValue("id")
					name := sc.attrValue("name")
					initials := sc.attrValue("initials")
					uid := sc.attrValue("userId")
					pid := sc.attrValue("providerId")
					if aid == "" {
						continue
					}
					if initials == "" {
						initials = pptxAuthorInitials(name)
					}
					authorKey := pptxModernAuthorIdentityKey(name, uid, pid)
					if _, exists := ctx.modernAuthorIDs[authorKey]; !exists {
						ctx.modernAuthorIDs[authorKey] = aid
					}
					if ctx.modernAuthorUsedIDs == nil {
						ctx.modernAuthorUsedIDs = make(map[string]bool)
					}
					ctx.modernAuthorUsedIDs[strings.ToUpper(strings.TrimSpace(aid))] = true
					ctx.modernAuthors = append(ctx.modernAuthors, pptxCommentAuthorEntry{
						id:         aid,
						name:       name,
						initials:   initials,
						userID:     uid,
						providerID: pid,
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
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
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
			if sid >= pptxMinSlideID && sid <= pptxMaxSlideID && sid > meta.maxSlideID {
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
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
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
		if cur[i].Subset || orig[i].Family != cur[i].Family || !strings.EqualFold(orig[i].Style, cur[i].Style) || !bytes.Equal(orig[i].Data, cur[i].Data) {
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
	sc := acquireXMLScanner(openTag)
	defer releaseXMLScanner(sc)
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

// pptxPatchExtLstSection 在<p:extLst>内部精确替换、插入或删除p14:sectionLst扩展并正确展开自闭合<p:extLst/>同时保留其他无关扩展节点
// 入参: extLstBytes 原始<p:extLst>...</p:extLst>或<p:extLst/>字节切片, pfx 主命名空间前缀, secExtXML 新分节扩展节点（空则删除）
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
	extLstBytes = bytes.TrimPrefix(extLstBytes, []byte{0xEF, 0xBB, 0xBF})
	sc := acquireXMLScanner(extLstBytes)
	defer releaseXMLScanner(sc)
	depth := 0
	extLstClose := -1
	selfStart, selfEnd := -1, -1
	selfRawName := ""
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
			if depth == 0 && sc.isLocal("extLst") {
				selfStart = sc.tagStart
				selfEnd = sc.pos
				selfRawName = string(sc.rawName)
			} else if depth == 1 && sc.isLocal("ext") {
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
	if selfStart >= 0 && selfEnd > selfStart {
		slashPos := selfEnd - 1
		for slashPos > selfStart && extLstBytes[slashPos] != '/' {
			slashPos--
		}
		if slashPos > selfStart {
			closeTag := selfRawName
			if closeTag == "" {
				closeTag = pfx + "extLst"
			}
			out := make([]byte, 0, len(extLstBytes)+len(secExtXML)+len(closeTag)+8)
			out = append(out, extLstBytes[:slashPos]...)
			out = append(out, '>')
			out = append(out, secExtXML...)
			out = append(out, "</"...)
			out = append(out, closeTag...)
			out = append(out, '>')
			out = append(out, extLstBytes[selfEnd:]...)
			return out
		}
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

// pptxPatchPresentationXMLChecked 基于xmlScanner对源presentation.xml执行增量补丁并向上返回修改保护哈希错误
// 入参: orig 源presentation.xml原始字节, spec 增量补丁规格
// 返回: []byte 增量补丁后的presentation.xml字节, bool 是否成功完成补丁, error 修改保护哈希错误
func pptxPatchPresentationXMLChecked(orig []byte, spec pptxPresPatchSpec) ([]byte, bool, error) {
	if len(orig) == 0 {
		return nil, false, nil
	}
	orig = bytes.TrimPrefix(orig, []byte{0xEF, 0xBB, 0xBF})
	type xmlSpan struct {
		start int
		end   int
		found bool
	}
	rootStart, rootEnd, rootCloseStart := -1, -1, -1
	pfx := "p:"
	spans := make(map[string]xmlSpan)
	sc := acquireXMLScanner(orig)
	defer releaseXMLScanner(sc)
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
				return nil, false, nil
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
		return nil, false, nil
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
		if spec.firstSlideNum >= 0 && spec.firstSlideNum != 1 {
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
			mid := int64(2147483648) + int64(i)*1024
			if i < len(spec.masterIDs) && spec.masterIDs[i] >= 2147483648 {
				mid = spec.masterIDs[i]
			}
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, `sldMasterId id="`...)
			b = strconv.AppendInt(b, mid, 10)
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
		b = strconv.AppendInt(b, pptxSafeNonNegPtToEMU(spec.width), 10)
		b = append(b, `" cy="`...)
		b = strconv.AppendInt(b, pptxSafeNonNegPtToEMU(spec.height), 10)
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
		b = strconv.AppendInt(b, pptxSafeNonNegPtToEMU(spec.notesWidth), 10)
		b = append(b, `" cy="`...)
		b = strconv.AppendInt(b, pptxSafeNonNegPtToEMU(spec.notesHeight), 10)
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
	if spec.updateDefaultTxStyle {
		defXML := rePrefix(pptxAppendTextStyleXMLWithMedia(nil, "p:defaultTextStyle", spec.defaultTextStyle, pptxDefaultTextStyleXML, spec.addPresMedia))
		if sp, ok := spans["defaultTextStyle"]; ok && sp.found {
			addPatch(sp.start, sp.end, 9, defXML)
		} else if len(defXML) > 0 {
			pos := insertBeforeAny("modifyVerifier", "extLst")
			addPatch(pos, pos, 9, defXML)
		}
	}
	if spec.updateProt {
		rawProtXML, perr := pptxAppendModifyVerifierXMLChecked(nil, spec.prot)
		if perr != nil {
			return nil, false, perr
		}
		protXML := rePrefix(rawProtXML)
		if sp, ok := spans["modifyVerifier"]; ok && sp.found {
			addPatch(sp.start, sp.end, 10, protXML)
		} else if len(protXML) > 0 {
			pos := insertBeforeAny("extLst")
			addPatch(pos, pos, 10, protXML)
		}
	}
	if spec.updateExtLst {
		secExt := pptxBuildSectionLstExtXML(pfx, spec.sections, slideIDs)
		extBody := rePrefix(spec.extLstXML)
		var newExtLst []byte
		if len(secExt) > 0 || len(extBody) > 0 {
			b := make([]byte, 0, len(secExt)+len(extBody)+32)
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, "extLst>"...)
			b = append(b, secExt...)
			b = append(b, extBody...)
			b = append(b, "</"...)
			b = append(b, pfx...)
			newExtLst = append(b, "extLst>"...)
		}
		if sp, ok := spans["extLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 11, newExtLst)
		} else if len(newExtLst) > 0 {
			addPatch(rootCloseStart, rootCloseStart, 11, newExtLst)
		}
	} else if spec.updateSections {
		secExt := pptxBuildSectionLstExtXML(pfx, spec.sections, slideIDs)
		if sp, ok := spans["extLst"]; ok && sp.found {
			newExtLst := pptxPatchExtLstSection(orig[sp.start:sp.end], pfx, secExt)
			addPatch(sp.start, sp.end, 11, newExtLst)
		} else if len(secExt) > 0 {
			newExtLst := pptxPatchExtLstSection(nil, pfx, secExt)
			addPatch(rootCloseStart, rootCloseStart, 11, newExtLst)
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
	return out, true, nil
}

// pptxDetectRootOfficeDocRelType 检测源OPC包根关系是否使用Strict OOXML主文档URI并返回应保留的根关系类型
// 入参: pkg 源OPC容器指针
// 返回: string 检测到的Strict或Transitional主文档根关系URI
func pptxDetectRootOfficeDocRelType(pkg *opcPackage) string {
	if pkg == nil {
		return relTypeOfficeDocument
	}
	rels, err := pkg.partRelsList("")
	if err != nil {
		return relTypeOfficeDocument
	}
	for _, r := range rels {
		if matchRelType(r.Type, relTypeOfficeDocument) {
			low := strings.ToLower(strings.TrimSpace(r.Type))
			if strings.HasPrefix(low, relPrefixStrict) || strings.Contains(low, "purl.oclc.org/ooxml/") {
				return r.Type
			}
		}
	}
	return relTypeOfficeDocument
}

// pptxExplicitStrictDisabled 检测WriteOption列表是否显式调用WithStrictConformance(false)关闭Strict模式
// 入参: opts 写出配置选项切片
// 返回: bool 是否显式关闭Strict模式
func pptxExplicitStrictDisabled(opts []WriteOption) bool {
	probe := writeConfig{strictConformance: true}
	for _, opt := range opts {
		if opt != nil {
			opt(&probe)
		}
	}
	return !probe.strictConformance
}

// pptxIsStandaloneSlidePkg 判断源OPC容器与主部件路径是否属于独立幻灯片(.sldx/.sldm)而非完整演示文稿
// 入参: pkg 源OPC容器指针, presPath 记录的演示文稿主部件路径
// 返回: bool 是否为独立幻灯片包
func pptxIsStandaloneSlidePkg(pkg *opcPackage, presPath string) bool {
	if pkg == nil {
		return false
	}
	cleaned := cleanOPCPartPath(presPath)
	if cleaned == "" {
		return true
	}
	ct := strings.ToLower(strings.TrimSpace(pkg.contentType(cleaned)))
	return ct == strings.ToLower(ctPPTSlide) || ct == strings.ToLower(ctPPTMacroSlide)
}

// pptxIsPresentationRootXML 检查原始XML字节的根元素本地名是否为presentation
// 入参: data XML原始字节切片
// 返回: bool 根元素是否为presentation
func pptxIsPresentationRootXML(data []byte) bool {
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			return sc.isLocal("presentation")
		}
	}
	return false
}

// pptxDowngradeStrictRelType 将ISO/IEC 29500 Strict OOXML关系类型URI降级为Transitional关系类型URI
// 入参: relType 原始关系类型URI
// 返回: string 降级后的关系类型URI
func pptxDowngradeStrictRelType(relType string) string {
	if len(relType) > len(relPrefixStrict) && strings.EqualFold(relType[:len(relPrefixStrict)], relPrefixStrict) {
		return relPrefixTransitional + relType[len(relPrefixStrict):]
	}
	return relType
}

// pptxDowngradeStrictRels 将关系列表中的全部Strict关系类型URI降级为Transitional URI
// 入参: rels 关系列表
// 返回: []opcRel 降级后的关系列表, bool 是否发生修改
func pptxDowngradeStrictRels(rels []opcRel) ([]opcRel, bool) {
	changed := false
	for i := range rels {
		downgraded := pptxDowngradeStrictRelType(rels[i].Type)
		if downgraded != rels[i].Type {
			rels[i].Type = downgraded
			changed = true
		}
	}
	return rels, changed
}

// pptxConvertXMLPartToTransitional 将单个XML部件开始标签中的ISO/IEC 29500 Strict命名空间与graphicData URI降级为Transitional URI并移除主文档根元素的conformance属性
// 入参: data 原始XML字节切片, isMainPart 是否为主文档部件
// 返回: []byte 降级后的XML字节切片, bool 是否发生变更
func pptxConvertXMLPartToTransitional(data []byte, isMainPart bool) ([]byte, bool) {
	if len(data) == 0 {
		return data, false
	}
	type editSpan struct {
		start int
		end   int
		repl  string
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
			gt := bytes.IndexByte(data[i+2:], '>')
			if gt < 0 {
				break
			}
			i += 2 + gt + 1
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
		dropConf := isMainPart && isRoot && (localTag == "document" || localTag == "workbook" || localTag == "presentation")
		for p < n {
			wsStart := p
			for p < n && isXMLSpace(data[p]) {
				p++
			}
			if p >= n {
				break
			}
			if data[p] == '>' {
				p++
				break
			}
			if data[p] == '/' {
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
						if transURI, ok := pptxStrictToTransitionalNS[decoded]; ok {
							edits = append(edits, editSpan{start: valStart, end: valEnd, repl: transURI})
						}
					} else if localTag == "graphicData" && attrName == "uri" {
						decoded := decodeXMLText(data[valStart:valEnd])
						if transURI, ok := pptxStrictToTransitionalNS[decoded]; ok {
							edits = append(edits, editSpan{start: valStart, end: valEnd, repl: transURI})
						}
					} else if dropConf && string(xmlLocalNameBytes(data[anStart:anEnd])) == "conformance" {
						edits = append(edits, editSpan{start: wsStart, end: p, repl: ""})
					}
				}
			}
		}
		i = p
	}
	if len(edits) == 0 {
		return data, false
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

// pptxDowngradeOPCWriterToTransitional 将opcWriter内全部根关系、部件关系、XML部件命名空间与主文档conformance属性统一降级为Transitional OOXML
// 入参: ow 目标OPC内存写出器指针
// 返回: error 读取透传ZIP条目错误
func pptxDowngradeOPCWriterToTransitional(ow *opcWriter) error {
	if ow == nil {
		return nil
	}
	mainNorm := normalizeOPCPartName(findMainDocumentPartFromRootRels(ow.rootRels))
	ow.rootRels, _ = pptxDowngradeStrictRels(ow.rootRels)
	for rp, rels := range ow.partRels {
		ow.partRels[rp], _ = pptxDowngradeStrictRels(rels)
	}
	partLimit := opcMaxPartBytes
	if ow.hasSrcLimits {
		partLimit = ow.srcMaxPartBytes
	} else if ow.srcMaxPartBytes != 0 {
		partLimit = ow.srcMaxPartBytes
	}
	var totalTracker *opcDecompTracker
	if ow.srcMaxTotalBytes >= 0 {
		lim := opcMaxTotalBytes
		if ow.srcMaxTotalBytes > 0 {
			lim = ow.srcMaxTotalBytes
		}
		totalTracker = &opcDecompTracker{
			limit:     lim,
			errPrefix: "opc total decompressed size",
		}
	}
	for i := range ow.parts {
		pt := &ow.parts[i]
		if !isOPCXMLPart(pt.name, pt.contentType) {
			continue
		}
		raw := pt.data
		if pt.hasFastRaw() {
			var readErr error
			raw, readErr = pt.rawZip.readEntryBytesBounded(pt.rawIdx, 0, normalizeOPCPartName(pt.name), partLimit, totalTracker, nil, nil, nil, nil)
			if readErr != nil {
				return readErr
			}
		} else if pt.rawFile != nil {
			var readErr error
			raw, readErr = readOPCZipFileBounded(pt.rawFile, normalizeOPCPartName(pt.name), partLimit, totalTracker, nil)
			if readErr != nil {
				return readErr
			}
		}
		if converted, changed := pptxConvertXMLPartToTransitional(raw, normalizeOPCPartName(pt.name) == mainNorm); changed {
			pt.data = converted
			pt.rawFile = nil
			pt.rawZip = nil
			pt.rawIdx = -1
		}
	}
	return nil
}

// pptxWritePresentation 按上下文取消信号、OPC增量保真与全特性写出规则将Presentation序列化至目标Writer
// 入参: ctx 取消上下文，nil采用Background, p 待写出演示文稿模型, w 目标输出流, opts 可选写出配置项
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
	defer clear(cfg.encryption.Password)
	wPt := p.Width
	if !pptxIsFinite(wPt) || wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := p.Height
	if !pptxIsFinite(hPt) || hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := p.NotesWidth
	if !pptxIsFinite(notesW) || notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := p.NotesHeight
	if !pptxIsFinite(notesH) || notesH <= 0 {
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
		var perr error
		props, perr = opcMergeCustomPropsFromPkgStrict(p.srcPkg, cfg.hasProps, cfg.props)
		if perr != nil {
			return 0, perr
		}
	}
	ow.setProperties(props)
	wctx := newPPTXWriteContext(&pptxOPCWriterAdapter{ow: ow})
	wctx.cancelCtx = ctx
	wctx.embeddedFonts = p.EmbeddedFonts
	standaloneSrc := p.srcPkg != nil && pptxIsStandaloneSlidePkg(p.srcPkg, p.srcPresPath)
	preserve := p.srcPkg != nil && !standaloneSrc && cfg.shouldPreserveOriginal()
	presPart := "ppt/presentation.xml"
	if preserve && p.srcPresPath != "" {
		presPart = cleanOPCPartPath(p.srcPresPath)
	}
	presDir := pptxPartDirPrefix(presPart)
	presDirLow := strings.ToLower(presDir)
	wctx.setRootDir(presDir)
	wctx.hasPreservedPkg = preserve
	if preserve {
		wctx.preservedPkg = p.srcPkg
	}
	subPathOf := func(low string) (string, bool) {
		if presDirLow != "" && strings.HasPrefix(low, presDirLow) {
			return low[len(presDirLow):], true
		}
		if presDirLow == "" {
			return low, true
		}
		if strings.HasPrefix(low, "ppt/") {
			return low[4:], true
		}
		return "", false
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
	maxThemeNum := 0
	themeDirty := !preserve || !p.hasOrigMetaSnap || pptxThemeFingerprint(p.Theme) != p.origThemeSnap
	themeVarsDirty := !preserve || !p.hasOrigMetaSnap || pptxThemeVariantsFingerprint(p.ThemeVariants) != p.origThemeVarsSnap
	mastersDirty := !preserve || !p.hasOrigMetaSnap || pptxMastersFingerprint(p.Masters) != p.origMastersSnap
	tableStylesDirty := !preserve || !p.hasOrigMetaSnap || pptxTableStylesFingerprint(p.TableStyles, p.DefaultTableStyleID) != p.origTableStylesSnap
	presPropsDirty := !preserve || !p.hasOrigMetaSnap || pptxPresPropsFingerprint(p.PresentationProperties) != p.origPresPropsSnap
	viewPropsDirty := !preserve || !p.hasOrigMetaSnap || pptxViewPropsFingerprint(p.ViewProperties) != p.origViewPropsSnap
	sectionsDirty := !preserve || !p.hasOrigMetaSnap || pptxSectionsFingerprint(p.Sections) != p.origSectionsSnap
	custShowsDirty := !preserve || !p.hasOrigMetaSnap || pptxCustomShowsFingerprint(p.CustomShows) != p.origCustShowsSnap
	notesMasterDirty := !preserve || !p.hasOrigMetaSnap || pptxNotesMasterFingerprint(p.NotesMaster) != p.origNotesMasterSnap
	handoutMasterDirty := !preserve || !p.hasOrigMetaSnap || pptxHandoutMasterFingerprint(p.HandoutMaster) != p.origHandoutMasterSnap
	defTxStyleDirty := !preserve || !p.hasOrigMetaSnap || pptxDefaultTextStyleFingerprint(p.DefaultTextStyle) != p.origDefTxStyleSnap
	extLstDirty := !preserve || !p.hasOrigMetaSnap || sha256.Sum256(p.extLstXML) != p.origExtLstSnap
	if preserve {
		if srcCT := p.srcPkg.contentType(presPart); srcCT != "" {
			mainCT = srcCT
		}
		pptxSeedWriteContextFromPkg(wctx, p.srcPkg)
		if p.personalInfoStripped {
			origLegacyAuthorsPath = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeCommentAuthors, "/commentAuthors")
			if origLegacyAuthorsPath == "" && p.srcPkg.hasPart("ppt/commentAuthors.xml") {
				origLegacyAuthorsPath = "ppt/commentAuthors.xml"
			}
			origModernAuthorsPath = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeModernAuthors, "/authors")
			if origModernAuthorsPath == "" && p.srcPkg.hasPart("ppt/authors.xml") {
				origModernAuthorsPath = "ppt/authors.xml"
			}
		} else {
			origLegacyAuthorsPath, origModernAuthorsPath = pptxSeedCommentAuthorsFromPkg(wctx, p.srcPkg, presPart)
		}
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
			sub, okSub := subPathOf(low)
			if !okSub {
				continue
			}
			base := strings.TrimSuffix(path.Base(low), path.Ext(low))
			if strings.HasPrefix(sub, "slides/slide") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "slide")); err == nil && v > maxSlidePartNum {
					maxSlidePartNum = v
				}
			} else if strings.HasPrefix(sub, "notesslides/notesslide") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "notesslide")); err == nil && v > maxNotesPartNum {
					maxNotesPartNum = v
				}
			} else if strings.HasPrefix(sub, "theme/theme") && !strings.HasPrefix(sub, "theme/themeoverride") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "theme")); err == nil && v > maxThemeNum {
					maxThemeNum = v
				}
			}
		}
	}
	srcStrict := p.srcPkg != nil && p.srcPkg.isStrictOOXML()
	strictDisabled := pptxExplicitStrictDisabled(opts)
	wantStrict := cfg.strictConformance || (srcStrict && !strictDisabled)
	downgradeStrict := srcStrict && strictDisabled && !cfg.strictConformance
	rootOfficeRelType := relTypeOfficeDocument
	if wantStrict {
		rootOfficeRelType = relTypeStrictOfficeDocument
		if p.srcPkg != nil {
			if det := pptxDetectRootOfficeDocRelType(p.srcPkg); det != relTypeOfficeDocument {
				rootOfficeRelType = det
			}
		}
	}
	ow.addRootRel("rId1", rootOfficeRelType, presPart)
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
	var masterIDs []int64
	var layoutPathByPtr map[*SlideLayout]string
	layoutPathByName := make(map[string]string)
	defaultLayoutPath := presDir + "slideLayouts/slideLayout1.xml"
	usePreservedMasters := false
	writtenManagedParts := make(map[string]bool)
	notesMasterRelID := ""
	handoutMasterRelID := ""
	themeSeq := maxThemeNum
	preservedNHThemes := make(map[string]bool)
	if preserve {
		if !notesMasterDirty && origNotesMasterPart != "" {
			if tp := pptxFindRelBySuffix(p.srcPkg, origNotesMasterPart, relTypeTheme, "/theme"); tp != "" {
				preservedNHThemes[normalizeOPCPartName(tp)] = true
			}
			if op := pptxFindRelBySuffix(p.srcPkg, origNotesMasterPart, relTypeThemeOverride, "/themeOverride"); op != "" {
				preservedNHThemes[normalizeOPCPartName(op)] = true
			}
		}
		if !handoutMasterDirty && origHandoutMasterPart != "" {
			if tp := pptxFindRelBySuffix(p.srcPkg, origHandoutMasterPart, relTypeTheme, "/theme"); tp != "" {
				preservedNHThemes[normalizeOPCPartName(tp)] = true
			}
			if op := pptxFindRelBySuffix(p.srcPkg, origHandoutMasterPart, relTypeThemeOverride, "/themeOverride"); op != "" {
				preservedNHThemes[normalizeOPCPartName(op)] = true
			}
		}
	}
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
		if themeVarsDirty {
			skipPresRels[pptxRelTypeThemeVariantManager] = true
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
			for _, m := range p.Masters {
				if m == nil {
					continue
				}
				for _, ly := range m.Layouts {
					if ly != nil && ly.partPath != "" {
						if wctx.layoutMasterClrMap == nil {
							wctx.layoutMasterClrMap = make(map[string]map[string]string)
						}
						wctx.layoutMasterClrMap[normalizeOPCPartName(ly.partPath)] = m.ColorMap
					}
				}
			}
			if fp := pptxFirstLayoutPartPath(p.Masters); fp != "" && p.srcPkg.hasPart(fp) {
				defaultLayoutPath = fp
			} else {
				for _, pt := range p.srcPkg.listParts() {
					low := strings.ToLower(cleanOPCPartPath(pt))
					if sub, okSub := subPathOf(low); okSub && strings.HasPrefix(sub, "slidelayouts/") && strings.HasSuffix(low, ".xml") {
						defaultLayoutPath = cleanOPCPartPath(pt)
						break
					}
				}
			}
		}
	}
	activeThemePart := ""
	if usePreservedMasters {
		if origThemePart != "" && p.srcPkg.hasPart(origThemePart) {
			activeThemePart = pptxExactPartPath(p.srcPkg, origThemePart)
		} else if len(p.Masters) > 0 && p.Masters[0] != nil && p.Masters[0].themePath != "" && p.srcPkg.hasPart(p.Masters[0].themePath) {
			activeThemePart = pptxExactPartPath(p.srcPkg, p.Masters[0].themePath)
		} else if p.srcPkg != nil {
			for _, pt := range p.srcPkg.listParts() {
				low := strings.ToLower(cleanOPCPartPath(pt))
				if sub, okSub := subPathOf(low); okSub && strings.HasPrefix(sub, "theme/theme") && !strings.HasPrefix(sub, "theme/themeoverride") && strings.HasSuffix(low, ".xml") {
					activeThemePart = cleanOPCPartPath(pt)
					break
				}
			}
		}
	}
	allocFreshPreservedTheme := func() string {
		for {
			themeSeq++
			cand := presDir + "theme/theme" + strconv.Itoa(themeSeq) + ".xml"
			if !writtenManagedParts[cand] && (p.srcPkg == nil || !p.srcPkg.hasPart(cand)) && !preservedNHThemes[normalizeOPCPartName(cand)] {
				return cand
			}
		}
	}
	if usePreservedMasters && themeDirty {
		themeBytes := pptxMarshalThemeBytes(p.Theme)
		defaultMasterPart := ""
		if len(p.Masters) > 0 && p.Masters[0] != nil && p.Masters[0].partPath != "" && p.srcPkg.hasPart(p.Masters[0].partPath) {
			defaultMasterPart = pptxExactPartPath(p.srcPkg, p.Masters[0].partPath)
		}
		var srcMasterParts []string
		for _, r := range ow.partRels[cleanOPCPartPath(presPart)] {
			if pptxRelMatches(r.Type, pptxRelTypeSlideMaster, "/slideMaster") && r.Target != "" && !strings.EqualFold(r.TargetMode, "External") {
				if mp := p.srcPkg.resolveTarget(presPart, r.Target); mp != "" {
					exactMP := pptxExactPartPath(p.srcPkg, mp)
					srcMasterParts = append(srcMasterParts, exactMP)
					if defaultMasterPart == "" {
						defaultMasterPart = exactMP
					}
				}
			}
		}
		otherThemeParts := make(map[string]bool, len(preservedNHThemes)+len(srcMasterParts))
		for tp := range preservedNHThemes {
			otherThemeParts[tp] = true
		}
		defMasterNorm := normalizeOPCPartName(defaultMasterPart)
		for _, mp := range srcMasterParts {
			if normalizeOPCPartName(mp) == defMasterNorm {
				continue
			}
			if tp := pptxFindRelBySuffix(p.srcPkg, mp, relTypeTheme, "/theme"); tp != "" {
				otherThemeParts[normalizeOPCPartName(tp)] = true
			}
		}
		masterThemePart := ""
		if len(p.Masters) > 0 && p.Masters[0] != nil && p.Masters[0].themePath != "" {
			masterThemePart = pptxExactPartPath(p.srcPkg, p.Masters[0].themePath)
		} else if defaultMasterPart != "" {
			if tp := pptxFindRelBySuffix(p.srcPkg, defaultMasterPart, relTypeTheme, "/theme"); tp != "" {
				masterThemePart = pptxExactPartPath(p.srcPkg, tp)
			}
		}
		presThemePart := ""
		if origThemePart != "" {
			presThemePart = pptxExactPartPath(p.srcPkg, origThemePart)
		}
		rebindPresTheme := func(newTheme string) {
			cleanPres := cleanOPCPartPath(presPart)
			cur := ow.partRels[cleanPres]
			reusedRID := ""
			kept := cur[:0]
			for _, r := range cur {
				if pptxRelMatches(r.Type, relTypeTheme, "/theme") {
					if reusedRID == "" {
						reusedRID = r.ID
					}
					continue
				}
				kept = append(kept, r)
			}
			ow.partRels[cleanPres] = kept
			if reusedRID == "" {
				reusedRID = allocPresRID()
			}
			ow.addPartRel(presPart, reusedRID, relTypeTheme, pptxResolveRelativeTarget(presPart, "/"+newTheme, "", presPart))
		}
		rebindDefaultMasterTheme := func(newTheme string) error {
			if defaultMasterPart == "" || !p.srcPkg.hasPart(defaultMasterPart) {
				return nil
			}
			mRaw, mErr := p.srcPkg.readPart(defaultMasterPart)
			if mErr != nil {
				return mErr
			}
			mCT := p.srcPkg.contentType(defaultMasterPart)
			if mCT == "" {
				mCT = pptxCTSlideMaster
			}
			ow.addPart(defaultMasterPart, mCT, mRaw)
			writtenManagedParts[defaultMasterPart] = true
			if err := ow.mergePreservedPartRels(p.srcPkg, defaultMasterPart, map[string]bool{relTypeTheme: true}); err != nil {
				return err
			}
			themeRID := ""
			usedMIDs := make(map[string]bool)
			for _, r := range ow.partRels[cleanOPCPartPath(defaultMasterPart)] {
				usedMIDs[r.ID] = true
			}
			if srcMRels, rerr := p.srcPkg.partRelsList(defaultMasterPart); rerr == nil {
				for _, r := range srcMRels {
					if pptxRelMatches(r.Type, relTypeTheme, "/theme") && r.ID != "" && !usedMIDs[r.ID] {
						themeRID = r.ID
						break
					}
				}
			}
			if themeRID == "" {
				themeRID = nextAvailableRelID(ow.partRels[cleanOPCPartPath(defaultMasterPart)])
			}
			ow.addPartRel(defaultMasterPart, themeRID, relTypeTheme, pptxResolveRelativeTarget(defaultMasterPart, "/"+newTheme, "", defaultMasterPart))
			return nil
		}
		masterThemeNorm := normalizeOPCPartName(masterThemePart)
		presThemeNorm := normalizeOPCPartName(presThemePart)
		switch {
		case masterThemeNorm != "":
			if otherThemeParts[masterThemeNorm] {
				freshTheme := allocFreshPreservedTheme()
				ow.addPart(freshTheme, pptxCTTheme, themeBytes)
				writtenManagedParts[freshTheme] = true
				activeThemePart = freshTheme
				if err := rebindDefaultMasterTheme(freshTheme); err != nil {
					return 0, err
				}
				rebindPresTheme(freshTheme)
			} else {
				ow.addPart(masterThemePart, pptxCTTheme, themeBytes)
				writtenManagedParts[masterThemePart] = true
				activeThemePart = masterThemePart
				if presThemeNorm == "" {
					rebindPresTheme(masterThemePart)
				} else if presThemeNorm != masterThemeNorm {
					if otherThemeParts[presThemeNorm] {
						rebindPresTheme(masterThemePart)
					} else {
						ow.addPart(presThemePart, pptxCTTheme, themeBytes)
						writtenManagedParts[presThemePart] = true
					}
				}
			}
		case presThemeNorm != "":
			if otherThemeParts[presThemeNorm] {
				freshTheme := allocFreshPreservedTheme()
				ow.addPart(freshTheme, pptxCTTheme, themeBytes)
				writtenManagedParts[freshTheme] = true
				activeThemePart = freshTheme
				rebindPresTheme(freshTheme)
				if err := rebindDefaultMasterTheme(freshTheme); err != nil {
					return 0, err
				}
			} else {
				ow.addPart(presThemePart, pptxCTTheme, themeBytes)
				writtenManagedParts[presThemePart] = true
				activeThemePart = presThemePart
			}
		default:
			freshTheme := allocFreshPreservedTheme()
			ow.addPart(freshTheme, pptxCTTheme, themeBytes)
			writtenManagedParts[freshTheme] = true
			activeThemePart = freshTheme
			rebindPresTheme(freshTheme)
			if err := rebindDefaultMasterTheme(freshTheme); err != nil {
				return 0, err
			}
		}
	}
	if !usePreservedMasters {
		var mainThemePart string
		var wroteThemeSeq int
		var merr error
		masterRelIDs, masterIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, mainThemePart, wroteThemeSeq, merr = pptxWriteMastersAndLayoutsToSink(wctx, presPart, p.Masters, p.Theme, pageBounds, allocPresRID, preservedNHThemes)
		if merr != nil {
			return 0, merr
		}
		activeThemePart = mainThemePart
		if wroteThemeSeq > themeSeq {
			themeSeq = wroteThemeSeq
		}
	}
	if notesMasterDirty || handoutMasterDirty {
		var nmArg *SlideNotesMaster
		var hmArg *SlideHandoutMaster
		if notesMasterDirty {
			nmArg = p.NotesMaster
		}
		if handoutMasterDirty {
			hmArg = p.HandoutMaster
		}
		if activeThemePart == "" && ((nmArg != nil && nmArg.Theme == nil) || (hmArg != nil && hmArg.Theme == nil)) {
			fallbackTheme := allocFreshPreservedTheme()
			ow.addPart(fallbackTheme, pptxCTTheme, pptxMarshalThemeBytes(nil))
			writtenManagedParts[fallbackTheme] = true
			activeThemePart = fallbackTheme
		}
		nhOpts := pptxNotesHandoutWriteOpts{
			defaultThemePart: activeThemePart,
			reservedThemes:   preservedNHThemes,
		}
		if preserve && origNotesMasterPart != "" {
			nhOpts.notesMasterPart = pptxExactPartPath(p.srcPkg, origNotesMasterPart)
		}
		if preserve && origHandoutMasterPart != "" {
			nhOpts.handoutMasterPart = pptxExactPartPath(p.srcPkg, origHandoutMasterPart)
		}
		nmRID, hmRID, nhErr := pptxWriteNotesAndHandoutMastersToSink(wctx, presPart, nmArg, hmArg, notesBounds, &themeSeq, allocPresRID, nhOpts)
		if nhErr != nil {
			return 0, nhErr
		}
		if notesMasterDirty {
			notesMasterRelID = nmRID
			if nmArg != nil {
				writtenNM := nhOpts.notesMasterPart
				if writtenNM == "" {
					writtenNM = presDir + "notesMasters/notesMaster1.xml"
				}
				writtenManagedParts[writtenNM] = true
			}
		}
		if handoutMasterDirty {
			handoutMasterRelID = hmRID
			if hmArg != nil {
				writtenHM := nhOpts.handoutMasterPart
				if writtenHM == "" {
					writtenHM = presDir + "handoutMasters/handoutMaster1.xml"
				}
				writtenManagedParts[writtenHM] = true
			}
		}
	}
	if presPropsDirty {
		ppPart := presDir + "presProps.xml"
		if preserve && origPresPropsPart != "" {
			ppPart = pptxExactPartPath(p.srcPkg, origPresPropsPart)
		}
		ow.addPart(ppPart, pptxCTPresProps, pptxBuildPresPropsXML(p.PresentationProperties))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypePresProps, pptxResolveRelativeTarget(presPart, "/"+ppPart, "", presPart))
		writtenManagedParts[ppPart] = true
	}
	if viewPropsDirty {
		vpPart := presDir + "viewProps.xml"
		if preserve && origViewPropsPart != "" {
			vpPart = pptxExactPartPath(p.srcPkg, origViewPropsPart)
		}
		ow.addPart(vpPart, pptxCTViewProps, pptxBuildViewPropsXML(p.ViewProperties))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypeViewProps, pptxResolveRelativeTarget(presPart, "/"+vpPart, "", presPart))
		writtenManagedParts[vpPart] = true
	}
	if tableStylesDirty {
		tsPart := presDir + "tableStyles.xml"
		if preserve && origTableStylesPart != "" {
			tsPart = pptxExactPartPath(p.srcPkg, origTableStylesPart)
		}
		ow.addPart(tsPart, pptxCTTableStyles, pptxBuildTableStylesBytes(p.TableStyles, p.DefaultTableStyleID))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypeTableStyles, pptxResolveRelativeTarget(presPart, "/"+tsPart, "", presPart))
		writtenManagedParts[tsPart] = true
	}
	if themeVarsDirty && len(p.ThemeVariants) > 0 {
		tvParts, tvErr := pptxWriteThemeVariantsToSink(wctx, presPart, p.ThemeVariants, wPt, hPt, allocPresRID)
		if tvErr != nil {
			return 0, tvErr
		}
		for _, pt := range tvParts {
			writtenManagedParts[pt] = true
		}
	}
	nextSlideID := int64(pptxMinSlideID)
	if origMeta.maxSlideID >= pptxMinSlideID && origMeta.maxSlideID < pptxMaxSlideID {
		nextSlideID = origMeta.maxSlideID + 1
	}
	usedSlideIDs := make(map[int64]bool, len(p.Slides))
	allocSlideID := func(prefer int64) (int64, error) {
		return pptxAllocValidSlideID(prefer, &nextSlideID, usedSlideIDs)
	}
	allocSlideRID := func(prefer string) string {
		if prefer != "" && !usedPresRIDs[prefer] {
			usedPresRIDs[prefer] = true
			return prefer
		}
		return allocPresRID()
	}
	type plannedSlide struct {
		sl             *Slide
		slideNum       int
		normSrc        string
		canPassthrough bool
		slidePart      string
		notesPart      string
		sid            int64
		srid           string
	}
	plans := make([]plannedSlide, 0, len(p.Slides))
	slideEntries := make([]pptxPresSlideEntry, 0, len(p.Slides))
	slideRelIDs := make([]string, 0, len(p.Slides))
	slideIDs := make([]int64, 0, len(p.Slides))
	usedOrigSlideParts := make(map[string]bool)
	keptOrigSlideParts := make(map[string]bool)
	origNormToFinalPart := make(map[string]string, len(p.Slides))
	jumpNormToFinalPart := make(map[string]string, len(p.Slides))
	finalSlideParts := make(map[string]bool, len(p.Slides))
	wctx.slideIDByNorm = make(map[string]int64, len(p.Slides))
	wctx.origSlideIDToFinal = make(map[int64]int64, len(p.Slides))
	wctx.deadOrigSlideIDs = make(map[int64]bool)
	fpCache := newPPTXMediaDigestCache()
	slideNum := 0
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		slideNum++
		normSrc := normalizeOPCPartName(sl.srcPartPath)
		origSlide, hasOrigSlide := origMeta.slidesByNorm[normSrc]
		canPassthrough := preserve && !notesMasterDirty && !(p.personalInfoStripped && len(sl.Comments) > 0) && sl.hasOrigSnap && normSrc != "" &&
			p.srcPkg.hasPart(sl.srcPartPath) && !usedOrigSlideParts[normSrc] &&
			pptxSlideFingerprintWithCache(sl, fpCache) == sl.origSnap
		var slidePart string
		var notesPart string
		var prefID int64
		prefRID := ""
		if canPassthrough {
			usedOrigSlideParts[normSrc] = true
			keptOrigSlideParts[normSrc] = true
			slidePart = pptxExactPartPath(p.srcPkg, sl.srcPartPath)
			if hasOrigSlide {
				prefID = origSlide.id
				prefRID = origSlide.rid
			}
		} else if preserve && normSrc != "" && p.srcPkg.hasPart(sl.srcPartPath) && !usedOrigSlideParts[normSrc] {
			usedOrigSlideParts[normSrc] = true
			slidePart = pptxExactPartPath(p.srcPkg, sl.srcPartPath)
			if hasOrigSlide {
				prefID = origSlide.id
				prefRID = origSlide.rid
			}
			maxNotesPartNum++
			notesPart = presDir + "notesSlides/notesSlide" + strconv.Itoa(maxNotesPartNum) + ".xml"
		} else if preserve {
			maxSlidePartNum++
			slidePart = presDir + "slides/slide" + strconv.Itoa(maxSlidePartNum) + ".xml"
			maxNotesPartNum++
			notesPart = presDir + "notesSlides/notesSlide" + strconv.Itoa(maxNotesPartNum) + ".xml"
		} else {
			slidePart = presDir + "slides/slide" + strconv.Itoa(slideNum) + ".xml"
			notesPart = presDir + "notesSlides/notesSlide" + strconv.Itoa(slideNum) + ".xml"
		}
		sid, sidErr := allocSlideID(prefID)
		if sidErr != nil {
			return 0, sidErr
		}
		srid := allocSlideRID(prefRID)
		slideEntries = append(slideEntries, pptxPresSlideEntry{id: sid, rid: srid})
		slideRelIDs = append(slideRelIDs, srid)
		slideIDs = append(slideIDs, sid)
		if normSrc != "" {
			if _, exists := origNormToFinalPart[normSrc]; !exists {
				origNormToFinalPart[normSrc] = slidePart
			}
		}
		if normJump := normalizeOPCPartName(sl.jumpPartPath); normJump != "" {
			if _, exists := jumpNormToFinalPart[normJump]; !exists {
				jumpNormToFinalPart[normJump] = slidePart
			}
		}
		finalSlideParts[normalizeOPCPartName(slidePart)] = true
		wctx.slideIDByNorm[normalizeOPCPartName(slidePart)] = sid
		if sl.origSlideID >= pptxMinSlideID {
			if _, exists := wctx.origSlideIDToFinal[sl.origSlideID]; !exists {
				wctx.origSlideIDToFinal[sl.origSlideID] = sid
			}
		}
		plans = append(plans, plannedSlide{
			sl:             sl,
			slideNum:       slideNum,
			normSrc:        normSrc,
			canPassthrough: canPassthrough,
			slidePart:      slidePart,
			notesPart:      notesPart,
			sid:            sid,
			srid:           srid,
		})
	}
	for normS, origEntry := range origMeta.slidesByNorm {
		if origEntry.id < pptxMinSlideID {
			continue
		}
		if mapped, alive := origNormToFinalPart[normS]; alive {
			if finalSID, ok := wctx.slideIDByNorm[normalizeOPCPartName(mapped)]; ok && finalSID >= pptxMinSlideID {
				wctx.origSlideIDToFinal[origEntry.id] = finalSID
			}
		} else {
			wctx.deadOrigSlideIDs[origEntry.id] = true
		}
	}
	if len(p.Sections) > 0 {
		slidePartByIdx := make(map[int]string, len(plans))
		planPos := 0
		for i, sl := range p.Slides {
			if sl != nil && planPos < len(plans) {
				slidePartByIdx[i] = plans[planPos].slidePart
				planPos++
			}
		}
		wctx.sectionFirstSlideIDs = make(map[string]string, len(p.Sections))
		for _, sec := range p.Sections {
			secKey := strings.ToUpper(strings.TrimSpace(sec.ID))
			if secKey == "" {
				continue
			}
			for _, si := range sec.SlideIndices {
				if sp, ok := slidePartByIdx[si]; ok && sp != "" {
					wctx.sectionFirstSlideIDs[secKey] = sp
					break
				}
			}
		}
	}
	wctx.resolveSlideJump = func(uri string) (string, bool) {
		resolvedPart := pptxResolveInternalSlidePartPath(uri, presDir)
		resolvedNorm := normalizeOPCPartName(resolvedPart)
		norm := normalizeOPCPartName(uri)
		if resolvedNorm == "" {
			resolvedNorm = norm
		}
		if resolvedNorm == "" {
			return "", false
		}
		if mapped, ok := jumpNormToFinalPart[resolvedNorm]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
			return mapped, true
		}
		if norm != "" && norm != resolvedNorm {
			if mapped, ok := jumpNormToFinalPart[norm]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
				return mapped, true
			}
		}
		if mapped, ok := origNormToFinalPart[resolvedNorm]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
			return mapped, true
		}
		if norm != "" && norm != resolvedNorm {
			if mapped, ok := origNormToFinalPart[norm]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
				return mapped, true
			}
		}
		if preserve {
			if _, wasOrig := origMeta.slidesByNorm[resolvedNorm]; wasOrig {
				return "", false
			}
			if norm != "" && norm != resolvedNorm {
				if _, wasOrig := origMeta.slidesByNorm[norm]; wasOrig {
					return "", false
				}
			}
		}
		if finalSlideParts[resolvedNorm] {
			return resolvedPart, true
		}
		if norm != "" && norm != resolvedNorm && finalSlideParts[norm] {
			if clean := cleanOPCPartPath(uri); clean != "" && normalizeOPCPartName(clean) == norm {
				return clean, true
			}
			return resolvedPart, true
		}
		if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(plans) {
			return plans[n-1].slidePart, true
		}
		return "", false
	}
	resolveTargetLayout := func(sl *Slide) string {
		targetLayout := defaultLayoutPath
		if usePreservedMasters {
			refValid := false
			if sl.layoutRef != nil && len(p.Masters) > 0 {
				for _, m := range p.Masters {
					if m == nil {
						continue
					}
					for _, ly := range m.Layouts {
						if ly == sl.layoutRef {
							refValid = true
							break
						}
					}
					if refValid {
						break
					}
				}
			} else if sl.layoutRef != nil && len(p.Masters) == 0 {
				refValid = true
			}
			if refValid && sl.layoutRef.partPath != "" && p.srcPkg.hasPart(sl.layoutRef.partPath) {
				targetLayout = pptxExactPartPath(p.srcPkg, sl.layoutRef.partPath)
			} else if sl.layoutPath != "" && p.srcPkg.hasPart(sl.layoutPath) {
				targetLayout = pptxExactPartPath(p.srcPkg, sl.layoutPath)
			} else if sl.LayoutName != "" {
				if mp := pptxMatchLayoutPartPath(p.Masters, sl.LayoutName); mp != "" && p.srcPkg.hasPart(mp) {
					targetLayout = pptxExactPartPath(p.srcPkg, mp)
				}
			}
			return pptxExactPartPath(p.srcPkg, targetLayout)
		}
		matched := false
		if sl.layoutRef != nil && layoutPathByPtr != nil {
			if mapped, ok := layoutPathByPtr[sl.layoutRef]; ok {
				targetLayout = mapped
				matched = true
			}
		}
		if !matched && sl.layoutPath != "" {
			pathKey := strings.ToLower(cleanOPCPartPath(sl.layoutPath))
			if sl.LayoutName != "" {
				if mapped, ok := layoutPathByName[pathKey+"|name:"+strings.ToLower(sl.LayoutName)]; ok {
					targetLayout = mapped
					matched = true
				}
			}
			if !matched {
				if mapped, ok := layoutPathByName[pathKey]; ok {
					targetLayout = mapped
					matched = true
				}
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
		return targetLayout
	}
	processedPassthroughNotes := make(map[string]bool)
	for _, pl := range plans {
		if err := ctx.Err(); err != nil {
			return 0, err
		}
		if pl.canPassthrough {
			relTarget := pptxResolveRelativeTarget(presPart, "/"+pl.slidePart, "", presPart)
			ow.addPartRel(presPart, pl.srid, pptxRelTypeSlide, relTarget)
			if srcRels, rerr := p.srcPkg.partRelsList(pl.slidePart); rerr == nil && len(srcRels) > 0 {
				deadRIDs := make(map[string]bool)
				remapTargets := make(map[string]string)
				expectedLayoutRel := ""
				if !usePreservedMasters {
					targetLayout := resolveTargetLayout(pl.sl)
					expectedLayoutRel = pptxResolveRelativeTarget(pl.slidePart, "/"+cleanOPCPartPath(targetLayout), "", pl.slidePart)
				}
				foundLayoutRel := false
				for _, r := range srcRels {
					if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
						continue
					}
					if !usePreservedMasters && pptxRelMatches(r.Type, pptxRelTypeSlideLayout, "/slideLayout") {
						foundLayoutRel = true
						if expectedLayoutRel != "" && r.Target != expectedLayoutRel {
							remapTargets[r.ID] = expectedLayoutRel
						}
						continue
					}
					if pptxRelMatches(r.Type, relTypeNotesSlide, "/notesSlide") {
						notesPart := pptxExactPartPath(p.srcPkg, p.srcPkg.resolveTarget(pl.slidePart, r.Target))
						normNotes := normalizeOPCPartName(notesPart)
						if normNotes != "" && !processedPassthroughNotes[normNotes] && p.srcPkg.hasPart(notesPart) {
							processedPassthroughNotes[normNotes] = true
							if notesRels, nrerr := p.srcPkg.partRelsList(notesPart); nrerr == nil && len(notesRels) > 0 {
								notesDeadRIDs := make(map[string]bool)
								notesRemapTargets := make(map[string]string)
								for _, nr := range notesRels {
									if nr.Target == "" || strings.EqualFold(nr.TargetMode, "External") {
										continue
									}
									if !pptxRelMatches(nr.Type, pptxRelTypeSlide, "/slide") {
										continue
									}
									absNTgt := cleanOPCPartPath(p.srcPkg.resolveTarget(notesPart, nr.Target))
									normNTgt := normalizeOPCPartName(absNTgt)
									if mapped, ok := origNormToFinalPart[normNTgt]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
										newRel := pptxResolveRelativeTarget(notesPart, "/"+mapped, "", notesPart)
										if newRel != nr.Target {
											notesRemapTargets[nr.ID] = newRel
										}
									} else if _, wasOrig := origMeta.slidesByNorm[normNTgt]; wasOrig || !finalSlideParts[normNTgt] {
										notesDeadRIDs[nr.ID] = true
									}
								}
								if len(notesDeadRIDs) > 0 || len(notesRemapTargets) > 0 {
									rawNotes, nrerr := p.srcPkg.readPart(notesPart)
									if nrerr != nil {
										return 0, nrerr
									}
									if len(notesDeadRIDs) > 0 {
										rawNotes, _ = pptxStripDeadHyperlinkActionsXML(rawNotes, notesDeadRIDs)
									}
									nCT := p.srcPkg.contentType(notesPart)
									if nCT == "" {
										nCT = pptxCTNotesSlide
									}
									ow.addPart(notesPart, nCT, rawNotes)
									writtenManagedParts[notesPart] = true
									for _, nr := range notesRels {
										if notesDeadRIDs[nr.ID] {
											continue
										}
										ntgt := nr.Target
										if nt, ok := notesRemapTargets[nr.ID]; ok {
											ntgt = nt
										}
										ow.addPartRelWithMode(notesPart, nr.ID, nr.Type, ntgt, nr.TargetMode)
									}
								}
							}
						}
						continue
					}
					if !pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
						continue
					}
					absTgt := cleanOPCPartPath(p.srcPkg.resolveTarget(pl.slidePart, r.Target))
					normTgt := normalizeOPCPartName(absTgt)
					if mapped, ok := origNormToFinalPart[normTgt]; ok && finalSlideParts[normalizeOPCPartName(mapped)] {
						newRel := pptxResolveRelativeTarget(pl.slidePart, "/"+mapped, "", pl.slidePart)
						if newRel != r.Target {
							remapTargets[r.ID] = newRel
						}
					} else if _, wasOrig := origMeta.slidesByNorm[normTgt]; wasOrig || !finalSlideParts[normTgt] {
						deadRIDs[r.ID] = true
					}
				}
				needAddLayoutRel := !usePreservedMasters && !foundLayoutRel && expectedLayoutRel != ""
				if len(deadRIDs) > 0 || len(remapTargets) > 0 || needAddLayoutRel {
					rawSlide, rerr := p.srcPkg.readPart(pl.slidePart)
					if rerr != nil {
						return 0, rerr
					}
					if len(deadRIDs) > 0 {
						rawSlide, _ = pptxStripDeadHyperlinkActionsXML(rawSlide, deadRIDs)
					}
					sCT := p.srcPkg.contentType(pl.slidePart)
					if sCT == "" {
						sCT = pptxCTSlide
					}
					ow.addPart(pl.slidePart, sCT, rawSlide)
					writtenManagedParts[pl.slidePart] = true
					for _, r := range srcRels {
						if deadRIDs[r.ID] {
							continue
						}
						tgt := r.Target
						if nt, ok := remapTargets[r.ID]; ok {
							tgt = nt
						}
						ow.addPartRelWithMode(pl.slidePart, r.ID, r.Type, tgt, r.TargetMode)
					}
					if needAddLayoutRel {
						layoutRID := nextAvailableRelID(ow.partRels[cleanOPCPartPath(pl.slidePart)])
						ow.addPartRel(pl.slidePart, layoutRID, pptxRelTypeSlideLayout, expectedLayoutRel)
					}
				}
			}
			continue
		}
		sl := pl.sl
		targetLayout := resolveTargetLayout(sl)
		relLayoutTarget := pptxResolveRelativeTarget(pl.slidePart, "/"+cleanOPCPartPath(targetLayout), "", pl.slidePart)
		if err := pptxWriteSlidePartAt(wctx, *sl, pl.slidePart, pl.notesPart, pl.slideNum, pl.sid, presPart, pl.srid, relLayoutTarget, pageBounds); err != nil {
			return 0, err
		}
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	wroteLegacyAuthorsPart := ""
	wroteModernAuthorsPart := ""
	if wctx.wroteLegacyComments && len(wctx.legacyAuthors) > 0 {
		targetPart := presDir + "commentAuthors.xml"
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
		targetPart := presDir + "authors.xml"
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
		var usedByFamily map[string]map[rune]bool
		var usedRunes map[rune]bool
		for _, ef := range p.EmbeddedFonts {
			if ef.Subset {
				usedByFamily = CollectUsedRunesByFamily(p)
				usedRunes = pptxCollectPresentationRunes(p.Slides, p.Masters, p.NotesMaster, p.HandoutMaster)
				break
			}
		}
		var ferr error
		embeddedFontXML, ferr = pptxWriteEmbeddedFontsWithFamilies(wctx, presPart, p.EmbeddedFonts, usedByFamily, usedRunes, allocPresRID)
		if ferr != nil {
			return 0, ferr
		}
	}
	presMediaRels := make(map[string]string)
	addPresMedia := func(data []byte, format string) (string, bool) {
		partName, ok := wctx.pptxAllocMediaPart(data, format)
		if !ok {
			return "", false
		}
		relTarget := pptxResolveRelativeTarget(presPart, "/"+partName, "", presPart)
		if rid, exists := presMediaRels[relTarget]; exists {
			return rid, true
		}
		rid := allocPresRID()
		presMediaRels[relTarget] = rid
		ow.addPartRel(presPart, rid, relTypeImage, relTarget)
		return rid, true
	}
	buildPresExtXML := func() ([]byte, error) {
		presExtXML := p.extLstXML
		if len(presExtXML) > 0 && len(p.extRels) > 0 {
			addPresRawRel := func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
				if srcPart == "" {
					srcPart = p.srcPresPath
				}
				if srcPart == "" {
					srcPart = presPart
				}
				var relTarget string
				if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
					absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
					if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
						origKey := absOrig
						if origKey == "" {
							origKey = cleanOPCPartPath(partData.Path)
						}
						if written, wok := wctx.pptxAllocRawPart(origKey, partData.ContentType, partData.Data); wok {
							relTarget = pptxResolveRelativeTarget(presPart, "/"+written, "", presPart)
						}
					}
				}
				if relTarget == "" {
					if !strings.EqualFold(rel.TargetMode, "External") {
						absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
						if wctx.hasPreservedPkg && wctx.preservedPkg != nil && absOrig != "" && wctx.preservedPkg.hasPart(absOrig) {
							wctx.recordPreservedRef(absOrig)
							relTarget = pptxResolveRelativeTarget(presPart, "/"+absOrig, "", presPart)
						} else {
							if wctx.err == nil {
								wctx.err = fmt.Errorf("%w: failed to resolve presentation ext relationship %q (%s)", ErrInvalidReference, rel.Target, rel.ID)
							}
							return ""
						}
					} else {
						relTarget = rel.Target
					}
				}
				rid := allocPresRID()
				ow.addPartRelWithMode(presPart, rid, rel.Type, relTarget, rel.TargetMode)
				return rid
			}
			presExtXML = pptxRewritePartExtXML(presExtXML, p.srcPresPath, p.extRels, p.extParts, addPresRawRel)
			if wctx.err != nil {
				return nil, wctx.err
			}
		}
		return presExtXML, nil
	}
	var presXML []byte
	var origPresBytes []byte
	var builtPresExtXML []byte
	builtPresExt := false
	if preserve {
		if rawOrigPres, rerr := p.srcPkg.readPart(presPart); rerr == nil && len(rawOrigPres) > 0 {
			origPresBytes = rawOrigPres
			patchNotesW := p.NotesWidth
			if !pptxIsFinite(patchNotesW) || patchNotesW <= 0 {
				patchNotesW = origMeta.notesWidth
			}
			patchNotesH := p.NotesHeight
			if !pptxIsFinite(patchNotesH) || patchNotesH <= 0 {
				patchNotesH = origMeta.notesHeight
			}
			firstNum := pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum)
			slidesChanged := len(slideEntries) != len(origMeta.slidesByNorm)
			if !slidesChanged {
				for normS := range origMeta.slidesByNorm {
					if !keptOrigSlideParts[normS] {
						slidesChanged = true
						break
					}
				}
			}
			if extLstDirty {
				var eerr error
				builtPresExtXML, eerr = buildPresExtXML()
				if eerr != nil {
					return 0, eerr
				}
				builtPresExt = true
			}
			patched, ok, perr := pptxPatchPresentationXMLChecked(origPresBytes, pptxPresPatchSpec{
				slideEntries:         slideEntries,
				updateMasters:        !usePreservedMasters,
				masterRelIDs:         masterRelIDs,
				masterIDs:            masterIDs,
				updateNotesMaster:    notesMasterDirty,
				notesMasterRelID:     notesMasterRelID,
				updateHandoutMaster:  handoutMasterDirty,
				handoutMasterRelID:   handoutMasterRelID,
				updateSections:       sectionsDirty || (slidesChanged && (len(p.Sections) > 0 || bytes.Contains(origPresBytes, []byte("sectionLst")))),
				sections:             p.Sections,
				updateCustShows:      custShowsDirty || (slidesChanged && (len(p.CustomShows) > 0 || bytes.Contains(origPresBytes, []byte("custShowLst")))),
				customShows:          p.CustomShows,
				updateSize:           math.Abs(wPt-origMeta.width) > 0.01 || math.Abs(hPt-origMeta.height) > 0.01 || p.SlideSizeType != origMeta.sizeType,
				width:                wPt,
				height:               hPt,
				sizeType:             p.SlideSizeType,
				updateNotesSize:      math.Abs(patchNotesW-origMeta.notesWidth) > 0.01 || math.Abs(patchNotesH-origMeta.notesHeight) > 0.01,
				notesWidth:           patchNotesW,
				notesHeight:          patchNotesH,
				updateFirstNum:       firstNum != origMeta.firstSlideNum,
				firstSlideNum:        firstNum,
				updateDefaultTxStyle: defTxStyleDirty,
				defaultTextStyle:     p.DefaultTextStyle,
				addPresMedia:         addPresMedia,
				updateEmbFonts:       embFontsDirty,
				embeddedFontXML:      embeddedFontXML,
				updateProt:           !pptxProtectionEqual(origMeta.prot, p.Protection),
				prot:                 p.Protection,
				updateExtLst:         extLstDirty,
				extLstXML:            builtPresExtXML,
			})
			if perr != nil {
				return 0, perr
			}
			if ok {
				presXML = patched
			}
		}
	}
	if len(presXML) == 0 {
		presExtXML := builtPresExtXML
		if !builtPresExt {
			var eerr error
			presExtXML, eerr = buildPresExtXML()
			if eerr != nil {
				return 0, eerr
			}
		}
		var berr error
		presXML, berr = pptxBuildPresentationXMLWithSpecChecked(pptxPresWriteSpec{
			width:                    wPt,
			height:                   hPt,
			sizeType:                 p.SlideSizeType,
			notesWidth:               notesW,
			notesHeight:              notesH,
			firstSlideNum:            pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum),
			showSpecialPlsOnTitleSld: p.ShowSpecialPlaceholdersOnTitleSlide,
			rtl:                      p.RTL,
			strictFirstAndLastChars:  p.StrictFirstAndLastChars,
			masterRelIDs:             masterRelIDs,
			masterIDs:                masterIDs,
			notesMasterRelID:         notesMasterRelID,
			handoutMasterRelID:       handoutMasterRelID,
			slideRelIDs:              slideRelIDs,
			slideIDs:                 slideIDs,
			sections:                 p.Sections,
			customShows:              p.CustomShows,
			defaultTextStyle:         p.DefaultTextStyle,
			addPresMedia:             addPresMedia,
			embeddedFontXML:          embeddedFontXML,
			prot:                     p.Protection,
			extLstXML:                presExtXML,
		})
		if berr != nil {
			return 0, berr
		}
	}
	if preserve && extLstDirty && len(origPresBytes) > 0 {
		var origExtRaw []byte
		osc := acquireXMLScanner(origPresBytes)
		for osc.next() {
			if osc.kind == xmlStart && osc.depth == 2 && osc.isLocal("extLst") {
				rawExtLst := osc.captureElementXML()
				esc := acquireXMLScanner(rawExtLst)
				if esc.next() && esc.kind == xmlStart {
					if ex, _ := pptxScanExtLstPreserving(esc, map[string]bool{pptxSectionLstExtURI: true}); len(ex) > 0 {
						origExtRaw = append(origExtRaw, ex...)
					}
				}
				releaseXMLScanner(esc)
			}
		}
		releaseXMLScanner(osc)
		if len(origExtRaw) > 0 {
			usedInNew := make(map[string]bool)
			for _, id := range pptxExtractRelIDsFromXML(presXML) {
				usedInNew[id] = true
			}
			dropRIDs := make(map[string]bool)
			for _, id := range pptxExtractRelIDsFromXML(origExtRaw) {
				if !usedInNew[id] {
					dropRIDs[id] = true
				}
			}
			if len(dropRIDs) > 0 {
				cleanPres := cleanOPCPartPath(presPart)
				curRels := ow.partRels[cleanPres]
				keptRels := curRels[:0]
				for _, r := range curRels {
					if dropRIDs[r.ID] {
						if !strings.EqualFold(r.TargetMode, "External") && r.Target != "" {
							if tgt := p.srcPkg.resolveTarget(presPart, r.Target); tgt != "" {
								normTgt := normalizeOPCPartName(tgt)
								if !wctx.preservedRefParts[normTgt] {
									writtenManagedParts[pptxExactPartPath(p.srcPkg, tgt)] = true
								}
							}
						}
						continue
					}
					keptRels = append(keptRels, r)
				}
				ow.partRels[cleanPres] = keptRels
			}
		}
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
		keptHasLegacyComments := false
		keptHasModernComments := false
		isStructuralRel := func(relType string) bool {
			return pptxRelMatches(relType, pptxRelTypeSlide, "/slide") ||
				pptxRelMatches(relType, pptxRelTypeSlideLayout, "/slideLayout") ||
				pptxRelMatches(relType, pptxRelTypeSlideMaster, "/slideMaster") ||
				pptxRelMatches(relType, pptxRelTypeNotesMaster, "/notesMaster") ||
				pptxRelMatches(relType, pptxRelTypeHandoutMaster, "/handoutMaster")
		}
		var auxQueue []string
		auxVisited := make(map[string]bool)
		for normSlide := range keptOrigSlideParts {
			if rels, rerr := p.srcPkg.partRelsList(normSlide); rerr == nil {
				for _, rel := range rels {
					if rel.Target == "" || strings.EqualFold(rel.TargetMode, "External") {
						continue
					}
					if pptxRelMatches(rel.Type, pptxRelTypeComments, "/comments") {
						if strings.Contains(strings.ToLower(rel.Type), "2018/10/relationships/comments") {
							keptHasModernComments = true
						} else {
							keptHasLegacyComments = true
						}
					}
					if isStructuralRel(rel.Type) {
						continue
					}
					if tgt := p.srcPkg.resolveTarget(normSlide, rel.Target); tgt != "" {
						normTgt := normalizeOPCPartName(tgt)
						keptAuxParts[normTgt] = true
						if !auxVisited[normTgt] {
							auxVisited[normTgt] = true
							auxQueue = append(auxQueue, normTgt)
						}
					}
				}
			}
		}
		for len(auxQueue) > 0 {
			cur := auxQueue[0]
			auxQueue = auxQueue[1:]
			if rels, rerr := p.srcPkg.partRelsList(cur); rerr == nil {
				for _, rel := range rels {
					if rel.Target == "" || strings.EqualFold(rel.TargetMode, "External") || isStructuralRel(rel.Type) {
						continue
					}
					if tgt := p.srcPkg.resolveTarget(cur, rel.Target); tgt != "" {
						normTgt := normalizeOPCPartName(tgt)
						keptAuxParts[normTgt] = true
						if !auxVisited[normTgt] {
							auxVisited[normTgt] = true
							auxQueue = append(auxQueue, normTgt)
						}
					}
				}
			}
		}
		dropLegacyAuthors := !wctx.wroteLegacyComments && !keptHasLegacyComments
		dropModernAuthors := !wctx.wroteModernComments && !keptHasModernComments
		if dropLegacyAuthors {
			if origLegacyAuthorsPath != "" {
				managedParts[pptxExactPartPath(p.srcPkg, origLegacyAuthorsPath)] = true
			}
			managedParts[presDir+"commentAuthors.xml"] = true
			managedParts["ppt/commentAuthors.xml"] = true
		}
		if dropModernAuthors {
			if origModernAuthorsPath != "" {
				managedParts[pptxExactPartPath(p.srcPkg, origModernAuthorsPath)] = true
			}
			managedParts[presDir+"authors.xml"] = true
			managedParts["ppt/authors.xml"] = true
		}
		if dropLegacyAuthors || dropModernAuthors {
			cleanPres := cleanOPCPartPath(presPart)
			curRels := ow.partRels[cleanPres]
			keptRels := curRels[:0]
			for _, r := range curRels {
				if dropLegacyAuthors && pptxRelMatches(r.Type, pptxRelTypeCommentAuthors, "/commentAuthors") {
					continue
				}
				if dropModernAuthors && pptxRelMatches(r.Type, pptxRelTypeModernAuthors, "/authors") {
					continue
				}
				keptRels = append(keptRels, r)
			}
			ow.partRels[cleanPres] = keptRels
		}
		for _, pt := range p.srcPkg.listParts() {
			cleanPt := cleanOPCPartPath(pt)
			normPt := normalizeOPCPartName(cleanPt)
			low := strings.ToLower(cleanPt)
			sub, okSub := subPathOf(low)
			if !okSub {
				continue
			}
			if strings.HasPrefix(sub, "slides/slide") {
				if !keptOrigSlideParts[normPt] {
					managedParts[cleanPt] = true
				}
			} else if strings.HasPrefix(sub, "notesslides/notesslide") || strings.HasPrefix(sub, "comments/") {
				if !keptAuxParts[normPt] {
					managedParts[cleanPt] = true
				}
			}
			if !usePreservedMasters {
				if strings.HasPrefix(sub, "slidemasters/") || strings.HasPrefix(sub, "slidelayouts/") {
					managedParts[cleanPt] = true
				} else if strings.HasPrefix(sub, "theme/") && !preservedNHThemes[normPt] && !keptAuxParts[normPt] && !wctx.preservedRefParts[normPt] {
					managedParts[cleanPt] = true
				}
			}
			if notesMasterDirty && strings.HasPrefix(sub, "notesmasters/") {
				managedParts[cleanPt] = true
			}
			if handoutMasterDirty && strings.HasPrefix(sub, "handoutmasters/") {
				managedParts[cleanPt] = true
			}
			if embFontsDirty && strings.HasPrefix(sub, "fonts/") {
				managedParts[cleanPt] = true
			}
			if themeVarsDirty && strings.HasPrefix(sub, "themevariants/") {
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
		if cfg.hasThumbnail || p.stripThumbnails {
			managedRootRels[relTypeThumbnail] = true
			for _, tp := range opcCollectThumbnailParts(p.srcPkg) {
				managedParts[tp] = true
			}
		}
		if err := ow.copyPreservedParts(p.srcPkg, managedParts, managedRootRels); err != nil {
			return 0, err
		}
	}
	effectiveCfg := cfg
	if wantStrict {
		effectiveCfg.strictConformance = true
	}
	ow.applyExtra(effectiveCfg)
	if downgradeStrict {
		if err := pptxDowngradeOPCWriterToTransitional(ow); err != nil {
			return 0, err
		}
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	sinkCfg := cfg
	sinkCfg.stripMacros = false
	sinkCfg.stripPrinterSettings = false
	sinkCfg.stripExternalLinks = false
	sinkCfg.documentVariant = ""
	sinkCfg.vbaProject = nil
	sinkCfg.hasThumbnail = false
	sinkCfg.sensitivityLabels = nil
	sinkCfg.strictConformance = false
	sinkCfg.deterministic = false
	sinkCfg.deterministicModTime = time.Time{}
	sinkCfg.hasProps = false
	sinkCfg.extraParts = nil
	sinkCfg.extraRels = nil
	sinkCfg.extraContentTypes = nil
	sinkCfg.customXMLParts = nil
	sink, err := newOOXMLStreamSink(w, sinkCfg)
	if err != nil {
		return 0, err
	}
	if err := ow.writeTo(sink); err != nil {
		sink.Abort()
		return sink.bytesWritten(), err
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
		effChildRot := ch.Rotation
		if math.Abs(sx-sy) > 1e-6 && math.Abs(ch.Rotation) > 1e-6 {
			cr := ch.Rotation * math.Pi / 180.0
			cCos, cSin := math.Cos(cr), math.Sin(cr)
			w = ch.Bounds.Width() * math.Hypot(sx*cCos, sy*cSin)
			h = ch.Bounds.Height() * math.Hypot(sx*cSin, sy*cCos)
			effChildRot = mod360(math.Atan2(sy*cSin, sx*cCos) * 180.0 / math.Pi)
		}
		localCX := (ch.Bounds.Min.X + ch.Bounds.Width()*0.5 - chBounds.Min.X) * sx
		localCY := (ch.Bounds.Min.Y + ch.Bounds.Height()*0.5 - chBounds.Min.Y) * sy
		if grp.FlipH {
			localCX = grpBounds.Width() - localCX
		}
		if grp.FlipV {
			localCY = grpBounds.Height() - localCY
		}
		_ = localX
		_ = localY
		cx := grpBounds.Min.X + localCX
		cy := grpBounds.Min.Y + localCY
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
		ch.Rotation = mod360(grp.Rotation + rotSign*effChildRot)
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
	return pptxMasterCoreSignatureWithFallback(m, nil)
}

// pptxMasterCoreSignatureWithFallback 在母版Theme为空时对称补齐主主题回退后生成主体结构指纹
// 入参: m 母版模型指针, fallbackTheme 所属演示文稿主主题回退指针
// 返回: [32]byte 母版主体指纹
func pptxMasterCoreSignatureWithFallback(m *SlideMaster, fallbackTheme *Theme) [32]byte {
	if m == nil {
		return [32]byte{}
	}
	cp := *m
	cp.Layouts = nil
	if cp.Theme == nil && fallbackTheme != nil {
		cp.Theme = fallbackTheme
	}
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
func pptxMergeUniqueTableStyles(dst *Presentation, srcStyles []SlideTableStyleDef) {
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
		cloned := pptxCloneTableStyles([]SlideTableStyleDef{st})
		dst.TableStyles = append(dst.TableStyles, cloned[0])
	}
}

// pptxClearSlideSrcBindings 清除跨演示文稿导入幻灯片的源包路径与快照绑定，保留自包含内部部件关系并清理无法解析的悬空原始XML
// 入参: sl 目标幻灯片指针
func pptxClearSlideSrcBindings(sl *Slide) {
	if sl == nil {
		return
	}
	origSlidePart := sl.srcPartPath
	origNotesPart := sl.notesPartPath
	if len(sl.TimingRawXML) > 0 {
		referenced := pptxExtractRelIDsFromXML(sl.TimingRawXML)
		if len(referenced) > 0 {
			byID := make(map[string]opcRel, len(sl.timingRels))
			for _, r := range sl.timingRels {
				if r.ID != "" {
					byID[r.ID] = r
				}
			}
			keptRels := make([]opcRel, 0, len(referenced))
			okAll := true
			for _, id := range referenced {
				r, ok := byID[id]
				if !ok {
					okAll = false
					break
				}
				if !strings.EqualFold(r.TargetMode, "External") {
					absOrig := cleanOPCPartPath(pptxResolveOPCTarget(origSlidePart, r.Target))
					if _, hasPart := pptxLookupRawPart(sl.timingParts, absOrig, r.ID); !hasPart {
						okAll = false
						break
					}
					if absOrig != "" {
						r.Target = "/" + absOrig
					}
				}
				keptRels = append(keptRels, r)
			}
			if okAll {
				sl.timingRels = keptRels
			} else {
				sl.TimingRawXML = nil
				sl.timingRels = nil
				sl.timingParts = nil
			}
		} else {
			sl.timingRels = nil
			sl.timingParts = nil
		}
	} else {
		sl.timingRels = nil
		sl.timingParts = nil
	}
	if len(sl.notesRawXML) > 0 {
		referenced := pptxExtractRelIDsFromXML(sl.notesRawXML)
		if len(referenced) > 0 {
			byID := make(map[string]opcRel, len(sl.notesRawRels))
			for _, r := range sl.notesRawRels {
				if r.ID != "" {
					byID[r.ID] = r
				}
			}
			keptRels := make([]opcRel, 0, len(referenced))
			okAll := true
			for _, id := range referenced {
				r, ok := byID[id]
				if !ok {
					okAll = false
					break
				}
				if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") || pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") {
					keptRels = append(keptRels, r)
					continue
				}
				if !strings.EqualFold(r.TargetMode, "External") {
					absOrig := cleanOPCPartPath(pptxResolveOPCTarget(origNotesPart, r.Target))
					if _, hasPart := pptxLookupRawPart(sl.notesRawParts, absOrig, r.ID); !hasPart {
						okAll = false
						break
					}
					if absOrig != "" {
						r.Target = "/" + absOrig
					}
				}
				keptRels = append(keptRels, r)
			}
			if okAll {
				sl.notesRawRels = keptRels
			} else {
				sl.notesRawXML = nil
				sl.notesRawRels = nil
				sl.notesRawParts = nil
			}
		} else {
			sl.notesRawRels = nil
			sl.notesRawParts = nil
		}
	} else {
		sl.notesRawRels = nil
		sl.notesRawParts = nil
	}
	if len(sl.controlsRels) > 0 && origSlidePart != "" {
		for i := range sl.controlsRels {
			if !strings.EqualFold(sl.controlsRels[i].TargetMode, "External") && !strings.HasPrefix(sl.controlsRels[i].Target, "/") {
				if absOrig := cleanOPCPartPath(pptxResolveOPCTarget(origSlidePart, sl.controlsRels[i].Target)); absOrig != "" {
					sl.controlsRels[i].Target = "/" + absOrig
				}
			}
		}
	}
	if len(sl.extRels) > 0 && origSlidePart != "" {
		for i := range sl.extRels {
			if !strings.EqualFold(sl.extRels[i].TargetMode, "External") && !strings.HasPrefix(sl.extRels[i].Target, "/") {
				if absOrig := cleanOPCPartPath(pptxResolveOPCTarget(origSlidePart, sl.extRels[i].Target)); absOrig != "" {
					sl.extRels[i].Target = "/" + absOrig
				}
			}
		}
	}
	if sl.jumpPartPath == "" && origSlidePart != "" {
		sl.jumpPartPath = origSlidePart
	}
	sl.srcPartPath = ""
	sl.notesPartPath = ""
	sl.layoutPath = ""
	sl.creationID = ""
	sl.hasOrigSnap = false
	sl.origSnap = [32]byte{}
	sl.origSlideIdx = 0
	sl.hasOrigSlideIdx = false
	var clearEl func(el *SlideElement, fallbackPart string)
	clearEl = func(el *SlideElement, fallbackPart string) {
		if el == nil {
			return
		}
		basePart := el.srcPartPath
		if basePart == "" {
			basePart = fallbackPart
		}
		if len(el.rawRels) > 0 && basePart != "" {
			for i := range el.rawRels {
				if !strings.EqualFold(el.rawRels[i].TargetMode, "External") && !strings.HasPrefix(el.rawRels[i].Target, "/") {
					if absOrig := cleanOPCPartPath(pptxResolveOPCTarget(basePart, el.rawRels[i].Target)); absOrig != "" {
						el.rawRels[i].Target = "/" + absOrig
					}
				}
			}
		}
		el.srcPartPath = ""
		for i := range el.Children {
			clearEl(&el.Children[i], basePart)
		}
	}
	for _, el := range sl.Elements {
		clearEl(el, origSlidePart)
	}
	for _, nel := range sl.NotesElements {
		clearEl(nel, origNotesPart)
	}
}

// pptxCollectSlideCommentGUIDs 递归收集批注切片及其回复树中全部已占用大写批注GUID
// 入参: list 批注切片, used 目标已占用大写GUID集合
func pptxCollectSlideCommentGUIDs(list []SlideComment, used map[string]bool) {
	for _, cm := range list {
		if id := strings.TrimSpace(cm.ID); id != "" {
			used[strings.ToUpper(id)] = true
		}
		if len(cm.Replies) > 0 {
			pptxCollectSlideCommentGUIDs(cm.Replies, used)
		}
	}
}

// pptxCollectPresentationCommentGUIDs 收集演示文稿全部幻灯片已有批注及其回复的大写GUID集合
// 入参: p 目标演示文稿指针
// 返回: map[string]bool 已占用大写GUID集合
func pptxCollectPresentationCommentGUIDs(p *Presentation) map[string]bool {
	used := make(map[string]bool)
	if p == nil {
		return used
	}
	for _, existing := range p.Slides {
		if existing != nil && len(existing.Comments) > 0 {
			pptxCollectSlideCommentGUIDs(existing.Comments, used)
		}
	}
	return used
}

// pptxReassignSlideCommentGUIDsWithUsed 基于共享已占用GUID集合为单张幻灯片重生成全局唯一现代批注GUID并同步映射父子回复引用
// 入参: sl 待重分配批注GUID的幻灯片指针, used 跨页复用的已占用大写GUID集合（就地增量更新）
func pptxReassignSlideCommentGUIDsWithUsed(sl *Slide, used map[string]bool) {
	if sl == nil || len(sl.Comments) == 0 {
		return
	}
	if used == nil {
		used = make(map[string]bool)
	}
	pptxCollectSlideCommentGUIDs(sl.Comments, used)
	allocUniqueGUID := func() string {
		for {
			cand := generateOPCItemUUID()
			up := strings.ToUpper(cand)
			if !used[up] {
				used[up] = true
				return cand
			}
		}
	}
	idMap := make(map[string]string, len(sl.Comments))
	for i := range sl.Comments {
		c := &sl.Comments[i]
		c.CreationID = ""
		c.rawAnchorXML = nil
		c.origAnchorSnap = ""
		isModern := c.Threaded || len(c.Replies) > 0 || c.Status != "" || c.ParentID != "" || c.AnchorShapeID > 0 || c.HasTextAnchor || c.HasTableAnchor || c.UserID != "" || c.ProviderID != "" || len(c.Paragraphs) > 0 || len(c.Mentions) > 0 || pptxIsValidGUID(c.ID)
		if isModern {
			oldID := strings.TrimSpace(c.ID)
			newID := allocUniqueGUID()
			c.ID = newID
			if oldID != "" {
				idMap[strings.ToUpper(oldID)] = newID
			}
		}
	}
	var remapReplies func(replies []SlideComment, parentNewID string)
	remapReplies = func(replies []SlideComment, parentNewID string) {
		for ri := range replies {
			rep := &replies[ri]
			oldRID := strings.TrimSpace(rep.ID)
			newRID := allocUniqueGUID()
			rep.ID = newRID
			if oldRID != "" {
				idMap[strings.ToUpper(oldRID)] = newRID
			}
			if pid := strings.TrimSpace(rep.ParentID); pid != "" {
				if mapped, ok := idMap[strings.ToUpper(pid)]; ok {
					rep.ParentID = mapped
				} else {
					rep.ParentID = parentNewID
				}
			} else {
				rep.ParentID = parentNewID
			}
			rep.CreationID = ""
			rep.rawAnchorXML = nil
			rep.origAnchorSnap = ""
			if len(rep.Replies) > 0 {
				remapReplies(rep.Replies, newRID)
			}
		}
	}
	for i := range sl.Comments {
		c := &sl.Comments[i]
		if pid := strings.TrimSpace(c.ParentID); pid != "" {
			if mapped, ok := idMap[strings.ToUpper(pid)]; ok {
				c.ParentID = mapped
			}
		}
		if len(c.Replies) > 0 {
			remapReplies(c.Replies, c.ID)
		}
	}
}

// pptxReassignSlideCommentGUIDs 为导入或复制的幻灯片重生成全局唯一现代批注GUID并同步映射父子回复引用，避免与目标演示文稿已有批注冲突
// 入参: p 目标演示文稿指针, sl 待重分配批注GUID的幻灯片指针
func pptxReassignSlideCommentGUIDs(p *Presentation, sl *Slide) {
	if sl == nil || len(sl.Comments) == 0 {
		return
	}
	pptxReassignSlideCommentGUIDsWithUsed(sl, pptxCollectPresentationCommentGUIDs(p))
}

// pptxRewriteSlideJumpsWithSections 递归更新单张幻灯片全部元素（含Zoom）、备注元素与备注段落中的内部幻灯片跳转并保护仍有存活页的SectionZoom
// 入参: sl 目标幻灯片指针, remap 内部路径重映射回调, aliveSectionFirstPart 大写存活节GUID到首张存活页部件路径映射（可为nil）
func pptxRewriteSlideJumpsWithSections(sl *Slide, remap func(string) (string, bool), aliveSectionFirstPart map[string]string) {
	if sl == nil || remap == nil {
		return
	}
	pptxRewriteSlideElementsJumpsWithSections(&sl.Elements, sl.srcPartPath, remap, aliveSectionFirstPart)
	if len(sl.NotesElements) > 0 {
		pptxRewriteSlideElementsJumpsWithSections(&sl.NotesElements, sl.notesPartPath, remap, aliveSectionFirstPart)
	}
	for pi := range sl.NotesParagraphs {
		for ri := range sl.NotesParagraphs[pi].Runs {
			r := &sl.NotesParagraphs[pi].Runs[ri]
			pptxUpdateSlideActionJumpInPlace(&r.Action, &r.LinkURI, remap)
			pptxUpdateSlideActionJumpInPlace(&r.HoverAction, nil, remap)
		}
	}
}

// pptxRewriteSlideJumps 递归更新单张幻灯片全部元素（含Zoom）、备注元素与备注段落中的内部幻灯片跳转引用
// 入参: sl 目标幻灯片指针, remap 内部路径重映射回调
func pptxRewriteSlideJumps(sl *Slide, remap func(string) (string, bool)) {
	pptxRewriteSlideJumpsWithSections(sl, remap, nil)
}

// pptxModernAuthorIdentityKey 构造Office 365现代批注作者的复合去重身份键（UserID非空时按(UserID,ProviderID,Name)区分同名不同人）
// 入参: name 作者姓名, userID 用户标识, providerID 身份提供方标识
// 返回: string 复合身份去重键
func pptxModernAuthorIdentityKey(name, userID, providerID string) string {
	if name == "" {
		name = "Author"
	}
	uid := strings.ToLower(strings.TrimSpace(userID))
	pid := strings.ToLower(strings.TrimSpace(providerID))
	if uid != "" {
		return "uid:" + uid + "\x00" + pid + "\x00" + name
	}
	if pid != "" {
		return "pid:" + pid + "\x00" + name
	}
	return "name:" + name
}

// pptxClearPresentationOrigSlideIndices 清除演示文稿全部幻灯片的导出原始索引缓存标记以防止增删重排合并后页码错乱
// 入参: p 目标演示文稿指针
func pptxClearPresentationOrigSlideIndices(p *Presentation) {
	if p == nil {
		return
	}
	for _, sl := range p.Slides {
		if sl != nil {
			sl.origSlideIdx = 0
			sl.hasOrigSlideIdx = false
		}
	}
}

// pptxRewriteSlideZoomSectionIDs 递归重写单张幻灯片全部元素（含组合子元素与备注元素）Zoom XML中的sectionZmObj/@sectionId
// 入参: sl 目标幻灯片指针, secIDMap 大写旧节GUID到新节GUID映射表
func pptxRewriteSlideZoomSectionIDs(sl *Slide, secIDMap map[string]string) {
	if sl == nil || len(secIDMap) == 0 {
		return
	}
	var walk func(el *SlideElement)
	walk = func(el *SlideElement) {
		if el == nil {
			return
		}
		if len(el.RawGraphicXML) > 0 && pptxIsZoomGraphicXML(el.RawGraphicXML) {
			el.RawGraphicXML = pptxRewriteZoomSectionIDXML(el.RawGraphicXML, secIDMap)
		}
		for i := range el.Children {
			walk(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		walk(el)
	}
	for _, nel := range sl.NotesElements {
		walk(nel)
	}
}

// pptxStripUnreachableSlideOnlyZoom 清理无/slide关系的原生SlideZoom中指向非目标幻灯片的死sldZmObj节点
// 入参: elems 元素指针切片地址, allowedSelfID 允许保留的自指ST_SlideId(<=0表示清理全部无关系sldZmObj)
func pptxStripUnreachableSlideOnlyZoom(elems *[]*SlideElement, allowedSelfID int64) {
	if elems == nil {
		return
	}
	var walkElem func(el *SlideElement) bool
	walkElem = func(el *SlideElement) bool {
		if el == nil {
			return true
		}
		if len(el.RawGraphicXML) > 0 && pptxIsZoomGraphicXML(el.RawGraphicXML) {
			hasSlideRel := false
			for _, r := range el.rawRels {
				if !strings.EqualFold(r.TargetMode, "External") && pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
					hasSlideRel = true
					break
				}
			}
			if !hasSlideRel {
				deadIDs := make(map[int64]bool)
				sc := acquireXMLScanner(el.RawGraphicXML)
				for sc.next() {
					if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("sldZmObj") {
						if sid, ok := parseIntBytes(attrOrEmpty(sc, "sldId")); ok && sid > 0 && (allowedSelfID <= 0 || sid != allowedSelfID) {
							deadIDs[sid] = true
						}
					}
				}
				releaseXMLScanner(sc)
				if len(deadIDs) > 0 {
					cleaned, chg := pptxStripDeadZoomNodesWithIDsXML(el.RawGraphicXML, nil, deadIDs, nil)
					if chg {
						if len(bytes.TrimSpace(cleaned)) == 0 {
							return false
						}
						el.RawGraphicXML = cleaned
					}
				}
			}
		}
		if len(el.Children) > 0 {
			kept := el.Children[:0]
			for i := range el.Children {
				if walkElem(&el.Children[i]) {
					kept = append(kept, el.Children[i])
				}
			}
			clear(el.Children[len(kept):])
			el.Children = kept
		}
		return true
	}
	s := *elems
	kept := s[:0]
	for _, el := range s {
		if walkElem(el) {
			kept = append(kept, el)
		}
	}
	for i := len(kept); i < len(s); i++ {
		s[i] = nil
	}
	*elems = kept
}

// pptxReplaceCommentsText 递归替换批注与回复中的富文本段落或纯文本内容并返回累计替换次数
// 入参: cmts 批注切片, keys 有序替换键切片, replacements 替换键值映射表
// 返回: int 累计替换次数
func pptxReplaceCommentsText(cmts []SlideComment, keys []string, replacements map[string]string) int {
	total := 0
	for i := range cmts {
		c := &cmts[i]
		if len(c.Paragraphs) > 0 {
			n := pptxReplaceParagraphsText(c.Paragraphs, keys, replacements)
			if n > 0 {
				c.Text = pptxParagraphsPlainText(c.Paragraphs)
				c.origTextSnap = c.Text
				c.origParasSnap = c.Text
				total += n
			}
		} else if c.Text != "" {
			rep, n := pptxReplacePlainText(c.Text, keys, replacements)
			if n > 0 {
				c.Text = rep
				total += n
			}
		}
		if len(c.Replies) > 0 {
			total += pptxReplaceCommentsText(c.Replies, keys, replacements)
		}
	}
	return total
}

// pptxReplaceCommentsRegexp 递归按正则表达式替换批注与回复中的富文本段落或纯文本内容并返回累计替换次数
// 入参: cmts 批注切片, re 编译后的正则表达式, repl 替换模板
// 返回: int 累计替换次数
func pptxReplaceCommentsRegexp(cmts []SlideComment, re *regexp.Regexp, repl string) int {
	total := 0
	for i := range cmts {
		c := &cmts[i]
		if len(c.Paragraphs) > 0 {
			n := pptxReplaceParagraphsRegexp(c.Paragraphs, re, repl)
			if n > 0 {
				c.Text = pptxParagraphsPlainText(c.Paragraphs)
				c.origTextSnap = c.Text
				c.origParasSnap = c.Text
				total += n
			}
		} else if c.Text != "" {
			rep, n := pptxReplacePlainTextRegexp(c.Text, re, repl)
			if n > 0 {
				c.Text = rep
				total += n
			}
		}
		if len(c.Replies) > 0 {
			total += pptxReplaceCommentsRegexp(c.Replies, re, repl)
		}
	}
	return total
}

// pptxFindElementByIDInSlice 在元素值切片中递归按ShapeID查找匹配元素指针
// 入参: elems 元素值切片, id 目标ShapeID
// 返回: *SlideElement 匹配元素指针，未找到返回nil
func pptxFindElementByIDInSlice(elems []SlideElement, id uint32) *SlideElement {
	for i := range elems {
		if elems[i].ShapeID == id {
			return &elems[i]
		}
		if len(elems[i].Children) > 0 {
			if found := pptxFindElementByIDInSlice(elems[i].Children, id); found != nil {
				return found
			}
		}
	}
	return nil
}

// pptxCollectElementShapeIDs 递归收集幻灯片元素及其所有组合子元素的非零ShapeID集合
// 入参: el 幻灯片元素指针, dst 目标ShapeID集合
func pptxCollectElementShapeIDs(el *SlideElement, dst map[uint32]bool) {
	if el == nil || dst == nil {
		return
	}
	if el.ShapeID > 0 {
		dst[el.ShapeID] = true
	}
	for i := range el.Children {
		pptxCollectElementShapeIDs(&el.Children[i], dst)
	}
}

// pptxPruneAnimationsForDeletedShapes 清理指向已删除形状ShapeID的动画与触发器动画并作废过期原始时间轴XML
// 入参: s 目标幻灯片指针, deletedIDs 已删除元素的ShapeID集合
func pptxPruneAnimationsForDeletedShapes(s *Slide, deletedIDs map[uint32]bool) {
	if s == nil || len(deletedIDs) == 0 {
		return
	}
	changed := false
	if len(s.Animations) > 0 {
		kept := s.Animations[:0]
		for _, a := range s.Animations {
			if deletedIDs[a.TargetShapeID] || (a.TriggerShapeID > 0 && deletedIDs[a.TriggerShapeID]) {
				changed = true
				continue
			}
			kept = append(kept, a)
		}
		s.Animations = kept
	}
	if changed || len(s.TimingRawXML) > 0 {
		s.TimingRawXML = nil
		s.timingRels = nil
		s.timingParts = nil
	}
}

// pptxSyncNotesBodyElements 同步幻灯片NotesElements中的body占位符段落并决定是否保留原始备注版式快照
// 入参: s 目标幻灯片指针, paras 最新备注段落列表, clearEmpty 是否按清空备注规则清理过期原始备注
func pptxSyncNotesBodyElements(s *Slide, paras []SlideParagraph, clearEmpty bool) {
	if s == nil {
		return
	}
	hasCustomNonBody := s.NotesBackground != nil && s.NotesBackground.Kind != ScenePaintNone
	for _, nel := range s.NotesElements {
		if nel == nil {
			continue
		}
		ph := strings.ToLower(strings.TrimSpace(nel.Placeholder))
		if ph == "body" {
			if len(paras) > 0 {
				nel.Paragraphs = pptxCloneParagraphs(paras)
			} else {
				nel.Paragraphs = nil
			}
		} else if ph != "sldimg" && ph != "sldnum" {
			hasCustomNonBody = true
		}
	}
	if clearEmpty {
		s.notesRawXML = nil
		s.notesRawRels = nil
		s.notesRawParts = nil
		s.notesPartPath = ""
		if !hasCustomNonBody {
			s.NotesElements = nil
			s.hasNotesCustomSnap = false
			s.notesElemsSnap = [32]byte{}
			s.notesBgSnap = [32]byte{}
		} else {
			s.hasNotesCustomSnap = false
		}
	} else if s.hasNotesCustomSnap {
		s.notesElemsSnap, s.notesBgSnap = pptxNotesCustomSnapshot(s.NotesElements, s.NotesBackground)
	}
}

// pptxDeleteElementByIDInSlice 在元素值切片中递归按ShapeID删除首个匹配元素并收集被删元素树全部ShapeID
// 入参: elems 元素值切片指针, id 目标ShapeID, deletedIDs 可选被删ShapeID集合
// 返回: bool 是否成功找到并删除
func pptxDeleteElementByIDInSlice(elems *[]SlideElement, id uint32, deletedIDs map[uint32]bool) bool {
	if elems == nil {
		return false
	}
	s := *elems
	for i := range s {
		if s[i].ShapeID == id {
			pptxCollectElementShapeIDs(&s[i], deletedIDs)
			copy(s[i:], s[i+1:])
			s[len(s)-1] = SlideElement{}
			*elems = s[:len(s)-1]
			return true
		}
		if len(s[i].Children) > 0 && pptxDeleteElementByIDInSlice(&s[i].Children, id, deletedIDs) {
			return true
		}
	}
	return false
}

// pptxClonePresentationPtr 生成Presentation的完全独立深拷贝（隔离源包句柄、重建母版版式指针并分配独立直连字体缓存）
// 入参: src 源演示文稿指针
// 返回: *Presentation 深拷贝演示文稿指针
func pptxClonePresentationPtr(src *Presentation) *Presentation {
	if src == nil {
		return nil
	}
	cp := &Presentation{
		Width:                               src.Width,
		Height:                              src.Height,
		SlideSizeType:                       src.SlideSizeType,
		NotesWidth:                          src.NotesWidth,
		NotesHeight:                         src.NotesHeight,
		FirstSlideNum:                       src.FirstSlideNum,
		HasFirstSlideNum:                    src.HasFirstSlideNum,
		ShowSpecialPlaceholdersOnTitleSlide: pptxCloneBoolPtr(src.ShowSpecialPlaceholdersOnTitleSlide),
		RTL:                                 src.RTL,
		StrictFirstAndLastChars:             pptxCloneBoolPtr(src.StrictFirstAndLastChars),
		Properties:                          cloneDocProperties(src.Properties),
		Theme:                               pptxCloneThemePublicPtr(src.Theme),
		ThemeVariants:                       pptxCloneThemeVariants(src.ThemeVariants),
		DefaultTextStyle:                    pptxCloneTextStylePtr(src.DefaultTextStyle),
		Protection:                          pptxCloneProtectionPtr(src.Protection),
		NotesMaster:                         pptxCloneNotesMasterPtr(src.NotesMaster),
		HandoutMaster:                       pptxCloneHandoutMasterPtr(src.HandoutMaster),
		PresentationProperties:              pptxClonePresPropsPtr(src.PresentationProperties),
		ViewProperties:                      pptxCloneViewPropsPtr(src.ViewProperties),
		TableStyles:                         pptxCloneTableStyles(src.TableStyles),
		DefaultTableStyleID:                 src.DefaultTableStyleID,
		stripThumbnails:                     src.stripThumbnails,
		personalInfoStripped:                src.personalInfoStripped,
		directFont:                          &pptxDirectFontState{},
		extLstXML:                           bytes.Clone(src.extLstXML),
		extRels:                             append([]opcRel(nil), src.extRels...),
		extParts:                            pptxCloneRawParts(src.extParts),
	}
	layoutMap := make(map[*SlideLayout]*SlideLayout)
	if len(src.Masters) > 0 {
		cp.Masters = make([]*SlideMaster, len(src.Masters))
		for i, m := range src.Masters {
			cm := pptxCloneSlideMasterPtr(m)
			if cm != nil {
				cm.owner = cp
				cm.partPath = ""
				cm.themePath = ""
				cm.rawXML = nil
				for li := range cm.Layouts {
					if cm.Layouts[li] != nil {
						cm.Layouts[li].partPath = ""
						cm.Layouts[li].themeOvrPath = ""
						cm.Layouts[li].rawXML = nil
					}
					if m != nil && li < len(m.Layouts) && m.Layouts[li] != nil && cm.Layouts[li] != nil {
						layoutMap[m.Layouts[li]] = cm.Layouts[li]
					}
				}
			}
			cp.Masters[i] = cm
		}
	}
	if cp.NotesMaster != nil {
		cp.NotesMaster.partPath = ""
		cp.NotesMaster.themePath = ""
		cp.NotesMaster.rawXML = nil
	}
	if cp.HandoutMaster != nil {
		cp.HandoutMaster.partPath = ""
		cp.HandoutMaster.themePath = ""
		cp.HandoutMaster.rawXML = nil
	}
	if len(src.Sections) > 0 {
		cp.Sections = make([]SlideSection, len(src.Sections))
		for i, sec := range src.Sections {
			cp.Sections[i] = SlideSection{
				ID:           sec.ID,
				Name:         sec.Name,
				SlideIndices: append([]int(nil), sec.SlideIndices...),
			}
		}
	}
	if len(src.CustomShows) > 0 {
		cp.CustomShows = make([]PresentationCustomShow, len(src.CustomShows))
		for i, cs := range src.CustomShows {
			cp.CustomShows[i] = PresentationCustomShow{
				ID:           cs.ID,
				Name:         cs.Name,
				SlideIndices: append([]int(nil), cs.SlideIndices...),
			}
		}
	}
	if len(src.EmbeddedFonts) > 0 {
		cp.EmbeddedFonts = make([]PresentationEmbeddedFont, len(src.EmbeddedFonts))
		for i, ef := range src.EmbeddedFonts {
			cp.EmbeddedFonts[i] = PresentationEmbeddedFont{
				Family: ef.Family,
				Style:  ef.Style,
				Data:   bytes.Clone(ef.Data),
				Subset: ef.Subset,
			}
		}
	}
	if len(src.Slides) > 0 {
		cp.Slides = make([]*Slide, len(src.Slides))
		for i, sl := range src.Slides {
			if sl == nil {
				continue
			}
			csl := pptxCloneSlidePtr(sl)
			pptxClearSlideSrcBindings(csl)
			csl.owner = cp
			if sl.layoutRef != nil {
				if mapped, ok := layoutMap[sl.layoutRef]; ok {
					csl.layoutRef = mapped
				} else {
					csl.layoutRef = nil
				}
			}
			cp.Slides[i] = csl
		}
	}
	return cp
}

// pptxWriteThemeVariantsToSink 将主题变体列表及themeVariantManager.xml写入OPC输出目标并登记主部件关系
// 入参: ctx PPTX写出状态, presPart 演示文稿主部件路径, variants 主题变体切片, defaultW 默认页面宽(pt), defaultH 默认页面高(pt), allocPresRID 分配主部件关系ID回调
// 返回: []string 写入的部件路径列表, error 序列化或写出错误
func pptxWriteThemeVariantsToSink(ctx *pptxWriteContext, presPart string, variants []ThemeVariant, defaultW, defaultH float64, allocPresRID func() string) ([]string, error) {
	if ctx == nil || ctx.sink == nil || len(variants) == 0 {
		return nil, nil
	}
	baseDir := ctx.baseDir()
	mgrPart := baseDir + "themeVariants/themeVariantManager.xml"
	var written []string
	var buf []byte
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><t:themeVariantManager xmlns:t="`...)
	buf = append(buf, pptxNSTV...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `"><t:themeVariantLst>`...)
	for i, v := range variants {
		name := v.Name
		if name == "" {
			name = "Variant " + strconv.Itoa(i+1)
		}
		vid := strings.TrimSpace(v.ID)
		if vid == "" {
			vid = generateOPCItemUUID()
		}
		vw := v.Width
		if vw <= 0 {
			vw = defaultW
		}
		vh := v.Height
		if vh <= 0 {
			vh = defaultH
		}
		vThemePart := baseDir + "themeVariants/variant" + strconv.Itoa(i+1) + "/theme/theme1.xml"
		var thBytes []byte
		if v.Theme != nil {
			tb, err := v.Theme.MarshalXMLBytes()
			if err != nil {
				return nil, err
			}
			thBytes = tb
		} else if len(v.RawXML) > 0 {
			thBytes = v.RawXML
		} else {
			thBytes = pptxMarshalThemeBytes(nil)
		}
		if err := ctx.sink.addPart(vThemePart, pptxCTTheme, thBytes); err != nil {
			return nil, err
		}
		written = append(written, vThemePart)
		rid := "rId" + strconv.Itoa(i+1)
		relTgt := pptxResolveRelativeTarget(mgrPart, "/"+vThemePart, "", mgrPart)
		ctx.sink.addPartRel(mgrPart, rid, pptxRelTypeThemeVariant, relTgt, "")
		buf = append(buf, `<t:themeVariant name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `" vid="`...)
		buf = appendXMLEscaped(buf, vid)
		buf = append(buf, `" cx="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(vw), 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, pptxSafePtToEMU(vh), 10)
		buf = append(buf, `" r:id="`...)
		buf = appendXMLEscaped(buf, rid)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</t:themeVariantLst></t:themeVariantManager>`...)
	if err := ctx.sink.addPart(mgrPart, pptxCTThemeVariantManager, buf); err != nil {
		return nil, err
	}
	written = append(written, mgrPart)
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeThemeVariantManager, pptxResolveRelativeTarget(presPart, "/"+mgrPart, "", presPart), "")
	return written, nil
}

// pptxGroupChildWorldMatrix 构造组合子坐标系至幻灯片世界坐标系的精确2D仿射变换矩阵
// 入参: grp 组合元素指针, parentMat 父级世界变换矩阵
// 返回: gfxgo.Matrix 子元素坐标到世界坐标的复合变换矩阵
func pptxGroupChildWorldMatrix(grp *SlideElement, parentMat gfxgo.Matrix) gfxgo.Matrix {
	grpBounds := grp.Bounds
	var chBounds gfxgo.Rect
	if grp.GroupChildBounds != nil {
		chBounds = *grp.GroupChildBounds
	} else {
		chBounds = pptxGroupChildrenBounds(grp.Children, grpBounds)
	}
	if grpBounds.Empty() && !chBounds.Empty() {
		grpBounds = chBounds
	}
	grpXF := dmlTransform{
		X:        grpBounds.Min.X,
		Y:        grpBounds.Min.Y,
		W:        grpBounds.Width(),
		H:        grpBounds.Height(),
		Rot:      grp.Rotation,
		FlipH:    grp.FlipH,
		FlipV:    grp.FlipV,
		HasChOff: true,
		ChX:      chBounds.Min.X,
		ChY:      chBounds.Min.Y,
		ChW:      chBounds.Width(),
		ChH:      chBounds.Height(),
	}
	childMat := dmlGroupChildMatrix(grpXF)
	if !parentMat.IsZero() && !parentMat.IsIdentity() {
		return parentMat.Mul(childMat)
	}
	return childMat
}

// pptxTransformConnShapeToWorld 将组合局部坐标系下的元素外框与旋转翻转通过完整仿射矩阵映射为幻灯片世界坐标系连接信息
// 入参: el 目标形状元素, parentMat 所属组合到世界坐标的复合矩阵
// 返回: pptxConnShapeInfo 世界坐标系下的包围盒、旋转角与翻转标志
func pptxTransformConnShapeToWorld(el *SlideElement, parentMat gfxgo.Matrix) pptxConnShapeInfo {
	if parentMat.IsZero() || parentMat.IsIdentity() {
		return pptxConnShapeInfo{
			bounds: el.Bounds,
			rot:    el.Rotation,
			flipH:  el.FlipH,
			flipV:  el.FlipV,
		}
	}
	elXF := dmlTransform{
		X:     el.Bounds.Min.X,
		Y:     el.Bounds.Min.Y,
		W:     el.Bounds.Width(),
		H:     el.Bounds.Height(),
		Rot:   el.Rotation,
		FlipH: el.FlipH,
		FlipV: el.FlipV,
	}
	totalMat := parentMat.Mul(dmlTransformMatrix(elXF))
	wc := totalMat.TransformPoint(gfxgo.Pt(elXF.W*0.5, elXF.H*0.5))
	wx := totalMat.TransformPoint(gfxgo.Pt(elXF.W, elXF.H*0.5))
	wy := totalMat.TransformPoint(gfxgo.Pt(elXF.W*0.5, elXF.H))
	vxX, vxY := wx.X-wc.X, wx.Y-wc.Y
	vyX, vyY := wy.X-wc.X, wy.Y-wc.Y
	ww := math.Hypot(vxX, vxY) * 2.0
	wh := math.Hypot(vyX, vyY) * 2.0
	rot := mod360(math.Atan2(vxY, vxX) * 180.0 / math.Pi)
	det := vxX*vyY - vxY*vyX
	flipV := det < 0
	return pptxConnShapeInfo{
		bounds: gfxgo.RectXYWH(wc.X-ww*0.5, wc.Y-wh*0.5, ww, wh),
		rot:    rot,
		flipH:  false,
		flipV:  flipV,
	}
}

// pptxCollectConnShapes 递归收集幻灯片内全部形状ID到世界坐标系包围盒与旋转翻转的映射表
// 入参: elems 元素指针切片, out 目标映射表
func pptxCollectConnShapes(elems []*SlideElement, out map[uint32]pptxConnShapeInfo) {
	var walk func(el *SlideElement, parentMat gfxgo.Matrix, depth int)
	walk = func(el *SlideElement, parentMat gfxgo.Matrix, depth int) {
		if el == nil || depth >= pptxMaxGroupDepth {
			return
		}
		if el.ShapeID > 0 {
			out[el.ShapeID] = pptxTransformConnShapeToWorld(el, parentMat)
		}
		if el.Kind == "group" && len(el.Children) > 0 {
			nextMat := pptxGroupChildWorldMatrix(el, parentMat)
			for i := range el.Children {
				walk(&el.Children[i], nextMat, depth+1)
			}
		}
	}
	for _, el := range elems {
		walk(el, gfxgo.Identity(), 0)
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

// pptxRerouteSingleConnector 根据绑定的起止形状最新坐标、连接点与障碍包围盒重算单个连接符的包围盒、翻转、旋转与正交避障路由
// 入参: el 连接符元素指针, shapes ShapeID到最新几何信息的映射表
func pptxRerouteSingleConnector(el *SlideElement, shapes map[uint32]pptxConnShapeInfo) {
	pptxRerouteConnectorOrthogonal(el, shapes)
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

// baseDir 返回当前PPTX写出上下文的主部件目录前缀（未显式设置时默认"ppt/"）
// 返回: string 目录前缀（非空时以"/"结尾）
func (ctx *pptxWriteContext) baseDir() string {
	if ctx != nil && ctx.hasRootDir {
		return ctx.rootDir
	}
	return "ppt/"
}

// setRootDir 显式设置当前PPTX写出上下文的主部件目录前缀以兼容非ppt/主路径
// 入参: dir 主部件目录前缀（可为空串表示根路径）
func (ctx *pptxWriteContext) setRootDir(dir string) {
	if ctx == nil {
		return
	}
	clean := cleanOPCPartPath(dir)
	if clean != "" {
		clean = strings.TrimSuffix(clean, "/") + "/"
	}
	ctx.rootDir = clean
	ctx.hasRootDir = true
}

// lookupPreservedMediaByHash 在增量或保真写出模式下按内容哈希检索源包已有未变更媒体路径以启用零重压直拷
// 入参: sum 内容SHA-256摘要, wantExt 目标文件扩展名（小写无点号）
// 返回: string 源包中匹配的规范化部件路径, bool 是否命中可零重压直拷的源媒体
func (ctx *pptxWriteContext) lookupPreservedMediaByHash(sum [32]byte, wantExt string) (string, bool) {
	if ctx == nil || !ctx.hasPreservedPkg || ctx.preservedPkg == nil {
		return "", false
	}
	if !ctx.preservedMediaReady {
		ctx.preservedMediaReady = true
		ctx.preservedMediaByHash = make(map[[32]byte]string)
		baseDirLow := strings.ToLower(ctx.baseDir())
		for _, pt := range ctx.preservedPkg.listParts() {
			cleanPt := cleanOPCPartPath(pt)
			low := strings.ToLower(cleanPt)
			sub := low
			if baseDirLow != "" && strings.HasPrefix(low, baseDirLow) {
				sub = low[len(baseDirLow):]
			} else if strings.HasPrefix(low, "ppt/") {
				sub = low[4:]
			}
			if !strings.HasPrefix(sub, "media/") {
				continue
			}
			data, err := ctx.preservedPkg.readPart(cleanPt)
			if err != nil || len(data) == 0 {
				continue
			}
			h := sha256.Sum256(data)
			if _, exists := ctx.preservedMediaByHash[h]; !exists {
				ctx.preservedMediaByHash[h] = cleanPt
			}
		}
	}
	origPart, ok := ctx.preservedMediaByHash[sum]
	if !ok || origPart == "" {
		return "", false
	}
	origExt := strings.TrimPrefix(strings.ToLower(path.Ext(origPart)), ".")
	if wantExt != "" && origExt != "" && origExt != wantExt && !(origExt == "jpg" && wantExt == "jpeg") && !(origExt == "jpeg" && wantExt == "jpg") {
		return "", false
	}
	return origPart, true
}

// pptxAllocMediaPart 按内容哈希去重写入媒体部件并返回规范化OPC部件路径同时在保真/增量写出模式下复用源包压缩流零重压直拷
// 入参: data 图像原始字节, format 显式声明格式
// 返回: string 规范化OPC媒体部件路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocMediaPart(data []byte, format string) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	if ctx.mediaPool != nil {
		ext, ct := normalizeImageExtAndCT(data, format)
		partName, isNew := ctx.mediaPool.add(ext, data)
		cleanPart := cleanOPCPartPath(partName)
		if isNew {
			ctx.sink.setDefaultContentType(ext, ct)
			if err := ctx.sink.addPart(cleanPart, "", data); err != nil {
				ctx.err = err
				return "", false
			}
		} else if norm := normalizeOPCPartName(cleanPart); norm != "" {
			if ctx.reusedMediaParts == nil {
				ctx.reusedMediaParts = make(map[string]bool)
			}
			ctx.reusedMediaParts[norm] = true
		}
		return cleanPart, true
	}
	sum := sha256.Sum256(data)
	if existing, ok := ctx.mediaMap[sum]; ok {
		return existing, true
	}
	ext, ct := normalizeImageExtAndCT(data, format)
	if origPart, ok := ctx.lookupPreservedMediaByHash(sum, ext); ok {
		ctx.recordPreservedRef(origPart)
		ctx.mediaMap[sum] = origPart
		return origPart, true
	}
	ctx.mediaSeq++
	partName := ctx.baseDir() + "media/image" + strconv.Itoa(ctx.mediaSeq) + "." + ext
	ctx.sink.setDefaultContentType(ext, ct)
	if err := ctx.sink.addPart(partName, "", data); err != nil {
		ctx.err = err
		return "", false
	}
	ctx.mediaMap[sum] = partName
	return partName, true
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

// ensureSVGFonts 懒初始化SVG回退PNG光栅化所需的真实字体目录（含内嵌字体）
// 返回: *fontCatalog 可用于SVG文本渲染的字体目录指针
func (ctx *pptxWriteContext) ensureSVGFonts() *fontCatalog {
	if ctx == nil {
		return nil
	}
	if ctx.svgFontInit {
		return ctx.svgFontCat
	}
	ctx.svgFontInit = true
	cat := newFontCatalogWithOptions(FontOptions{}, nil)
	for _, ef := range ctx.embeddedFonts {
		if len(ef.Data) > 0 {
			_ = cat.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
		}
	}
	ctx.svgFontCat = cat
	return cat
}

// recordPreservedRef 将经由addRawRel直接引用的源包部件纳入受保护集合以防模板流式孤儿清理误删
// 入参: partPath 源OPC部件路径
func (ctx *pptxWriteContext) recordPreservedRef(partPath string) {
	if ctx == nil || partPath == "" {
		return
	}
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return
	}
	if ctx.preservedRefParts == nil {
		ctx.preservedRefParts = make(map[string]bool)
	}
	ctx.preservedRefParts[norm] = true
}

// allocThemeOverridePart 递增分配不与原包既有部件碰撞的新themeOverride部件路径
// 返回: string 新的themeOverride部件路径
func (ctx *pptxWriteContext) allocThemeOverridePart() string {
	baseDir := ctx.baseDir()
	for {
		ctx.themeOvrSeq++
		cand := baseDir + "theme/themeOverride" + strconv.Itoa(ctx.themeOvrSeq) + ".xml"
		if !ctx.hasPreservedPkg || ctx.preservedPkg == nil || !ctx.preservedPkg.hasPart(cand) {
			return cand
		}
	}
}

// pptxAllocLegacyCommentIdx 校验或分配合法无符号非负整数传统批注idx并同步更新所属作者的lastIdx最大值
// 入参: authorNumID 传统批注作者数字ID, rawID 待校验的原始批注ID
// 返回: uint32 合法且不与同作者冲突的非负整数idx
func (ctx *pptxWriteContext) pptxAllocLegacyCommentIdx(authorNumID int, rawID string) uint32 {
	if ctx.legacyAuthorUsedIdx == nil {
		ctx.legacyAuthorUsedIdx = make(map[int]map[uint32]bool)
	}
	used := ctx.legacyAuthorUsedIdx[authorNumID]
	if used == nil {
		used = make(map[uint32]bool)
		ctx.legacyAuthorUsedIdx[authorNumID] = used
	}
	authorIdx := -1
	for i := range ctx.legacyAuthors {
		if ctx.legacyAuthors[i].numID == authorNumID {
			authorIdx = i
			break
		}
	}
	var curLast uint32
	if authorIdx >= 0 {
		curLast = ctx.legacyAuthors[authorIdx].lastIdx
	}
	val, ok := pptxParseLegacyCommentIdx(rawID)
	if !ok || used[val] {
		cand := curLast + 1
		if cand == 0 {
			cand = 1
		}
		for used[cand] {
			cand++
			if cand == 0 {
				cand = 1
			}
		}
		val = cand
	}
	used[val] = true
	if authorIdx >= 0 && val > ctx.legacyAuthors[authorIdx].lastIdx {
		ctx.legacyAuthors[authorIdx].lastIdx = val
	}
	return val
}

// pptxAllocUniqueModernCommentID 在演示文稿级写出上下文内跨页与同页严格去重并生成合法现代批注或回复GUID
// 入参: rawID 原始批注或回复ID, isReply 是否为回复节点
// 返回: string 全局唯一且格式合法的花括号GUID
func (ctx *pptxWriteContext) pptxAllocUniqueModernCommentID(rawID string, isReply bool) string {
	if ctx.usedModernCommentIDs == nil {
		ctx.usedModernCommentIDs = make(map[string]bool)
	}
	cand := strings.TrimSpace(rawID)
	if pptxIsValidGUID(cand) {
		up := strings.ToUpper(cand)
		if !ctx.usedModernCommentIDs[up] {
			ctx.usedModernCommentIDs[up] = true
			return cand
		}
	}
	prefix := uint32(0xC0000000)
	if isReply {
		prefix = 0xE0000000
	}
	for {
		ctx.modernCommentGUIDSeq++
		seq := ctx.modernCommentGUIDSeq
		gen := pptxFormatCommentGUID(prefix, seq)
		up := strings.ToUpper(gen)
		if !ctx.usedModernCommentIDs[up] {
			ctx.usedModernCommentIDs[up] = true
			return gen
		}
	}
}

// pptxRegisterModernAuthorWithMeta 按(UserID,ProviderID,Name)复合身份去重注册Office 365现代批注作者并保留元数据，严格校验GUID格式防范旧版数字ID与重复作者GUID
// 入参: name 作者姓名, initials 作者首字母缩写, preferredID 优先使用的作者GUID, userID 用户AAD/邮箱标识, providerID 身份提供方标识
// 返回: string 唯一合法现代批注作者GUID
func (ctx *pptxWriteContext) pptxRegisterModernAuthorWithMeta(name, initials, preferredID, userID, providerID string) string {
	if name == "" {
		name = "Author"
	}
	key := pptxModernAuthorIdentityKey(name, userID, providerID)
	if id, ok := ctx.modernAuthorIDs[key]; ok {
		for i := range ctx.modernAuthors {
			if ctx.modernAuthors[i].id == id {
				if ctx.modernAuthors[i].userID == "" && userID != "" {
					ctx.modernAuthors[i].userID = userID
				}
				if ctx.modernAuthors[i].providerID == "" && providerID != "" {
					ctx.modernAuthors[i].providerID = providerID
				}
				break
			}
		}
		return id
	}
	prefTrim := strings.TrimSpace(preferredID)
	if strings.TrimSpace(userID) == "" && strings.TrimSpace(providerID) == "" && pptxIsValidGUID(prefTrim) {
		for i := range ctx.modernAuthors {
			if strings.EqualFold(ctx.modernAuthors[i].id, prefTrim) && ctx.modernAuthors[i].name == name {
				return ctx.modernAuthors[i].id
			}
		}
	}
	if ctx.modernAuthorUsedIDs == nil {
		ctx.modernAuthorUsedIDs = make(map[string]bool, len(ctx.modernAuthors)+4)
		for _, a := range ctx.modernAuthors {
			if a.id != "" {
				ctx.modernAuthorUsedIDs[strings.ToUpper(strings.TrimSpace(a.id))] = true
			}
		}
	}
	id := prefTrim
	if !pptxIsValidGUID(id) || ctx.modernAuthorUsedIDs[strings.ToUpper(id)] {
		seq := uint64(len(ctx.modernAuthors)) + 1
		for {
			cand := pptxFormatAuthorGUID(seq)
			if !ctx.modernAuthorUsedIDs[cand] {
				id = cand
				break
			}
			seq++
		}
	}
	ctx.modernAuthorUsedIDs[strings.ToUpper(id)] = true
	if initials == "" {
		initials = pptxAuthorInitials(name)
	}
	ctx.modernAuthorIDs[key] = id
	ctx.modernAuthors = append(ctx.modernAuthors, pptxCommentAuthorEntry{
		id:         id,
		name:       name,
		initials:   initials,
		userID:     userID,
		providerID: providerID,
	})
	return id
}

// pptxAllocChartPart 生成经典DrawingML图表或ChartEx扩展图表XML及附属部件写入OPC输出目标并返回规范化图表部件路径
// 入参: chart 图表数据模型
// 返回: string 规范化图表部件路径, string 图表关系类型URI, bool 是否为ChartEx扩展图表, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocChartPart(chart *Chart) (string, string, bool, bool) {
	if chart == nil || ctx.err != nil {
		return "", "", false, false
	}
	baseDir := ctx.baseDir()
	ct, relType, extPrefix, isEx := chartPartMeta(chart)
	ctx.chartSeq++
	fileName := extPrefix + strconv.Itoa(ctx.chartSeq) + ".xml"
	partName := baseDir + "charts/" + fileName
	nextRel := 1
	extRID := ""
	if chartShouldEmbedWorkbook(chart) {
		wbBytes, berr := buildChartEmbeddedWorkbook(chart)
		if berr != nil && len(chart.ExternalWorkbook) > 0 {
			seriesChanged := chart.hasOrigSeriesFingerprint && chartSeriesDataFingerprint(chart) != chart.origSeriesFingerprint
			if !seriesChanged {
				wbBytes = bytes.Clone(chart.ExternalWorkbook)
			}
		}
		if len(wbBytes) > 0 {
			ctx.embedSeq++
			embedFile := "Microsoft_Excel_Worksheet" + strconv.Itoa(ctx.embedSeq) + ".xlsx"
			embedPart := baseDir + "embeddings/" + embedFile
			ctx.sink.setDefaultContentType("xlsx", pptxCTExcelPackage)
			if err := ctx.sink.addPart(embedPart, pptxCTExcelPackage, wbBytes); err != nil {
				ctx.err = err
				return "", "", false, false
			}
			extRID = "rId" + strconv.Itoa(nextRel)
			nextRel++
			ctx.sink.addPartRel(partName, extRID, pptxRelTypePackage, pptxResolveRelativeTarget(partName, "/"+embedPart, "", partName), "")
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
		sf := "style" + strconv.Itoa(ctx.chartStyleSeq) + ".xml"
		if err := ctx.sink.addPart(baseDir+"charts/"+sf, pptxCTChartStyle, styleXML); err != nil {
			ctx.err = err
			return "", "", false, false
		}
		ctx.sink.addPartRel(partName, "rId"+strconv.Itoa(nextRel), pptxRelTypeChartStyle, sf, "")
		nextRel++
	}
	if len(colorXML) > 0 {
		ctx.chartStyleSeq++
		cf := "colors" + strconv.Itoa(ctx.chartStyleSeq) + ".xml"
		if err := ctx.sink.addPart(baseDir+"charts/"+cf, pptxCTChartColorStyle, colorXML); err != nil {
			ctx.err = err
			return "", "", false, false
		}
		ctx.sink.addPartRel(partName, "rId"+strconv.Itoa(nextRel), pptxRelTypeChartColorStyle, cf, "")
	}
	return partName, relType, isEx, true
}

// pptxAllocRawPart 按内容、扩展名、内容类型与目录去重写入OLE对象、3D模型或现代扩展图形依赖的原始二进制/XML部件
// 入参: origPath 源OPC部件路径, ct 部件内容类型, data 部件字节数据
// 返回: string 目标包内规范化路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocRawPart(origPath, ct string, data []byte) (string, bool) {
	return ctx.pptxAllocRawPartWithSig(origPath, ct, data, "")
}

// pptxAllocRawPartWithSig 按内容、扩展名、内容类型、目标目录与子关系指纹去重写入原始二进制/XML部件并防止序号溢出碰撞
// 入参: origPath 源OPC部件路径, ct 部件内容类型, data 部件字节数据, subRelSig 子关系树内容指纹
// 返回: string 目标包内规范化路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocRawPartWithSig(origPath, ct string, data []byte, subRelSig string) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	cleanOrig := cleanOPCPartPath(origPath)
	normOrig := normalizeOPCPartName(cleanOrig)
	ext := strings.TrimPrefix(strings.ToLower(path.Ext(cleanOrig)), ".")
	if ext == "" {
		ext = "bin"
	}
	baseDir := ctx.baseDir()
	dir := baseDir + "embeddings"
	if origDir := path.Dir(cleanOrig); origDir != "" && origDir != "." {
		lowDir := strings.ToLower(origDir)
		baseLow := strings.ToLower(baseDir)
		if (baseLow != "" && strings.HasPrefix(lowDir+"/", baseLow)) || strings.HasPrefix(lowDir, "ppt/") {
			dir = origDir
		}
	}
	if ct == "" {
		switch ext {
		case "xml":
			ct = ctXML
		case "glb":
			ct = pptxCTGLB
		case "gltf":
			ct = pptxCTGLTF
		default:
			ct = "application/octet-stream"
		}
	}
	if ext == "glb" || ext == "gltf" {
		ctx.sink.setDefaultContentType(ext, ct)
	}
	h := sha256.New()
	h.Write([]byte(strings.ToLower(dir)))
	h.Write([]byte{0})
	h.Write([]byte(ext))
	h.Write([]byte{0})
	h.Write([]byte(strings.ToLower(ct)))
	h.Write([]byte{0})
	h.Write([]byte(subRelSig))
	h.Write([]byte{0})
	h.Write(data)
	var sum [32]byte
	h.Sum(sum[:0])
	if existing, ok := ctx.rawPartMap[sum]; ok {
		if normOrig != "" {
			if ctx.rawPartWritten == nil {
				ctx.rawPartWritten = make(map[string]string)
			}
			ctx.rawPartWritten[normOrig] = existing
		}
		return existing, true
	}
	if ctx.writtenRawParts == nil {
		ctx.writtenRawParts = make(map[string]bool)
	}
	trimmedDir := strings.TrimSuffix(dir, "/")
	var partName string
	for {
		if ctx.rawPartSeq == math.MaxUint64 {
			ctx.rawPartSeq = 1
		} else {
			ctx.rawPartSeq++
		}
		cand := trimmedDir + "/rawPart" + strconv.FormatUint(ctx.rawPartSeq, 10) + "." + ext
		candNorm := normalizeOPCPartName(cand)
		if ctx.writtenRawParts[candNorm] {
			continue
		}
		if ctx.hasPreservedPkg && ctx.preservedPkg != nil && ctx.preservedPkg.hasPart(cand) {
			continue
		}
		partName = cand
		ctx.writtenRawParts[candNorm] = true
		break
	}
	if err := ctx.sink.addPart(partName, ct, data); err != nil {
		ctx.err = err
		return "", false
	}
	ctx.rawPartMap[sum] = partName
	if normOrig != "" {
		if ctx.rawPartWritten == nil {
			ctx.rawPartWritten = make(map[string]string)
		}
		ctx.rawPartWritten[normOrig] = partName
	}
	return partName, true
}

// pptxAllocAVMediaPart 按内容哈希去重写入音视频媒体部件并返回规范化OPC部件路径
// 入参: kind 媒体类别(audio或video), data 媒体原始字节, format 显式声明格式
// 返回: string 规范化OPC音视频部件路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocAVMediaPart(kind string, data []byte, format string) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	sum := sha256.Sum256(data)
	if existing, ok := ctx.avMap[sum]; ok {
		return existing, true
	}
	ext, ct := pptxMediaExtAndCT(kind, format, data)
	if origPart, ok := ctx.lookupPreservedMediaByHash(sum, ext); ok {
		ctx.recordPreservedRef(origPart)
		ctx.avMap[sum] = origPart
		return origPart, true
	}
	ctx.avSeq++
	partName := ctx.baseDir() + "media/media" + strconv.Itoa(ctx.avSeq) + "." + ext
	ctx.sink.setDefaultContentType(ext, ct)
	if err := ctx.sink.addPart(partName, "", data); err != nil {
		ctx.err = err
		return "", false
	}
	ctx.avMap[sum] = partName
	return partName, true
}

// Clone 返回当前Presentation的完全独立深拷贝，无副作用且不修改原演示文稿
// 返回: *Presentation 深拷贝后的演示文稿指针
func (p *Presentation) Clone() *Presentation {
	return pptxClonePresentationPtr(p)
}

// SetSize 设置演示文稿幻灯片逻辑宽高（单位pt，过滤NaN与无穷大）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
func (p *Presentation) SetSize(wPt, hPt float64) {
	if p == nil {
		return
	}
	if pptxIsFinite(wPt) && wPt > 0 {
		p.Width = wPt
	}
	if pptxIsFinite(hPt) && hPt > 0 {
		p.Height = hPt
	}
}

// SetProtection 设置演示文稿的只读修改保护配置，提供明文口令且未含哈希时自动派生标准保护哈希，空配置清除保护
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
	pw := cp.Password
	cp.Password = nil
	defer clear(pw)
	if len(cp.Hash.Hash) == 0 && cp.Hash.LegacyXOR == 0 && len(pw) > 0 {
		alg := cp.Hash.Algorithm
		if alg == "" {
			alg = "SHA-512"
		}
		spin := cp.Hash.SpinCount
		if spin == 0 {
			spin = offCryptoDefaultSpinCount
		}
		ph, err := hashProtectionPassword(pw, alg, spin)
		if err != nil {
			return err
		}
		cp.Hash = ph
	}
	p.Protection = cp
	return nil
}

// AddThemeVariant 向演示文稿追加一个主题变体定义（深拷贝Theme模型）
// 入参: variant 主题变体定义
// 返回: error 参数为空错误
func (p *Presentation) AddThemeVariant(variant ThemeVariant) error {
	if p == nil {
		return ErrNilArgument
	}
	cp := ThemeVariant{
		Name:   variant.Name,
		ID:     strings.TrimSpace(variant.ID),
		Width:  variant.Width,
		Height: variant.Height,
		Theme:  pptxCloneThemePublicPtr(variant.Theme),
		RawXML: bytes.Clone(variant.RawXML),
	}
	if cp.Name == "" {
		cp.Name = "Variant " + strconv.Itoa(len(p.ThemeVariants)+1)
	}
	if cp.ID == "" {
		cp.ID = generateOPCItemUUID()
	}
	if cp.Width <= 0 {
		cp.Width = p.Width
	}
	if cp.Height <= 0 {
		cp.Height = p.Height
	}
	p.ThemeVariants = append(p.ThemeVariants, cp)
	return nil
}

// ApplyThemeVariant 将指定0基索引处的主题变体应用为演示文稿当前主题并触发全量样式重求值
// 入参: index 0基主题变体索引
// 返回: error 参数为空、越界或变体主题无效错误
func (p *Presentation) ApplyThemeVariant(index int) error {
	if p == nil {
		return ErrNilArgument
	}
	if index < 0 || index >= len(p.ThemeVariants) {
		return fmt.Errorf("%w: theme variant index %d out of [0,%d)", ErrOutOfRange, index, len(p.ThemeVariants))
	}
	v := p.ThemeVariants[index]
	th := v.Theme
	if th == nil && len(v.RawXML) > 0 {
		parsed, err := ParseThemeXML(v.RawXML)
		if err != nil {
			return err
		}
		th = parsed
	}
	if th == nil {
		return fmt.Errorf("%w: theme variant %d has nil theme", ErrInvalidArgument, index)
	}
	return p.ApplyTheme(th)
}

// SetHeaderFooter 统一配置演示文稿母版、版式及全部幻灯片的页眉、页脚、日期与幻灯片编号显示及内容
// 入参: cfg 页眉页脚统一配置结构体
// 返回: error 接收者为空错误
func (p *Presentation) SetHeaderFooter(cfg SlideHeaderFooterConfig) error {
	if p == nil {
		return ErrNilArgument
	}
	applyHF := func(dst **SlideHeaderFooter) {
		if cfg.ShowDateTime == nil && cfg.ShowFooter == nil && cfg.ShowSlideNumber == nil && cfg.ShowHeader == nil {
			return
		}
		if *dst == nil {
			*dst = &SlideHeaderFooter{}
		}
		if cfg.ShowDateTime != nil {
			v := *cfg.ShowDateTime
			(*dst).DateTime = &v
		}
		if cfg.ShowFooter != nil {
			v := *cfg.ShowFooter
			(*dst).Footer = &v
		}
		if cfg.ShowSlideNumber != nil {
			v := *cfg.ShowSlideNumber
			(*dst).SlideNumber = &v
		}
		if cfg.ShowHeader != nil {
			v := *cfg.ShowHeader
			(*dst).Header = &v
		}
	}
	if cfg.HideOnTitleSlide != nil {
		showSpecial := !*cfg.HideOnTitleSlide
		p.ShowSpecialPlaceholdersOnTitleSlide = &showSpecial
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		applyHF(&m.HeaderFooter)
		for _, ly := range m.Layouts {
			if ly == nil {
				continue
			}
			applyHF(&ly.HeaderFooter)
		}
	}
	hideTitle := cfg.HideOnTitleSlide != nil && *cfg.HideOnTitleSlide
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		isTitle := false
		if _, ly := pptxFindSourceLayoutAndMaster(p, sl); ly != nil && (ly.Type == "title" || ly.Type == "ctrTitle") {
			isTitle = true
		} else if strings.EqualFold(strings.TrimSpace(sl.LayoutName), "Title Slide") || strings.EqualFold(strings.TrimSpace(sl.LayoutName), "title") || strings.EqualFold(strings.TrimSpace(sl.LayoutName), "ctrTitle") {
			isTitle = true
		}
		if hideTitle && isTitle {
			bFalse := false
			_ = sl.SetHeaderFooter(SlideHeaderFooterConfig{
				ShowDateTime:    &bFalse,
				ShowFooter:      &bFalse,
				ShowSlideNumber: &bFalse,
				ShowHeader:      &bFalse,
			})
			continue
		}
		if err := sl.SetHeaderFooter(cfg); err != nil {
			return err
		}
	}
	return nil
}

// VerifyProtectionPassword 校验给定口令是否匹配当前演示文稿的修改保护配置
// 入参: pw 待校验口令字节
// 返回: bool 口令是否匹配
func (p *Presentation) VerifyProtectionPassword(pw []byte) bool {
	ok, err := p.VerifyProtectionPasswordContext(context.Background(), pw)
	return err == nil && ok
}

// VerifyProtectionPasswordContext 携带上下文校验给定口令是否匹配当前演示文稿的修改保护配置
// 入参: ctx 取消上下文，nil采用Background, pw 待校验口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (p *Presentation) VerifyProtectionPasswordContext(ctx context.Context, pw []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if p == nil {
		return false, nil
	}
	return p.Protection.VerifyPasswordContext(ctx, pw)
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
		owner:    p,
	}
	p.Masters = append(p.Masters, m)
	return m
}

// DeleteMaster 删除指定索引处的幻灯片母版并同步清理幻灯片对被删母版版式的悬空引用
// 入参: idx 待删除母版0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteMaster(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Masters) {
		return fmt.Errorf("%w: master index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Masters))
	}
	removed := p.Masters[idx]
	if removed != nil {
		deadLayouts := make(map[*SlideLayout]bool, len(removed.Layouts))
		deadPaths := make(map[string]bool, len(removed.Layouts))
		for _, ly := range removed.Layouts {
			if ly != nil {
				deadLayouts[ly] = true
				if ly.partPath != "" {
					deadPaths[normalizeOPCPartName(ly.partPath)] = true
				}
			}
		}
		for _, sl := range p.Slides {
			if sl == nil {
				continue
			}
			if sl.layoutRef != nil && deadLayouts[sl.layoutRef] {
				sl.layoutRef = nil
				sl.layoutPath = ""
			} else if sl.layoutPath != "" && deadPaths[normalizeOPCPartName(sl.layoutPath)] {
				sl.layoutPath = ""
			}
		}
		removed.owner = nil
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
	pptxClearPresentationOrigSlideIndices(p)
	sl := &Slide{owner: p}
	p.Slides = append(p.Slides, sl)
	return sl
}

// AddSlideWithLayout 基于指定SlideLayout指针追加新幻灯片并自动实例化版式占位符返回稳定指针
// 入参: layout 目标幻灯片版式指针
// 返回: *Slide 新增幻灯片指针
func (p *Presentation) AddSlideWithLayout(layout *SlideLayout) *Slide {
	if p == nil {
		return nil
	}
	pptxClearPresentationOrigSlideIndices(p)
	sl := &Slide{
		layoutRef: layout,
		owner:     p,
	}
	if layout != nil {
		sl.LayoutName = layout.Name
		sl.layoutPath = layout.partPath
		sl.Elements = pptxInstantiateLayoutPlaceholders(layout)
	}
	p.Slides = append(p.Slides, sl)
	return sl
}

// AddSlideWithLayoutName 按版式名称或类型在多母版中匹配版式并自动实例化占位符追加新幻灯片
// 入参: layoutName 目标版式名称或类型
// 返回: *Slide 新增幻灯片指针
func (p *Presentation) AddSlideWithLayoutName(layoutName string) *Slide {
	if p == nil {
		return nil
	}
	if ly := p.FindLayout(layoutName); ly != nil {
		return p.AddSlideWithLayout(ly)
	}
	pptxClearPresentationOrigSlideIndices(p)
	sl := &Slide{
		LayoutName: layoutName,
		owner:      p,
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
		cand := pptxFormatSectionGUID(uint64(seq), uint64(seq))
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

// AddCustomShow 向演示文稿追加自定义放映方案并返回其指针（防uint32回绕重复ID）
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
// 返回: *PresentationCustomShow 新增自定义放映指针
func (p *Presentation) AddCustomShow(name string, slideIndices ...int) *PresentationCustomShow {
	if p == nil {
		return nil
	}
	nextID, ok := pptxAllocCustomShowID(p.CustomShows)
	if !ok {
		return nil
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	p.CustomShows = append(p.CustomShows, PresentationCustomShow{
		ID:           nextID,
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

// InsertSlide 在指定位置插入给定幻灯片指针并同步维护分节、自定义放映及内部幻灯片跳转偏移
// 入参: idx 插入目标0基索引, slide 待插入幻灯片指针
// 返回: error 参数非法或索引越界错误
func (p *Presentation) InsertSlide(idx int, slide *Slide) error {
	if p == nil || slide == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx > len(p.Slides) {
		return fmt.Errorf("%w: slide insert index %d out of [0,%d]", ErrOutOfRange, idx, len(p.Slides))
	}
	origPartSet := make(map[string]bool, len(p.Slides))
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		if p.srcPkg != nil && sl.srcPartPath != "" {
			origPartSet[normalizeOPCPartName(sl.srcPartPath)] = true
		}
		if sl.jumpPartPath != "" {
			origPartSet[normalizeOPCPartName(sl.jumpPartPath)] = true
		}
	}
	p.Slides = append(p.Slides, nil)
	copy(p.Slides[idx+1:], p.Slides[idx:])
	slide.owner = p
	p.Slides[idx] = slide
	pptxClearPresentationOrigSlideIndices(p)
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnInsert(p.Sections[i].SlideIndices, idx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnInsert(p.CustomShows[i].SlideIndices, idx)
	}
	remap := func(uri string) (string, bool) {
		if len(origPartSet) > 0 {
			resolvedNorm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
			norm := normalizeOPCPartName(uri)
			if origPartSet[resolvedNorm] || (norm != "" && origPartSet[norm]) {
				return uri, true
			}
		}
		if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= idx+1 {
			dir := path.Dir(cleanOPCPartPath(uri))
			if dir != "" && dir != "." {
				return dir + "/slide" + strconv.Itoa(n+1) + ".xml", true
			}
			return "slide" + strconv.Itoa(n+1) + ".xml", true
		}
		return uri, true
	}
	for _, sl := range p.Slides {
		if sl != nil {
			pptxRewriteSlideJumps(sl, remap)
		}
	}
	return nil
}

// DeleteSlide 删除指定索引处的幻灯片并同步清理分节、自定义放映及内部幻灯片跳转与Zoom中的悬空引用
// 入参: idx 待删除幻灯片0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteSlide(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Slides) {
		return fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Slides))
	}
	deleted := p.Slides[idx]
	deletedNorms := make(map[string]bool, 2)
	if deleted != nil {
		if deleted.srcPartPath != "" {
			deletedNorms[normalizeOPCPartName(deleted.srcPartPath)] = true
		}
		if deleted.jumpPartPath != "" {
			deletedNorms[normalizeOPCPartName(deleted.jumpPartPath)] = true
		}
	}
	copy(p.Slides[idx:], p.Slides[idx+1:])
	p.Slides[len(p.Slides)-1] = nil
	p.Slides = p.Slides[:len(p.Slides)-1]
	pptxClearPresentationOrigSlideIndices(p)
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnDelete(p.Sections[i].SlideIndices, idx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnDelete(p.CustomShows[i].SlideIndices, idx)
	}
	survivingOrig := make(map[string]bool, len(p.Slides))
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		if p.srcPkg != nil && sl.srcPartPath != "" {
			survivingOrig[normalizeOPCPartName(sl.srcPartPath)] = true
		}
		if sl.jumpPartPath != "" {
			survivingOrig[normalizeOPCPartName(sl.jumpPartPath)] = true
		}
	}
	aliveSectionFirstPart := make(map[string]string, len(p.Sections))
	for _, sec := range p.Sections {
		secKey := strings.ToUpper(strings.TrimSpace(sec.ID))
		if secKey == "" {
			continue
		}
		for _, si := range sec.SlideIndices {
			if si >= 0 && si < len(p.Slides) && p.Slides[si] != nil {
				part := pptxEnsureSlideJumpPartPath(p, p.Slides[si], presDir)
				if part != "" {
					aliveSectionFirstPart[secKey] = part
					survivingOrig[normalizeOPCPartName(part)] = true
					break
				}
			}
		}
	}
	remap := func(uri string) (string, bool) {
		resolvedNorm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
		norm := normalizeOPCPartName(uri)
		if len(deletedNorms) > 0 && (deletedNorms[resolvedNorm] || (norm != "" && deletedNorms[norm])) {
			return "", false
		}
		if len(survivingOrig) > 0 && (survivingOrig[resolvedNorm] || (norm != "" && survivingOrig[norm])) {
			return uri, true
		}
		if n, ok := pptxParseSlideIndexFromURI(uri); ok {
			if n == idx+1 {
				return "", false
			}
			if n > idx+1 {
				dir := path.Dir(cleanOPCPartPath(uri))
				if dir == "." {
					dir = ""
				}
				if dir != "" {
					return dir + "/slide" + strconv.Itoa(n-1) + ".xml", true
				}
				return "slide" + strconv.Itoa(n-1) + ".xml", true
			}
		}
		return uri, true
	}
	for _, sl := range p.Slides {
		if sl != nil {
			pptxRewriteSlideJumpsWithSections(sl, remap, aliveSectionFirstPart)
		}
	}
	return nil
}

// DuplicateSlide 深拷贝指定索引处的幻灯片并原地插入到其后方，同时严格重分配唯一现代批注GUID并同步更新分节、自定义放映及内部跳页偏移
// 入参: idx 源幻灯片0基索引
// 返回: *Slide 复制并插入后的幻灯片指针, error 参数非法或索引越界错误
func (p *Presentation) DuplicateSlide(idx int) (*Slide, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Slides) || p.Slides[idx] == nil {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Slides))
	}
	origPartSet := make(map[string]bool, len(p.Slides))
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		if p.srcPkg != nil && sl.srcPartPath != "" {
			origPartSet[normalizeOPCPartName(sl.srcPartPath)] = true
		}
		if sl.jumpPartPath != "" {
			origPartSet[normalizeOPCPartName(sl.jumpPartPath)] = true
		}
	}
	cloned := pptxCloneSlidePtr(p.Slides[idx])
	pptxClearSlideSrcBindings(cloned)
	cloned.jumpPartPath = ""
	cloned.origSlideID = 0
	pptxReassignSlideCommentGUIDs(p, cloned)
	cloned.owner = p
	dstIdx := idx + 1
	p.Slides = append(p.Slides, nil)
	copy(p.Slides[dstIdx+1:], p.Slides[dstIdx:])
	p.Slides[dstIdx] = cloned
	pptxClearPresentationOrigSlideIndices(p)
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnInsert(p.Sections[i].SlideIndices, dstIdx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnInsert(p.CustomShows[i].SlideIndices, dstIdx)
	}
	remap := func(uri string) (string, bool) {
		if len(origPartSet) > 0 {
			resolvedNorm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
			norm := normalizeOPCPartName(uri)
			if origPartSet[resolvedNorm] || (norm != "" && origPartSet[norm]) {
				return uri, true
			}
		}
		if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= dstIdx+1 {
			dir := path.Dir(cleanOPCPartPath(uri))
			if dir != "" && dir != "." {
				return dir + "/slide" + strconv.Itoa(n+1) + ".xml", true
			}
			return "slide" + strconv.Itoa(n+1) + ".xml", true
		}
		return uri, true
	}
	for _, sl := range p.Slides {
		if sl != nil {
			pptxRewriteSlideJumps(sl, remap)
		}
	}
	return cloned, nil
}

// MoveSlide 将指定索引处的幻灯片移动至目标索引位置并同步更新分节、自定义放映及内部幻灯片跳转引用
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
	origPartSet := make(map[string]bool, len(p.Slides))
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	for _, s := range p.Slides {
		if s == nil {
			continue
		}
		if p.srcPkg != nil && s.srcPartPath != "" {
			origPartSet[normalizeOPCPartName(s.srcPartPath)] = true
		}
		if s.jumpPartPath != "" {
			origPartSet[normalizeOPCPartName(s.jumpPartPath)] = true
		}
	}
	sl := p.Slides[from]
	if from < to {
		copy(p.Slides[from:to], p.Slides[from+1:to+1])
	} else {
		copy(p.Slides[to+1:from+1], p.Slides[to:from])
	}
	p.Slides[to] = sl
	pptxClearPresentationOrigSlideIndices(p)
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnMove(p.Sections[i].SlideIndices, from, to)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnMove(p.CustomShows[i].SlideIndices, from, to)
	}
	remap := func(uri string) (string, bool) {
		if len(origPartSet) > 0 {
			resolvedNorm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
			norm := normalizeOPCPartName(uri)
			if origPartSet[resolvedNorm] || (norm != "" && origPartSet[norm]) {
				return uri, true
			}
		}
		if n, ok := pptxParseSlideIndexFromURI(uri); ok {
			oldIdx := n - 1
			newIdx := oldIdx
			if oldIdx == from {
				newIdx = to
			} else if from < to && oldIdx > from && oldIdx <= to {
				newIdx = oldIdx - 1
			} else if from > to && oldIdx >= to && oldIdx < from {
				newIdx = oldIdx + 1
			}
			if newIdx != oldIdx {
				dir := path.Dir(cleanOPCPartPath(uri))
				if dir != "" && dir != "." {
					return dir + "/slide" + strconv.Itoa(newIdx+1) + ".xml", true
				}
				return "slide" + strconv.Itoa(newIdx+1) + ".xml", true
			}
		}
		return uri, true
	}
	for _, s := range p.Slides {
		if s != nil {
			pptxRewriteSlideJumps(s, remap)
		}
	}
	return nil
}

// ReorderSlides 按指定0基排列切片重新排序全部幻灯片并同步重映射分节、自定义放映与内部跳转索引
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
	origPartSet := make(map[string]bool, n)
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if presDir == "" {
		presDir = "ppt/"
	}
	for _, s := range p.Slides {
		if s == nil {
			continue
		}
		if p.srcPkg != nil && s.srcPartPath != "" {
			origPartSet[normalizeOPCPartName(s.srcPartPath)] = true
		}
		if s.jumpPartPath != "" {
			origPartSet[normalizeOPCPartName(s.jumpPartPath)] = true
		}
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
	pptxClearPresentationOrigSlideIndices(p)
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxRemapIndicesOnReorder(p.Sections[i].SlideIndices, oldToNew)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxRemapIndicesOnReorder(p.CustomShows[i].SlideIndices, oldToNew)
	}
	remap := func(uri string) (string, bool) {
		if len(origPartSet) > 0 {
			resolvedNorm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
			norm := normalizeOPCPartName(uri)
			if origPartSet[resolvedNorm] || (norm != "" && origPartSet[norm]) {
				return uri, true
			}
		}
		if num, ok := pptxParseSlideIndexFromURI(uri); ok && num >= 1 && num <= n {
			newIdx := oldToNew[num-1]
			if newIdx != num-1 {
				dir := path.Dir(cleanOPCPartPath(uri))
				if dir != "" && dir != "." {
					return dir + "/slide" + strconv.Itoa(newIdx+1) + ".xml", true
				}
				return "slide" + strconv.Itoa(newIdx+1) + ".xml", true
			}
		}
		return uri, true
	}
	for _, s := range p.Slides {
		if s != nil {
			pptxRewriteSlideJumps(s, remap)
		}
	}
	return nil
}

// pptxImportSlide 内部导入单张幻灯片实现，支持按UseDestinationTheme沿用目标主题/母版以及单页导入时清理隔离不可达跳页与死Zoom
// 入参: src 源演示文稿指针, slideIdx 源幻灯片0基索引, opt 导入主题与母版策略选项, keepInternalJumps 是否保留源内部跳页供AppendPresentation统一重映射, usedCommentGUIDs 批量导入时共享的已占用大写批注GUID集合（可为nil）
// 返回: *Slide 导入后新增的幻灯片指针, error 参数非法或索引越界错误
func (p *Presentation) pptxImportSlide(src *Presentation, slideIdx int, opt PresentationImportOptions, keepInternalJumps bool, usedCommentGUIDs map[string]bool) (*Slide, error) {
	if p == nil || src == nil {
		return nil, ErrNilArgument
	}
	if slideIdx < 0 || slideIdx >= len(src.Slides) || src.Slides[slideIdx] == nil {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(src.Slides))
	}
	srcSlide := src.Slides[slideIdx]
	srcPresDir := pptxPartDirPrefix(cleanOPCPartPath(src.srcPresPath))
	if srcPresDir == "" {
		srcPresDir = "ppt/"
	}
	dstPresDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if dstPresDir == "" {
		dstPresDir = "ppt/"
	}
	origSlidePart := cleanOPCPartPath(srcSlide.srcPartPath)
	if origSlidePart == "" {
		origSlidePart = cleanOPCPartPath(srcSlide.jumpPartPath)
	}
	if origSlidePart == "" {
		origSlidePart = srcPresDir + "slides/slide" + strconv.Itoa(slideIdx+1) + ".xml"
	}
	origNotesPart := cleanOPCPartPath(srcSlide.notesPartPath)
	if origNotesPart == "" {
		origNotesPart = srcPresDir + "notesSlides/notesSlide" + strconv.Itoa(slideIdx+1) + ".xml"
	}
	origSelfSlideID := srcSlide.origSlideID
	clonedSlide := pptxCloneSlidePtr(srcSlide)
	pptxClearSlideSrcBindings(clonedSlide)
	clonedSlide.jumpPartPath = ""
	clonedSlide.origSlideID = 0
	if usedCommentGUIDs != nil {
		pptxReassignSlideCommentGUIDsWithUsed(clonedSlide, usedCommentGUIDs)
	} else {
		pptxReassignSlideCommentGUIDs(p, clonedSlide)
	}
	srcMaster, srcLayout := pptxFindSourceLayoutAndMaster(src, srcSlide)
	if opt.UseDestinationTheme {
		clonedSlide.ThemeOverride = nil
		var dstMaster *SlideMaster
		for _, m := range p.Masters {
			if m != nil {
				dstMaster = m
				break
			}
		}
		var dstLayout *SlideLayout
		if dstMaster != nil {
			wantName := clonedSlide.LayoutName
			wantType := ""
			if srcLayout != nil {
				if srcLayout.Name != "" {
					wantName = srcLayout.Name
				}
				wantType = srcLayout.Type
			}
			if wantName != "" {
				for _, ly := range dstMaster.Layouts {
					if ly != nil && strings.EqualFold(ly.Name, wantName) {
						dstLayout = ly
						break
					}
				}
			}
			if dstLayout == nil && wantType != "" {
				for _, ly := range dstMaster.Layouts {
					if ly != nil && strings.EqualFold(ly.Type, wantType) {
						dstLayout = ly
						break
					}
				}
			}
			if dstLayout == nil {
				for _, ly := range dstMaster.Layouts {
					if ly != nil && strings.EqualFold(ly.Type, "blank") {
						dstLayout = ly
						break
					}
				}
			}
			if dstLayout == nil {
				for _, ly := range dstMaster.Layouts {
					if ly != nil {
						dstLayout = ly
						break
					}
				}
			}
		}
		if dstLayout != nil {
			clonedSlide.layoutRef = dstLayout
			clonedSlide.LayoutName = dstLayout.Name
		} else {
			clonedSlide.layoutRef = nil
		}
		dstTheme := p.Theme
		if dstMaster != nil && dstMaster.Theme != nil {
			dstTheme = dstMaster.Theme
		}
		if dstTheme != nil {
			var layers []map[string]string
			if dstMaster != nil && len(dstMaster.ColorMap) > 0 {
				layers = append(layers, dstMaster.ColorMap)
			}
			if !clonedSlide.ResetColorMap {
				if dstLayout != nil && !dstLayout.ResetColorMap && len(dstLayout.ColorMapOverride) > 0 {
					layers = append(layers, dstLayout.ColorMapOverride)
				}
				if len(clonedSlide.ColorMapOverride) > 0 {
					layers = append(layers, clonedSlide.ColorMapOverride)
				}
			}
			cm := pptxMergeColorMapLayers(layers...)
			for _, el := range clonedSlide.Elements {
				pptxReapplyElementThemeRecursive(el, dstTheme, cm, p.TableStyles)
			}
			var notesBaseCM map[string]string
			if p.NotesMaster != nil {
				notesBaseCM = pptxMergeColorMapLayers(p.NotesMaster.ColorMap)
			}
			notesCM := pptxMergeColorMapLayers(notesBaseCM, clonedSlide.NotesColorMapOverride)
			for _, nel := range clonedSlide.NotesElements {
				pptxReapplyElementThemeRecursive(nel, dstTheme, notesCM, p.TableStyles)
			}
		}
	} else if srcMaster != nil {
		srcFallbackTheme := src.Theme
		if srcFallbackTheme == nil && len(src.Masters) > 0 && src.Masters[0] != nil {
			srcFallbackTheme = src.Masters[0].Theme
		}
		dstFallbackTheme := p.Theme
		if dstFallbackTheme == nil && len(p.Masters) > 0 && p.Masters[0] != nil {
			dstFallbackTheme = p.Masters[0].Theme
		}
		srcMasterWithTheme := pptxCloneSlideMasterPtr(srcMaster)
		if srcMasterWithTheme.Theme == nil && srcFallbackTheme != nil {
			srcMasterWithTheme.Theme = pptxCloneThemePublicPtr(srcFallbackTheme)
		}
		srcMasterSig := pptxMasterCoreSignature(srcMasterWithTheme)
		var dstMaster *SlideMaster
		for _, m := range p.Masters {
			if m != nil && pptxMasterCoreSignatureWithFallback(m, dstFallbackTheme) == srcMasterSig {
				dstMaster = m
				if dstMaster.owner == nil {
					dstMaster.owner = p
				}
				break
			}
		}
		if dstMaster == nil {
			dstMaster = srcMasterWithTheme
			dstMaster.Layouts = nil
			dstMaster.partPath = ""
			dstMaster.themePath = ""
			dstMaster.rawXML = nil
			dstMaster.owner = p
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
	pptxClearPresentationOrigSlideIndices(p)
	clonedSlide.owner = p
	p.Slides = append(p.Slides, clonedSlide)
	if !keepInternalJumps {
		selfNorm := normalizeOPCPartName(origSlidePart)
		selfBase := strings.ToLower(path.Base(origSlidePart))
		makeIsolateRemap := func(basePart string) func(string) (string, bool) {
			return func(uri string) (string, bool) {
				clean, _, isSlide := pptxNormalizeInternalSlideURI(uri)
				if !isSlide {
					return uri, true
				}
				isSelf := false
				if selfNorm != "" {
					if normalizeOPCPartName(uri) == selfNorm {
						isSelf = true
					} else if basePart != "" && normalizeOPCPartName(pptxResolveOPCTarget(basePart, uri)) == selfNorm {
						isSelf = true
					} else if normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, srcPresDir)) == selfNorm {
						isSelf = true
					} else if selfBase != "" && strings.EqualFold(path.Base(clean), selfBase) && srcSlide.srcPartPath == "" && srcSlide.jumpPartPath == "" {
						isSelf = true
					}
				}
				if !isSelf {
					return "", false
				}
				selfDstPart := pptxEnsureSlideJumpPartPath(p, clonedSlide, dstPresDir)
				if selfDstPart == "" {
					return "", false
				}
				return "/" + cleanOPCPartPath(selfDstPart), true
			}
		}
		pptxRewriteSlideElementsJumpsInPlace(&clonedSlide.Elements, origSlidePart, makeIsolateRemap(origSlidePart))
		pptxStripUnreachableSlideOnlyZoom(&clonedSlide.Elements, origSelfSlideID)
		if len(clonedSlide.NotesElements) > 0 {
			pptxRewriteSlideElementsJumpsInPlace(&clonedSlide.NotesElements, origNotesPart, makeIsolateRemap(origNotesPart))
			pptxStripUnreachableSlideOnlyZoom(&clonedSlide.NotesElements, origSelfSlideID)
		}
		remapNotes := makeIsolateRemap(origNotesPart)
		for pi := range clonedSlide.NotesParagraphs {
			for ri := range clonedSlide.NotesParagraphs[pi].Runs {
				r := &clonedSlide.NotesParagraphs[pi].Runs[ri]
				pptxUpdateSlideActionJumpInPlace(&r.Action, &r.LinkURI, remapNotes)
				pptxUpdateSlideActionJumpInPlace(&r.HoverAction, nil, remapNotes)
			}
		}
	}
	return clonedSlide, nil
}

// ImportSlide 从源演示文稿深度导入指定幻灯片，可选沿用目标主题/母版并自动隔离单页内不可达跳页与死Zoom关系
// 入参: src 源演示文稿指针, slideIdx 源幻灯片0基索引, opts 可选导入策略（多次传入取末项）
// 返回: *Slide 导入后新增的幻灯片指针, error 参数非法或索引越界错误
func (p *Presentation) ImportSlide(src *Presentation, slideIdx int, opts ...PresentationImportOptions) (*Slide, error) {
	var opt PresentationImportOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	return p.pptxImportSlide(src, slideIdx, opt, false, nil)
}

// AppendPresentation 将源演示文稿的全部幻灯片、母版版式、资源、分节、自定义放映深度合并至当前演示文稿末尾并重映射源内部跳页与节Zoom标识
// 入参: src 源演示文稿指针, opts 可选追加策略（多次传入取末项）
// 返回: error 参数非法或导入错误
func (p *Presentation) AppendPresentation(src *Presentation, opts ...PresentationAppendOptions) error {
	if p == nil || src == nil {
		return ErrNilArgument
	}
	var opt PresentationAppendOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	impOpt := PresentationImportOptions{UseDestinationTheme: opt.UseDestinationTheme}
	baseOffset := len(p.Slides)
	srcPresDir := pptxPartDirPrefix(cleanOPCPartPath(src.srcPresPath))
	if srcPresDir == "" {
		srcPresDir = "ppt/"
	}
	dstPresDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if dstPresDir == "" {
		dstPresDir = "ppt/"
	}
	dstPresDirLow := strings.ToLower(dstPresDir)
	occupiedNums := make(map[int]bool)
	maxOccupiedNum := 0
	recordOccupiedPath := func(partPath string) {
		if n, ok := pptxParseSlideIndexFromURI(partPath); ok && n > 0 {
			occupiedNums[n] = true
			if n > maxOccupiedNum {
				maxOccupiedNum = n
			}
		}
	}
	if p.srcPkg != nil {
		for _, pt := range p.srcPkg.listParts() {
			low := strings.ToLower(cleanOPCPartPath(pt))
			sub := ""
			if strings.HasPrefix(low, dstPresDirLow) {
				sub = low[len(dstPresDirLow):]
			} else if strings.HasPrefix(low, "ppt/") {
				sub = low[4:]
			}
			if strings.HasPrefix(sub, "slides/slide") {
				recordOccupiedPath(pt)
			}
		}
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		if sl.srcPartPath != "" {
			recordOccupiedPath(sl.srcPartPath)
		}
		if sl.jumpPartPath != "" {
			recordOccupiedPath(sl.jumpPartPath)
		}
	}
	needStableJumpPart := p.srcPkg != nil || len(occupiedNums) > 0
	nextTargetNum := baseOffset
	if maxOccupiedNum > nextTargetNum {
		nextTargetNum = maxOccupiedNum
	}
	srcOrigSlideParts := make(map[string]bool)
	srcOrigSlideBases := make(map[string]bool)
	if src.srcPkg != nil {
		srcPresDirLow := strings.ToLower(srcPresDir)
		for _, pt := range src.srcPkg.listParts() {
			cleanP := cleanOPCPartPath(pt)
			low := strings.ToLower(cleanP)
			sub := ""
			if strings.HasPrefix(low, srcPresDirLow) {
				sub = low[len(srcPresDirLow):]
			} else if strings.HasPrefix(low, "ppt/") {
				sub = low[4:]
			}
			if strings.HasPrefix(sub, "slides/slide") {
				if normP := normalizeOPCPartName(cleanP); normP != "" {
					srcOrigSlideParts[normP] = true
					srcOrigSlideBases[strings.ToLower(path.Base(cleanP))] = true
				}
			}
		}
		if srcPresPart := cleanOPCPartPath(src.srcPresPath); srcPresPart != "" && src.srcPkg.hasPart(srcPresPart) {
			srcOrigMeta := pptxScanOrigPresentationMeta(src.srcPkg, srcPresPart)
			for normP := range srcOrigMeta.slidesByNorm {
				srcOrigSlideParts[normP] = true
				srcOrigSlideBases[strings.ToLower(path.Base(normP))] = true
			}
		}
	}
	srcPartToOldIdx := make(map[string]int, len(src.Slides))
	srcBaseToOldIdx := make(map[string]int, len(src.Slides))
	srcBaseDup := make(map[string]bool)
	recordSrcPart := func(partPath string, idx int) {
		cleanP := cleanOPCPartPath(partPath)
		if normP := normalizeOPCPartName(cleanP); normP != "" {
			if _, exists := srcPartToOldIdx[normP]; !exists {
				srcPartToOldIdx[normP] = idx
			}
			base := strings.ToLower(path.Base(cleanP))
			if prev, dup := srcBaseToOldIdx[base]; dup && prev != idx {
				srcBaseDup[base] = true
			} else {
				srcBaseToOldIdx[base] = idx
			}
		}
	}
	for i, sl := range src.Slides {
		if sl == nil {
			continue
		}
		if sl.jumpPartPath != "" {
			recordSrcPart(sl.jumpPartPath, i)
		}
		if sl.srcPartPath != "" {
			recordSrcPart(sl.srcPartPath, i)
		}
	}
	indexMap := make(map[int]int, len(src.Slides))
	targetNumByNewIdx := make(map[int]int, len(src.Slides))
	imported := make([]*Slide, 0, len(src.Slides))
	importedOrigSlideParts := make([]string, 0, len(src.Slides))
	importedOrigNotesParts := make([]string, 0, len(src.Slides))
	usedCommentGUIDs := pptxCollectPresentationCommentGUIDs(p)
	for i := range src.Slides {
		if src.Slides[i] == nil {
			continue
		}
		origSlidePart := cleanOPCPartPath(src.Slides[i].srcPartPath)
		if origSlidePart == "" {
			origSlidePart = cleanOPCPartPath(src.Slides[i].jumpPartPath)
		}
		if origSlidePart == "" {
			origSlidePart = srcPresDir + "slides/slide" + strconv.Itoa(i+1) + ".xml"
		}
		origNotesPart := cleanOPCPartPath(src.Slides[i].notesPartPath)
		if origNotesPart == "" {
			origNotesPart = srcPresDir + "notesSlides/notesSlide" + strconv.Itoa(i+1) + ".xml"
		}
		sl, err := p.pptxImportSlide(src, i, impOpt, true, usedCommentGUIDs)
		if err != nil {
			return err
		}
		newIdx := len(p.Slides) - 1
		indexMap[i] = newIdx
		for {
			nextTargetNum++
			if !occupiedNums[nextTargetNum] {
				occupiedNums[nextTargetNum] = true
				break
			}
		}
		targetNumByNewIdx[newIdx] = nextTargetNum
		if needStableJumpPart {
			sl.jumpPartPath = dstPresDir + "slides/slide" + strconv.Itoa(nextTargetNum) + ".xml"
		}
		imported = append(imported, sl)
		importedOrigSlideParts = append(importedOrigSlideParts, origSlidePart)
		importedOrigNotesParts = append(importedOrigNotesParts, origNotesPart)
	}
	makeRemap := func(basePart string) func(string) (string, bool) {
		return func(uri string) (string, bool) {
			clean, style, isSlide := pptxNormalizeInternalSlideURI(uri)
			if !isSlide {
				return uri, true
			}
			oldIdx := -1
			normURI := normalizeOPCPartName(uri)
			if normURI != "" {
				if idx, ok := srcPartToOldIdx[normURI]; ok {
					oldIdx = idx
				}
			}
			normResolved := ""
			if basePart != "" {
				if resolved := cleanOPCPartPath(pptxResolveOPCTarget(basePart, uri)); resolved != "" {
					normResolved = normalizeOPCPartName(resolved)
					if oldIdx < 0 && normResolved != "" {
						if idx, ok := srcPartToOldIdx[normResolved]; ok {
							oldIdx = idx
						}
					}
				}
			}
			normPres := ""
			if style == "slides" {
				normPres = normalizeOPCPartName(srcPresDir + clean)
				if oldIdx < 0 && normPres != "" {
					if idx, ok := srcPartToOldIdx[normPres]; ok {
						oldIdx = idx
					}
				}
			}
			base := strings.ToLower(path.Base(clean))
			if oldIdx < 0 {
				if idx, ok := srcBaseToOldIdx[base]; ok && !srcBaseDup[base] {
					oldIdx = idx
				}
			}
			if oldIdx < 0 {
				isDeletedOrig := (normURI != "" && srcOrigSlideParts[normURI]) ||
					(normResolved != "" && srcOrigSlideParts[normResolved]) ||
					(normPres != "" && srcOrigSlideParts[normPres]) ||
					(base != "" && srcOrigSlideBases[base])
				if isDeletedOrig {
					return "", false
				}
				if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(src.Slides) {
					if targetSl := src.Slides[n-1]; targetSl != nil && targetSl.srcPartPath == "" && targetSl.jumpPartPath == "" {
						oldIdx = n - 1
					}
				}
			}
			if oldIdx < 0 {
				return "", false
			}
			newIdx, ok := indexMap[oldIdx]
			if !ok {
				return "", false
			}
			targetNum := targetNumByNewIdx[newIdx]
			if targetNum <= 0 {
				targetNum = newIdx + 1
			}
			targetFile := "slide" + strconv.Itoa(targetNum) + ".xml"
			switch style {
			case "../slides":
				return "../slides/" + targetFile, true
			case "./":
				return "./" + targetFile, true
			case "":
				return targetFile, true
			default:
				if srcPresDir != dstPresDir && strings.EqualFold(style, strings.TrimSuffix(srcPresDir, "/")+"/slides") {
					return strings.TrimSuffix(dstPresDir, "/") + "/slides/" + targetFile, true
				}
				return style + "/" + targetFile, true
			}
		}
	}
	for k, sl := range imported {
		remapSlide := makeRemap(importedOrigSlideParts[k])
		pptxRewriteSlideElementsJumpsInPlace(&sl.Elements, importedOrigSlideParts[k], remapSlide)
		remapNotes := makeRemap(importedOrigNotesParts[k])
		if len(sl.NotesElements) > 0 {
			pptxRewriteSlideElementsJumpsInPlace(&sl.NotesElements, importedOrigNotesParts[k], remapNotes)
		}
		for pi := range sl.NotesParagraphs {
			for ri := range sl.NotesParagraphs[pi].Runs {
				r := &sl.NotesParagraphs[pi].Runs[ri]
				pptxUpdateSlideActionJumpInPlace(&r.Action, &r.LinkURI, remapNotes)
				pptxUpdateSlideActionJumpInPlace(&r.HoverAction, nil, remapNotes)
			}
		}
	}
	secIDMap := make(map[string]string, len(src.Sections))
	for _, sec := range src.Sections {
		var mapped []int
		for _, oldIdx := range sec.SlideIndices {
			if newIdx, ok := indexMap[oldIdx]; ok {
				mapped = append(mapped, newIdx)
			}
		}
		if len(mapped) > 0 || len(sec.SlideIndices) == 0 {
			newSec := p.AddSection(sec.Name, mapped...)
			oldID := strings.ToUpper(strings.TrimSpace(sec.ID))
			if oldID != "" && newSec != nil && newSec.ID != "" && !strings.EqualFold(sec.ID, newSec.ID) {
				secIDMap[oldID] = newSec.ID
			}
		}
	}
	if len(secIDMap) > 0 {
		for _, sl := range imported {
			pptxRewriteSlideZoomSectionIDs(sl, secIDMap)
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

// FindTextRegexp 跨Run使用已编译正则表达式在整份演示文稿全部幻灯片（含图表、文本框、形状、表格、组合元素与备注）以及母版、版式和页眉页脚占位符中查找匹配文本
// 入参: re 编译后的正则表达式
// 返回: []SlideTextMatch 匹配结果列表
func (p *Presentation) FindTextRegexp(re *regexp.Regexp) []SlideTextMatch {
	if p == nil || re == nil {
		return nil
	}
	var matches []SlideTextMatch
	for si, sl := range p.Slides {
		if sl != nil {
			pptxFindSlideTextWithMatcher(sl, si, re.MatchString, &matches)
		}
	}
	findElems := func(elems []SlideElement, phs []*SlideElement) {
		for ei := range elems {
			pptxFindElementTextWithMatcher(&elems[ei], re.MatchString, -1, ei, &matches)
		}
		for pi, ph := range phs {
			pptxFindElementTextWithMatcher(ph, re.MatchString, -1, len(elems)+pi, &matches)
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

// WriteTo 将Presentation按默认选项序列化为符合ECMA-376的PPTX输出并实现标准io.WriterTo接口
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

// WriteToContext 携带上下文将Presentation序列化为符合ECMA-376的PPTX输出并在关键节点响应取消信号（若演示文稿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil采用Background, w 目标输出流, opts 可选写出配置项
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

// SaveFileContext 携带上下文将Presentation保存至指定本地PPTX文件路径（原地覆写先写临时文件再原子替换；若演示文稿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil采用Background, path 目标文件路径, opts 可选写出配置项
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

// DeleteLayout 删除当前幻灯片母版中指定索引处的版式并同步清理幻灯片悬空layoutRef引用
// 入参: idx 待删除版式0基索引
// 返回: error 参数非法或索引越界错误
func (m *SlideMaster) DeleteLayout(idx int) error {
	if m == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(m.Layouts) {
		return fmt.Errorf("%w: layout index %d out of [0,%d)", ErrOutOfRange, idx, len(m.Layouts))
	}
	removed := m.Layouts[idx]
	if removed != nil && m.owner != nil {
		deadPath := normalizeOPCPartName(removed.partPath)
		for _, sl := range m.owner.Slides {
			if sl == nil {
				continue
			}
			if sl.layoutRef == removed {
				sl.layoutRef = nil
				sl.layoutPath = ""
			} else if deadPath != "" && normalizeOPCPartName(sl.layoutPath) == deadPath {
				sl.layoutPath = ""
			}
		}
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

// Clone 返回当前Slide的完全独立深拷贝，无副作用且不修改原幻灯片
// 返回: *Slide 深拷贝后的幻灯片指针
func (s *Slide) Clone() *Slide {
	if s == nil {
		return nil
	}
	cp := pptxCloneSlidePtr(s)
	pptxClearSlideSrcBindings(cp)
	return cp
}

// ReplaceText 对单张幻灯片中的文本框、形状、表格、组合子元素、演讲者备注（含备注元素）与批注执行跨Run文本替换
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
	var bodyNoteEl *SlideElement
	for _, nel := range s.NotesElements {
		if nel == nil {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(nel.Placeholder), "body") {
			if bodyNoteEl == nil {
				bodyNoteEl = nel
			}
			continue
		}
		total += pptxReplaceElementText(nel, keys, replacements)
	}
	if len(s.NotesParagraphs) > 0 {
		n := pptxReplaceParagraphsText(s.NotesParagraphs, keys, replacements)
		if n > 0 {
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			pptxSyncNotesBodyElements(s, s.NotesParagraphs, false)
			total += n
		}
	} else if s.Notes != "" {
		rep, n := pptxReplacePlainText(s.Notes, keys, replacements)
		if n > 0 {
			s.Notes = rep
			lines := strings.Split(rep, "\n")
			syncParas := make([]SlideParagraph, len(lines))
			for i, line := range lines {
				if line != "" {
					syncParas[i] = SlideParagraph{Runs: []SlideRun{{Text: line}}}
				}
			}
			pptxSyncNotesBodyElements(s, syncParas, false)
			total += n
		}
	} else if bodyNoteEl != nil {
		n := pptxReplaceElementText(bodyNoteEl, keys, replacements)
		if n > 0 {
			s.NotesParagraphs = pptxCloneParagraphs(bodyNoteEl.Paragraphs)
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			if s.hasNotesCustomSnap {
				s.notesElemsSnap, s.notesBgSnap = pptxNotesCustomSnapshot(s.NotesElements, s.NotesBackground)
			}
			total += n
		}
	}
	if len(s.Comments) > 0 {
		total += pptxReplaceCommentsText(s.Comments, keys, replacements)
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

// FindTextRegexp 跨Run使用已编译正则表达式在单张幻灯片（含文本框、形状、表格、组合元素、图表、SmartArt与演讲者备注）中查找匹配文本（结果中SlideIndex恒为0）
// 入参: re 编译后的正则表达式
// 返回: []SlideTextMatch 匹配结果列表
func (s *Slide) FindTextRegexp(re *regexp.Regexp) []SlideTextMatch {
	if s == nil || re == nil {
		return nil
	}
	var matches []SlideTextMatch
	pptxFindSlideTextWithMatcher(s, 0, re.MatchString, &matches)
	return matches
}

// ReplaceTextRegexp 跨Run使用正则表达式替换单张幻灯片中的匹配文本（含文本框、形状、表格、组合元素、备注与批注）并返回替换总次数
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
	var bodyNoteEl *SlideElement
	for _, nel := range s.NotesElements {
		if nel == nil {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(nel.Placeholder), "body") {
			if bodyNoteEl == nil {
				bodyNoteEl = nel
			}
			continue
		}
		total += pptxReplaceElementRegexp(nel, re, repl)
	}
	if len(s.NotesParagraphs) > 0 {
		n := pptxReplaceParagraphsRegexp(s.NotesParagraphs, re, repl)
		if n > 0 {
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			pptxSyncNotesBodyElements(s, s.NotesParagraphs, false)
			total += n
		}
	} else if s.Notes != "" {
		rep, n := pptxReplacePlainTextRegexp(s.Notes, re, repl)
		if n > 0 {
			s.Notes = rep
			lines := strings.Split(rep, "\n")
			syncParas := make([]SlideParagraph, len(lines))
			for i, line := range lines {
				if line != "" {
					syncParas[i] = SlideParagraph{Runs: []SlideRun{{Text: line}}}
				}
			}
			pptxSyncNotesBodyElements(s, syncParas, false)
			total += n
		}
	} else if bodyNoteEl != nil {
		n := pptxReplaceElementRegexp(bodyNoteEl, re, repl)
		if n > 0 {
			s.NotesParagraphs = pptxCloneParagraphs(bodyNoteEl.Paragraphs)
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			if s.hasNotesCustomSnap {
				s.notesElemsSnap, s.notesBgSnap = pptxNotesCustomSnapshot(s.NotesElements, s.NotesBackground)
			}
			total += n
		}
	}
	if len(s.Comments) > 0 {
		total += pptxReplaceCommentsRegexp(s.Comments, re, repl)
	}
	return total
}

// SetNotes 设置单张幻灯片演讲者备注纯文本并同步联动NotesParagraphs与NotesElements（清空时清除过期备注防止复活）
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
		pptxSyncNotesBodyElements(s, nil, true)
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
	pptxSyncNotesBodyElements(s, paras, false)
	return nil
}

// SetNotesParagraphs 设置单张幻灯片演讲者备注富文本段落并同步更新纯文本Notes与NotesElements（清空时清除过期备注防止复活）
// 入参: paras 演讲者备注富文本段落列表
// 返回: error 参数非法错误
func (s *Slide) SetNotesParagraphs(paras []SlideParagraph) error {
	if s == nil {
		return ErrNilArgument
	}
	s.NotesParagraphs = pptxCloneParagraphs(paras)
	s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
	s.notesSnap = s.Notes
	clearEmpty := len(s.NotesParagraphs) == 0 && s.Notes == ""
	pptxSyncNotesBodyElements(s, s.NotesParagraphs, clearEmpty)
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

// AddThreadedComment 向幻灯片追加一条Office 365现代线程批注并生成跨页同页全局唯一GUID返回批注指针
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
	id := ""
	for {
		cand := generateOPCItemUUID()
		if !used[strings.ToUpper(cand)] {
			id = cand
			break
		}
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

// nextShapeID 扫描当前幻灯片及组合子树中的ShapeID并返回下一个唯一非零编号（安全处理MaxUint32边界防回绕冲突）
// 返回: uint32 新分配的唯一非零ShapeID
func (s *Slide) nextShapeID() uint32 {
	maxID := uint32(1)
	used := map[uint32]bool{1: true}
	var scan func(el *SlideElement)
	scan = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID >= 2 {
			used[el.ShapeID] = true
			if el.ShapeID > maxID {
				maxID = el.ShapeID
			}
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
	if maxID < math.MaxUint32 {
		return maxID + 1
	}
	for cand := uint32(2); ; cand++ {
		if !used[cand] {
			return cand
		}
		if cand == math.MaxUint32 {
			break
		}
	}
	return 2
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
		ShapeID:           s.nextShapeID(),
		Kind:              "textbox",
		Name:              "TextBox " + strconv.Itoa(len(s.Elements)+1),
		Bounds:            bounds,
		PresetGeometry:    "rect",
		Paragraphs:        paras,
		TextPadding:       [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVerticalAlign: "top",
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
		ShapeID:           s.nextShapeID(),
		Kind:              "shape",
		Name:              "Shape " + strconv.Itoa(len(s.Elements)+1),
		Bounds:            bounds,
		Fill:              cloneScenePaintPtr(fill),
		Stroke:            cloneSceneStrokePtr(stroke),
		PresetGeometry:    preset,
		TextPadding:       [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVerticalAlign: "middle",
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
		ShapeID:           s.nextShapeID(),
		Kind:              "shape",
		Name:              "CustomShape " + strconv.Itoa(len(s.Elements)+1),
		Bounds:            bounds,
		Fill:              cloneScenePaintPtr(fill),
		Stroke:            cloneSceneStrokePtr(stroke),
		CustomPath:        &cp,
		TextPadding:       [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVerticalAlign: "middle",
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
		ShapeID:        s.nextShapeID(),
		Kind:           "image",
		Name:           "Picture " + strconv.Itoa(len(s.Elements)+1),
		Bounds:         bounds,
		PresetGeometry: "rect",
		ImageData:      cp,
		ImageFormat:    format,
		SVGData:        svgData,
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
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			}
		}
	}
	el := &SlideElement{
		ShapeID: s.nextShapeID(),
		Kind:    "table",
		Name:    "Table " + strconv.Itoa(len(s.Elements)+1),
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
		Name:     "Group " + strconv.Itoa(len(s.Elements)+1),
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
	cp := cloneChartPtr(chart)
	if cp != nil && len(cp.ExternalWorkbook) > 0 && !cp.hasOrigSeriesFingerprint {
		cp.origSeriesFingerprint = chartSeriesDataFingerprint(cp)
		cp.hasOrigSeriesFingerprint = true
	}
	el := &SlideElement{
		ShapeID: s.nextShapeID(),
		Kind:    "chart",
		Name:    "Chart " + strconv.Itoa(len(s.Elements)+1),
		Bounds:  bounds,
		Chart:   cp,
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
		ShapeID:        s.nextShapeID(),
		Kind:           "shape",
		Name:           "Connector " + strconv.Itoa(len(s.Elements)+1),
		IsConnector:    true,
		Bounds:         bounds,
		Stroke:         st,
		PresetGeometry: preset,
	}
	if startShapeID > 0 {
		el.StartConnectionID = startShapeID
		el.StartConnectionIndex = startSiteIdx
	}
	if endShapeID > 0 {
		el.EndConnectionID = endShapeID
		el.EndConnectionIndex = endSiteIdx
	}
	s.Elements = append(s.Elements, el)
	return el
}

// RerouteConnectors 根据连接符StartConnectionID与EndConnectionID绑定形状的最新坐标及连接点站点号自动重算包围盒、方向翻转与肘形/曲线拐点，组合内连接符经完整仿射矩阵精确反算至组合局部坐标系
func (s *Slide) RerouteConnectors() {
	if s == nil || len(s.Elements) == 0 {
		return
	}
	shapes := make(map[uint32]pptxConnShapeInfo, len(s.Elements))
	pptxCollectConnShapes(s.Elements, shapes)
	var reroute func(el *SlideElement, parentMat gfxgo.Matrix, depth int) bool
	reroute = func(el *SlideElement, parentMat gfxgo.Matrix, depth int) bool {
		if el == nil || depth >= pptxMaxGroupDepth {
			return false
		}
		changed := false
		if el.IsConnector || el.StartConnectionID != 0 || el.EndConnectionID != 0 {
			changed = true
			inGroup := !parentMat.IsZero() && !parentMat.IsIdentity()
			if inGroup {
				lp0, lp1 := pptxConnectorCurrentEndpoints(el)
				wp0 := parentMat.TransformPoint(lp0)
				wp1 := parentMat.TransformPoint(lp1)
				wdx, wdy := wp1.X-wp0.X, wp1.Y-wp0.Y
				el.Bounds = gfxgo.RectXYWH(math.Min(wp0.X, wp1.X), math.Min(wp0.Y, wp1.Y), math.Abs(wdx), math.Abs(wdy))
				el.Rotation = 0
				el.FlipH = wdx < 0
				el.FlipV = wdy < 0
			}
			pptxRerouteSingleConnector(el, shapes)
			if inGroup {
				if invMat, ok := parentMat.Invert(); ok {
					if el.CustomPath != nil && !el.CustomPath.Empty() {
						worldP := el.CustomPath.Transform(gfxgo.Translate(el.Bounds.Min.X, el.Bounds.Min.Y))
						localP := worldP.Transform(invMat)
						lb := localP.Bounds()
						if lb.Width() < 0.5 {
							lb.Max.X = lb.Min.X + 0.5
						}
						if lb.Height() < 0.5 {
							lb.Max.Y = lb.Min.Y + 0.5
						}
						zeroP := localP.Transform(gfxgo.Translate(-lb.Min.X, -lb.Min.Y))
						el.Bounds = lb
						el.CustomPath = &zeroP
						cg := pptxPathToCustomGeometry(zeroP, lb)
						if len(cg.Paths) > 0 {
							cg.Paths[0].Fill = "none"
						}
						el.CustomGeometry = cg
						el.Rotation = 0
						el.HasExplicitRotation = true
						el.FlipH = false
						el.HasExplicitFlipH = true
						el.FlipV = false
						el.HasExplicitFlipV = true
					} else {
						wp0, wp1 := pptxConnectorCurrentEndpoints(el)
						lp0 := invMat.TransformPoint(wp0)
						lp1 := invMat.TransformPoint(wp1)
						ldx, ldy := lp1.X-lp0.X, lp1.Y-lp0.Y
						if el.Rotation == 90 && (strings.HasPrefix(el.PresetGeometry, "bentConnector") || strings.HasPrefix(el.PresetGeometry, "curvedConnector")) {
							lcx := (lp0.X + lp1.X) * 0.5
							lcy := (lp0.Y + lp1.Y) * 0.5
							lw := math.Abs(ldy)
							lh := math.Abs(ldx)
							el.Bounds = gfxgo.RectXYWH(lcx-lw*0.5, lcy-lh*0.5, lw, lh)
							el.Rotation = 90
							el.HasExplicitRotation = true
							el.FlipH = ldy < 0
							el.HasExplicitFlipH = true
							el.FlipV = ldx > 0
							el.HasExplicitFlipV = true
						} else {
							el.Bounds = gfxgo.RectXYWH(math.Min(lp0.X, lp1.X), math.Min(lp0.Y, lp1.Y), math.Abs(ldx), math.Abs(ldy))
							el.Rotation = 0
							el.HasExplicitRotation = true
							el.FlipH = ldx < 0
							el.HasExplicitFlipH = true
							el.FlipV = ldy < 0
							el.HasExplicitFlipV = true
						}
					}
				}
			}
		}
		if el.Kind == "group" && len(el.Children) > 0 {
			nextMat := pptxGroupChildWorldMatrix(el, parentMat)
			hadChildBounds := el.GroupChildBounds != nil
			var origChildBounds gfxgo.Rect
			if !hadChildBounds {
				origChildBounds = pptxGroupChildrenBounds(el.Children, el.Bounds)
			}
			childChanged := false
			for i := range el.Children {
				if reroute(&el.Children[i], nextMat, depth+1) {
					childChanged = true
				}
			}
			if !hadChildBounds && childChanged && !origChildBounds.Empty() {
				cb := origChildBounds
				el.GroupChildBounds = &cb
			}
			if childChanged {
				changed = true
			}
		}
		return changed
	}
	for _, el := range s.Elements {
		reroute(el, gfxgo.Identity(), 0)
	}
}

// Group 将幻灯片中指定的已有顶层元素原地组合为一个组合形状并按最高选中元素的Z序位置放回
// 入参: els 待组合的顶层幻灯片元素指针列表
// 返回: *SlideElement 新建组合元素指针, error 参数非法或元素不属于当前幻灯片错误
func (s *Slide) Group(els ...*SlideElement) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if len(els) == 0 {
		return nil, fmt.Errorf("%w: Group requires at least one element", ErrInvalidArgument)
	}
	selected := make(map[*SlideElement]bool, len(els))
	for _, el := range els {
		if el == nil {
			return nil, ErrNilArgument
		}
		selected[el] = true
	}
	var children []SlideElement
	matched := 0
	topIdx := -1
	for i, existing := range s.Elements {
		if existing != nil && selected[existing] {
			children = append(children, pptxCloneElement(*existing))
			matched++
			topIdx = i
		}
	}
	if matched != len(selected) {
		return nil, fmt.Errorf("%w: one or more elements do not belong to slide", ErrInvalidReference)
	}
	bounds := pptxGroupChildrenBounds(children, gfxgo.Rect{})
	cb := bounds
	grp := &SlideElement{
		ShapeID:          s.nextShapeID(),
		Kind:             "group",
		Name:             "Group " + strconv.Itoa(len(s.Elements)+1),
		Bounds:           bounds,
		GroupChildBounds: &cb,
		Children:         children,
	}
	nextElems := make([]*SlideElement, 0, len(s.Elements)-matched+1)
	inserted := false
	for i, existing := range s.Elements {
		if existing != nil && selected[existing] {
			if i == topIdx && !inserted {
				nextElems = append(nextElems, grp)
				inserted = true
			}
			continue
		}
		nextElems = append(nextElems, existing)
	}
	if !inserted {
		nextElems = append(nextElems, grp)
	}
	s.Elements = nextElems
	return grp, nil
}

// UngroupAt 取消指定索引处组合元素的组合状态并将全部子元素映射至幻灯片坐标系原地展开
// 入参: idx 待取消组合元素的0基索引
// 返回: []*SlideElement 展开后的子元素指针切片, error 参数非法、索引越界或非组合元素错误
func (s *Slide) UngroupAt(idx int) ([]*SlideElement, error) {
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

// Ungroup 按组合元素指针取消组合状态并将全部子元素映射至幻灯片坐标系原地展开
// 入参: el 目标组合元素指针
// 返回: []*SlideElement 展开后的子元素指针切片, error 参数非法、元素不属于当前幻灯片或非组合元素错误
func (s *Slide) Ungroup(el *SlideElement) ([]*SlideElement, error) {
	if s == nil || el == nil {
		return nil, ErrNilArgument
	}
	for i, existing := range s.Elements {
		if existing == el {
			return s.UngroupAt(i)
		}
	}
	return nil, fmt.Errorf("%w: group element not found in slide", ErrInvalidReference)
}

// SetHeaderFooter 统一配置当前幻灯片的页眉、页脚、日期与幻灯片编号显隐状态及占位符内容
// 入参: cfg 页眉页脚统一配置结构体
// 返回: error 接收者为空错误
func (s *Slide) SetHeaderFooter(cfg SlideHeaderFooterConfig) error {
	if s == nil {
		return ErrNilArgument
	}
	if cfg.ShowDateTime != nil || cfg.ShowFooter != nil || cfg.ShowSlideNumber != nil || cfg.ShowHeader != nil {
		if s.HeaderFooter == nil {
			s.HeaderFooter = &SlideHeaderFooter{}
		}
		if cfg.ShowDateTime != nil {
			v := *cfg.ShowDateTime
			s.HeaderFooter.DateTime = &v
		}
		if cfg.ShowFooter != nil {
			v := *cfg.ShowFooter
			s.HeaderFooter.Footer = &v
		}
		if cfg.ShowSlideNumber != nil {
			v := *cfg.ShowSlideNumber
			s.HeaderFooter.SlideNumber = &v
		}
		if cfg.ShowHeader != nil {
			v := *cfg.ShowHeader
			s.HeaderFooter.Header = &v
		}
	}
	pageW, pageH := pptxDefaultWidthPt, pptxDefaultHeightPt
	if s.owner != nil {
		if s.owner.Width > 0 {
			pageW = s.owner.Width
		}
		if s.owner.Height > 0 {
			pageH = s.owner.Height
		}
	}
	syncPH := func(phType, phIdx string, show *bool, text string, fieldType string, defBounds gfxgo.Rect, defAlign string) {
		el := s.FindPlaceholder(phType)
		if show != nil && !*show {
			if el != nil {
				el.Hidden = true
			}
			return
		}
		needCreate := (show != nil && *show) || text != ""
		if !needCreate {
			return
		}
		if el == nil {
			el = &SlideElement{
				ShapeID:           s.nextShapeID(),
				Kind:              "textbox",
				Name:              phType,
				Placeholder:       phType,
				PlaceholderIndex:  phIdx,
				Bounds:            defBounds,
				TextVerticalAlign: "middle",
			}
			s.Elements = append(s.Elements, el)
		}
		el.Hidden = false
		if fieldType != "" {
			if len(el.Paragraphs) == 0 || text != "" {
				disp := text
				if disp == "" {
					disp = "<#>"
				}
				el.Paragraphs = []SlideParagraph{{
					Align: defAlign,
					Runs:  []SlideRun{{Text: disp, FontSize: 12, FieldType: fieldType, FieldID: generateOPCItemUUID()}},
				}}
			}
		} else if text != "" {
			el.Paragraphs = []SlideParagraph{{
				Align: defAlign,
				Runs:  []SlideRun{{Text: text, FontSize: 12}},
			}}
		}
	}
	syncPH("dt", "10", cfg.ShowDateTime, cfg.DateTimeText, "", gfxgo.RectXYWH(36, pageH-42, pageW*0.28, 28), "left")
	syncPH("ftr", "11", cfg.ShowFooter, cfg.FooterText, "", gfxgo.RectXYWH(pageW*0.32, pageH-42, pageW*0.36, 28), "center")
	syncPH("sldNum", "12", cfg.ShowSlideNumber, "", "slidenum", gfxgo.RectXYWH(pageW-180, pageH-42, 144, 28), "right")
	syncPH("hdr", "13", cfg.ShowHeader, cfg.HeaderText, "", gfxgo.RectXYWH(36, 12, pageW-72, 24), "center")
	return nil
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
	cp := pptxCloneMediaPtr(&media)
	cp.Kind = kind
	if cp.PosterFormat == "" && len(cp.PosterData) > 0 {
		cp.PosterFormat, _ = detectMediaExtAndMIME(cp.PosterData, "")
	}
	el := &SlideElement{
		ShapeID:        s.nextShapeID(),
		Kind:           "media",
		Name:           "Media " + strconv.Itoa(len(s.Elements)+1),
		Bounds:         bounds,
		PresetGeometry: "rect",
		ImageData:      bytes.Clone(cp.PosterData),
		ImageFormat:    cp.PosterFormat,
		Media:          cp,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// ReplyComment 向指定ID的幻灯片批注追加一条回复并自动启用线程批注模式（跨同页与跨页全局唯一GUID）
// 入参: commentID 目标父批注ID, author 回复作者姓名, text 回复正文内容
// 返回: *SlideComment 新增回复指针, error 参数非法或未找到目标批注错误
func (s *Slide) ReplyComment(commentID, author, text string) (*SlideComment, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if strings.TrimSpace(commentID) == "" {
		return nil, fmt.Errorf("%w: empty comment id", ErrInvalidArgument)
	}
	used := make(map[string]bool, len(s.Comments)*2)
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
	for i := range s.Comments {
		if s.Comments[i].ID == commentID {
			rep := s.Comments[i].AddReply(author, text)
			for used[strings.ToUpper(rep.ID)] {
				rep.ID = generateOPCItemUUID()
			}
			return rep, nil
		}
	}
	return nil, fmt.Errorf("%w: comment %q", ErrNotFound, commentID)
}

// AddSmartArt 将可编辑SmartArtModel编译为标准Diagram部件添加到幻灯片并返回新增元素稳定指针
// 入参: bounds SmartArt图形边界矩形(pt), model 可编辑SmartArt模型指针
// 返回: *SlideElement 新增SmartArt元素指针, error 参数非法或模型构建失败错误
func (s *Slide) AddSmartArt(bounds gfxgo.Rect, model *SmartArtModel) (*SlideElement, error) {
	if s == nil || model == nil {
		return nil, ErrNilArgument
	}
	parts, err := model.BuildParts()
	if err != nil {
		return nil, err
	}
	el := &SlideElement{
		ShapeID:  s.nextShapeID(),
		Kind:     "smartart",
		Name:     "SmartArt " + strconv.Itoa(len(s.Elements)+1),
		Bounds:   bounds,
		SmartArt: parts,
	}
	s.Elements = append(s.Elements, el)
	return el, nil
}

// AddOLEObject 向幻灯片添加嵌入式OLE对象（附带原始二进制载荷与预览图）并返回元素稳定指针
// 入参: bounds OLE对象显示位置与尺寸(pt), progID OLE程序标识(如Excel.Sheet.12), objData 嵌入对象原始字节, objExt 嵌入对象文件扩展名(如xlsx/bin), previewImg 可选预览图片字节, previewFmt 预览图片格式
// 返回: *SlideElement 新增OLE元素指针, error 参数非法错误
func (s *Slide) AddOLEObject(bounds gfxgo.Rect, progID string, objData []byte, objExt string, previewImg []byte, previewFmt string) (*SlideElement, error) {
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
	objRelType := pptxRelTypeOLEObject
	switch ext {
	case "xlsx":
		objCT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
		objRelType = pptxRelTypePackage
	case "xlsm":
		objCT = "application/vnd.ms-excel.sheet.macroEnabled.12"
		objRelType = pptxRelTypePackage
	case "docx":
		objCT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
		objRelType = pptxRelTypePackage
	case "docm":
		objCT = "application/vnd.ms-word.document.macroEnabled.12"
		objRelType = pptxRelTypePackage
	case "pptx":
		objCT = ctPPTMain
		objRelType = pptxRelTypePackage
	case "pptm":
		objCT = "application/vnd.ms-powerpoint.presentation.macroEnabled.12"
		objRelType = pptxRelTypePackage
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
	picID := uint32(2)
	if shapeID < math.MaxUint32 {
		picID = shapeID + 1
	} else if shapeID == 2 {
		picID = 3
	}
	name := "Object " + strconv.Itoa(len(s.Elements)+1)
	objPart := "ppt/embeddings/oleObject" + strconv.FormatUint(uint64(shapeID), 10) + "." + ext
	imgPart := "ppt/media/olePreview" + strconv.FormatUint(uint64(shapeID), 10) + "." + imgExt
	var gf []byte
	gf = append(gf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
	gf = strconv.AppendUint(gf, uint64(shapeID), 10)
	gf = append(gf, `" name="`...)
	gf = appendXMLEscaped(gf, name)
	gf = append(gf, `"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`...)
	gf = pptxAppendXfrmXML(gf, "p:xfrm", bounds, 0, false, false, false, gfxgo.Rect{})
	gf = append(gf, `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj spid="_x0000_s`...)
	gf = strconv.AppendUint(gf, uint64(1024)+uint64(shapeID), 10)
	gf = append(gf, `" name="`...)
	gf = appendXMLEscaped(gf, name)
	gf = append(gf, `" r:id="rIdOleObj" imgW="`...)
	imgW := bounds.Width()
	if !pptxIsFinite(imgW) || imgW < 1 {
		imgW = 1
	}
	imgH := bounds.Height()
	if !pptxIsFinite(imgH) || imgH < 1 {
		imgH = 1
	}
	gf = strconv.AppendInt(gf, pptxSafeNonNegPtToEMU(imgW), 10)
	gf = append(gf, `" imgH="`...)
	gf = strconv.AppendInt(gf, pptxSafeNonNegPtToEMU(imgH), 10)
	gf = append(gf, `" progId="`...)
	gf = appendXMLEscaped(gf, progID)
	gf = append(gf, `"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="`...)
	gf = strconv.AppendUint(gf, uint64(picID), 10)
	gf = append(gf, `" name="`...)
	gf = appendXMLEscaped(gf, name+" Preview")
	gf = append(gf, `"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdOleImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>`...)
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
			{ID: "rIdOleObj", Type: objRelType, Target: "../embeddings/" + path.Base(objPart)},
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

// AddMath 向幻灯片添加包含OMML原生数学公式的文本框并返回元素稳定指针
// 入参: bounds 公式文本框位置与尺寸(pt), formula 数学公式模型指针
// 返回: *SlideElement 新增公式文本框指针
func (s *Slide) AddMath(bounds gfxgo.Rect, formula *MathFormula) *SlideElement {
	if s == nil || formula == nil {
		return nil
	}
	cp := pptxCloneMathFormulaPtr(formula)
	el := &SlideElement{
		ShapeID:           s.nextShapeID(),
		Kind:              "textbox",
		Name:              "Equation " + strconv.Itoa(len(s.Elements)+1),
		Bounds:            bounds,
		PresetGeometry:    "rect",
		TextVerticalAlign: "middle",
		TextPadding:       [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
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

// DeleteElement 删除幻灯片中指定索引处的元素并同步清理指向已删元素的动画与触发器
// 入参: idx 待删除元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) DeleteElement(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	deletedIDs := make(map[uint32]bool)
	pptxCollectElementShapeIDs(s.Elements[idx], deletedIDs)
	copy(s.Elements[idx:], s.Elements[idx+1:])
	s.Elements[len(s.Elements)-1] = nil
	s.Elements = s.Elements[:len(s.Elements)-1]
	pptxPruneAnimationsForDeletedShapes(s, deletedIDs)
	return nil
}

// FindElementByID 按稳定ShapeID在幻灯片及其组合子元素中查找匹配元素指针
// 入参: id 目标形状ShapeID
// 返回: *SlideElement 匹配元素指针，未找到返回nil
func (s *Slide) FindElementByID(id uint32) *SlideElement {
	if s == nil || id == 0 {
		return nil
	}
	for _, el := range s.Elements {
		if el == nil {
			continue
		}
		if el.ShapeID == id {
			return el
		}
		if len(el.Children) > 0 {
			if found := pptxFindElementByIDInSlice(el.Children, id); found != nil {
				return found
			}
		}
	}
	return nil
}

// DeleteElementByID 按稳定ShapeID在幻灯片及其组合子元素中删除首个匹配元素并同步清理指向已删元素的动画与触发器
// 入参: id 待删除形状ShapeID
// 返回: error 参数非法或元素未找到错误
func (s *Slide) DeleteElementByID(id uint32) error {
	if s == nil {
		return ErrNilArgument
	}
	if id == 0 {
		return fmt.Errorf("%w: shape id 0", ErrNotFound)
	}
	deletedIDs := make(map[uint32]bool)
	for i, el := range s.Elements {
		if el == nil {
			continue
		}
		if el.ShapeID == id {
			pptxCollectElementShapeIDs(el, deletedIDs)
			copy(s.Elements[i:], s.Elements[i+1:])
			s.Elements[len(s.Elements)-1] = nil
			s.Elements = s.Elements[:len(s.Elements)-1]
			pptxPruneAnimationsForDeletedShapes(s, deletedIDs)
			return nil
		}
		if len(el.Children) > 0 && pptxDeleteElementByIDInSlice(&el.Children, id, deletedIDs) {
			pptxPruneAnimationsForDeletedShapes(s, deletedIDs)
			return nil
		}
	}
	return fmt.Errorf("%w: shape id %d", ErrNotFound, id)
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
		idxOK := !hasIdx || el.PlaceholderIndex == wantIdx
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

// BringToFrontAt 将幻灯片中指定索引处的元素置于顶层（切片末尾）
// 入参: idx 目标元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) BringToFrontAt(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	return s.MoveElement(idx, len(s.Elements)-1)
}

// SendToBackAt 将幻灯片中指定索引处的元素置于底层（切片首位）
// 入参: idx 目标元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) SendToBackAt(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	return s.MoveElement(idx, 0)
}

// DuplicateElement 深拷贝幻灯片中指定索引处的元素并赋予唯一非零ShapeID原地插入到其后方返回稳定指针
// 入参: idx 源元素0基索引
// 返回: *SlideElement 复制并插入后的元素指针, error 参数非法或索引越界错误
func (s *Slide) DuplicateElement(idx int) (*SlideElement, error) {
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

// AddReply 向Office 365现代线程批注追加一条回复并生成跨页同页全局唯一GUID返回回复指针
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
	used := make(map[string]bool, len(c.Replies)+1)
	if c.ID != "" {
		used[strings.ToUpper(strings.TrimSpace(c.ID))] = true
	}
	for _, rp := range c.Replies {
		if rp.ID != "" {
			used[strings.ToUpper(strings.TrimSpace(rp.ID))] = true
		}
	}
	id := ""
	for {
		cand := generateOPCItemUUID()
		if !used[strings.ToUpper(cand)] {
			id = cand
			break
		}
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
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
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
			if cell.TextVerticalAlign == "" {
				cell.TextVerticalAlign = "middle"
			}
			newRow[c] = cell
		} else {
			newRow[c] = SlideTableCell{
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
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
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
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
			RowSpan:           1,
			ColSpan:           1,
			TextVerticalAlign: "middle",
			Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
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
			for c := col; c >= 0; c-- {
				if c >= len(t.Rows[r]) {
					continue
				}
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
