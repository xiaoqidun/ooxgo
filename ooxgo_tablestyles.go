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
	"fmt"
	"math"
	"strconv"
	"strings"
	"sync"

	"github.com/xiaoqidun/gfxgo"
)

// PowerPoint全部74种内置标准表格样式GUID常量
const (
	// SlideTableStyleNoStyleNoGrid 表示无样式无网格表格样式
	SlideTableStyleNoStyleNoGrid = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
	// SlideTableStyleNoStyleTableGrid 表示无样式普通网格表格样式
	SlideTableStyleNoStyleTableGrid = "{5940675A-B579-460E-94D1-54222C63F5DA}"
	// SlideTableStyleThemedStyle1Accent1 表示主题样式1-强调色1
	SlideTableStyleThemedStyle1Accent1 = "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}"
	// SlideTableStyleThemedStyle1Accent2 表示主题样式1-强调色2
	SlideTableStyleThemedStyle1Accent2 = "{284E427A-3D55-4303-BF80-6455036E1DE7}"
	// SlideTableStyleThemedStyle1Accent3 表示主题样式1-强调色3
	SlideTableStyleThemedStyle1Accent3 = "{69C7853C-536D-4A76-A0AE-DD22124D55A5}"
	// SlideTableStyleThemedStyle1Accent4 表示主题样式1-强调色4
	SlideTableStyleThemedStyle1Accent4 = "{775DCB02-9BB8-47FD-8907-85C794F793BA}"
	// SlideTableStyleThemedStyle1Accent5 表示主题样式1-强调色5
	SlideTableStyleThemedStyle1Accent5 = "{35758FB7-9AC5-4552-8A53-C91805E547FA}"
	// SlideTableStyleThemedStyle1Accent6 表示主题样式1-强调色6
	SlideTableStyleThemedStyle1Accent6 = "{08FB837D-C827-4EFA-A057-4D05807E0F7C}"
	// SlideTableStyleThemedStyle2Accent1 表示主题样式2-强调色1
	SlideTableStyleThemedStyle2Accent1 = "{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}"
	// SlideTableStyleThemedStyle2Accent2 表示主题样式2-强调色2
	SlideTableStyleThemedStyle2Accent2 = "{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}"
	// SlideTableStyleThemedStyle2Accent3 表示主题样式2-强调色3
	SlideTableStyleThemedStyle2Accent3 = "{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}"
	// SlideTableStyleThemedStyle2Accent4 表示主题样式2-强调色4
	SlideTableStyleThemedStyle2Accent4 = "{E269D01E-BC32-4049-B463-5C60D7B0CCD2}"
	// SlideTableStyleThemedStyle2Accent5 表示主题样式2-强调色5
	SlideTableStyleThemedStyle2Accent5 = "{327F97BB-C833-4FB7-BDE5-3F7075034690}"
	// SlideTableStyleThemedStyle2Accent6 表示主题样式2-强调色6
	SlideTableStyleThemedStyle2Accent6 = "{638B1855-1B75-4FBE-930C-398BA8C253C6}"
	// SlideTableStyleLightStyle1 表示浅色样式1
	SlideTableStyleLightStyle1 = "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}"
	// SlideTableStyleLightStyle1Accent1 表示浅色样式1-强调色1
	SlideTableStyleLightStyle1Accent1 = "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}"
	// SlideTableStyleLightStyle1Accent2 表示浅色样式1-强调色2
	SlideTableStyleLightStyle1Accent2 = "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}"
	// SlideTableStyleLightStyle1Accent3 表示浅色样式1-强调色3
	SlideTableStyleLightStyle1Accent3 = "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}"
	// SlideTableStyleLightStyle1Accent4 表示浅色样式1-强调色4
	SlideTableStyleLightStyle1Accent4 = "{D27102A9-8310-4765-A935-A1911B00CA55}"
	// SlideTableStyleLightStyle1Accent5 表示浅色样式1-强调色5
	SlideTableStyleLightStyle1Accent5 = "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}"
	// SlideTableStyleLightStyle1Accent6 表示浅色样式1-强调色6
	SlideTableStyleLightStyle1Accent6 = "{68D230F3-CF80-4859-8CE7-A43EE81993B5}"
	// SlideTableStyleLightStyle2 表示浅色样式2
	SlideTableStyleLightStyle2 = "{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}"
	// SlideTableStyleLightStyle2Accent1 表示浅色样式2-强调色1
	SlideTableStyleLightStyle2Accent1 = "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}"
	// SlideTableStyleLightStyle2Accent2 表示浅色样式2-强调色2
	SlideTableStyleLightStyle2Accent2 = "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}"
	// SlideTableStyleLightStyle2Accent3 表示浅色样式2-强调色3
	SlideTableStyleLightStyle2Accent3 = "{F2DE63D5-997A-4646-A377-4702673A728D}"
	// SlideTableStyleLightStyle2Accent4 表示浅色样式2-强调色4
	SlideTableStyleLightStyle2Accent4 = "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}"
	// SlideTableStyleLightStyle2Accent5 表示浅色样式2-强调色5
	SlideTableStyleLightStyle2Accent5 = "{5A111915-BE36-4E01-A7E5-04B1672EAD32}"
	// SlideTableStyleLightStyle2Accent6 表示浅色样式2-强调色6
	SlideTableStyleLightStyle2Accent6 = "{912C8C85-51F0-491E-9774-3900AFEF0FD7}"
	// SlideTableStyleLightStyle3 表示浅色样式3
	SlideTableStyleLightStyle3 = "{616DA210-FB5B-4158-B5E0-FEB733F419BA}"
	// SlideTableStyleLightStyle3Accent1 表示浅色样式3-强调色1
	SlideTableStyleLightStyle3Accent1 = "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}"
	// SlideTableStyleLightStyle3Accent2 表示浅色样式3-强调色2
	SlideTableStyleLightStyle3Accent2 = "{5DA37D80-6434-44D0-A028-1B22A696006F}"
	// SlideTableStyleLightStyle3Accent3 表示浅色样式3-强调色3
	SlideTableStyleLightStyle3Accent3 = "{8799B23B-EC83-4686-B30A-512413B5E67A}"
	// SlideTableStyleLightStyle3Accent4 表示浅色样式3-强调色4
	SlideTableStyleLightStyle3Accent4 = "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}"
	// SlideTableStyleLightStyle3Accent5 表示浅色样式3-强调色5
	SlideTableStyleLightStyle3Accent5 = "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}"
	// SlideTableStyleLightStyle3Accent6 表示浅色样式3-强调色6
	SlideTableStyleLightStyle3Accent6 = "{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}"
	// SlideTableStyleMediumStyle1 表示中等深浅样式1
	SlideTableStyleMediumStyle1 = "{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}"
	// SlideTableStyleMediumStyle1Accent1 表示中等深浅样式1-强调色1
	SlideTableStyleMediumStyle1Accent1 = "{B301B821-A1FF-4177-AEE7-76D212191A09}"
	// SlideTableStyleMediumStyle1Accent2 表示中等深浅样式1-强调色2
	SlideTableStyleMediumStyle1Accent2 = "{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}"
	// SlideTableStyleMediumStyle1Accent3 表示中等深浅样式1-强调色3
	SlideTableStyleMediumStyle1Accent3 = "{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}"
	// SlideTableStyleMediumStyle1Accent4 表示中等深浅样式1-强调色4
	SlideTableStyleMediumStyle1Accent4 = "{1E171933-4619-4E11-9A3F-F7608DF75F80}"
	// SlideTableStyleMediumStyle1Accent5 表示中等深浅样式1-强调色5
	SlideTableStyleMediumStyle1Accent5 = "{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}"
	// SlideTableStyleMediumStyle1Accent6 表示中等深浅样式1-强调色6
	SlideTableStyleMediumStyle1Accent6 = "{10A1B5D5-9B99-4C35-A422-299274C87663}"
	// SlideTableStyleMediumStyle2 表示中等深浅样式2
	SlideTableStyleMediumStyle2 = "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}"
	// SlideTableStyleMediumStyle2Accent1 表示中等深浅样式2-强调色1
	SlideTableStyleMediumStyle2Accent1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
	// SlideTableStyleMediumStyle2Accent2 表示中等深浅样式2-强调色2
	SlideTableStyleMediumStyle2Accent2 = "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}"
	// SlideTableStyleMediumStyle2Accent3 表示中等深浅样式2-强调色3
	SlideTableStyleMediumStyle2Accent3 = "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}"
	// SlideTableStyleMediumStyle2Accent4 表示中等深浅样式2-强调色4
	SlideTableStyleMediumStyle2Accent4 = "{00A15C55-8517-42AA-B614-E9B94910E393}"
	// SlideTableStyleMediumStyle2Accent5 表示中等深浅样式2-强调色5
	SlideTableStyleMediumStyle2Accent5 = "{7DF18680-E054-41AD-8BC1-D1AEF772440D}"
	// SlideTableStyleMediumStyle2Accent6 表示中等深浅样式2-强调色6
	SlideTableStyleMediumStyle2Accent6 = "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}"
	// SlideTableStyleMediumStyle3 表示中等深浅样式3
	SlideTableStyleMediumStyle3 = "{8EC20E35-A176-4012-BC5E-935CFFF8708E}"
	// SlideTableStyleMediumStyle3Accent1 表示中等深浅样式3-强调色1
	SlideTableStyleMediumStyle3Accent1 = "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}"
	// SlideTableStyleMediumStyle3Accent2 表示中等深浅样式3-强调色2
	SlideTableStyleMediumStyle3Accent2 = "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}"
	// SlideTableStyleMediumStyle3Accent3 表示中等深浅样式3-强调色3
	SlideTableStyleMediumStyle3Accent3 = "{EB344D84-9AFB-497E-A393-DC336BA19D2E}"
	// SlideTableStyleMediumStyle3Accent4 表示中等深浅样式3-强调色4
	SlideTableStyleMediumStyle3Accent4 = "{EB9631B5-78F2-41C9-869B-9F39066F8104}"
	// SlideTableStyleMediumStyle3Accent5 表示中等深浅样式3-强调色5
	SlideTableStyleMediumStyle3Accent5 = "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}"
	// SlideTableStyleMediumStyle3Accent6 表示中等深浅样式3-强调色6
	SlideTableStyleMediumStyle3Accent6 = "{2A488322-F2BA-4B5B-9748-0D474271808F}"
	// SlideTableStyleMediumStyle4 表示中等深浅样式4
	SlideTableStyleMediumStyle4 = "{D7AC3CCA-C797-4891-BE02-D94E43425B78}"
	// SlideTableStyleMediumStyle4Accent1 表示中等深浅样式4-强调色1
	SlideTableStyleMediumStyle4Accent1 = "{69CF1AB2-1976-4502-BF36-3FF5EA218861}"
	// SlideTableStyleMediumStyle4Accent2 表示中等深浅样式4-强调色2
	SlideTableStyleMediumStyle4Accent2 = "{8A107856-5554-42FB-B03E-39F5DBC370BA}"
	// SlideTableStyleMediumStyle4Accent3 表示中等深浅样式4-强调色3
	SlideTableStyleMediumStyle4Accent3 = "{0505E3EF-67EA-436B-97B2-0124C06EBD24}"
	// SlideTableStyleMediumStyle4Accent4 表示中等深浅样式4-强调色4
	SlideTableStyleMediumStyle4Accent4 = "{C4B1156A-380E-4F78-BDF5-A606A8083BF9}"
	// SlideTableStyleMediumStyle4Accent5 表示中等深浅样式4-强调色5
	SlideTableStyleMediumStyle4Accent5 = "{22838BEF-8BB2-4498-84A7-C5851F593DF1}"
	// SlideTableStyleMediumStyle4Accent6 表示中等深浅样式4-强调色6
	SlideTableStyleMediumStyle4Accent6 = "{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}"
	// SlideTableStyleDarkStyle1 表示深色样式1
	SlideTableStyleDarkStyle1 = "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}"
	// SlideTableStyleDarkStyle1Accent1 表示深色样式1-强调色1
	SlideTableStyleDarkStyle1Accent1 = "{125E5076-3810-47DD-B79F-674D7AD40C01}"
	// SlideTableStyleDarkStyle1Accent2 表示深色样式1-强调色2
	SlideTableStyleDarkStyle1Accent2 = "{37CE84F3-28C3-443E-9E96-99CF82512B78}"
	// SlideTableStyleDarkStyle1Accent3 表示深色样式1-强调色3
	SlideTableStyleDarkStyle1Accent3 = "{D03447BB-5D67-496B-8E87-E561075AD55C}"
	// SlideTableStyleDarkStyle1Accent4 表示深色样式1-强调色4
	SlideTableStyleDarkStyle1Accent4 = "{E929F9F4-4A8F-4326-A1B4-22849713DDAB}"
	// SlideTableStyleDarkStyle1Accent5 表示深色样式1-强调色5
	SlideTableStyleDarkStyle1Accent5 = "{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}"
	// SlideTableStyleDarkStyle1Accent6 表示深色样式1-强调色6
	SlideTableStyleDarkStyle1Accent6 = "{AF606853-7671-496A-8E4F-DF71F8EC918B}"
	// SlideTableStyleDarkStyle2 表示深色样式2
	SlideTableStyleDarkStyle2 = "{5202B0CA-FC54-4496-8BCA-5EF66A818D29}"
	// SlideTableStyleDarkStyle2Accent1Accent2 表示深色样式2-强调色1/强调色2
	SlideTableStyleDarkStyle2Accent1Accent2 = "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}"
	// SlideTableStyleDarkStyle2Accent3Accent4 表示深色样式2-强调色3/强调色4
	SlideTableStyleDarkStyle2Accent3Accent4 = "{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}"
	// SlideTableStyleDarkStyle2Accent5Accent6 表示深色样式2-强调色5/强调色6
	SlideTableStyleDarkStyle2Accent5Accent6 = "{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}"
)

// PowerPoint内置标准表格样式族枚举
const (
	pptTblKindNoGrid pptBuiltinTableKind = iota
	pptTblKindTableGrid
	pptTblKindThemed1
	pptTblKindThemed2
	pptTblKindLight1
	pptTblKindLight2
	pptTblKindLight3
	pptTblKindMedium1
	pptTblKindMedium2
	pptTblKindMedium3
	pptTblKindMedium4
	pptTblKindDark1
	pptTblKindDark2
)

// PowerPoint完整74种标准内置表格样式GUID映射表及缓存
var (
	pptBuiltinTableStyleSpecs = map[string]pptBuiltinTableStyleSpec{
		SlideTableStyleNoStyleNoGrid:            {ID: SlideTableStyleNoStyleNoGrid, Name: "No Style, No Grid", Kind: pptTblKindNoGrid},
		SlideTableStyleNoStyleTableGrid:         {ID: SlideTableStyleNoStyleTableGrid, Name: "No Style, Table Grid", Kind: pptTblKindTableGrid, Accent: "tx1"},
		SlideTableStyleThemedStyle1Accent1:      {ID: SlideTableStyleThemedStyle1Accent1, Name: "Themed Style 1 - Accent 1", Kind: pptTblKindThemed1, Accent: "accent1"},
		SlideTableStyleThemedStyle1Accent2:      {ID: SlideTableStyleThemedStyle1Accent2, Name: "Themed Style 1 - Accent 2", Kind: pptTblKindThemed1, Accent: "accent2"},
		SlideTableStyleThemedStyle1Accent3:      {ID: SlideTableStyleThemedStyle1Accent3, Name: "Themed Style 1 - Accent 3", Kind: pptTblKindThemed1, Accent: "accent3"},
		SlideTableStyleThemedStyle1Accent4:      {ID: SlideTableStyleThemedStyle1Accent4, Name: "Themed Style 1 - Accent 4", Kind: pptTblKindThemed1, Accent: "accent4"},
		SlideTableStyleThemedStyle1Accent5:      {ID: SlideTableStyleThemedStyle1Accent5, Name: "Themed Style 1 - Accent 5", Kind: pptTblKindThemed1, Accent: "accent5"},
		SlideTableStyleThemedStyle1Accent6:      {ID: SlideTableStyleThemedStyle1Accent6, Name: "Themed Style 1 - Accent 6", Kind: pptTblKindThemed1, Accent: "accent6"},
		SlideTableStyleThemedStyle2Accent1:      {ID: SlideTableStyleThemedStyle2Accent1, Name: "Themed Style 2 - Accent 1", Kind: pptTblKindThemed2, Accent: "accent1"},
		SlideTableStyleThemedStyle2Accent2:      {ID: SlideTableStyleThemedStyle2Accent2, Name: "Themed Style 2 - Accent 2", Kind: pptTblKindThemed2, Accent: "accent2"},
		SlideTableStyleThemedStyle2Accent3:      {ID: SlideTableStyleThemedStyle2Accent3, Name: "Themed Style 2 - Accent 3", Kind: pptTblKindThemed2, Accent: "accent3"},
		SlideTableStyleThemedStyle2Accent4:      {ID: SlideTableStyleThemedStyle2Accent4, Name: "Themed Style 2 - Accent 4", Kind: pptTblKindThemed2, Accent: "accent4"},
		SlideTableStyleThemedStyle2Accent5:      {ID: SlideTableStyleThemedStyle2Accent5, Name: "Themed Style 2 - Accent 5", Kind: pptTblKindThemed2, Accent: "accent5"},
		SlideTableStyleThemedStyle2Accent6:      {ID: SlideTableStyleThemedStyle2Accent6, Name: "Themed Style 2 - Accent 6", Kind: pptTblKindThemed2, Accent: "accent6"},
		SlideTableStyleLightStyle1:              {ID: SlideTableStyleLightStyle1, Name: "Light Style 1", Kind: pptTblKindLight1, Accent: "tx1"},
		SlideTableStyleLightStyle1Accent1:       {ID: SlideTableStyleLightStyle1Accent1, Name: "Light Style 1 - Accent 1", Kind: pptTblKindLight1, Accent: "accent1"},
		SlideTableStyleLightStyle1Accent2:       {ID: SlideTableStyleLightStyle1Accent2, Name: "Light Style 1 - Accent 2", Kind: pptTblKindLight1, Accent: "accent2"},
		SlideTableStyleLightStyle1Accent3:       {ID: SlideTableStyleLightStyle1Accent3, Name: "Light Style 1 - Accent 3", Kind: pptTblKindLight1, Accent: "accent3"},
		SlideTableStyleLightStyle1Accent4:       {ID: SlideTableStyleLightStyle1Accent4, Name: "Light Style 1 - Accent 4", Kind: pptTblKindLight1, Accent: "accent4"},
		SlideTableStyleLightStyle1Accent5:       {ID: SlideTableStyleLightStyle1Accent5, Name: "Light Style 1 - Accent 5", Kind: pptTblKindLight1, Accent: "accent5"},
		SlideTableStyleLightStyle1Accent6:       {ID: SlideTableStyleLightStyle1Accent6, Name: "Light Style 1 - Accent 6", Kind: pptTblKindLight1, Accent: "accent6"},
		SlideTableStyleLightStyle2:              {ID: SlideTableStyleLightStyle2, Name: "Light Style 2", Kind: pptTblKindLight2, Accent: "tx1"},
		SlideTableStyleLightStyle2Accent1:       {ID: SlideTableStyleLightStyle2Accent1, Name: "Light Style 2 - Accent 1", Kind: pptTblKindLight2, Accent: "accent1"},
		SlideTableStyleLightStyle2Accent2:       {ID: SlideTableStyleLightStyle2Accent2, Name: "Light Style 2 - Accent 2", Kind: pptTblKindLight2, Accent: "accent2"},
		SlideTableStyleLightStyle2Accent3:       {ID: SlideTableStyleLightStyle2Accent3, Name: "Light Style 2 - Accent 3", Kind: pptTblKindLight2, Accent: "accent3"},
		SlideTableStyleLightStyle2Accent4:       {ID: SlideTableStyleLightStyle2Accent4, Name: "Light Style 2 - Accent 4", Kind: pptTblKindLight2, Accent: "accent4"},
		SlideTableStyleLightStyle2Accent5:       {ID: SlideTableStyleLightStyle2Accent5, Name: "Light Style 2 - Accent 5", Kind: pptTblKindLight2, Accent: "accent5"},
		SlideTableStyleLightStyle2Accent6:       {ID: SlideTableStyleLightStyle2Accent6, Name: "Light Style 2 - Accent 6", Kind: pptTblKindLight2, Accent: "accent6"},
		SlideTableStyleLightStyle3:              {ID: SlideTableStyleLightStyle3, Name: "Light Style 3", Kind: pptTblKindLight3, Accent: "tx1"},
		SlideTableStyleLightStyle3Accent1:       {ID: SlideTableStyleLightStyle3Accent1, Name: "Light Style 3 - Accent 1", Kind: pptTblKindLight3, Accent: "accent1"},
		SlideTableStyleLightStyle3Accent2:       {ID: SlideTableStyleLightStyle3Accent2, Name: "Light Style 3 - Accent 2", Kind: pptTblKindLight3, Accent: "accent2"},
		SlideTableStyleLightStyle3Accent3:       {ID: SlideTableStyleLightStyle3Accent3, Name: "Light Style 3 - Accent 3", Kind: pptTblKindLight3, Accent: "accent3"},
		SlideTableStyleLightStyle3Accent4:       {ID: SlideTableStyleLightStyle3Accent4, Name: "Light Style 3 - Accent 4", Kind: pptTblKindLight3, Accent: "accent4"},
		SlideTableStyleLightStyle3Accent5:       {ID: SlideTableStyleLightStyle3Accent5, Name: "Light Style 3 - Accent 5", Kind: pptTblKindLight3, Accent: "accent5"},
		SlideTableStyleLightStyle3Accent6:       {ID: SlideTableStyleLightStyle3Accent6, Name: "Light Style 3 - Accent 6", Kind: pptTblKindLight3, Accent: "accent6"},
		SlideTableStyleMediumStyle1:             {ID: SlideTableStyleMediumStyle1, Name: "Medium Style 1", Kind: pptTblKindMedium1, Accent: "tx1"},
		SlideTableStyleMediumStyle1Accent1:      {ID: SlideTableStyleMediumStyle1Accent1, Name: "Medium Style 1 - Accent 1", Kind: pptTblKindMedium1, Accent: "accent1"},
		SlideTableStyleMediumStyle1Accent2:      {ID: SlideTableStyleMediumStyle1Accent2, Name: "Medium Style 1 - Accent 2", Kind: pptTblKindMedium1, Accent: "accent2"},
		SlideTableStyleMediumStyle1Accent3:      {ID: SlideTableStyleMediumStyle1Accent3, Name: "Medium Style 1 - Accent 3", Kind: pptTblKindMedium1, Accent: "accent3"},
		SlideTableStyleMediumStyle1Accent4:      {ID: SlideTableStyleMediumStyle1Accent4, Name: "Medium Style 1 - Accent 4", Kind: pptTblKindMedium1, Accent: "accent4"},
		SlideTableStyleMediumStyle1Accent5:      {ID: SlideTableStyleMediumStyle1Accent5, Name: "Medium Style 1 - Accent 5", Kind: pptTblKindMedium1, Accent: "accent5"},
		SlideTableStyleMediumStyle1Accent6:      {ID: SlideTableStyleMediumStyle1Accent6, Name: "Medium Style 1 - Accent 6", Kind: pptTblKindMedium1, Accent: "accent6"},
		SlideTableStyleMediumStyle2:             {ID: SlideTableStyleMediumStyle2, Name: "Medium Style 2", Kind: pptTblKindMedium2, Accent: "tx1"},
		SlideTableStyleMediumStyle2Accent1:      {ID: SlideTableStyleMediumStyle2Accent1, Name: "Medium Style 2 - Accent 1", Kind: pptTblKindMedium2, Accent: "accent1"},
		SlideTableStyleMediumStyle2Accent2:      {ID: SlideTableStyleMediumStyle2Accent2, Name: "Medium Style 2 - Accent 2", Kind: pptTblKindMedium2, Accent: "accent2"},
		SlideTableStyleMediumStyle2Accent3:      {ID: SlideTableStyleMediumStyle2Accent3, Name: "Medium Style 2 - Accent 3", Kind: pptTblKindMedium2, Accent: "accent3"},
		SlideTableStyleMediumStyle2Accent4:      {ID: SlideTableStyleMediumStyle2Accent4, Name: "Medium Style 2 - Accent 4", Kind: pptTblKindMedium2, Accent: "accent4"},
		SlideTableStyleMediumStyle2Accent5:      {ID: SlideTableStyleMediumStyle2Accent5, Name: "Medium Style 2 - Accent 5", Kind: pptTblKindMedium2, Accent: "accent5"},
		SlideTableStyleMediumStyle2Accent6:      {ID: SlideTableStyleMediumStyle2Accent6, Name: "Medium Style 2 - Accent 6", Kind: pptTblKindMedium2, Accent: "accent6"},
		SlideTableStyleMediumStyle3:             {ID: SlideTableStyleMediumStyle3, Name: "Medium Style 3", Kind: pptTblKindMedium3, Accent: "tx1"},
		SlideTableStyleMediumStyle3Accent1:      {ID: SlideTableStyleMediumStyle3Accent1, Name: "Medium Style 3 - Accent 1", Kind: pptTblKindMedium3, Accent: "accent1"},
		SlideTableStyleMediumStyle3Accent2:      {ID: SlideTableStyleMediumStyle3Accent2, Name: "Medium Style 3 - Accent 2", Kind: pptTblKindMedium3, Accent: "accent2"},
		SlideTableStyleMediumStyle3Accent3:      {ID: SlideTableStyleMediumStyle3Accent3, Name: "Medium Style 3 - Accent 3", Kind: pptTblKindMedium3, Accent: "accent3"},
		SlideTableStyleMediumStyle3Accent4:      {ID: SlideTableStyleMediumStyle3Accent4, Name: "Medium Style 3 - Accent 4", Kind: pptTblKindMedium3, Accent: "accent4"},
		SlideTableStyleMediumStyle3Accent5:      {ID: SlideTableStyleMediumStyle3Accent5, Name: "Medium Style 3 - Accent 5", Kind: pptTblKindMedium3, Accent: "accent5"},
		SlideTableStyleMediumStyle3Accent6:      {ID: SlideTableStyleMediumStyle3Accent6, Name: "Medium Style 3 - Accent 6", Kind: pptTblKindMedium3, Accent: "accent6"},
		SlideTableStyleMediumStyle4:             {ID: SlideTableStyleMediumStyle4, Name: "Medium Style 4", Kind: pptTblKindMedium4, Accent: "tx1"},
		SlideTableStyleMediumStyle4Accent1:      {ID: SlideTableStyleMediumStyle4Accent1, Name: "Medium Style 4 - Accent 1", Kind: pptTblKindMedium4, Accent: "accent1"},
		SlideTableStyleMediumStyle4Accent2:      {ID: SlideTableStyleMediumStyle4Accent2, Name: "Medium Style 4 - Accent 2", Kind: pptTblKindMedium4, Accent: "accent2"},
		SlideTableStyleMediumStyle4Accent3:      {ID: SlideTableStyleMediumStyle4Accent3, Name: "Medium Style 4 - Accent 3", Kind: pptTblKindMedium4, Accent: "accent3"},
		SlideTableStyleMediumStyle4Accent4:      {ID: SlideTableStyleMediumStyle4Accent4, Name: "Medium Style 4 - Accent 4", Kind: pptTblKindMedium4, Accent: "accent4"},
		SlideTableStyleMediumStyle4Accent5:      {ID: SlideTableStyleMediumStyle4Accent5, Name: "Medium Style 4 - Accent 5", Kind: pptTblKindMedium4, Accent: "accent5"},
		SlideTableStyleMediumStyle4Accent6:      {ID: SlideTableStyleMediumStyle4Accent6, Name: "Medium Style 4 - Accent 6", Kind: pptTblKindMedium4, Accent: "accent6"},
		SlideTableStyleDarkStyle1:               {ID: SlideTableStyleDarkStyle1, Name: "Dark Style 1", Kind: pptTblKindDark1, Accent: "tx1"},
		SlideTableStyleDarkStyle1Accent1:        {ID: SlideTableStyleDarkStyle1Accent1, Name: "Dark Style 1 - Accent 1", Kind: pptTblKindDark1, Accent: "accent1"},
		SlideTableStyleDarkStyle1Accent2:        {ID: SlideTableStyleDarkStyle1Accent2, Name: "Dark Style 1 - Accent 2", Kind: pptTblKindDark1, Accent: "accent2"},
		SlideTableStyleDarkStyle1Accent3:        {ID: SlideTableStyleDarkStyle1Accent3, Name: "Dark Style 1 - Accent 3", Kind: pptTblKindDark1, Accent: "accent3"},
		SlideTableStyleDarkStyle1Accent4:        {ID: SlideTableStyleDarkStyle1Accent4, Name: "Dark Style 1 - Accent 4", Kind: pptTblKindDark1, Accent: "accent4"},
		SlideTableStyleDarkStyle1Accent5:        {ID: SlideTableStyleDarkStyle1Accent5, Name: "Dark Style 1 - Accent 5", Kind: pptTblKindDark1, Accent: "accent5"},
		SlideTableStyleDarkStyle1Accent6:        {ID: SlideTableStyleDarkStyle1Accent6, Name: "Dark Style 1 - Accent 6", Kind: pptTblKindDark1, Accent: "accent6"},
		SlideTableStyleDarkStyle2:               {ID: SlideTableStyleDarkStyle2, Name: "Dark Style 2", Kind: pptTblKindDark2, Accent: "tx1", Accent2: "dk2"},
		SlideTableStyleDarkStyle2Accent1Accent2: {ID: SlideTableStyleDarkStyle2Accent1Accent2, Name: "Dark Style 2 - Accent 1/Accent 2", Kind: pptTblKindDark2, Accent: "accent1", Accent2: "accent2"},
		SlideTableStyleDarkStyle2Accent3Accent4: {ID: SlideTableStyleDarkStyle2Accent3Accent4, Name: "Dark Style 2 - Accent 3/Accent 4", Kind: pptTblKindDark2, Accent: "accent3", Accent2: "accent4"},
		SlideTableStyleDarkStyle2Accent5Accent6: {ID: SlideTableStyleDarkStyle2Accent5Accent6, Name: "Dark Style 2 - Accent 5/Accent 6", Kind: pptTblKindDark2, Accent: "accent5", Accent2: "accent6"},
	}
	pptBuiltinTableStyleMu    sync.RWMutex
	pptBuiltinTableStyleCache = make(map[string]*pptTableStyle, 8)
	xlsxTableAccentOrder      = [7]string{"dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
)

// SlideTableStyleRefDef 表示自定义表格样式中的主题fillRef或lnRef格式方案索引与基准色引用
type SlideTableStyleRefDef struct {
	Index       int
	Color       *gfxgo.Color
	SchemeColor string
}

// SlideTableStyleBorderDef 表示自定义表格样式分区中单条边框的颜色、画刷、线宽、虚线、复合线型、主题引用与无边框配置
type SlideTableStyleBorderDef struct {
	Color      *gfxgo.Color
	Paint      *ScenePaint
	Width      float64
	NoLine     bool
	Dash       string
	CustomDash []float64
	Compound   string
	Cap        string
	Join       string
	LineRef    *SlideTableStyleRefDef
}

// SlideTableCell3DDef 表示表格样式或单元格<a:cell3D>三维倒角与光照配置
type SlideTableCell3DDef struct {
	Material       string
	BevelPreset    string
	BevelWidth     float64
	BevelHeight    float64
	LightRig       string
	LightDirection string
}

// SlideTableStylePartDef 表示自定义表格样式单个分区的填充（纯色/渐变/图案/图片/fillRef）、八向边框（含对角斜线）、三维倒角、文字色、字族与粗斜体定义
type SlideTableStylePartDef struct {
	Fill         *gfxgo.Color
	FillPaint    *ScenePaint
	FillRef      *SlideTableStyleRefDef
	NoFill       bool
	Left         *SlideTableStyleBorderDef
	Right        *SlideTableStyleBorderDef
	Top          *SlideTableStyleBorderDef
	Bottom       *SlideTableStyleBorderDef
	InsideH      *SlideTableStyleBorderDef
	InsideV      *SlideTableStyleBorderDef
	DiagTLBR     *SlideTableStyleBorderDef
	DiagBLTR     *SlideTableStyleBorderDef
	Cell3D       *SlideTableCell3DDef
	TextColor    *gfxgo.Color
	Bold         *bool
	Italic       *bool
	FontRef      string
	FontLatin    string
	FontEastAsia string
	FontCS       string
}

// SlideTableStyleDef 表示PowerPoint自定义表格样式定义及全部13个条件分区样式
type SlideTableStyleDef struct {
	ID              string
	Name            string
	Background      *gfxgo.Color
	BackgroundPaint *ScenePaint
	BackgroundRef   *SlideTableStyleRefDef
	WholeTable      *SlideTableStylePartDef
	FirstRow        *SlideTableStylePartDef
	LastRow         *SlideTableStylePartDef
	FirstCol        *SlideTableStylePartDef
	LastCol         *SlideTableStylePartDef
	Band1H          *SlideTableStylePartDef
	Band2H          *SlideTableStylePartDef
	Band1V          *SlideTableStylePartDef
	Band2V          *SlideTableStylePartDef
	NWCell          *SlideTableStylePartDef
	NECell          *SlideTableStylePartDef
	SWCell          *SlideTableStylePartDef
	SECell          *SlideTableStylePartDef
}

// pptBuiltinTableKind 表示PowerPoint内置表格样式所属视觉家族
type pptBuiltinTableKind uint8

// pptBuiltinTableStyleSpec 描述单个PowerPoint内置标准表格样式的元数据与主题色槽位
type pptBuiltinTableStyleSpec struct {
	ID      string
	Name    string
	Kind    pptBuiltinTableKind
	Accent  string
	Accent2 string
}

// pptTableStyleRef 表示表格样式中的fillRef或lnRef主题格式方案索引与基准色
type pptTableStyleRef struct {
	Has   bool
	Index int
	Color dmlColorSpec
}

// pptTablePartStyle 表示PowerPoint表格单个分区的填充、边框（含对角斜线）、三维倒角与文字样式
type pptTablePartStyle struct {
	Fill            dmlFill
	FillRef         pptTableStyleRef
	Left            dmlStroke
	Right           dmlStroke
	Top             dmlStroke
	Bottom          dmlStroke
	InsideH         dmlStroke
	InsideV         dmlStroke
	DiagTLBR        dmlStroke
	DiagBLTR        dmlStroke
	BorderRefs      [8]pptTableStyleRef
	Cell3D          *SlideTableCell3DDef
	HasTextColor    bool
	TextColor       dmlColorSpec
	HasFontRefColor bool
	FontRefColor    dmlColorSpec
	HasBold         bool
	Bold            bool
	HasItalic       bool
	Italic          bool
	FontRef         string
	FontLatin       string
	FontEastAsia    string
	FontCS          string
}

// pptTableStyle 表示PowerPoint完整表格样式及全部13个分区覆盖定义
type pptTableStyle struct {
	ID       string
	Name     string
	TblBg    dmlFill
	TblBgRef pptTableStyleRef
	WholeTbl *pptTablePartStyle
	Band1H   *pptTablePartStyle
	Band2H   *pptTablePartStyle
	Band1V   *pptTablePartStyle
	Band2V   *pptTablePartStyle
	FirstRow *pptTablePartStyle
	LastRow  *pptTablePartStyle
	FirstCol *pptTablePartStyle
	LastCol  *pptTablePartStyle
	NWCell   *pptTablePartStyle
	NECell   *pptTablePartStyle
	SWCell   *pptTablePartStyle
	SECell   *pptTablePartStyle
}

// pptTableCellResolvedStyle 表示表格单个单元格合并全部生效分区后的最终视觉样式
type pptTableCellResolvedStyle struct {
	HasFill         bool
	Fill            ScenePaint
	Borders         [4]*SceneStroke
	BorderPriority  [4]uint8
	DiagTLBR        *SceneStroke
	DiagBLTR        *SceneStroke
	Cell3D          *SlideTableCell3DDef
	HasTextColor    bool
	TextColor       gfxgo.Color
	HasBold         bool
	Bold            bool
	HasItalic       bool
	Italic          bool
	HasFontRef      bool
	FontRef         string
	HasFontRefColor bool
	FontRefColor    gfxgo.Color
	FontLatin       string
	FontEastAsia    string
	FontCS          string
}

// xlsxBuiltinTableStyle 表示Excel超级表内置样式在指定主题下求值后的完整视觉配置
type xlsxBuiltinTableStyle struct {
	Name                  string
	HasHeaderFill         bool
	HeaderFill            gfxgo.Color
	HeaderText            gfxgo.Color
	HeaderBold            bool
	HasWholeFill          bool
	WholeFill             gfxgo.Color
	WholeText             gfxgo.Color
	HasStripeRowFill      bool
	StripeRowFill         gfxgo.Color
	HasStripeRow2Fill     bool
	StripeRow2Fill        gfxgo.Color
	HasStripeColFill      bool
	StripeColFill         gfxgo.Color
	HasFirstColFill       bool
	FirstColFill          gfxgo.Color
	FirstColText          gfxgo.Color
	FirstColBold          bool
	HasLastColFill        bool
	LastColFill           gfxgo.Color
	LastColText           gfxgo.Color
	LastColBold           bool
	HasTotalFill          bool
	TotalFill             gfxgo.Color
	TotalText             gfxgo.Color
	TotalBold             bool
	HasOuterBorder        bool
	OuterBorder           gfxgo.Color
	OuterWidth            float64
	HasInnerHBorder       bool
	InnerHBorder          gfxgo.Color
	InnerHWidth           float64
	HasInnerVBorder       bool
	InnerVBorder          gfxgo.Color
	InnerVWidth           float64
	HasHeaderBottomBorder bool
	HeaderBottomBorder    gfxgo.Color
	HeaderBottomWidth     float64
	HasTotalTopBorder     bool
	TotalTopBorder        gfxgo.Color
	TotalTopWidth         float64
	TotalBottomDouble     bool
	TotalBottomBorder     gfxgo.Color
}

// ParseSlideTableStylesXML 解析ppt/tableStyles.xml为有序自定义表格样式定义列表
// 入参: data tableStyles.xml原始字节切片
// 返回: []SlideTableStyleDef 解析后的自定义表格样式列表, error 解析或格式错误
func ParseSlideTableStylesXML(data []byte) ([]SlideTableStyleDef, error) {
	return parseTableStylesDefWithTheme(data, nil)
}

// parseTableStylesDefWithTheme 使用指定主题配色解析ppt/tableStyles.xml为有序自定义表格样式定义列表
// 入参: data tableStyles.xml原始字节切片, th 文档主题数据（nil时使用默认主题）
// 返回: []SlideTableStyleDef 解析后的自定义表格样式列表, error 解析或格式错误
func parseTableStylesDefWithTheme(data []byte, th *themeData) ([]SlideTableStyleDef, error) {
	return parseTableStylesDefWithThemeOpts(data, th)
}

// parseTableStylesDefWithThemeOpts 按可选MCE配置与指定主题配色解析ppt/tableStyles.xml为有序自定义表格样式定义列表
// 入参: data tableStyles.xml原始字节切片, th 文档主题数据（nil时使用默认主题）, opts 可选MCE配置项
// 返回: []SlideTableStyleDef 解析后的自定义表格样式列表, error 解析或格式错误
func parseTableStylesDefWithThemeOpts(data []byte, th *themeData, opts ...mceOption) ([]SlideTableStyleDef, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty tableStyles xml", ErrUnsupportedFormat)
	}
	processed, merr := preprocessMCEXML(data, opts...)
	if merr != nil {
		return nil, merr
	}
	sc := acquireXMLScanner(processed)
	defer releaseXMLScanner(sc)
	hasRoot := false
	var out []SlideTableStyleDef
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("tblStyleLst") {
			hasRoot = true
			continue
		}
		if sc.isLocal("tblStyle") {
			hasRoot = true
			ts := scanPPTTableStyle(sc)
			if ts != nil {
				out = append(out, tableStyleDefFromInternal(ts, th))
			}
		}
	}
	if !hasRoot {
		return nil, fmt.Errorf("%w: missing tblStyleLst root element", ErrUnsupportedFormat)
	}
	return out, nil
}

// MarshalSlideTableStylesXML 将自定义表格样式列表序列化为标准DrawingML ppt/tableStyles.xml字节切片
// 入参: styles 自定义表格样式定义切片, defaultStyleID 默认样式GUID（为空时取首个样式ID或内置默认样式）
// 返回: []byte 序列化后的tableStyles.xml字节切片, error 序列化错误
func MarshalSlideTableStylesXML(styles []SlideTableStyleDef, defaultStyleID string) ([]byte, error) {
	defID := normalizeTableStyleGUID(defaultStyleID)
	if defID == "" {
		for _, st := range styles {
			if id := normalizeTableStyleGUID(st.ID); id != "" {
				defID = id
				break
			}
		}
	}
	if defID == "" {
		defID = SlideTableStyleMediumStyle2Accent1
	}
	buf := make([]byte, 0, 256+len(styles)*512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="`...)
	buf = appendXMLEscaped(buf, defID)
	buf = append(buf, `">`...)
	for _, st := range styles {
		buf = appendTableStyleXML(buf, st)
	}
	buf = append(buf, `</a:tblStyleLst>`...)
	return buf, nil
}

// appendTableStyleXMLWithTag 按指定标签名序列化单个SlideTableStyleDef（deterministic为true时不生成随机UUID）
// 入参: dst 目标字节缓冲, tag 外层XML标签名, st 表格样式定义, deterministic 是否禁止生成随机GUID
// 返回: []byte 追加后的字节缓冲
func appendTableStyleXMLWithTag(dst []byte, tag string, st SlideTableStyleDef, deterministic bool) []byte {
	id := normalizeTableStyleGUID(st.ID)
	if id == "" && !deterministic {
		id = generateOPCItemUUID()
	}
	dst = append(dst, '<')
	dst = append(dst, tag...)
	dst = append(dst, ` styleId="`...)
	dst = appendXMLEscaped(dst, id)
	dst = append(dst, `" styleName="`...)
	dst = appendXMLEscaped(dst, st.Name)
	dst = append(dst, `">`...)
	if st.BackgroundRef != nil {
		dst = append(dst, `<a:tblBg>`...)
		dst = appendTableStyleRefXML(dst, "fillRef", st.BackgroundRef)
		dst = append(dst, `</a:tblBg>`...)
	} else if st.BackgroundPaint != nil && st.BackgroundPaint.Kind != ScenePaintNone {
		dst = append(dst, `<a:tblBg>`...)
		dst = appendTableStylePaintXML(dst, *st.BackgroundPaint)
		dst = append(dst, `</a:tblBg>`...)
	} else if st.Background != nil {
		dst = append(dst, `<a:tblBg><a:solidFill>`...)
		dst = appendTableStyleColorXML(dst, *st.Background)
		dst = append(dst, `</a:solidFill></a:tblBg>`...)
	}
	dst = appendTableStylePartXML(dst, "wholeTbl", st.WholeTable)
	dst = appendTableStylePartXML(dst, "band1H", st.Band1H)
	dst = appendTableStylePartXML(dst, "band2H", st.Band2H)
	dst = appendTableStylePartXML(dst, "band1V", st.Band1V)
	dst = appendTableStylePartXML(dst, "band2V", st.Band2V)
	dst = appendTableStylePartXML(dst, "lastCol", st.LastCol)
	dst = appendTableStylePartXML(dst, "firstCol", st.FirstCol)
	dst = appendTableStylePartXML(dst, "lastRow", st.LastRow)
	dst = appendTableStylePartXML(dst, "seCell", st.SECell)
	dst = appendTableStylePartXML(dst, "swCell", st.SWCell)
	dst = appendTableStylePartXML(dst, "firstRow", st.FirstRow)
	dst = appendTableStylePartXML(dst, "neCell", st.NECell)
	dst = appendTableStylePartXML(dst, "nwCell", st.NWCell)
	dst = append(dst, `</`...)
	dst = append(dst, tag...)
	return append(dst, '>')
}

// appendTableStyleXML 将单个SlideTableStyleDef序列化为DrawingML <a:tblStyle>节点供tableStyles.xml使用
// 入参: dst 目标字节缓冲, st 表格样式定义
// 返回: []byte 追加后的字节缓冲
func appendTableStyleXML(dst []byte, st SlideTableStyleDef) []byte {
	return appendTableStyleXMLWithTag(dst, "a:tblStyle", st, false)
}

// appendInlineTableStyleXML 将单个SlideTableStyleDef序列化为标准ECMA-376 <a:tableStyle>内联表样式节点
// 入参: dst 目标字节缓冲, st 表格样式定义
// 返回: []byte 追加后的字节缓冲
func appendInlineTableStyleXML(dst []byte, st SlideTableStyleDef) []byte {
	return appendTableStyleXMLWithTag(dst, "a:tableStyle", st, false)
}

// appendTableStyleFingerprintXML 确定性序列化单个SlideTableStyleDef用于指纹计算（禁止生成随机GUID）
// 入参: dst 目标字节缓冲, st 表格样式定义
// 返回: []byte 追加后的字节缓冲
func appendTableStyleFingerprintXML(dst []byte, st SlideTableStyleDef) []byte {
	return appendTableStyleXMLWithTag(dst, "a:tableStyle", st, true)
}

// marshalTableStylesFingerprintBytes 确定性序列化表样式集合与默认样式ID用于指纹计算（禁止生成随机GUID）
// 入参: styles 自定义表格样式定义切片, defaultStyleID 默认样式GUID
// 返回: []byte 确定性序列化字节切片
func marshalTableStylesFingerprintBytes(styles []SlideTableStyleDef, defaultStyleID string) []byte {
	defID := normalizeTableStyleGUID(defaultStyleID)
	if defID == "" {
		for _, st := range styles {
			if id := normalizeTableStyleGUID(st.ID); id != "" {
				defID = id
				break
			}
		}
	}
	buf := make([]byte, 0, 128+len(styles)*256)
	buf = append(buf, `<a:tblStyleLst def="`...)
	buf = appendXMLEscaped(buf, defID)
	buf = append(buf, `">`...)
	for _, st := range styles {
		buf = appendTableStyleXMLWithTag(buf, "a:tblStyle", st, true)
	}
	return append(buf, `</a:tblStyleLst>`...)
}

// tableStyleRefDefFromInternal 将内部pptTableStyleRef转换为公开*SlideTableStyleRefDef
// 入参: ref 内部主题填充或线条引用, th 文档主题数据
// 返回: *SlideTableStyleRefDef 公开主题引用指针，未声明时返回nil
func tableStyleRefDefFromInternal(ref pptTableStyleRef, th *themeData) *SlideTableStyleRefDef {
	if !ref.Has {
		return nil
	}
	out := &SlideTableStyleRefDef{Index: ref.Index}
	if ref.Color.Kind == dmlColorScheme && ref.Color.Scheme != "" {
		out.SchemeColor = ref.Color.Scheme
	}
	if ref.Color.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ref.Color, nil, nil); ok {
			out.Color = cloneColorPtr(&c)
		}
	}
	return out
}

// tableStyleDefFromInternal 将内部*pptTableStyle转换为公开SlideTableStyleDef结构
// 入参: ts 内部PowerPoint表格样式指针, th 文档主题数据
// 返回: SlideTableStyleDef 公开表格样式定义
func tableStyleDefFromInternal(ts *pptTableStyle, th *themeData) SlideTableStyleDef {
	if th == nil {
		th = builtinDefaultTheme
	}
	unitRect := gfxgo.RectXYWH(0, 0, 100, 100)
	def := SlideTableStyleDef{
		ID:         ts.ID,
		Name:       ts.Name,
		WholeTable: tableStylePartDefFromInternal(ts.WholeTbl, th),
		FirstRow:   tableStylePartDefFromInternal(ts.FirstRow, th),
		LastRow:    tableStylePartDefFromInternal(ts.LastRow, th),
		FirstCol:   tableStylePartDefFromInternal(ts.FirstCol, th),
		LastCol:    tableStylePartDefFromInternal(ts.LastCol, th),
		Band1H:     tableStylePartDefFromInternal(ts.Band1H, th),
		Band2H:     tableStylePartDefFromInternal(ts.Band2H, th),
		Band1V:     tableStylePartDefFromInternal(ts.Band1V, th),
		Band2V:     tableStylePartDefFromInternal(ts.Band2V, th),
		NWCell:     tableStylePartDefFromInternal(ts.NWCell, th),
		NECell:     tableStylePartDefFromInternal(ts.NECell, th),
		SWCell:     tableStylePartDefFromInternal(ts.SWCell, th),
		SECell:     tableStylePartDefFromInternal(ts.SECell, th),
	}
	if ts.TblBgRef.Has {
		def.BackgroundRef = tableStyleRefDefFromInternal(ts.TblBgRef, th)
		if def.BackgroundRef != nil && def.BackgroundRef.Color != nil {
			def.Background = cloneColorPtr(def.BackgroundRef.Color)
		}
	} else if ts.TblBg.Kind != dmlFillInherit && ts.TblBg.Kind != dmlFillNone {
		p := dmlFillToScenePaint(ts.TblBg, unitRect, th, nil, nil)
		if p.Kind != ScenePaintNone {
			def.BackgroundPaint = &p
			if p.Kind == ScenePaintSolid {
				def.Background = cloneColorPtr(&p.Color)
			} else if p.Extra != nil && len(p.Extra.Stops) > 0 {
				def.Background = cloneColorPtr(&p.Extra.Stops[0].Color)
			} else if p.Kind == ScenePaintPattern {
				def.Background = cloneColorPtr(&p.Color)
			}
		}
	}
	return def
}

// tableStylePartDefFromInternal 将内部*pptTablePartStyle转换为公开*SlideTableStylePartDef结构
// 入参: ps 内部表格分区样式指针, th 文档主题数据
// 返回: *SlideTableStylePartDef 公开表格分区样式指针
func tableStylePartDefFromInternal(ps *pptTablePartStyle, th *themeData) *SlideTableStylePartDef {
	if ps == nil {
		return nil
	}
	if th == nil {
		th = builtinDefaultTheme
	}
	unitRect := gfxgo.RectXYWH(0, 0, 100, 100)
	out := &SlideTableStylePartDef{
		Left:         tableStyleBorderDefFromStroke(ps.Left, ps.BorderRefs[3], th),
		Right:        tableStyleBorderDefFromStroke(ps.Right, ps.BorderRefs[1], th),
		Top:          tableStyleBorderDefFromStroke(ps.Top, ps.BorderRefs[0], th),
		Bottom:       tableStyleBorderDefFromStroke(ps.Bottom, ps.BorderRefs[2], th),
		InsideH:      tableStyleBorderDefFromStroke(ps.InsideH, ps.BorderRefs[4], th),
		InsideV:      tableStyleBorderDefFromStroke(ps.InsideV, ps.BorderRefs[5], th),
		DiagTLBR:     tableStyleBorderDefFromStroke(ps.DiagTLBR, ps.BorderRefs[6], th),
		DiagBLTR:     tableStyleBorderDefFromStroke(ps.DiagBLTR, ps.BorderRefs[7], th),
		Cell3D:       cloneTableCell3D(ps.Cell3D),
		FontRef:      ps.FontRef,
		FontLatin:    ps.FontLatin,
		FontEastAsia: ps.FontEastAsia,
		FontCS:       ps.FontCS,
	}
	if ps.Fill.Kind == dmlFillNone || (ps.FillRef.Has && ps.FillRef.Index == 0) {
		out.NoFill = true
	} else if ps.FillRef.Has {
		out.FillRef = tableStyleRefDefFromInternal(ps.FillRef, th)
		if out.FillRef != nil && out.FillRef.Color != nil {
			out.Fill = cloneColorPtr(out.FillRef.Color)
		}
	} else if ps.Fill.Kind != dmlFillInherit {
		p := dmlFillToScenePaint(ps.Fill, unitRect, th, nil, nil)
		if p.Kind != ScenePaintNone {
			out.FillPaint = &p
			if p.Kind == ScenePaintSolid {
				out.Fill = cloneColorPtr(&p.Color)
			} else if p.Extra != nil && len(p.Extra.Stops) > 0 {
				out.Fill = cloneColorPtr(&p.Extra.Stops[0].Color)
			} else if p.Kind == ScenePaintPattern {
				out.Fill = cloneColorPtr(&p.Color)
			}
		}
	}
	if ps.HasTextColor {
		if c, ok := th.resolveColor(ps.TextColor, nil, nil); ok {
			out.TextColor = cloneColorPtr(&c)
		}
	} else if ps.HasFontRefColor {
		if c, ok := th.resolveColor(ps.FontRefColor, nil, nil); ok {
			out.TextColor = cloneColorPtr(&c)
		}
	}
	if ps.HasBold {
		b := ps.Bold
		out.Bold = &b
	}
	if ps.HasItalic {
		it := ps.Italic
		out.Italic = &it
	}
	return out
}

// tableStyleBorderDefFromStroke 将内部表格边框描边或lnRef转换为公开*SlideTableStyleBorderDef
// 入参: st 直接描边样式, ref 主题线条引用, th 文档主题数据
// 返回: *SlideTableStyleBorderDef 公开边框样式指针，未定义返回nil
func tableStyleBorderDefFromStroke(st dmlStroke, ref pptTableStyleRef, th *themeData) *SlideTableStyleBorderDef {
	if th == nil {
		th = builtinDefaultTheme
	}
	unitRect := gfxgo.RectXYWH(0, 0, 100, 100)
	if ref.Has {
		if ref.Index == 0 {
			return &SlideTableStyleBorderDef{NoLine: true, LineRef: tableStyleRefDefFromInternal(ref, th)}
		}
		w := 0.5
		if ref.Index == 2 {
			w = 1.0
		} else if ref.Index >= 3 {
			w = 1.5
		}
		lref := tableStyleRefDefFromInternal(ref, th)
		b := &SlideTableStyleBorderDef{Width: w, LineRef: lref}
		if lref != nil && lref.Color != nil {
			b.Color = cloneColorPtr(lref.Color)
		}
		return b
	}
	if !st.HasLine {
		return nil
	}
	if st.NoFill {
		return &SlideTableStyleBorderDef{NoLine: true}
	}
	b := &SlideTableStyleBorderDef{
		Width:    st.Width,
		Dash:     st.PrstDash,
		Compound: st.Compound,
	}
	if len(st.CustomDash) > 0 {
		b.CustomDash = append([]float64(nil), st.CustomDash...)
	}
	switch st.Cap {
	case gfxgo.CapRound:
		b.Cap = "rnd"
	case gfxgo.CapSquare:
		b.Cap = "sq"
	}
	switch st.Join {
	case gfxgo.JoinRound:
		b.Join = "round"
	case gfxgo.JoinBevel:
		b.Join = "bevel"
	}
	if st.Fill.Kind != dmlFillInherit && st.Fill.Kind != dmlFillNone {
		p := dmlFillToScenePaint(st.Fill, unitRect, th, nil, nil)
		if p.Kind != ScenePaintNone {
			b.Paint = &p
			if p.Kind == ScenePaintSolid {
				b.Color = cloneColorPtr(&p.Color)
			} else if p.Extra != nil && len(p.Extra.Stops) > 0 {
				b.Color = cloneColorPtr(&p.Extra.Stops[0].Color)
			} else if p.Kind == ScenePaintPattern {
				b.Color = cloneColorPtr(&p.Color)
			}
		}
	}
	return b
}

// appendTableStyleRefXML 序列化表格样式中的<a:fillRef>或<a:lnRef>主题格式方案引用元素
// 入参: dst 目标字节缓冲, tag 标签名（fillRef或lnRef）, ref 主题引用定义
// 返回: []byte 追加后的字节缓冲
func appendTableStyleRefXML(dst []byte, tag string, ref *SlideTableStyleRefDef) []byte {
	if ref == nil {
		return dst
	}
	dst = append(dst, `<a:`...)
	dst = append(dst, tag...)
	dst = append(dst, ` idx="`...)
	dst = strconv.AppendInt(dst, int64(ref.Index), 10)
	dst = append(dst, `">`...)
	if ref.SchemeColor != "" {
		dst = append(dst, `<a:schemeClr val="`...)
		dst = appendXMLEscaped(dst, ref.SchemeColor)
		dst = append(dst, `"/>`...)
	} else if ref.Color != nil {
		dst = appendTableStyleColorXML(dst, *ref.Color)
	}
	dst = append(dst, `</a:`...)
	dst = append(dst, tag...)
	return append(dst, '>')
}

// appendTableStylePaintXML 将纯色、线性渐变、径向/路径渐变与预置图案ScenePaint序列化为DrawingML填充XML
// 入参: dst 目标字节缓冲, p 场景画刷
// 返回: []byte 追加后的字节缓冲
func appendTableStylePaintXML(dst []byte, p ScenePaint) []byte {
	switch p.Kind {
	case ScenePaintSolid:
		dst = append(dst, `<a:solidFill>`...)
		dst = appendTableStyleColorXML(dst, p.Color)
		return append(dst, `</a:solidFill>`...)
	case ScenePaintLinear:
		if p.Extra == nil || len(p.Extra.Stops) == 0 {
			return dst
		}
		pe := p.Extra
		dst = append(dst, `<a:gradFill><a:gsLst>`...)
		for _, st := range pe.Stops {
			pos := int64(math.Round(clamp01(st.Offset) * 100000.0))
			dst = append(dst, `<a:gs pos="`...)
			dst = strconv.AppendInt(dst, pos, 10)
			dst = append(dst, `">`...)
			dst = appendTableStyleColorXML(dst, st.Color)
			dst = append(dst, `</a:gs>`...)
		}
		ang := math.Atan2(pe.End.Y-pe.Start.Y, pe.End.X-pe.Start.X) * 180.0 / math.Pi
		if ang < 0 {
			ang += 360.0
		}
		dst = append(dst, `</a:gsLst><a:lin ang="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(ang*60000.0)), 10)
		return append(dst, `" scaled="1"/></a:gradFill>`...)
	case ScenePaintRadial, ScenePaintPathGradient:
		if p.Extra == nil || len(p.Extra.Stops) == 0 {
			return dst
		}
		pe := p.Extra
		dst = append(dst, `<a:gradFill><a:gsLst>`...)
		for _, st := range pe.Stops {
			pos := int64(math.Round(clamp01(st.Offset) * 100000.0))
			dst = append(dst, `<a:gs pos="`...)
			dst = strconv.AppendInt(dst, pos, 10)
			dst = append(dst, `">`...)
			dst = appendTableStyleColorXML(dst, st.Color)
			dst = append(dst, `</a:gs>`...)
		}
		pt := pe.PathType
		if pt == "" {
			if p.Kind == ScenePaintRadial {
				pt = "circle"
			} else {
				pt = "rect"
			}
		}
		dst = append(dst, `</a:gsLst><a:path path="`...)
		dst = appendXMLEscaped(dst, pt)
		dst = append(dst, `"><a:fillToRect l="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(clamp01(pe.FillToRect[0])*100000.0)), 10)
		dst = append(dst, `" t="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(clamp01(pe.FillToRect[1])*100000.0)), 10)
		dst = append(dst, `" r="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(clamp01(pe.FillToRect[2])*100000.0)), 10)
		dst = append(dst, `" b="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(clamp01(pe.FillToRect[3])*100000.0)), 10)
		return append(dst, `"/></a:path></a:gradFill>`...)
	case ScenePaintPattern:
		prst := ""
		var bg gfxgo.Color
		if p.Extra != nil {
			prst = p.Extra.Pattern
			bg = p.Extra.BackgroundColor
		}
		if prst == "" {
			prst = "pct20"
		}
		dst = append(dst, `<a:pattFill prst="`...)
		dst = appendXMLEscaped(dst, prst)
		dst = append(dst, `"><a:fgClr>`...)
		dst = appendTableStyleColorXML(dst, p.Color)
		dst = append(dst, `</a:fgClr><a:bgClr>`...)
		dst = appendTableStyleColorXML(dst, bg)
		return append(dst, `</a:bgClr></a:pattFill>`...)
	}
	return dst
}

// appendTableStyleColorXML 序列化单个DrawingML <a:srgbClr>颜色元素（含可选alpha修饰）
// 入参: dst 目标字节缓冲, c 颜色值
// 返回: []byte 追加后的字节缓冲
func appendTableStyleColorXML(dst []byte, c gfxgo.Color) []byte {
	dst = append(dst, `<a:srgbClr val="`...)
	dst = append(dst, formatHexRGB(c)...)
	a := clamp01(float64(c.A))
	if a < 1-1e-4 {
		dst = append(dst, `"><a:alpha val="`...)
		dst = strconv.AppendInt(dst, int64(math.Round(a*100000.0)), 10)
		dst = append(dst, `"/></a:srgbClr>`...)
		return dst
	}
	return append(dst, `"/>`...)
}

// appendTableStyleBorderXML 序列化表格分区中的单条边框元素（支持lnRef、渐变/图案画刷、prstDash/custDash与cmpd复合线型）
// 入参: dst 目标字节缓冲, tag 边框方向标签名, b 边框样式指针
// 返回: []byte 追加后的字节缓冲
func appendTableStyleBorderXML(dst []byte, tag string, b *SlideTableStyleBorderDef) []byte {
	if b == nil {
		return dst
	}
	dst = append(dst, `<a:`...)
	dst = append(dst, tag...)
	dst = append(dst, `>`...)
	if b.LineRef != nil {
		dst = appendTableStyleRefXML(dst, "lnRef", b.LineRef)
	} else if b.NoLine {
		dst = append(dst, `<a:ln><a:noFill/></a:ln>`...)
	} else {
		dst = append(dst, `<a:ln`...)
		if b.Width > 0 {
			dst = append(dst, ` w="`...)
			dst = strconv.AppendInt(dst, ptToEMU(b.Width), 10)
			dst = append(dst, '"')
		}
		if b.Cap != "" {
			dst = append(dst, ` cap="`...)
			dst = appendXMLEscaped(dst, b.Cap)
			dst = append(dst, '"')
		}
		if b.Compound != "" {
			dst = append(dst, ` cmpd="`...)
			dst = appendXMLEscaped(dst, b.Compound)
			dst = append(dst, '"')
		}
		dst = append(dst, `>`...)
		if b.Paint != nil && b.Paint.Kind != ScenePaintNone {
			dst = appendTableStylePaintXML(dst, *b.Paint)
		} else if b.Color != nil {
			dst = append(dst, `<a:solidFill>`...)
			dst = appendTableStyleColorXML(dst, *b.Color)
			dst = append(dst, `</a:solidFill>`...)
		}
		if len(b.CustomDash) >= 2 {
			dst = append(dst, `<a:custDash>`...)
			for i := 0; i+1 < len(b.CustomDash); i += 2 {
				dst = append(dst, `<a:ds d="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(math.Max(b.CustomDash[i], 0.1)*100000.0)), 10)
				dst = append(dst, `" sp="`...)
				dst = strconv.AppendInt(dst, int64(math.Round(math.Max(b.CustomDash[i+1], 0.1)*100000.0)), 10)
				dst = append(dst, `"/>`...)
			}
			dst = append(dst, `</a:custDash>`...)
		} else if b.Dash != "" {
			dst = append(dst, `<a:prstDash val="`...)
			dst = appendXMLEscaped(dst, b.Dash)
			dst = append(dst, `"/>`...)
		}
		switch b.Join {
		case "round":
			dst = append(dst, `<a:round/>`...)
		case "bevel":
			dst = append(dst, `<a:bevel/>`...)
		}
		dst = append(dst, `</a:ln>`...)
	}
	dst = append(dst, `</a:`...)
	dst = append(dst, tag...)
	dst = append(dst, `>`...)
	return dst
}

// appendTableStylePartXML 序列化单个表格条件分区元素及其tcTxStyle与tcStyle定义
// 入参: dst 目标字节缓冲, tag 分区标签名, part 分区样式指针
// 返回: []byte 追加后的字节缓冲
func appendTableStylePartXML(dst []byte, tag string, part *SlideTableStylePartDef) []byte {
	if part == nil {
		return dst
	}
	hasTx := part.TextColor != nil || part.Bold != nil || part.Italic != nil || part.FontRef != "" || part.FontLatin != "" || part.FontEastAsia != "" || part.FontCS != ""
	hasBdr := part.Left != nil || part.Right != nil || part.Top != nil || part.Bottom != nil || part.InsideH != nil || part.InsideV != nil || part.DiagTLBR != nil || part.DiagBLTR != nil
	hasFill := part.NoFill || part.Fill != nil || (part.FillPaint != nil && part.FillPaint.Kind != ScenePaintNone) || part.FillRef != nil
	has3D := part.Cell3D != nil
	if !hasTx && !hasBdr && !hasFill && !has3D {
		return dst
	}
	dst = append(dst, `<a:`...)
	dst = append(dst, tag...)
	dst = append(dst, `>`...)
	if hasTx {
		dst = append(dst, `<a:tcTxStyle`...)
		if part.Bold != nil {
			if *part.Bold {
				dst = append(dst, ` b="on"`...)
			} else {
				dst = append(dst, ` b="off"`...)
			}
		}
		if part.Italic != nil {
			if *part.Italic {
				dst = append(dst, ` i="on"`...)
			} else {
				dst = append(dst, ` i="off"`...)
			}
		}
		dst = append(dst, `>`...)
		if part.FontLatin != "" || part.FontEastAsia != "" || part.FontCS != "" {
			dst = append(dst, `<a:font><a:latin typeface="`...)
			dst = appendXMLEscaped(dst, part.FontLatin)
			dst = append(dst, `"/><a:ea typeface="`...)
			dst = appendXMLEscaped(dst, part.FontEastAsia)
			dst = append(dst, `"/><a:cs typeface="`...)
			dst = appendXMLEscaped(dst, part.FontCS)
			dst = append(dst, `"/></a:font>`...)
		} else if part.FontRef != "" {
			dst = append(dst, `<a:fontRef idx="`...)
			dst = appendXMLEscaped(dst, part.FontRef)
			dst = append(dst, `"/>`...)
		}
		if part.TextColor != nil {
			dst = appendTableStyleColorXML(dst, *part.TextColor)
		}
		dst = append(dst, `</a:tcTxStyle>`...)
	}
	if hasBdr || hasFill || has3D {
		dst = append(dst, `<a:tcStyle>`...)
		if hasBdr {
			dst = append(dst, `<a:tcBdr>`...)
			dst = appendTableStyleBorderXML(dst, "left", part.Left)
			dst = appendTableStyleBorderXML(dst, "right", part.Right)
			dst = appendTableStyleBorderXML(dst, "top", part.Top)
			dst = appendTableStyleBorderXML(dst, "bottom", part.Bottom)
			dst = appendTableStyleBorderXML(dst, "insideH", part.InsideH)
			dst = appendTableStyleBorderXML(dst, "insideV", part.InsideV)
			dst = appendTableStyleBorderXML(dst, "tl2br", part.DiagTLBR)
			dst = appendTableStyleBorderXML(dst, "bl2tr", part.DiagBLTR)
			dst = append(dst, `</a:tcBdr>`...)
		}
		if hasFill {
			if part.FillRef != nil && !part.NoFill {
				dst = appendTableStyleRefXML(dst, "fillRef", part.FillRef)
			} else {
				dst = append(dst, `<a:fill>`...)
				if part.NoFill {
					dst = append(dst, `<a:noFill/>`...)
				} else if part.FillPaint != nil && part.FillPaint.Kind != ScenePaintNone {
					dst = appendTableStylePaintXML(dst, *part.FillPaint)
				} else if part.Fill != nil {
					dst = append(dst, `<a:solidFill>`...)
					dst = appendTableStyleColorXML(dst, *part.Fill)
					dst = append(dst, `</a:solidFill>`...)
				}
				dst = append(dst, `</a:fill>`...)
			}
		}
		if has3D {
			dst = appendTableCell3DXML(dst, part.Cell3D)
		}
		dst = append(dst, `</a:tcStyle>`...)
	}
	dst = append(dst, `</a:`...)
	dst = append(dst, tag...)
	dst = append(dst, `>`...)
	return dst
}

// normalizeTableStyleGUID 将表格样式GUID规范化为带花括号的大写形式
// 入参: id 原始表格样式GUID字符串
// 返回: string 规范化后的大写GUID，空输入返回空串
func normalizeTableStyleGUID(id string) string {
	s := strings.ToUpper(strings.TrimSpace(id))
	if s == "" {
		return ""
	}
	if s[0] != '{' {
		s = "{" + s
	}
	if s[len(s)-1] != '}' {
		s = s + "}"
	}
	return s
}

// parsePPTTableStylesChecked 解析ppt/tableStyles.xml并向上传播MCE预处理错误
// 入参: data tableStyles.xml原始字节, opts 可选MCE配置项
// 返回: map[string]*pptTableStyle 按规范化GUID索引的表格样式表, error MCE校验错误
func parsePPTTableStylesChecked(data []byte, opts ...mceOption) (map[string]*pptTableStyle, error) {
	out := make(map[string]*pptTableStyle)
	if len(data) == 0 {
		return out, nil
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return nil, err
	}
	sc := acquireXMLScanner(processed)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("tblStyle") {
			ts := scanPPTTableStyle(sc)
			if ts != nil && ts.ID != "" {
				out[ts.ID] = ts
			}
		}
	}
	return out, nil
}

// parsePPTTableStyles 解析ppt/tableStyles.xml为按规范化GUID索引的表格样式映射表
// 入参: data tableStyles.xml原始字节
// 返回: map[string]*pptTableStyle 按规范化GUID索引的表格样式表
func parsePPTTableStyles(data []byte) map[string]*pptTableStyle {
	out, err := parsePPTTableStylesChecked(data)
	if err != nil {
		return make(map[string]*pptTableStyle)
	}
	return out
}

// scanPPTTableStyle 从<a:tblStyle>开始事件扫描单个完整PowerPoint表格样式定义
// 入参: sc 处于tblStyle起始标签的XML扫描器
// 返回: *pptTableStyle 解析得到的PowerPoint表格样式
func scanPPTTableStyle(sc *xmlScanner) *pptTableStyle {
	ts := &pptTableStyle{
		ID:   normalizeTableStyleGUID(sc.attrValue("styleId")),
		Name: sc.attrValue("styleName"),
	}
	if sc.kind != xmlStart {
		return ts
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tblBg":
					ts.TblBg, ts.TblBgRef = scanPPTTableBg(sc)
					continue
				case "wholeTbl":
					ts.WholeTbl = scanPPTTablePartStyle(sc)
					continue
				case "band1H":
					ts.Band1H = scanPPTTablePartStyle(sc)
					continue
				case "band2H":
					ts.Band2H = scanPPTTablePartStyle(sc)
					continue
				case "band1V":
					ts.Band1V = scanPPTTablePartStyle(sc)
					continue
				case "band2V":
					ts.Band2V = scanPPTTablePartStyle(sc)
					continue
				case "firstRow":
					ts.FirstRow = scanPPTTablePartStyle(sc)
					continue
				case "lastRow":
					ts.LastRow = scanPPTTablePartStyle(sc)
					continue
				case "firstCol":
					ts.FirstCol = scanPPTTablePartStyle(sc)
					continue
				case "lastCol":
					ts.LastCol = scanPPTTablePartStyle(sc)
					continue
				case "nwCell":
					ts.NWCell = scanPPTTablePartStyle(sc)
					continue
				case "neCell":
					ts.NECell = scanPPTTablePartStyle(sc)
					continue
				case "swCell":
					ts.SWCell = scanPPTTablePartStyle(sc)
					continue
				case "seCell":
					ts.SECell = scanPPTTablePartStyle(sc)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ts
}

// scanPPTTableBg 扫描<a:tblBg>表格整体背景填充或主题fillRef引用
// 入参: sc 处于tblBg起始标签的XML扫描器
// 返回: dmlFill 直接填充样式, pptTableStyleRef 主题填充引用
func scanPPTTableBg(sc *xmlScanner) (dmlFill, pptTableStyleRef) {
	var fill dmlFill
	var ref pptTableStyleRef
	if sc.kind != xmlStart {
		return fill, ref
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("fillRef") {
					ref = scanPPTTableFillRef(sc)
					fill = dmlFill{}
					continue
				}
				if isDMLFillTag(sc.local) {
					fill = scanDMLFill(sc)
					ref = pptTableStyleRef{}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return fill, ref
}

// scanPPTTablePartStyle 扫描单个表格分区的<a:tcTxStyle>与<a:tcStyle>样式定义
// 入参: sc 处于表格分区起始标签的XML扫描器
// 返回: *pptTablePartStyle 表格分区样式定义
func scanPPTTablePartStyle(sc *xmlScanner) *pptTablePartStyle {
	ps := &pptTablePartStyle{}
	if sc.kind != xmlStart {
		return ps
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tcTxStyle":
					scanPPTTableCellTextStyle(sc, ps)
					continue
				case "tcStyle":
					scanPPTTableCellStyle(sc, ps)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ps
}

// scanPPTTableCellTextStyle 扫描<a:tcTxStyle>内的粗斜体、字体引用与文字颜色
// 入参: sc 处于tcTxStyle事件的XML扫描器, ps 目标表格分区样式
func scanPPTTableCellTextStyle(sc *xmlScanner, ps *pptTablePartStyle) {
	if b, ok := sc.attrString("b"); ok {
		if b == "on" || b == "1" || strings.EqualFold(b, "true") {
			ps.HasBold = true
			ps.Bold = true
		} else if b == "off" || b == "0" || strings.EqualFold(b, "false") {
			ps.HasBold = true
			ps.Bold = false
		}
	}
	if it, ok := sc.attrString("i"); ok {
		if it == "on" || it == "1" || strings.EqualFold(it, "true") {
			ps.HasItalic = true
			ps.Italic = true
		} else if it == "off" || it == "0" || strings.EqualFold(it, "false") {
			ps.HasItalic = true
			ps.Italic = false
		}
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("fontRef") {
					ps.FontRef = sc.attrValue("idx")
					if sc.kind == xmlStart {
						c := scanChildDMLColor(sc)
						if c.Kind != dmlColorNone {
							ps.HasFontRefColor = true
							ps.FontRefColor = c
							if !ps.HasTextColor {
								ps.HasTextColor = true
								ps.TextColor = c
							}
						}
						continue
					}
				} else if sc.isLocal("font") && sc.kind == xmlStart {
					fDepth := 1
					for fDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if fDepth == 1 {
								switch string(sc.local) {
								case "latin":
									ps.FontLatin = sc.attrValue("typeface")
								case "ea":
									ps.FontEastAsia = sc.attrValue("typeface")
								case "cs":
									ps.FontCS = sc.attrValue("typeface")
								}
							}
							if sc.kind == xmlStart {
								fDepth++
							}
						case xmlEnd:
							fDepth--
						}
					}
					continue
				} else if isDMLColorTag(sc.local) {
					c := scanDMLColorElement(sc)
					if c.Kind != dmlColorNone {
						ps.HasTextColor = true
						ps.TextColor = c
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// cloneTableCell3D 深拷贝表格单元格三维倒角配置指针
// 入参: c3 源三维倒角配置指针
// 返回: *SlideTableCell3DDef 拷贝后的指针，源为nil返回nil
func cloneTableCell3D(c3 *SlideTableCell3DDef) *SlideTableCell3DDef {
	if c3 == nil {
		return nil
	}
	cp := *c3
	return &cp
}

// appendTableCell3DXML 序列化DrawingML <a:cell3D>三维倒角与光照配置XML片段
// 入参: dst 目标字节缓冲, c3 单元格三维倒角配置指针
// 返回: []byte 追加后的字节缓冲
func appendTableCell3DXML(dst []byte, c3 *SlideTableCell3DDef) []byte {
	if c3 == nil {
		return dst
	}
	dst = append(dst, `<a:cell3D`...)
	if c3.Material != "" {
		dst = append(dst, ` prstMaterial="`...)
		dst = appendXMLEscaped(dst, c3.Material)
		dst = append(dst, '"')
	}
	dst = append(dst, `><a:bevel`...)
	if c3.BevelWidth > 0 {
		dst = append(dst, ` w="`...)
		dst = strconv.AppendInt(dst, ptToEMU(c3.BevelWidth), 10)
		dst = append(dst, '"')
	}
	if c3.BevelHeight > 0 {
		dst = append(dst, ` h="`...)
		dst = strconv.AppendInt(dst, ptToEMU(c3.BevelHeight), 10)
		dst = append(dst, '"')
	}
	if c3.BevelPreset != "" {
		dst = append(dst, ` prst="`...)
		dst = appendXMLEscaped(dst, c3.BevelPreset)
		dst = append(dst, '"')
	}
	dst = append(dst, `/>`...)
	if c3.LightRig != "" || c3.LightDirection != "" {
		rig := c3.LightRig
		if rig == "" {
			rig = "threePt"
		}
		dir := c3.LightDirection
		if dir == "" {
			dir = "t"
		}
		dst = append(dst, `<a:lightRig rig="`...)
		dst = appendXMLEscaped(dst, rig)
		dst = append(dst, `" dir="`...)
		dst = appendXMLEscaped(dst, dir)
		dst = append(dst, `"/>`...)
	}
	return append(dst, `</a:cell3D>`...)
}

// scanPPTTableCell3D 扫描<a:cell3D>内的材质、倒角与光照组配置
// 入参: sc 处于cell3D事件的XML扫描器
// 返回: *SlideTableCell3DDef 解析后的三维倒角配置
func scanPPTTableCell3D(sc *xmlScanner) *SlideTableCell3DDef {
	c3 := &SlideTableCell3DDef{
		Material: sc.attrValue("prstMaterial"),
	}
	if sc.kind != xmlStart {
		return c3
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "bevel":
					c3.BevelPreset = sc.attrValue("prst")
					if w, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && w > 0 {
						c3.BevelWidth = emuToPt(w)
					}
					if h, ok := parseFloatBytes(attrOrEmpty(sc, "h")); ok && h > 0 {
						c3.BevelHeight = emuToPt(h)
					}
				case "lightRig":
					c3.LightRig = sc.attrValue("rig")
					c3.LightDirection = sc.attrValue("dir")
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return c3
}

// scanPPTTableCellStyle 扫描<a:tcStyle>内的边框集合、填充定义与三维倒角
// 入参: sc 处于tcStyle起始标签的XML扫描器, ps 目标表格分区样式
func scanPPTTableCellStyle(sc *xmlScanner, ps *pptTablePartStyle) {
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tcBdr":
					scanPPTTableBorders(sc, ps)
					continue
				case "fill":
					ps.Fill = scanPPTTableFillContainer(sc)
					ps.FillRef = pptTableStyleRef{}
					continue
				case "fillRef":
					ps.FillRef = scanPPTTableFillRef(sc)
					ps.Fill = dmlFill{}
					continue
				case "cell3D":
					ps.Cell3D = scanPPTTableCell3D(sc)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// scanPPTTableBorders 扫描<a:tcBdr>内的四边、内外网格与对角斜线边框描边样式
// 入参: sc 处于tcBdr起始标签的XML扫描器, ps 目标表格分区样式
func scanPPTTableBorders(sc *xmlScanner, ps *pptTablePartStyle) {
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "left":
					ps.Left, ps.BorderRefs[3] = scanPPTTableBorderEdge(sc)
					continue
				case "right":
					ps.Right, ps.BorderRefs[1] = scanPPTTableBorderEdge(sc)
					continue
				case "top":
					ps.Top, ps.BorderRefs[0] = scanPPTTableBorderEdge(sc)
					continue
				case "bottom":
					ps.Bottom, ps.BorderRefs[2] = scanPPTTableBorderEdge(sc)
					continue
				case "insideH":
					ps.InsideH, ps.BorderRefs[4] = scanPPTTableBorderEdge(sc)
					continue
				case "insideV":
					ps.InsideV, ps.BorderRefs[5] = scanPPTTableBorderEdge(sc)
					continue
				case "tl2br":
					ps.DiagTLBR, ps.BorderRefs[6] = scanPPTTableBorderEdge(sc)
					continue
				case "bl2tr":
					ps.DiagBLTR, ps.BorderRefs[7] = scanPPTTableBorderEdge(sc)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// scanPPTTableBorderEdge 扫描单条表格边框容器内的<a:ln>或<a:lnRef>定义
// 入参: sc 处于边框边容器起始标签的XML扫描器
// 返回: dmlStroke 直接描边样式, pptTableStyleRef 主题线条引用
func scanPPTTableBorderEdge(sc *xmlScanner) (dmlStroke, pptTableStyleRef) {
	var st dmlStroke
	var ref pptTableStyleRef
	if sc.kind != xmlStart {
		return st, ref
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("ln") {
					st = scanDMLStroke(sc)
					ref = pptTableStyleRef{}
					continue
				}
				if sc.isLocal("lnRef") {
					ref = scanPPTTableLineRef(sc)
					st = dmlStroke{}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return st, ref
}

// scanPPTTableFillContainer 扫描<a:fill>容器内的DrawingML填充元素
// 入参: sc 处于fill容器起始标签的XML扫描器
// 返回: dmlFill 单元格填充样式
func scanPPTTableFillContainer(sc *xmlScanner) dmlFill {
	var fill dmlFill
	if sc.kind != xmlStart {
		return fill
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && isDMLFillTag(sc.local) {
				fill = scanDMLFill(sc)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return fill
}

// scanPPTTableFillRef 扫描<a:fillRef>主题格式方案填充索引与phClr基准色
// 入参: sc 处于fillRef事件的XML扫描器
// 返回: pptTableStyleRef 主题填充引用定义
func scanPPTTableFillRef(sc *xmlScanner) pptTableStyleRef {
	idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
	var c dmlColorSpec
	if sc.kind == xmlStart {
		c = scanChildDMLColor(sc)
	}
	return pptTableStyleRef{Has: true, Index: int(idx), Color: c}
}

// scanPPTTableLineRef 扫描<a:lnRef>主题格式方案描边索引与phClr基准色
// 入参: sc 处于lnRef事件的XML扫描器
// 返回: pptTableStyleRef 主题描边引用定义
func scanPPTTableLineRef(sc *xmlScanner) pptTableStyleRef {
	idx, _ := parseIntBytes(attrOrEmpty(sc, "idx"))
	var c dmlColorSpec
	if sc.kind == xmlStart {
		c = scanChildDMLColor(sc)
	}
	return pptTableStyleRef{Has: true, Index: int(idx), Color: c}
}

// lookupPPTTableStyle 优先在文档自定义tableStyles中查找，未命中时按单个GUID惰性构建并缓存对应Office内置预设
// 入参: styleID 表格样式GUID, custom 文档自定义表格样式映射表
// 返回: *pptTableStyle 匹配的表格样式，未命中时返回nil
func lookupPPTTableStyle(styleID string, custom map[string]*pptTableStyle) *pptTableStyle {
	key := normalizeTableStyleGUID(styleID)
	if key == "" {
		return nil
	}
	if ts := custom[key]; ts != nil {
		return ts
	}
	pptBuiltinTableStyleMu.RLock()
	ts, ok := pptBuiltinTableStyleCache[key]
	pptBuiltinTableStyleMu.RUnlock()
	if ok {
		return ts
	}
	spec, exists := pptBuiltinTableStyleSpecs[key]
	if !exists {
		return nil
	}
	built := buildPPTBuiltinTableStyle(spec)
	pptBuiltinTableStyleMu.Lock()
	if existing, found := pptBuiltinTableStyleCache[key]; found {
		pptBuiltinTableStyleMu.Unlock()
		return existing
	}
	pptBuiltinTableStyleCache[key] = built
	pptBuiltinTableStyleMu.Unlock()
	return built
}

// resolvePPTTableFill 结合主题fmtScheme与phClr基准色求值表格直接填充或fillRef引用
// 入参: fill 直接填充样式, ref 主题填充引用, bounds 局部包围盒, theme 文档主题数据, clrMap 颜色槽位映射表
// 返回: ScenePaint 求值后的画刷, bool 是否有有效填充, bool 是否显式清除填充
func resolvePPTTableFill(fill dmlFill, ref pptTableStyleRef, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string) (ScenePaint, bool, bool) {
	return resolvePPTTableFillWithBlip(fill, ref, bounds, theme, clrMap, nil)
}

// resolvePPTTableFillWithBlip 结合主题fmtScheme、phClr基准色与OPC图片解析回调求值表格填充（完整支持blipFill图片纹理）
// 入参: fill 直接填充样式, ref 主题填充引用, bounds 局部包围盒, theme 文档主题数据, clrMap 颜色槽位映射表, resolveBlip OPC图片关系ID解析回调
// 返回: ScenePaint 求值后的画刷, bool 是否有有效填充, bool 是否显式清除填充
func resolvePPTTableFillWithBlip(fill dmlFill, ref pptTableStyleRef, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string, resolveBlip func(rid string) ([]byte, string, bool)) (ScenePaint, bool, bool) {
	buildBlipPaint := func(f dmlFill, phColor *gfxgo.Color) (ScenePaint, bool) {
		if resolveBlip == nil {
			return ScenePaint{}, false
		}
		var data []byte
		var format string
		ok := false
		if f.BlipSVGRID != "" {
			data, format, ok = resolveBlip(f.BlipSVGRID)
		}
		if !ok && f.BlipRID != "" {
			data, format, ok = resolveBlip(f.BlipRID)
		}
		if !ok || len(data) == 0 {
			return ScenePaint{}, false
		}
		p := ImageScenePaint(data, format, bounds)
		pe := p.ensureExtra()
		pe.Crop = dmlSrcRectToCrop(f.SrcRect)
		pe.Tile = f.Tile
		pe.TileScaleX = f.TileSpec.SX
		pe.TileScaleY = f.TileSpec.SY
		pe.TileOffsetX = f.TileSpec.TX
		pe.TileOffsetY = f.TileSpec.TY
		pe.TileFlip = f.TileSpec.Flip
		pe.TileAlign = f.TileSpec.Align
		pe.ImageEffects = dmlBlipEffectsToSceneImageEffects(f, theme, clrMap, phColor)
		if f.HasRotateWithShape {
			rw := f.RotateWithShape
			pe.RotateWithShape = &rw
		}
		return p, true
	}
	if ref.Has {
		if ref.Index == 0 {
			return ScenePaint{}, false, true
		}
		var phColor *gfxgo.Color
		if ref.Color.Kind != dmlColorNone {
			if c, ok := theme.resolveColor(ref.Color, clrMap, nil); ok {
				phColor = &c
			}
		}
		if tmpl, ok := theme.lookupFmtFill(ref.Index); ok {
			if tmpl.Kind == dmlFillNone {
				return ScenePaint{}, false, true
			}
			if tmpl.Kind == dmlFillBlip {
				if p, bok := buildBlipPaint(tmpl, phColor); bok {
					return p, true, false
				}
			}
			p := dmlFillToScenePaint(tmpl, bounds, theme, clrMap, phColor)
			if p.Kind != ScenePaintNone {
				return p, true, false
			}
		}
		if phColor != nil {
			return SolidScenePaint(*phColor), true, false
		}
		return ScenePaint{}, false, false
	}
	if fill.Kind == dmlFillNone {
		return ScenePaint{}, false, true
	}
	if fill.Kind == dmlFillBlip {
		if p, bok := buildBlipPaint(fill, nil); bok {
			return p, true, false
		}
		return ScenePaint{}, false, false
	}
	if fill.Kind != dmlFillInherit {
		p := dmlFillToScenePaint(fill, bounds, theme, clrMap, nil)
		if p.Kind != ScenePaintNone {
			return p, true, false
		}
	}
	return ScenePaint{}, false, false
}

// resolvePPTTableStroke 结合主题fmtScheme与phClr基准色求值表格直接描边或lnRef引用
// 入参: st 直接描边样式, ref 主题描边引用, bounds 局部包围盒, theme 文档主题数据, clrMap 颜色槽位映射表
// 返回: *SceneStroke 求值后的描边, bool 是否有有效描边, bool 是否显式清除描边
func resolvePPTTableStroke(st dmlStroke, ref pptTableStyleRef, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string) (*SceneStroke, bool, bool) {
	if ref.Has {
		if ref.Index == 0 {
			return nil, false, true
		}
		var phColor *gfxgo.Color
		if ref.Color.Kind != dmlColorNone {
			if c, ok := theme.resolveColor(ref.Color, clrMap, nil); ok {
				phColor = &c
			}
		}
		if tmpl, ok := theme.lookupFmtLine(ref.Index); ok {
			if tmpl.NoFill {
				return nil, false, true
			}
			if ss := dmlStrokeToSceneStroke(tmpl, bounds, theme, clrMap, phColor); ss != nil {
				return ss, true, false
			}
		}
		if phColor != nil {
			w := 0.5
			if ref.Index == 2 {
				w = 1.0
			} else if ref.Index >= 3 {
				w = 1.5
			}
			return &SceneStroke{
				Paint:      SolidScenePaint(*phColor),
				Width:      w,
				Cap:        gfxgo.CapButt,
				Join:       gfxgo.JoinMiter,
				MiterLimit: 8.0,
			}, true, false
		}
		return nil, false, false
	}
	if !st.HasLine {
		return nil, false, false
	}
	if st.NoFill {
		return nil, false, true
	}
	if ss := dmlStrokeToSceneStroke(st, bounds, theme, clrMap, nil); ss != nil {
		return ss, true, false
	}
	return nil, false, false
}

// resolvePPTTableCellStyleBand 按ECMA-376分区优先级与条纹步长计算PowerPoint表格指定单元格的最终样式
// 入参: style 表格样式定义, row 单元格0基行索引, col 单元格0基列索引, numRows 表格总行数, numCols 表格总列数, firstRow 是否启用标题行, lastRow 是否启用汇总行, firstCol 是否启用首列强调, lastCol 是否启用末列强调, bandRow 是否启用镶边行, bandCol 是否启用镶边列, rowBandSize 行条纹步长, colBandSize 列条纹步长, theme 文档主题数据, clrMap 颜色槽位映射表
// 返回: pptTableCellResolvedStyle 合并后的单元格最终视觉样式
func resolvePPTTableCellStyleBand(style *pptTableStyle, row, col, numRows, numCols int, firstRow, lastRow, firstCol, lastCol, bandRow, bandCol bool, rowBandSize, colBandSize int, theme *themeData, clrMap map[string]string) pptTableCellResolvedStyle {
	return resolvePPTTableCellStyleBandWithBlip(style, row, col, numRows, numCols, firstRow, lastRow, firstCol, lastCol, bandRow, bandCol, rowBandSize, colBandSize, theme, clrMap, nil)
}

// resolvePPTTableCellStyleBandWithBlip 按ECMA-376分区优先级、条纹步长与OPC图片解析回调计算PowerPoint表格单元格最终样式
// 入参: style 表格样式定义, row 单元格0基行索引, col 单元格0基列索引, numRows 表格总行数, numCols 表格总列数, firstRow 是否启用标题行, lastRow 是否启用汇总行, firstCol 是否启用首列强调, lastCol 是否启用末列强调, bandRow 是否启用镶边行, bandCol 是否启用镶边列, rowBandSize 行条纹步长, colBandSize 列条纹步长, theme 文档主题数据, clrMap 颜色槽位映射表, resolveBlip OPC图片关系ID解析回调
// 返回: pptTableCellResolvedStyle 合并后的单元格最终视觉样式
func resolvePPTTableCellStyleBandWithBlip(style *pptTableStyle, row, col, numRows, numCols int, firstRow, lastRow, firstCol, lastCol, bandRow, bandCol bool, rowBandSize, colBandSize int, theme *themeData, clrMap map[string]string, resolveBlip func(rid string) ([]byte, string, bool)) pptTableCellResolvedStyle {
	var out pptTableCellResolvedStyle
	if style == nil {
		return out
	}
	if rowBandSize <= 0 {
		rowBandSize = 1
	}
	if colBandSize <= 0 {
		colBandSize = 1
	}
	unitRect := gfxgo.RectXYWH(0, 0, 100, 100)
	if p, ok, _ := resolvePPTTableFillWithBlip(style.TblBg, style.TblBgRef, unitRect, theme, clrMap, resolveBlip); ok {
		out.HasFill = true
		out.Fill = p
	}
	applyPPTTablePartToCell(&out, style.WholeTbl, 1, row == 0, col == numCols-1, row == numRows-1, col == 0, theme, clrMap, resolveBlip)
	if bandCol && !(firstRow && row == 0) && !(lastRow && row == numRows-1) {
		dataC0 := 0
		if firstCol {
			dataC0 = 1
		}
		dataC1 := numCols - 1
		if lastCol {
			dataC1 = numCols - 2
		}
		if col >= dataC0 && col <= dataC1 {
			bandIdx := (col - dataC0) / colBandSize
			bandC0 := dataC0 + bandIdx*colBandSize
			bandC1 := bandC0 + colBandSize - 1
			if bandC1 > dataC1 {
				bandC1 = dataC1
			}
			part := style.Band1V
			if bandIdx%2 == 1 {
				part = style.Band2V
			}
			dataR0 := 0
			if firstRow {
				dataR0 = 1
			}
			dataR1 := numRows - 1
			if lastRow {
				dataR1 = numRows - 2
			}
			applyPPTTablePartToCell(&out, part, 2, row == dataR0, col == bandC1, row == dataR1, col == bandC0, theme, clrMap, resolveBlip)
		}
	}
	if bandRow {
		dataR0 := 0
		if firstRow {
			dataR0 = 1
		}
		dataR1 := numRows - 1
		if lastRow {
			dataR1 = numRows - 2
		}
		if row >= dataR0 && row <= dataR1 {
			bandIdx := (row - dataR0) / rowBandSize
			bandR0 := dataR0 + bandIdx*rowBandSize
			bandR1 := bandR0 + rowBandSize - 1
			if bandR1 > dataR1 {
				bandR1 = dataR1
			}
			part := style.Band1H
			if bandIdx%2 == 1 {
				part = style.Band2H
			}
			applyPPTTablePartToCell(&out, part, 2, row == bandR0, col == numCols-1, row == bandR1, col == 0, theme, clrMap, resolveBlip)
		}
	}
	if firstCol && col == 0 {
		applyPPTTablePartToCell(&out, style.FirstCol, 3, row == 0, true, row == numRows-1, true, theme, clrMap, resolveBlip)
	}
	if lastCol && col == numCols-1 {
		applyPPTTablePartToCell(&out, style.LastCol, 3, row == 0, true, row == numRows-1, true, theme, clrMap, resolveBlip)
	}
	if lastRow && row == numRows-1 {
		applyPPTTablePartToCell(&out, style.LastRow, 4, true, col == numCols-1, true, col == 0, theme, clrMap, resolveBlip)
	}
	if firstRow && row == 0 {
		applyPPTTablePartToCell(&out, style.FirstRow, 4, true, col == numCols-1, true, col == 0, theme, clrMap, resolveBlip)
	}
	if firstRow && firstCol && row == 0 && col == 0 {
		applyPPTTablePartToCell(&out, style.NWCell, 5, true, true, true, true, theme, clrMap, resolveBlip)
	}
	if firstRow && lastCol && row == 0 && col == numCols-1 {
		applyPPTTablePartToCell(&out, style.NECell, 5, true, true, true, true, theme, clrMap, resolveBlip)
	}
	if lastRow && firstCol && row == numRows-1 && col == 0 {
		applyPPTTablePartToCell(&out, style.SWCell, 5, true, true, true, true, theme, clrMap, resolveBlip)
	}
	if lastRow && lastCol && row == numRows-1 && col == numCols-1 {
		applyPPTTablePartToCell(&out, style.SECell, 5, true, true, true, true, theme, clrMap, resolveBlip)
	}
	return out
}

// applyPPTTablePartToCell 按分区优先级将表格分区样式叠加到单元格解析结果并用显式无边框标记保留noFill抑制语义
// 入参: dst 目标单元格解析样式, part 表格分区样式, prio 分区优先级(1=WholeTbl至5=Corner), atTop 是否处于子区域顶边, atRight 是否处于子区域右边, atBottom 是否处于子区域底边, atLeft 是否处于子区域左边, theme 文档主题数据, clrMap 颜色槽位映射表, resolveBlip OPC图片关系ID解析回调
func applyPPTTablePartToCell(dst *pptTableCellResolvedStyle, part *pptTablePartStyle, prio uint8, atTop, atRight, atBottom, atLeft bool, theme *themeData, clrMap map[string]string, resolveBlip func(rid string) ([]byte, string, bool)) {
	if part == nil {
		return
	}
	unitRect := gfxgo.RectXYWH(0, 0, 100, 100)
	if p, hasFill, clearFill := resolvePPTTableFillWithBlip(part.Fill, part.FillRef, unitRect, theme, clrMap, resolveBlip); clearFill {
		dst.HasFill = false
		dst.Fill = ScenePaint{}
	} else if hasFill {
		dst.HasFill = true
		dst.Fill = p
	}
	applyEdge := func(idx int, st dmlStroke, ref pptTableStyleRef) {
		ss, hasLine, clearLine := resolvePPTTableStroke(st, ref, unitRect, theme, clrMap)
		if clearLine {
			dst.Borders[idx] = &SceneStroke{Paint: ScenePaint{Kind: ScenePaintNone}}
			dst.BorderPriority[idx] = prio
			return
		}
		if hasLine {
			dst.Borders[idx] = ss
			dst.BorderPriority[idx] = prio
		}
	}
	if atTop {
		applyEdge(0, part.Top, part.BorderRefs[0])
	} else {
		applyEdge(0, part.InsideH, part.BorderRefs[4])
	}
	if atRight {
		applyEdge(1, part.Right, part.BorderRefs[1])
	} else {
		applyEdge(1, part.InsideV, part.BorderRefs[5])
	}
	if atBottom {
		applyEdge(2, part.Bottom, part.BorderRefs[2])
	} else {
		applyEdge(2, part.InsideH, part.BorderRefs[4])
	}
	if atLeft {
		applyEdge(3, part.Left, part.BorderRefs[3])
	} else {
		applyEdge(3, part.InsideV, part.BorderRefs[5])
	}
	if ss, hasLine, clearLine := resolvePPTTableStroke(part.DiagTLBR, part.BorderRefs[6], unitRect, theme, clrMap); clearLine {
		dst.DiagTLBR = nil
	} else if hasLine {
		dst.DiagTLBR = ss
	}
	if ss, hasLine, clearLine := resolvePPTTableStroke(part.DiagBLTR, part.BorderRefs[7], unitRect, theme, clrMap); clearLine {
		dst.DiagBLTR = nil
	} else if hasLine {
		dst.DiagBLTR = ss
	}
	if part.Cell3D != nil {
		dst.Cell3D = cloneTableCell3D(part.Cell3D)
	}
	if part.HasFontRefColor {
		if c, ok := theme.resolveColor(part.FontRefColor, clrMap, nil); ok {
			dst.HasFontRefColor = true
			dst.FontRefColor = c
			if !part.HasTextColor {
				dst.HasTextColor = true
				dst.TextColor = c
			}
		}
	}
	if part.HasTextColor {
		if c, ok := theme.resolveColor(part.TextColor, clrMap, nil); ok {
			dst.HasTextColor = true
			dst.TextColor = c
		}
	}
	if part.HasBold {
		dst.HasBold = true
		dst.Bold = part.Bold
	}
	if part.HasItalic {
		dst.HasItalic = true
		dst.Italic = part.Italic
	}
	if part.FontRef != "" {
		dst.HasFontRef = true
		dst.FontRef = part.FontRef
	}
	if part.FontLatin != "" {
		dst.FontLatin = part.FontLatin
	}
	if part.FontEastAsia != "" {
		dst.FontEastAsia = part.FontEastAsia
	}
	if part.FontCS != "" {
		dst.FontCS = part.FontCS
	}
}

// tblSchemeSpec 按主题色槽位与修饰算子构造DrawingML颜色规格
// 入参: scheme 主题色槽位名称, mods 可选颜色修饰算子列表
// 返回: dmlColorSpec 构造后的DrawingML颜色规格
func tblSchemeSpec(scheme string, mods ...dmlColorMod) dmlColorSpec {
	return dmlColorSpec{Kind: dmlColorScheme, Scheme: scheme, Mods: mods}
}

// tblSchemeFill 按主题色槽位与修饰算子构造纯色DrawingML填充
// 入参: scheme 主题色槽位名称, mods 可选颜色修饰算子列表
// 返回: dmlFill 构造后的纯色填充样式
func tblSchemeFill(scheme string, mods ...dmlColorMod) dmlFill {
	return dmlFill{Kind: dmlFillSolid, Color: tblSchemeSpec(scheme, mods...)}
}

// tblSchemeStroke 按线宽、主题色槽位与修饰算子构造DrawingML描边
// 入参: widthPt 线宽pt, scheme 主题色槽位名称, mods 可选颜色修饰算子列表
// 返回: dmlStroke 构造后的描边样式
func tblSchemeStroke(widthPt float64, scheme string, mods ...dmlColorMod) dmlStroke {
	return dmlStroke{
		HasLine:  true,
		Width:    widthPt,
		Fill:     tblSchemeFill(scheme, mods...),
		Cap:      gfxgo.CapButt,
		Join:     gfxgo.JoinMiter,
		MiterLim: 8.0,
	}
}

// tblNoLineStroke 构造显式清除边框的空描边定义
// 返回: dmlStroke 显式无填充描边样式
func tblNoLineStroke() dmlStroke {
	return dmlStroke{HasLine: true, NoFill: true}
}

// buildPPTBuiltinTableStyle 根据标准样式家族与主题槽位动态构建PowerPoint内置表格样式
// 入参: spec PowerPoint内置表格样式元数据规格
// 返回: *pptTableStyle 构建完成的PowerPoint表格样式
func buildPPTBuiltinTableStyle(spec pptBuiltinTableStyleSpec) *pptTableStyle {
	acc := spec.Accent
	if acc == "" {
		acc = "tx1"
	}
	acc2 := spec.Accent2
	if acc2 == "" {
		acc2 = acc
	}
	tint20 := dmlColorMod{Kind: dmlModTint, Value: 0.20}
	tint40 := dmlColorMod{Kind: dmlModTint, Value: 0.40}
	tint60 := dmlColorMod{Kind: dmlModTint, Value: 0.60}
	shade75 := dmlColorMod{Kind: dmlModShade, Value: 0.75}
	shade55 := dmlColorMod{Kind: dmlModShade, Value: 0.55}
	shade40 := dmlColorMod{Kind: dmlModShade, Value: 0.40}
	ts := &pptTableStyle{ID: spec.ID, Name: spec.Name}
	switch spec.Kind {
	case pptTblKindNoGrid:
		ts.WholeTbl = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         tblNoLineStroke(),
			Right:        tblNoLineStroke(),
			Top:          tblNoLineStroke(),
			Bottom:       tblNoLineStroke(),
			InsideH:      tblNoLineStroke(),
			InsideV:      tblNoLineStroke(),
		}
	case pptTblKindTableGrid:
		gridLn := tblSchemeStroke(1.0, "tx1")
		ts.WholeTbl = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         gridLn,
			Right:        gridLn,
			Top:          gridLn,
			Bottom:       gridLn,
			InsideH:      gridLn,
			InsideV:      gridLn,
		}
	case pptTblKindThemed1:
		whiteLn := tblSchemeStroke(1.0, "bg1")
		accLn := tblSchemeStroke(1.0, acc)
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, tint20),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         whiteLn,
			Right:        whiteLn,
			Top:          accLn,
			Bottom:       accLn,
			InsideH:      whiteLn,
			InsideV:      whiteLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint40)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint40)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.25, "bg1"),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
	case pptTblKindThemed2:
		accLn := tblSchemeStroke(1.0, acc)
		lightLn := tblSchemeStroke(0.75, acc, tint60)
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill("bg1"),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         accLn,
			Right:        accLn,
			Top:          accLn,
			Bottom:       accLn,
			InsideH:      lightLn,
			InsideV:      lightLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(1.5, acc),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
			Bottom:  tblSchemeStroke(2.0, acc),
		}
		ts.FirstCol = &pptTablePartStyle{HasBold: true, Bold: true}
		ts.LastCol = &pptTablePartStyle{HasBold: true, Bold: true}
	case pptTblKindLight1:
		topBotLn := tblSchemeStroke(1.0, acc)
		ts.WholeTbl = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Top:          topBotLn,
			Bottom:       topBotLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec(acc),
			HasBold:      true,
			Bold:         true,
			Top:          tblSchemeStroke(1.5, acc),
			Bottom:       tblSchemeStroke(1.5, acc),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
			Bottom:  tblSchemeStroke(1.5, acc),
		}
		ts.FirstCol = &pptTablePartStyle{HasBold: true, Bold: true}
		ts.LastCol = &pptTablePartStyle{HasBold: true, Bold: true}
	case pptTblKindLight2:
		ln := tblSchemeStroke(0.75, acc)
		ts.WholeTbl = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         ln,
			Right:        ln,
			Top:          ln,
			Bottom:       ln,
			InsideH:      ln,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, tint20),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(1.5, acc),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
			Bottom:  tblSchemeStroke(1.5, acc),
		}
		ts.FirstCol = &pptTablePartStyle{HasBold: true, Bold: true}
		ts.LastCol = &pptTablePartStyle{HasBold: true, Bold: true}
	case pptTblKindLight3:
		gridLn := tblSchemeStroke(0.75, acc)
		ts.WholeTbl = &pptTablePartStyle{
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         gridLn,
			Right:        gridLn,
			Top:          gridLn,
			Bottom:       gridLn,
			InsideH:      gridLn,
			InsideV:      gridLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(1.5, acc),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
		}
		ts.FirstCol = &pptTablePartStyle{HasBold: true, Bold: true}
		ts.LastCol = &pptTablePartStyle{HasBold: true, Bold: true}
	case pptTblKindMedium1:
		hLn := tblSchemeStroke(0.75, acc)
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill("bg1"),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Top:          hLn,
			Bottom:       hLn,
			InsideH:      hLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.0, acc),
		}
		ts.LastRow = &pptTablePartStyle{
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc),
			Bottom:  tblSchemeStroke(1.5, acc),
		}
		ts.FirstCol = &pptTablePartStyle{HasBold: true, Bold: true}
		ts.LastCol = &pptTablePartStyle{HasBold: true, Bold: true}
	case pptTblKindMedium2:
		whiteLn := tblSchemeStroke(1.0, "bg1")
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, tint20),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         whiteLn,
			Right:        whiteLn,
			Top:          whiteLn,
			Bottom:       whiteLn,
			InsideH:      whiteLn,
			InsideV:      whiteLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint40)}
		ts.Band2H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint40)}
		ts.Band2V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.25, "bg1"),
		}
		ts.LastRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, tint40),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			HasBold:      true,
			Bold:         true,
			Top:          tblSchemeStroke(2.0, "bg1"),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
	case pptTblKindMedium3:
		gridLn := tblSchemeStroke(0.75, acc, shade75)
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill("bg1"),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         gridLn,
			Right:        gridLn,
			Top:          gridLn,
			Bottom:       gridLn,
			InsideH:      gridLn,
			InsideV:      gridLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint20)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(1.5, acc, shade55),
		}
		ts.LastRow = &pptTablePartStyle{
			Fill:    tblSchemeFill(acc, tint40),
			HasBold: true,
			Bold:    true,
			Top:     tblSchemeStroke(1.5, acc, shade75),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:    tblSchemeFill(acc, tint40),
			HasBold: true,
			Bold:    true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:    tblSchemeFill(acc, tint40),
			HasBold: true,
			Bold:    true,
		}
	case pptTblKindMedium4:
		whiteLn := tblSchemeStroke(1.0, "bg1")
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, tint20),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         whiteLn,
			Right:        whiteLn,
			Top:          whiteLn,
			Bottom:       whiteLn,
			InsideH:      whiteLn,
			InsideV:      whiteLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint60)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, tint60)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.25, "bg1"),
		}
		ts.LastRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Top:          tblSchemeStroke(2.0, "bg1"),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
	case pptTblKindDark1:
		whiteLn := tblSchemeStroke(0.75, "bg1")
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade55),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			Left:         whiteLn,
			Right:        whiteLn,
			Top:          whiteLn,
			Bottom:       whiteLn,
			InsideH:      whiteLn,
			InsideV:      whiteLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc, shade75)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc, shade75)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade40),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.25, "bg1"),
		}
		ts.LastRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade40),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Top:          tblSchemeStroke(2.0, "bg1"),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade40),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc, shade40),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
	case pptTblKindDark2:
		whiteLn := tblSchemeStroke(1.0, "bg1")
		ts.WholeTbl = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc2, tint20),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("tx1"),
			Left:         whiteLn,
			Right:        whiteLn,
			Top:          whiteLn,
			Bottom:       whiteLn,
			InsideH:      whiteLn,
			InsideV:      whiteLn,
		}
		ts.Band1H = &pptTablePartStyle{Fill: tblSchemeFill(acc2, tint40)}
		ts.Band1V = &pptTablePartStyle{Fill: tblSchemeFill(acc2, tint40)}
		ts.FirstRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Bottom:       tblSchemeStroke(2.25, "bg1"),
		}
		ts.LastRow = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc2),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
			Top:          tblSchemeStroke(2.0, "bg1"),
		}
		ts.FirstCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc2, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
		ts.LastCol = &pptTablePartStyle{
			Fill:         tblSchemeFill(acc2, shade75),
			HasTextColor: true,
			TextColor:    tblSchemeSpec("bg1"),
			HasBold:      true,
			Bold:         true,
		}
	}
	return ts
}

// lookupXLSXTableStyle 按名称解析全部60种Excel标准内置超级表样式并结合文档主题实时派生颜色
// 入参: name Excel超级表样式名称, theme 文档主题数据（nil采用默认主题）
// 返回: *xlsxBuiltinTableStyle 派生后的超级表样式，未命中时返回nil
func lookupXLSXTableStyle(name string, theme *themeData) *xlsxBuiltinTableStyle {
	trimmed := strings.TrimSpace(name)
	if trimmed == "" {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	low := strings.ToLower(trimmed)
	if strings.HasPrefix(low, "tablestylelight") {
		n, err := strconv.Atoi(low[len("tablestylelight"):])
		if err == nil && n >= 1 && n <= 21 {
			return buildXLSXLightTableStyle("TableStyleLight"+strconv.Itoa(n), n, th)
		}
	}
	if strings.HasPrefix(low, "tablestylemedium") {
		n, err := strconv.Atoi(low[len("tablestylemedium"):])
		if err == nil && n >= 1 && n <= 28 {
			return buildXLSXMediumTableStyle("TableStyleMedium"+strconv.Itoa(n), n, th)
		}
	}
	if strings.HasPrefix(low, "tablestyledark") {
		n, err := strconv.Atoi(low[len("tablestyledark"):])
		if err == nil && n >= 1 && n <= 11 {
			return buildXLSXDarkTableStyle("TableStyleDark"+strconv.Itoa(n), n, th)
		}
	}
	return nil
}

// xlsxThemeColorWithMod 从主题色槽位求值并应用可选DrawingML颜色修饰算子
// 入参: th 文档主题数据, scheme 主题色槽位名称, mods 可选颜色修饰算子列表
// 返回: gfxgo.Color 求值后的颜色，解析失败时回退为黑色
func xlsxThemeColorWithMod(th *themeData, scheme string, mods ...dmlColorMod) gfxgo.Color {
	c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: scheme, Mods: mods}, nil, nil)
	if !ok {
		return gfxgo.Black
	}
	return c
}

// buildXLSXLightTableStyle 构建TableStyleLight1..21浅色系超级表样式
// 入参: name 规范化样式名称, idx 浅色系样式序号(1..21), th 文档主题数据
// 返回: *xlsxBuiltinTableStyle 浅色系超级表样式配置
func buildXLSXLightTableStyle(name string, idx int, th *themeData) *xlsxBuiltinTableStyle {
	group := (idx - 1) / 7
	acc := xlsxTableAccentOrder[(idx-1)%7]
	base := xlsxThemeColorWithMod(th, acc)
	light20 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.20})
	light40 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.40})
	dk1 := xlsxThemeColorWithMod(th, "dk1")
	lt1 := xlsxThemeColorWithMod(th, "lt1")
	st := &xlsxBuiltinTableStyle{
		Name:              name,
		HeaderBold:        true,
		WholeText:         dk1,
		FirstColBold:      true,
		FirstColText:      dk1,
		LastColBold:       true,
		LastColText:       dk1,
		TotalBold:         true,
		TotalText:         dk1,
		HasTotalTopBorder: true,
		TotalTopBorder:    base,
		TotalTopWidth:     0.75,
		TotalBottomDouble: true,
		TotalBottomBorder: base,
	}
	switch group {
	case 0:
		st.HeaderText = dk1
		st.HasHeaderBottomBorder = true
		st.HeaderBottomBorder = base
		st.HeaderBottomWidth = 1.25
		st.HasStripeRowFill = true
		st.StripeRowFill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light20
	case 1:
		st.HasHeaderFill = true
		st.HeaderFill = base
		st.HeaderText = lt1
		st.HasHeaderBottomBorder = true
		st.HeaderBottomBorder = base
		st.HeaderBottomWidth = 1.0
		st.HasStripeRowFill = true
		st.StripeRowFill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light20
		st.HasOuterBorder = true
		st.OuterBorder = base
		st.OuterWidth = 0.75
		st.HasInnerHBorder = true
		st.InnerHBorder = light40
		st.InnerHWidth = 0.5
	case 2:
		st.HasHeaderFill = true
		st.HeaderFill = light20
		st.HeaderText = dk1
		st.HasHeaderBottomBorder = true
		st.HeaderBottomBorder = base
		st.HeaderBottomWidth = 1.25
		st.HasStripeRowFill = true
		st.StripeRowFill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light20
		st.HasOuterBorder = true
		st.OuterBorder = base
		st.OuterWidth = 0.75
		st.HasInnerHBorder = true
		st.InnerHBorder = light40
		st.InnerHWidth = 0.5
		st.HasInnerVBorder = true
		st.InnerVBorder = light40
		st.InnerVWidth = 0.5
	}
	return st
}

// buildXLSXMediumTableStyle 构建TableStyleMedium1..28中度色系超级表样式
// 入参: name 规范化样式名称, idx 中度色系样式序号(1..28), th 文档主题数据
// 返回: *xlsxBuiltinTableStyle 中度色系超级表样式配置
func buildXLSXMediumTableStyle(name string, idx int, th *themeData) *xlsxBuiltinTableStyle {
	group := (idx - 1) / 7
	acc := xlsxTableAccentOrder[(idx-1)%7]
	base := xlsxThemeColorWithMod(th, acc)
	dark75 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModShade, Value: 0.75})
	light20 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.20})
	light40 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.40})
	light60 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.60})
	dk1 := xlsxThemeColorWithMod(th, "dk1")
	lt1 := xlsxThemeColorWithMod(th, "lt1")
	st := &xlsxBuiltinTableStyle{
		Name:              name,
		HeaderBold:        true,
		WholeText:         dk1,
		FirstColBold:      true,
		FirstColText:      dk1,
		LastColBold:       true,
		LastColText:       dk1,
		TotalBold:         true,
		TotalText:         dk1,
		HasTotalTopBorder: true,
		TotalTopBorder:    base,
		TotalTopWidth:     1.0,
		TotalBottomDouble: true,
		TotalBottomBorder: base,
	}
	switch group {
	case 0:
		st.HasHeaderFill = true
		st.HeaderFill = base
		st.HeaderText = lt1
		st.HasStripeRowFill = true
		st.StripeRowFill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light20
		st.HasInnerHBorder = true
		st.InnerHBorder = light60
		st.InnerHWidth = 0.5
		st.HasOuterBorder = true
		st.OuterBorder = base
		st.OuterWidth = 0.75
	case 1:
		st.HasHeaderFill = true
		st.HeaderFill = base
		st.HeaderText = lt1
		st.HasStripeRowFill = true
		st.StripeRowFill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light20
		st.HasOuterBorder = true
		st.OuterBorder = base
		st.OuterWidth = 0.75
		st.HasInnerHBorder = true
		st.InnerHBorder = light60
		st.InnerHWidth = 0.5
		st.HasInnerVBorder = true
		st.InnerVBorder = light60
		st.InnerVWidth = 0.5
	case 2:
		st.HasHeaderFill = true
		st.HeaderFill = dark75
		st.HeaderText = lt1
		st.HasWholeFill = true
		st.WholeFill = light20
		st.HasStripeRowFill = true
		st.StripeRowFill = light40
		st.HasStripeColFill = true
		st.StripeColFill = light40
		st.HasOuterBorder = true
		st.OuterBorder = dark75
		st.OuterWidth = 1.0
		st.HasInnerHBorder = true
		st.InnerHBorder = lt1
		st.InnerHWidth = 0.75
		st.HasInnerVBorder = true
		st.InnerVBorder = lt1
		st.InnerVWidth = 0.75
	case 3:
		st.HasHeaderFill = true
		st.HeaderFill = base
		st.HeaderText = lt1
		st.HasWholeFill = true
		st.WholeFill = light20
		st.HasStripeRowFill = true
		st.StripeRowFill = light40
		st.HasStripeRow2Fill = true
		st.StripeRow2Fill = light20
		st.HasStripeColFill = true
		st.StripeColFill = light40
		st.HasFirstColFill = true
		st.FirstColFill = light40
		st.HasLastColFill = true
		st.LastColFill = light40
		st.HasTotalFill = true
		st.TotalFill = light40
		st.HasOuterBorder = true
		st.OuterBorder = base
		st.OuterWidth = 1.0
		st.HasInnerHBorder = true
		st.InnerHBorder = lt1
		st.InnerHWidth = 0.75
		st.HasInnerVBorder = true
		st.InnerVBorder = lt1
		st.InnerVWidth = 0.75
	}
	return st
}

// buildXLSXDarkTableStyle 构建TableStyleDark1..11深色系超级表样式
// 入参: name 规范化样式名称, idx 深色系样式序号(1..11), th 文档主题数据
// 返回: *xlsxBuiltinTableStyle 深色系超级表样式配置
func buildXLSXDarkTableStyle(name string, idx int, th *themeData) *xlsxBuiltinTableStyle {
	dk1 := xlsxThemeColorWithMod(th, "dk1")
	lt1 := xlsxThemeColorWithMod(th, "lt1")
	if idx <= 7 {
		acc := xlsxTableAccentOrder[idx-1]
		base := xlsxThemeColorWithMod(th, acc)
		dark45 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModShade, Value: 0.45})
		dark65 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModShade, Value: 0.65})
		light40 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.40})
		light20 := xlsxThemeColorWithMod(th, acc, dmlColorMod{Kind: dmlModTint, Value: 0.20})
		return &xlsxBuiltinTableStyle{
			Name:                  name,
			HasHeaderFill:         true,
			HeaderFill:            dark45,
			HeaderText:            lt1,
			HeaderBold:            true,
			HasWholeFill:          true,
			WholeFill:             light20,
			WholeText:             dk1,
			HasStripeRowFill:      true,
			StripeRowFill:         light40,
			HasStripeColFill:      true,
			StripeColFill:         light40,
			HasFirstColFill:       true,
			FirstColFill:          dark65,
			FirstColText:          lt1,
			FirstColBold:          true,
			HasLastColFill:        true,
			LastColFill:           dark65,
			LastColText:           lt1,
			LastColBold:           true,
			HasTotalFill:          true,
			TotalFill:             dark65,
			TotalText:             lt1,
			TotalBold:             true,
			HasOuterBorder:        true,
			OuterBorder:           dark45,
			OuterWidth:            1.0,
			HasInnerHBorder:       true,
			InnerHBorder:          lt1,
			InnerHWidth:           0.75,
			HasInnerVBorder:       true,
			InnerVBorder:          lt1,
			InnerVWidth:           0.75,
			HasHeaderBottomBorder: true,
			HeaderBottomBorder:    lt1,
			HeaderBottomWidth:     1.5,
			HasTotalTopBorder:     true,
			TotalTopBorder:        base,
			TotalTopWidth:         1.25,
			TotalBottomDouble:     true,
			TotalBottomBorder:     dark45,
		}
	}
	pairs := [4][2]string{
		{"dk1", "dk2"},
		{"accent1", "accent2"},
		{"accent3", "accent4"},
		{"accent5", "accent6"},
	}
	pair := pairs[idx-8]
	c1 := xlsxThemeColorWithMod(th, pair[0])
	c2 := xlsxThemeColorWithMod(th, pair[1])
	c2Light20 := xlsxThemeColorWithMod(th, pair[1], dmlColorMod{Kind: dmlModTint, Value: 0.20})
	c2Light40 := xlsxThemeColorWithMod(th, pair[1], dmlColorMod{Kind: dmlModTint, Value: 0.40})
	c2Dark70 := xlsxThemeColorWithMod(th, pair[1], dmlColorMod{Kind: dmlModShade, Value: 0.70})
	return &xlsxBuiltinTableStyle{
		Name:                  name,
		HasHeaderFill:         true,
		HeaderFill:            c1,
		HeaderText:            lt1,
		HeaderBold:            true,
		HasWholeFill:          true,
		WholeFill:             c2Light20,
		WholeText:             dk1,
		HasStripeRowFill:      true,
		StripeRowFill:         c2Light40,
		HasStripeColFill:      true,
		StripeColFill:         c2Light40,
		HasFirstColFill:       true,
		FirstColFill:          c2Dark70,
		FirstColText:          lt1,
		FirstColBold:          true,
		HasLastColFill:        true,
		LastColFill:           c2Dark70,
		LastColText:           lt1,
		LastColBold:           true,
		HasTotalFill:          true,
		TotalFill:             c2,
		TotalText:             lt1,
		TotalBold:             true,
		HasOuterBorder:        true,
		OuterBorder:           c1,
		OuterWidth:            1.0,
		HasInnerHBorder:       true,
		InnerHBorder:          lt1,
		InnerHWidth:           0.75,
		HasInnerVBorder:       true,
		InnerVBorder:          lt1,
		InnerVWidth:           0.75,
		HasHeaderBottomBorder: true,
		HeaderBottomBorder:    lt1,
		HeaderBottomWidth:     1.5,
		HasTotalTopBorder:     true,
		TotalTopBorder:        c1,
		TotalTopWidth:         1.25,
		TotalBottomDouble:     true,
		TotalBottomBorder:     c1,
	}
}

// docxBuiltinBorder 构造指定线宽、线型与颜色的DOCX边框规格
// 入参: widthPt 边框线宽pt, style Word边框样式名, c 边框颜色
// 返回: docxBorderSpec 构造后的DOCX边框规格
func docxBuiltinBorder(widthPt float64, style string, c gfxgo.Color) docxBorderSpec {
	return docxBorderSpec{
		set:   true,
		style: style,
		rawSz: widthPt,
		stroke: &SceneStroke{
			Paint:      SolidScenePaint(c),
			Width:      widthPt,
			Cap:        gfxgo.CapButt,
			Join:       gfxgo.JoinMiter,
			MiterLimit: 8.0,
		},
	}
}

// docxBuiltinNoBorder 构造显式隐藏的DOCX空边框规格
// 返回: docxBorderSpec 显式无边框规格
func docxBuiltinNoBorder() docxBorderSpec {
	return docxBorderSpec{set: true, none: true, style: "none"}
}

// docxBuiltinColorPtr 将颜色值包装为独立指针供DOCX底纹字段使用
// 入参: c 目标颜色值
// 返回: *gfxgo.Color 颜色值指针
func docxBuiltinColorPtr(c gfxgo.Color) *gfxgo.Color {
	cp := c
	return &cp
}

// docxParseBuiltinTableStyleID 解析并规范化Word内置表格样式标识为样式族名与主题accent槽位
// 入参: styleID 原始DOCX表格样式ID或样式名
// 返回: string 规范化样式族名, string 主题accent槽位（无变体为空串）, bool 是否命中内置样式
func docxParseBuiltinTableStyleID(styleID string) (string, string, bool) {
	var b strings.Builder
	for i := 0; i < len(styleID); i++ {
		ch := styleID[i]
		if ch == ' ' || ch == '-' || ch == '_' || ch == '\t' {
			continue
		}
		if ch >= 'A' && ch <= 'Z' {
			ch += 'a' - 'A'
		}
		b.WriteByte(ch)
	}
	key := b.String()
	switch key {
	case "tablenormal", "normaltable":
		return "TableNormal", "", true
	case "tablegrid":
		return "TableGrid", "", true
	case "tablegridlight":
		return "TableGridLight", "", true
	}
	accent := ""
	base := key
	if len(key) > 7 && strings.HasPrefix(key[len(key)-7:], "accent") {
		d := key[len(key)-1]
		if d >= '1' && d <= '6' {
			accent = "accent" + string(d)
			base = key[:len(key)-7]
		}
	}
	switch base {
	case "lightshading":
		return "LightShading", accent, true
	case "lightlist":
		return "LightList", accent, true
	case "lightgrid":
		return "LightGrid", accent, true
	case "mediumshading1":
		return "MediumShading1", accent, true
	case "mediumshading2":
		return "MediumShading2", accent, true
	case "mediumlist1":
		return "MediumList1", accent, true
	case "mediumlist2":
		return "MediumList2", accent, true
	case "mediumgrid1":
		return "MediumGrid1", accent, true
	case "mediumgrid2":
		return "MediumGrid2", accent, true
	case "mediumgrid3":
		return "MediumGrid3", accent, true
	case "darklist":
		return "DarkList", accent, true
	case "colorfulshading":
		return "ColorfulShading", accent, true
	case "colorfullist":
		return "ColorfulList", accent, true
	case "colorfulgrid":
		return "ColorfulGrid", accent, true
	}
	return "", "", false
}

// docxNextAccentSlot 返回多彩表格样式使用的相邻主题辅色槽位
// 入参: accent 当前主色槽位
// 返回: string 相邻辅助主题色槽位
func docxNextAccentSlot(accent string) string {
	switch accent {
	case "accent1":
		return "accent2"
	case "accent2":
		return "accent3"
	case "accent3":
		return "accent4"
	case "accent4":
		return "accent5"
	case "accent5":
		return "accent6"
	case "accent6":
		return "accent1"
	default:
		return "accent2"
	}
}

// docxBuiltinTableStyle 返回Word常用内置表格样式（含Accent1..6变体）的默认回退docxStyle定义
// 入参: styleID DOCX表格样式ID或样式名, theme 文档主题数据（nil采用默认主题）
// 返回: *docxStyle 内置表格样式定义，未命中时返回nil
func docxBuiltinTableStyle(styleID string, theme *themeData) *docxStyle {
	family, accent, ok := docxParseBuiltinTableStyleID(styleID)
	if !ok {
		return nil
	}
	th := theme
	if th == nil {
		th = builtinDefaultTheme
	}
	dk1 := xlsxThemeColorWithMod(th, "dk1")
	lt1 := xlsxThemeColorWithMod(th, "lt1")
	accSlot := accent
	if accSlot == "" {
		if strings.HasPrefix(family, "Colorful") {
			accSlot = "accent1"
		} else {
			accSlot = "dk1"
		}
	}
	acc2Slot := docxNextAccentSlot(accSlot)
	acc := xlsxThemeColorWithMod(th, accSlot)
	acc2 := xlsxThemeColorWithMod(th, acc2Slot)
	tint15 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.15})
	tint20 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.20})
	tint25 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.25})
	tint30 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.30})
	tint40 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.40})
	tint50 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.50})
	tint60 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModTint, Value: 0.60})
	acc2Tint20 := xlsxThemeColorWithMod(th, acc2Slot, dmlColorMod{Kind: dmlModTint, Value: 0.20})
	acc2Tint25 := xlsxThemeColorWithMod(th, acc2Slot, dmlColorMod{Kind: dmlModTint, Value: 0.25})
	shade40 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModShade, Value: 0.40})
	shade55 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModShade, Value: 0.55})
	shade75 := xlsxThemeColorWithMod(th, accSlot, dmlColorMod{Kind: dmlModShade, Value: 0.75})
	if accSlot == "dk1" {
		shade40 = rgb8Color(0x00, 0x00, 0x00)
		shade55 = rgb8Color(0x26, 0x26, 0x26)
		shade75 = rgb8Color(0x40, 0x40, 0x40)
	}
	id := family
	if accent != "" {
		id = family + "-Accent" + accent[len(accent)-1:]
	}
	st := &docxStyle{
		id:       id,
		typ:      "table",
		name:     id,
		tblPr:    docxTblPr{rowBandSize: 1, colBandSize: 1, hasCellMar: [4]bool{true, true, true, true}, cellMar: [4]float64{0, 5.4, 0, 5.4}},
		tblConds: make(map[string]*docxTblStyleCond),
	}
	noBdr := docxBuiltinNoBorder()
	boldCond := func() *docxTblStyleCond {
		return &docxTblStyleCond{rPr: docxRPr{hasBold: true, bold: true}}
	}
	bandShade := func(c gfxgo.Color) *docxTblStyleCond {
		return &docxTblStyleCond{tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(c)}}
	}
	switch family {
	case "TableNormal":
		st.tblPr.borders = [6]docxBorderSpec{noBdr, noBdr, noBdr, noBdr, noBdr, noBdr}
	case "TableGrid":
		b := docxBuiltinBorder(0.5, "single", dk1)
		st.tblPr.borders = [6]docxBorderSpec{b, b, b, b, b, b}
	case "TableGridLight":
		b := docxBuiltinBorder(0.5, "single", rgb8Color(0xBF, 0xBF, 0xBF))
		st.tblPr.borders = [6]docxBorderSpec{b, b, b, b, b, b}
	case "LightShading":
		tb := docxBuiltinBorder(1.0, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{tb, noBdr, tb, noBdr, noBdr, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: acc},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{tb, {}, tb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{tb, {}, tb, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "LightList":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ib := docxBuiltinBorder(0.5, "single", tint50)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, noBdr, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, ob, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{ob, {}, {}, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = &docxTblStyleCond{tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint15), borders: [4]docxBorderSpec{ib, {}, ib, {}}}}
		st.tblConds["band1Vert"] = &docxTblStyleCond{tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint15), borders: [4]docxBorderSpec{{}, ib, {}, ib}}}
	case "LightGrid":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ib := docxBuiltinBorder(0.5, "single", acc)
		hb := docxBuiltinBorder(1.5, "single", acc)
		db := docxBuiltinBorder(1.0, "double", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ib, ib}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{db, {}, {}, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumShading1":
		hb := docxBuiltinBorder(0.5, "single", tint50)
		ab := docxBuiltinBorder(1.5, "single", acc)
		tb := docxBuiltinBorder(1.0, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{hb, noBdr, hb, noBdr, hb, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, ab, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{tb, {}, ab, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumShading2":
		ob := docxBuiltinBorder(1.5, "single", acc)
		wb := docxBuiltinBorder(1.5, "single", lt1)
		tb := docxBuiltinBorder(1.0, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, noBdr, ob, noBdr, noBdr, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, wb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint40), borders: [4]docxBorderSpec{tb, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumList1":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ih := docxBuiltinBorder(0.5, "single", tint60)
		hb := docxBuiltinBorder(1.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ih, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: acc},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{hb, {}, {}, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumList2":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ih := docxBuiltinBorder(0.5, "single", tint60)
		hb := docxBuiltinBorder(1.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, noBdr, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{hb, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint20)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = &docxTblStyleCond{tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint20), borders: [4]docxBorderSpec{ih, {}, ih, {}}}}
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumGrid1":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ib := docxBuiltinBorder(0.5, "single", tint60)
		hb := docxBuiltinBorder(1.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ib, ib}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint20), borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{hb, {}, {}, {}}},
		}
		st.tblConds["firstCol"] = boldCond()
		st.tblConds["lastCol"] = boldCond()
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumGrid2":
		ob := docxBuiltinBorder(1.5, "single", acc)
		ib := docxBuiltinBorder(0.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ib, ib}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, ob, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint40), borders: [4]docxBorderSpec{ob, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint20)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	case "MediumGrid3":
		ow := docxBuiltinBorder(1.5, "single", lt1)
		iw := docxBuiltinBorder(0.75, "single", lt1)
		hw := docxBuiltinBorder(2.25, "single", lt1)
		st.tblPr.hasShading = true
		st.tblPr.shading = docxBuiltinColorPtr(tint20)
		st.tblPr.borders = [6]docxBorderSpec{ow, ow, ow, ow, iw, iw}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, hw, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint40), borders: [4]docxBorderSpec{ow, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(tint40)
		st.tblConds["band2Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint40)
		st.tblConds["band2Vert"] = bandShade(tint20)
	case "DarkList":
		iw := docxBuiltinBorder(0.5, "single", lt1)
		hw := docxBuiltinBorder(1.5, "single", lt1)
		st.rPr = docxRPr{hasColor: true, color: lt1}
		st.tblPr.hasShading = true
		st.tblPr.shading = docxBuiltinColorPtr(shade55)
		st.tblPr.borders = [6]docxBorderSpec{noBdr, noBdr, noBdr, noBdr, iw, noBdr}
		darkHdr := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(shade40), borders: [4]docxBorderSpec{{}, {}, hw, {}}},
		}
		st.tblConds["firstRow"] = darkHdr
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(shade40), borders: [4]docxBorderSpec{hw, {}, {}, {}}},
		}
		darkCol := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(shade40)},
		}
		st.tblConds["firstCol"] = darkCol
		st.tblConds["lastCol"] = darkCol
		st.tblConds["band1Horz"] = bandShade(shade75)
		st.tblConds["band1Vert"] = bandShade(shade75)
	case "ColorfulShading":
		tb := docxBuiltinBorder(1.0, "single", acc)
		hb := docxBuiltinBorder(2.0, "single", acc2)
		lb := docxBuiltinBorder(1.5, "single", acc2)
		st.tblPr.hasShading = true
		st.tblPr.shading = docxBuiltinColorPtr(tint15)
		st.tblPr.borders = [6]docxBorderSpec{tb, noBdr, tb, noBdr, noBdr, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc2Tint20), borders: [4]docxBorderSpec{lb, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: acc},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc2Tint20)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(tint30)
		st.tblConds["band1Vert"] = bandShade(tint30)
	case "ColorfulList":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ih := docxBuiltinBorder(0.5, "single", acc2)
		hb := docxBuiltinBorder(1.5, "single", acc2)
		lb := docxBuiltinBorder(1.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ih, noBdr}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{borders: [4]docxBorderSpec{lb, {}, lb, {}}},
		}
		colCond := &docxTblStyleCond{rPr: docxRPr{hasBold: true, bold: true, hasColor: true, color: acc}}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(acc2Tint20)
		st.tblConds["band1Vert"] = bandShade(acc2Tint20)
	case "ColorfulGrid":
		ob := docxBuiltinBorder(1.0, "single", acc)
		ib := docxBuiltinBorder(0.5, "single", acc2)
		hb := docxBuiltinBorder(1.5, "single", acc2)
		lb := docxBuiltinBorder(1.5, "single", acc)
		st.tblPr.borders = [6]docxBorderSpec{ob, ob, ob, ob, ib, ib}
		st.tblConds["firstRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true, hasColor: true, color: lt1},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc), borders: [4]docxBorderSpec{{}, {}, hb, {}}},
		}
		st.tblConds["lastRow"] = &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(acc2Tint25), borders: [4]docxBorderSpec{lb, {}, {}, {}}},
		}
		colCond := &docxTblStyleCond{
			rPr:  docxRPr{hasBold: true, bold: true},
			tcPr: docxTcPr{hasShading: true, shading: docxBuiltinColorPtr(tint25)},
		}
		st.tblConds["firstCol"] = colCond
		st.tblConds["lastCol"] = colCond
		st.tblConds["band1Horz"] = bandShade(tint20)
		st.tblConds["band1Vert"] = bandShade(tint20)
	}
	return st
}

// resolveFonts 结合表格样式fontRef（major/minor）与显式字体配置按语言解析三槽字族名
// 入参: theme 文档主题数据, lang BCP-47语言标签或脚本标识
// 返回: string 拉丁字族名, string 东亚字族名, string 复杂脚本字族名
func (s pptTableCellResolvedStyle) resolveFonts(theme *themeData, lang string) (string, string, string) {
	latin, ea, cs := s.FontLatin, s.FontEastAsia, s.FontCS
	if s.HasFontRef && s.FontRef != "" && !strings.EqualFold(s.FontRef, "none") {
		ltSlot, eaSlot, csSlot := "+mn-lt", "+mn-ea", "+mn-cs"
		if strings.EqualFold(s.FontRef, "major") {
			ltSlot, eaSlot, csSlot = "+mj-lt", "+mj-ea", "+mj-cs"
		}
		if latin == "" {
			latin = theme.resolveThemeFontForLang(ltSlot, lang)
		}
		if ea == "" {
			ea = theme.resolveThemeFontForLang(eaSlot, lang)
		}
		if cs == "" {
			cs = theme.resolveThemeFontForLang(csSlot, lang)
		}
	}
	return latin, ea, cs
}
