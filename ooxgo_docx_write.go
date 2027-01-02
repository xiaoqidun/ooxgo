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
	"bytes"
	"context"
	"crypto/sha256"
	"encoding/base64"
	"encoding/binary"
	"encoding/hex"
	"fmt"
	"io"
	"math"
	"path"
	"reflect"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX标准写出部件内容类型、命名空间与内置关系常量
const (
	docxCTStyles               = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
	docxCTSettings             = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
	docxCTNumbering            = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
	docxCTHeader               = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
	docxCTFooter               = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
	docxCTFootnotes            = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
	docxCTEndnotes             = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"
	docxCTTheme                = "application/vnd.openxmlformats-officedocument.theme+xml"
	docxCTComments             = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
	docxCTCommentsExtended     = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
	docxCTCommentsExtensible   = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"
	docxCTCommentsIDs          = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"
	docxCTTasks                = "application/vnd.ms-office.documenttasks+xml"
	docxCTPeople               = "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"
	docxCTFontTable            = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"
	docxCTObfuscatedFont       = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
	docxCTTrueTypeFont         = "application/x-font-truetype"
	docxCTChartStyle           = "application/vnd.ms-office.chartstyle+xml"
	docxCTChartColorStyle      = "application/vnd.ms-office.chartcolorstyle+xml"
	docxCTActiveX              = "application/vnd.ms-office.activeX+xml"
	docxCTActiveXBin           = "application/vnd.ms-office.activeX"
	docxCTGlossary             = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml"
	docxCTWebSettings          = "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"
	docxRelTypeChartStyle      = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
	docxRelTypeChartColorStyle = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
	docxRelTypeTasks           = "http://schemas.microsoft.com/office/2019/05/relationships/documenttasks"
	docxNSWord                 = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	docxNSRel                  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	docxNSWP                   = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
	docxNSWP14                 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
	docxNSDrawing              = "http://schemas.openxmlformats.org/drawingml/2006/main"
	docxNSPic                  = "http://schemas.openxmlformats.org/drawingml/2006/picture"
	docxNSWPS                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
	docxNSWPG                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
	docxNSWPC                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
	docxNSChart                = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	docxNSCX                   = "http://schemas.microsoft.com/office/drawing/2014/chartex"
	docxNSDiagram              = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
	docxNSMath                 = "http://schemas.openxmlformats.org/officeDocument/2006/math"
	docxNSMC                   = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	docxNSVML                  = "urn:schemas-microsoft-com:vml"
	docxNSOffice               = "urn:schemas-microsoft-com:office:office"
	docxNSW10                  = "urn:schemas-microsoft-com:office:word"
	docxNSW14                  = "http://schemas.microsoft.com/office/word/2010/wordml"
	docxNSW15                  = "http://schemas.microsoft.com/office/word/2012/wordml"
	docxNSW16                  = "http://schemas.microsoft.com/office/word/2018/wordml"
	docxNSW16CEX               = "http://schemas.microsoft.com/office/word/2018/wordml/cex"
	docxNSW16CID               = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
	docxNSCommentReactions     = "http://schemas.microsoft.com/office/comments/2020/reactions"
	docxNSTasks                = "http://schemas.microsoft.com/office/tasks/2019/documenttasks"
	docxExtURICommentReactions = "{CE6994B0-6A32-4C9F-8C6B-6E91EDA988CE}"
	docxRootXMLNS              = ` xmlns:w="` + docxNSWord + `" xmlns:r="` + docxNSRel + `" xmlns:wp="` + docxNSWP + `" xmlns:wp14="` + docxNSWP14 + `" xmlns:a="` + docxNSDrawing + `" xmlns:pic="` + docxNSPic + `" xmlns:wps="` + docxNSWPS + `" xmlns:wpg="` + docxNSWPG + `" xmlns:wpc="` + docxNSWPC + `" xmlns:c="` + docxNSChart + `" xmlns:cx="` + docxNSCX + `" xmlns:dgm="` + docxNSDiagram + `" xmlns:m="` + docxNSMath + `" xmlns:mc="` + docxNSMC + `" xmlns:v="` + docxNSVML + `" xmlns:o="` + docxNSOffice + `" xmlns:w10="` + docxNSW10 + `" xmlns:w14="` + docxNSW14 + `" xmlns:w15="` + docxNSW15 + `" xmlns:w16cex="` + docxNSW16CEX + `"`
	docxXMLHeader              = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
	docxWriteHeading1          = 22.0
	docxWriteHeading2          = 16.0
	docxWriteHeading3          = 14.0
	docxWriteHeading4          = 12.0
	docxWriteHeading5          = 11.0
	docxWriteHeading6          = 10.5
)

// docxWriteHeadingSizes 映射1至6级标题默认字号与段前段后距
var docxWriteHeadingSizes = [7][3]float64{
	{10.5, 0, 0},
	{docxWriteHeading1, 16, 8},
	{docxWriteHeading2, 13, 6},
	{docxWriteHeading3, 10, 4},
	{docxWriteHeading4, 8, 4},
	{docxWriteHeading5, 6, 2},
	{docxWriteHeading6, 4, 2},
}

// docxTOACategoryNames 映射引文表TOA标准分类号默认类别名称
var docxTOACategoryNames = [17]string{
	"",
	"Cases",
	"Statutes",
	"Other Authorities",
	"Rules",
	"Treatises",
	"Regulations",
	"Constitutional Provisions",
	"Category 8",
	"Category 9",
	"Category 10",
	"Category 11",
	"Category 12",
	"Category 13",
	"Category 14",
	"Category 15",
	"Category 16",
}

// docxPinyinTable 映射常用中文汉字到汉语拼音用于INDEX与TOA中文拼音排序及字母分组
var docxPinyinTable = map[rune]string{
	'阿': "a", '安': "an", '按': "an", '案': "an", '奥': "ao",
	'八': "ba", '白': "bai", '百': "bai", '班': "ban", '版': "ban", '办': "ban", '半': "ban", '包': "bao", '保': "bao", '报': "bao", '北': "bei", '备': "bei", '本': "ben", '比': "bi", '笔': "bi", '必': "bi", '编': "bian", '变': "bian", '标': "biao", '表': "biao", '别': "bie", '并': "bing", '波': "bo", '博': "bo", '不': "bu", '布': "bu", '步': "bu", '部': "bu",
	'才': "cai", '材': "cai", '采': "cai", '财': "cai", '参': "can", '草': "cao", '操': "cao", '测': "ce", '策': "ce", '层': "ceng", '查': "cha", '差': "cha", '产': "chan", '常': "chang", '长': "chang", '场': "chang", '超': "chao", '车': "che", '陈': "chen", '称': "cheng", '成': "cheng", '程': "cheng", '城': "cheng", '持': "chi", '尺': "chi", '充': "chong", '重': "chong", '出': "chu", '初': "chu", '除': "chu", '处': "chu", '传': "chuan", '创': "chuang", '窗': "chuang", '春': "chun", '词': "ci", '次': "ci", '从': "cong", '粗': "cu", '存': "cun", '错': "cuo",
	'达': "da", '打': "da", '大': "da", '代': "dai", '带': "dai", '待': "dai", '单': "dan", '但': "dan", '当': "dang", '档': "dang", '导': "dao", '到': "dao", '道': "dao", '得': "de", '德': "de", '的': "de", '登': "deng", '等': "deng", '低': "di", '底': "di", '地': "di", '第': "di", '点': "dian", '电': "dian", '典': "dian", '调': "diao", '顶': "ding", '定': "ding", '东': "dong", '动': "dong", '读': "du", '独': "du", '度': "du", '端': "duan", '短': "duan", '段': "duan", '断': "duan", '对': "dui", '队': "dui", '多': "duo",
	'额': "e", '二': "er", '而': "er",
	'发': "fa", '法': "fa", '反': "fan", '返': "fan", '范': "fan", '方': "fang", '防': "fang", '访': "fang", '放': "fang", '非': "fei", '飞': "fei", '费': "fei", '分': "fen", '份': "fen", '丰': "feng", '封': "feng", '风': "feng", '否': "fou", '符': "fu", '服': "fu", '幅': "fu", '浮': "fu", '复': "fu", '副': "fu", '附': "fu", '负': "fu",
	'改': "gai", '概': "gai", '盖': "gai", '干': "gan", '感': "gan", '刚': "gang", '纲': "gang", '高': "gao", '稿': "gao", '告': "gao", '格': "ge", '个': "ge", '各': "ge", '给': "gei", '根': "gen", '跟': "gen", '更': "geng", '工': "gong", '公': "gong", '功': "gong", '供': "gong", '共': "gong", '构': "gou", '购': "gou", '估': "gu", '古': "gu", '固': "gu", '故': "gu", '关': "guan", '观': "guan", '官': "guan", '管': "guan", '光': "guang", '广': "guang", '规': "gui", '归': "gui", '国': "guo", '果': "guo", '过': "guo",
	'海': "hai", '含': "han", '汉': "han", '行': "hang", '航': "hang", '号': "hao", '好': "hao", '合': "he", '和': "he", '核': "he", '黑': "hei", '很': "hen", '横': "heng", '红': "hong", '宏': "hong", '后': "hou", '候': "hou", '呼': "hu", '户': "hu", '互': "hu", '护': "hu", '花': "hua", '华': "hua", '划': "hua", '画': "hua", '话': "hua", '化': "hua", '环': "huan", '换': "huan", '黄': "huang", '灰': "hui", '恢': "hui", '回': "hui", '会': "hui", '绘': "hui", '混': "hun", '活': "huo", '火': "huo", '或': "huo", '获': "huo",
	'机': "ji", '基': "ji", '积': "ji", '及': "ji", '极': "ji", '级': "ji", '即': "ji", '集': "ji", '计': "ji", '记': "ji", '纪': "ji", '技': "ji", '际': "ji", '继': "ji", '既': "ji", '加': "jia", '家': "jia", '价': "jia", '假': "jia", '架': "jia", '间': "jian", '兼': "jian", '检': "jian", '简': "jian", '减': "jian", '剪': "jian", '见': "jian", '件': "jian", '建': "jian", '健': "jian", '键': "jian", '渐': "jian", '江': "jiang", '将': "jiang", '讲': "jiang", '降': "jiang", '交': "jiao", '角': "jiao", '脚': "jiao", '校': "jiao", '较': "jiao", '教': "jiao", '阶': "jie", '接': "jie", '节': "jie", '结': "jie", '截': "jie", '解': "jie", '界': "jie", '借': "jie", '介': "jie", '今': "jin", '金': "jin", '仅': "jin", '紧': "jin", '进': "jin", '近': "jin", '禁': "jin", '京': "jing", '经': "jing", '精': "jing", '景': "jing", '境': "jing", '静': "jing", '镜': "jing", '究': "jiu", '九': "jiu", '久': "jiu", '旧': "jiu", '就': "jiu", '居': "ju", '局': "ju", '矩': "ju", '举': "ju", '句': "ju", '具': "ju", '距': "ju", '据': "ju", '聚': "ju", '卷': "juan", '决': "jue", '绝': "jue", '均': "jun", '军': "jun",
	'开': "kai", '刊': "kan", '看': "kan", '考': "kao", '靠': "kao", '科': "ke", '可': "ke", '克': "ke", '刻': "ke", '客': "ke", '课': "ke", '空': "kong", '控': "kong", '口': "kou", '扣': "kou", '库': "ku", '跨': "kua", '快': "kuai", '块': "kuai", '宽': "kuan", '款': "kuan", '框': "kuang", '况': "kuang", '扩': "kuo", '括': "kuo",
	'拉': "la", '来': "lai", '蓝': "lan", '栏': "lan", '览': "lan", '老': "lao", '劳': "lao", '乐': "le", '类': "lei", '累': "lei", '冷': "leng", '离': "li", '理': "li", '李': "li", '里': "li", '礼': "li", '力': "li", '历': "li", '立': "li", '丽': "li", '利': "li", '例': "li", '连': "lian", '联': "lian", '链': "lian", '两': "liang", '亮': "liang", '量': "liang", '料': "liao", '列': "lie", '林': "lin", '临': "lin", '邻': "lin", '零': "ling", '灵': "ling", '领': "ling", '令': "ling", '另': "ling", '流': "liu", '留': "liu", '刘': "liu", '六': "liu", '龙': "long", '楼': "lou", '漏': "lou", '路': "lu", '录': "lu", '陆': "lu", '律': "lv", '率': "lv", '绿': "lv", '滤': "lv", '略': "lue", '轮': "lun", '论': "lun", '罗': "luo", '逻': "luo", '落': "luo",
	'马': "ma", '码': "ma", '买': "mai", '卖': "mai", '满': "man", '慢': "man", '忙': "mang", '毛': "mao", '贸': "mao", '帽': "mao", '么': "me", '没': "mei", '每': "mei", '美': "mei", '媒': "mei", '门': "men", '们': "men", '蒙': "meng", '米': "mi", '密': "mi", '秘': "mi", '免': "mian", '面': "mian", '描': "miao", '秒': "miao", '民': "min", '敏': "min", '名': "ming", '明': "ming", '命': "ming", '模': "mo", '膜': "mo", '末': "mo", '默': "mo", '母': "mu", '木': "mu", '目': "mu",
	'拿': "na", '那': "na", '哪': "na", '纳': "na", '南': "nan", '难': "nan", '内': "nei", '能': "neng", '拟': "ni", '逆': "ni", '年': "nian", '念': "nian", '鸟': "niao", '您': "nin", '宁': "ning", '牛': "niu", '农': "nong", '弄': "nong", '女': "nv", '暖': "nuan",
	'欧': "ou", '偶': "ou",
	'拍': "pai", '排': "pai", '牌': "pai", '派': "pai", '盘': "pan", '判': "pan", '旁': "pang", '跑': "pao", '配': "pei", '喷': "pen", '朋': "peng", '碰': "peng", '批': "pi", '皮': "pi", '匹': "pi", '偏': "pian", '片': "pian", '篇': "pian", '票': "piao", '拼': "pin", '频': "pin", '品': "pin", '平': "ping", '评': "ping", '屏': "ping", '破': "po", '剖': "pou", '铺': "pu", '普': "pu", '谱': "pu",
	'七': "qi", '期': "qi", '其': "qi", '奇': "qi", '齐': "qi", '起': "qi", '启': "qi", '气': "qi", '汽': "qi", '器': "qi", '弃': "qi", '企': "qi", '恰': "qia", '千': "qian", '迁': "qian", '签': "qian", '前': "qian", '潜': "qian", '浅': "qian", '嵌': "qian", '强': "qiang", '墙': "qiang", '桥': "qiao", '巧': "qiao", '切': "qie", '且': "qie", '亲': "qin", '侵': "qin", '青': "qing", '轻': "qing", '清': "qing", '倾': "qing", '情': "qing", '请': "qing", '庆': "qing", '秋': "qiu", '求': "qiu", '球': "qiu", '区': "qu", '驱': "qu", '曲': "qu", '趋': "qu", '取': "qu", '去': "qu", '趣': "qu", '圈': "quan", '全': "quan", '权': "quan", '泉': "quan", '缺': "que", '确': "que", '群': "qun",
	'然': "ran", '染': "ran", '让': "rang", '绕': "rao", '热': "re", '人': "ren", '仁': "ren", '认': "ren", '任': "ren", '日': "ri", '容': "rong", '融': "rong", '柔': "rou", '如': "ru", '入': "ru", '软': "ruan", '锐': "rui", '润': "run", '若': "ruo", '弱': "ruo",
	'三': "san", '散': "san", '扫': "sao", '色': "se", '森': "sen", '删': "shan", '山': "shan", '闪': "shan", '善': "shan", '商': "shang", '上': "shang", '尚': "shang", '烧': "shao", '少': "shao", '绍': "shao", '设': "she", '社': "she", '射': "she", '涉': "she", '摄': "she", '申': "shen", '伸': "shen", '身': "shen", '深': "shen", '神': "shen", '审': "shen", '甚': "shen", '慎': "shen", '升': "sheng", '生': "sheng", '声': "sheng", '省': "sheng", '圣': "sheng", '胜': "sheng", '剩': "sheng", '师': "shi", '失': "shi", '施': "shi", '十': "shi", '石': "shi", '时': "shi", '识': "shi", '实': "shi", '食': "shi", '史': "shi", '使': "shi", '始': "shi", '士': "shi", '氏': "shi", '世': "shi", '市': "shi", '示': "shi", '式': "shi", '事': "shi", '试': "shi", '视': "shi", '室': "shi", '是': "shi", '适': "shi", '释': "shi", '收': "shou", '手': "shou", '守': "shou", '首': "shou", '寿': "shou", '受': "shou", '授': "shou", '售': "shou", '书': "shu", '输': "shu", '疏': "shu", '熟': "shu", '暑': "shu", '署': "shu", '属': "shu", '术': "shu", '束': "shu", '述': "shu", '树': "shu", '竖': "shu", '数': "shu", '刷': "shua", '双': "shuang", '水': "shui", '税': "shui", '顺': "shun", '瞬': "shun", '说': "shuo", '硕': "shuo", '司': "si", '丝': "si", '私': "si", '思': "si", '死': "si", '四': "si", '似': "si", '松': "song", '宋': "song", '送': "song", '搜': "sou", '苏': "su", '俗': "su", '诉': "su", '速': "su", '宿': "su", '素': "su", '塑': "su", '算': "suan", '虽': "sui", '随': "sui", '岁': "sui", '碎': "sui", '孙': "sun", '损': "sun", '缩': "suo", '所': "suo", '索': "suo", '锁': "suo",
	'他': "ta", '她': "ta", '它': "ta", '塔': "ta", '台': "tai", '太': "tai", '态': "tai", '泰': "tai", '谈': "tan", '弹': "tan", '探': "tan", '碳': "tan", '汤': "tang", '唐': "tang", '堂': "tang", '涛': "tao", '逃': "tao", '陶': "tao", '讨': "tao", '套': "tao", '特': "te", '腾': "teng", '梯': "ti", '提': "ti", '题': "ti", '体': "ti", '替': "ti", '天': "tian", '添': "tian", '田': "tian", '填': "tian", '条': "tiao", '跳': "tiao", '贴': "tie", '铁': "tie", '听': "ting", '厅': "ting", '停': "ting", '庭': "ting", '挺': "ting", '通': "tong", '同': "tong", '铜': "tong", '童': "tong", '统': "tong", '痛': "tong", '头': "tou", '投': "tou", '透': "tou", '突': "tu", '图': "tu", '徒': "tu", '涂': "tu", '途': "tu", '土': "tu", '团': "tuan", '推': "tui", '退': "tui", '吞': "tun", '托': "tuo", '拖': "tuo", '脱': "tuo", '拓': "tuo",
	'瓦': "wa", '挖': "wa", '外': "wai", '弯': "wan", '湾': "wan", '完': "wan", '玩': "wan", '顽': "wan", '晚': "wan", '万': "wan", '汪': "wang", '王': "wang", '网': "wang", '往': "wang", '望': "wang", '忘': "wang", '危': "wei", '威': "wei", '微': "wei", '为': "wei", '违': "wei", '围': "wei", '唯': "wei", '维': "wei", '伟': "wei", '伪': "wei", '尾': "wei", '委': "wei", '卫': "wei", '未': "wei", '位': "wei", '味': "wei", '谓': "wei", '温': "wen", '文': "wen", '纹': "wen", '闻': "wen", '稳': "wen", '问': "wen", '我': "wo", '握': "wo", '乌': "wu", '污': "wu", '屋': "wu", '无': "wu", '吴': "wu", '五': "wu", '午': "wu", '武': "wu", '舞': "wu", '务': "wu", '物': "wu", '误': "wu", '悟': "wu",
	'西': "xi", '吸': "xi", '希': "xi", '析': "xi", '息': "xi", '悉': "xi", '惜': "xi", '稀': "xi", '习': "xi", '席': "xi", '袭': "xi", '洗': "xi", '喜': "xi", '戏': "xi", '系': "xi", '细': "xi", '隙': "xi", '下': "xia", '夏': "xia", '先': "xian", '仙': "xian", '纤': "xian", '鲜': "xian", '闲': "xian", '弦': "xian", '贤': "xian", '显': "xian", '险': "xian", '现': "xian", '县': "xian", '限': "xian", '线': "xian", '宪': "xian", '陷': "xian", '献': "xian", '乡': "xiang", '相': "xiang", '香': "xiang", '箱': "xiang", '详': "xiang", '祥': "xiang", '享': "xiang", '响': "xiang", '想': "xiang", '向': "xiang", '巷': "xiang", '项': "xiang", '象': "xiang", '像': "xiang", '消': "xiao", '销': "xiao", '小': "xiao", '晓': "xiao", '孝': "xiao", '肖': "xiao", '效': "xiao", '笑': "xiao", '些': "xie", '协': "xie", '斜': "xie", '携': "xie", '写': "xie", '泄': "xie", '谢': "xie", '心': "xin", '辛': "xin", '欣': "xin", '新': "xin", '薪': "xin", '信': "xin", '兴': "xing", '星': "xing", '刑': "xing", '形': "xing", '型': "xing", '醒': "xing", '幸': "xing", '性': "xing", '姓': "xing", '兄': "xiong", '雄': "xiong", '休': "xiu", '修': "xiu", '秀': "xiu", '袖': "xiu", '须': "xu", '虚': "xu", '需': "xu", '徐': "xu", '许': "xu", '序': "xu", '叙': "xu", '绪': "xu", '续': "xu", '宣': "xuan", '悬': "xuan", '旋': "xuan", '选': "xuan", '炫': "xuan", '削': "xue", '学': "xue", '雪': "xue", '血': "xue", '寻': "xun", '巡': "xun", '询': "xun", '循': "xun", '训': "xun", '讯': "xun", '迅': "xun",
	'压': "ya", '押': "ya", '雅': "ya", '亚': "ya", '烟': "yan", '延': "yan", '严': "yan", '言': "yan", '岩': "yan", '沿': "yan", '研': "yan", '盐': "yan", '颜': "yan", '掩': "yan", '眼': "yan", '演': "yan", '厌': "yan", '验': "yan", '焰': "yan", '燕': "yan", '央': "yang", '扬': "yang", '羊': "yang", '阳': "yang", '杨': "yang", '洋': "yang", '仰': "yang", '养': "yang", '氧': "yang", '样': "yang", '邀': "yao", '腰': "yao", '摇': "yao", '遥': "yao", '咬': "yao", '药': "yao", '要': "yao", '耀': "yao", '耶': "ye", '爷': "ye", '也': "ye", '冶': "ye", '野': "ye", '业': "ye", '叶': "ye", '页': "ye", '夜': "ye", '液': "ye", '一': "yi", '伊': "yi", '衣': "yi", '医': "yi", '依': "yi", '仪': "yi", '宜': "yi", '遗': "yi", '移': "yi", '疑': "yi", '乙': "yi", '已': "yi", '以': "yi", '倚': "yi", '椅': "yi", '亿': "yi", '义': "yi", '艺': "yi", '议': "yi", '亦': "yi", '异': "yi", '抑': "yi", '译': "yi", '易': "yi", '益': "yi", '意': "yi", '溢': "yi", '毅': "yi", '翼': "yi", '因': "yin", '阴': "yin", '音': "yin", '银': "yin", '引': "yin", '饮': "yin", '隐': "yin", '印': "yin", '应': "ying", '英': "ying", '营': "ying", '迎': "ying", '盈': "ying", '影': "ying", '映': "ying", '硬': "ying", '拥': "yong", '庸': "yong", '永': "yong", '咏': "yong", '泳': "yong", '勇': "yong", '涌': "yong", '用': "yong", '优': "you", '忧': "you", '悠': "you", '尤': "you", '由': "you", '邮': "you", '犹': "you", '油': "you", '游': "you", '友': "you", '有': "you", '又': "you", '右': "you", '幼': "you", '诱': "you", '于': "yu", '余': "yu", '鱼': "yu", '娱': "yu", '渔': "yu", '愉': "yu", '与': "yu", '予': "yu", '宇': "yu", '羽': "yu", '雨': "yu", '语': "yu", '玉': "yu", '育': "yu", '域': "yu", '欲': "yu", '遇': "yu", '御': "yu", '裕': "yu", '预': "yu", '元': "yuan", '园': "yuan", '员': "yuan", '原': "yuan", '圆': "yuan", '援': "yuan", '缘': "yuan", '源': "yuan", '远': "yuan", '怨': "yuan", '院': "yuan", '愿': "yuan", '约': "yue", '月': "yue", '岳': "yue", '悦': "yue", '阅': "yue", '跃': "yue", '越': "yue", '云': "yun", '匀': "yun", '允': "yun", '运': "yun", '蕴': "yun", '韵': "yun",
	'杂': "za", '灾': "zai", '栽': "zai", '载': "zai", '宰': "zai", '再': "zai", '在': "zai", '咱': "zan", '暂': "zan", '赞': "zan", '脏': "zang", '藏': "zang", '遭': "zao", '早': "zao", '枣': "zao", '造': "zao", '噪': "zao", '燥': "zao", '则': "ze", '责': "ze", '择': "ze", '泽': "ze", '贼': "zei", '怎': "zen", '增': "zeng", '赠': "zeng", '扎': "zha", '摘': "zhai", '窄': "zhai", '债': "zhai", '占': "zhan", '战': "zhan", '站': "zhan", '栈': "zhan", '展': "zhan", '张': "zhang", '章': "zhang", '掌': "zhang", '涨': "zhang", '丈': "zhang", '帐': "zhang", '账': "zhang", '障': "zhang", '招': "zhao", '昭': "zhao", '找': "zhao", '召': "zhao", '兆': "zhao", '赵': "zhao", '照': "zhao", '罩': "zhao", '折': "zhe", '哲': "zhe", '者': "zhe", '这': "zhe", '浙': "zhe", '针': "zhen", '侦': "zhen", '珍': "zhen", '真': "zhen", '诊': "zhen", '枕': "zhen", '阵': "zhen", '振': "zhen", '震': "zhen", '镇': "zhen", '争': "zheng", '征': "zheng", '挣': "zheng", '睁': "zheng", '整': "zheng", '正': "zheng", '证': "zheng", '政': "zheng", '症': "zheng", '郑': "zheng", '之': "zhi", '支': "zhi", '只': "zhi", '汁': "zhi", '芝': "zhi", '枝': "zhi", '知': "zhi", '织': "zhi", '肢': "zhi", '脂': "zhi", '执': "zhi", '直': "zhi", '值': "zhi", '职': "zhi", '植': "zhi", '殖': "zhi", '止': "zhi", '旨': "zhi", '址': "zhi", '纸': "zhi", '指': "zhi", '至': "zhi", '志': "zhi", '制': "zhi", '质': "zhi", '治': "zhi", '致': "zhi", '智': "zhi", '滞': "zhi", '置': "zhi", '中': "zhong", '忠': "zhong", '终': "zhong", '钟': "zhong", '肿': "zhong", '种': "zhong", '仲': "zhong", '众': "zhong", '州': "zhou", '舟': "zhou", '周': "zhou", '洲': "zhou", '轴': "zhou", '昼': "zhou", '骤': "zhou", '朱': "zhu", '珠': "zhu", '诸': "zhu", '猪': "zhu", '竹': "zhu", '逐': "zhu", '主': "zhu", '煮': "zhu", '嘱': "zhu", '住': "zhu", '助': "zhu", '注': "zhu", '驻': "zhu", '柱': "zhu", '祝': "zhu", '著': "zhu", '筑': "zhu", '铸': "zhu", '抓': "zhua", '专': "zhuan", '砖': "zhuan", '转': "zhuan", '撰': "zhuan", '装': "zhuang", '庄': "zhuang", '壮': "zhuang", '状': "zhuang", '撞': "zhuang", '追': "zhui", '准': "zhun", '捉': "zhuo", '桌': "zhuo", '卓': "zhuo", '拙': "zhuo", '着': "zhuo", '琢': "zhuo", '咨': "zi", '姿': "zi", '资': "zi", '滋': "zi", '子': "zi", '紫': "zi", '字': "zi", '自': "zi", '宗': "zong", '综': "zong", '棕': "zong", '踪': "zong", '总': "zong", '纵': "zong", '走': "zou", '奏': "zou", '租': "zu", '足': "zu", '族': "zu", '阻': "zu", '组': "zu", '祖': "zu", '钻': "zuan", '嘴': "zui", '最': "zui", '罪': "zui", '尊': "zun", '遵': "zun", '左': "zuo", '佐': "zuo", '作': "zuo", '坐': "zuo", '座': "zuo", '做': "zuo",
}

// docxSettingsElementOrder 映射ECMA-376 CT_Settings标准子元素严格顺序权重
var docxSettingsElementOrder = map[string]int{
	"writeProtection":                     10,
	"view":                                20,
	"zoom":                                30,
	"removePersonalInformation":           40,
	"removeDateAndTime":                   50,
	"doNotDisplayPageBoundaries":          60,
	"displayBackgroundShape":              70,
	"printPostScriptOverText":             80,
	"printFractionalCharacterWidth":       90,
	"printFormsData":                      100,
	"embedTrueTypeFonts":                  110,
	"embedSystemFonts":                    120,
	"saveSubsetFonts":                     130,
	"saveFormsData":                       140,
	"mirrorMargins":                       150,
	"alignBordersAndEdges":                160,
	"bordersDoNotSurroundHeader":          170,
	"bordersDoNotSurroundFooter":          180,
	"gutterAtTop":                         190,
	"hideSpellingErrors":                  200,
	"hideGrammaticalErrors":               210,
	"activeWritingStyle":                  220,
	"proofState":                          230,
	"formsDesign":                         240,
	"attachedTemplate":                    250,
	"linkStyles":                          260,
	"stylePaneFormatFilter":               270,
	"stylePaneSortMethod":                 280,
	"documentType":                        290,
	"mailMerge":                           300,
	"revisionView":                        310,
	"trackRevisions":                      320,
	"doNotTrackMoves":                     330,
	"doNotTrackFormatting":                340,
	"documentProtection":                  350,
	"autoFormatOverride":                  360,
	"styleLockTheme":                      370,
	"styleLockQFSet":                      380,
	"defaultTabStop":                      390,
	"autoHyphenation":                     400,
	"consecutiveHyphenLimit":              410,
	"hyphenationZone":                     420,
	"doNotHyphenateCaps":                  430,
	"showEnvelope":                        440,
	"summaryLength":                       450,
	"clickAndTypeStyle":                   460,
	"defaultTableStyle":                   470,
	"evenAndOddHeaders":                   480,
	"bookFoldRevPrinting":                 490,
	"bookFoldPrinting":                    500,
	"bookFoldPrintingSheets":              510,
	"drawingGridHorizontalSpacing":        520,
	"drawingGridVerticalSpacing":          530,
	"displayHorizontalDrawingGridEvery":   540,
	"displayVerticalDrawingGridEvery":     550,
	"doNotUseMarginsForDrawingGridOrigin": 560,
	"drawingGridHorizontalOrigin":         570,
	"drawingGridVerticalOrigin":           580,
	"doNotShadeFormData":                  590,
	"noPunctuationKerning":                600,
	"characterSpacingControl":             610,
	"printTwoOnOne":                       620,
	"strictFirstAndLastChars":             630,
	"noLineBreaksAfter":                   640,
	"noLineBreaksBefore":                  650,
	"savePreviewPicture":                  660,
	"doNotValidateAgainstSchema":          670,
	"saveInvalidXml":                      680,
	"ignoreMixedContent":                  690,
	"alwaysShowPlaceholderText":           700,
	"doNotDemarcateInvalidXml":            710,
	"saveXmlDataOnly":                     720,
	"useXSLTWhenSaving":                   730,
	"saveThroughXslt":                     740,
	"showXMLTags":                         750,
	"alwaysMergeEmptyNamespace":           760,
	"updateFields":                        770,
	"hdrShapeDefaults":                    780,
	"footnotePr":                          790,
	"endnotePr":                           800,
	"compat":                              810,
	"docVars":                             820,
	"rsids":                               830,
	"mathPr":                              840,
	"uiCompat97To2003":                    850,
	"attachedSchema":                      860,
	"themeFontLang":                       870,
	"clrSchemeMapping":                    880,
	"doNotIncludeSubdocsInStats":          890,
	"doNotAutoCompressPictures":           900,
	"forceUpgrade":                        910,
	"captions":                            920,
	"readModeInkLockDown":                 930,
	"smartTagType":                        940,
	"schemaLibrary":                       950,
	"shapeDefaults":                       960,
	"doNotEmbedSmartTags":                 970,
	"decimalSymbol":                       980,
	"listSeparator":                       990,
}

// WordMailMergeCleanupOptions 配置邮件合并（ExecuteMailMerge/ExecuteMailMergeWithRegions/ExecuteMailMergeStream）执行后的空段、未用区域、未用域与容器域自动清理策略
type WordMailMergeCleanupOptions struct {
	RemoveEmptyParagraphs  bool
	RemoveUnusedRegions    bool
	RemoveUnusedFields     bool
	RemoveContainingFields bool
}

// WordFieldMergingArgs 封装邮件合并（ExecuteMailMerge/ExecuteMailMergeWithRegions/ExecuteMailMergeStream）单字段回调的上下文与自定义替换输出
type WordFieldMergingArgs struct {
	FieldName         string
	DocumentFieldName string
	FieldValue        any
	Text              string
	Image             *WordImage
	Run               *WordRun
	RecordIndex       int
	Handled           bool
}

// WordFieldMergingFunc 定义邮件合并（ExecuteMailMerge/ExecuteMailMergeWithRegions/ExecuteMailMergeStream）过程中拦截并定制单字段合并结果的回调函数类型
type WordFieldMergingFunc func(args *WordFieldMergingArgs)

// WordMailMergeOptions 配置ExecuteMailMerge、ExecuteMailMergeWithRegions与ExecuteMailMergeStream通用的邮件合并清理策略与字段合并回调
type WordMailMergeOptions struct {
	Cleanup WordMailMergeCleanupOptions
	OnField WordFieldMergingFunc
}

// docxWriteFieldPart 表示拆分后的纯文本片段或动态域指令片段
type docxWriteFieldPart struct {
	text  string
	instr string
}

// docxWriteNumDef 记录写出word/numbering.xml时的单级或多级自动编号列表定义
type docxWriteNumDef struct {
	id           int
	abstractID   int
	multiLevel   bool
	numStyleLink string
	styleLink    string
	levels       []WordListLevel
	overrides    []WordListLevelOverride
}

// docxPicBulletItem 记录word/numbering.xml中需要写出的图片项目符号条目
type docxPicBulletItem struct {
	id  int
	rid string
	wPt float64
	hPt float64
}

// docxTOCSwitchSpec 保存从TOC域指令解析出的级别范围、样式映射、TC类型、省略页码、图表题注、书签范围、页码分隔符与SEQ编号前缀开关
type docxTOCSwitchSpec struct {
	minLevel       int
	maxLevel       int
	customStyles   map[string]int
	tcType         string
	useTC          bool
	tcMinLevel     int
	tcMaxLevel     int
	omitPageMin    int
	omitPageMax    int
	omitAllPages   bool
	seqLabel       string
	captionNoLabel string
	bookmarkScope  string
	pageSep        string
	seqPrefix      string
	seqSep         string
	hasHyperlink   bool
	rawInstr       string
}

// docxTOCHeadingEntry 保存目录缓存生成期间收集的标题文本、级别、书签名、估算或精确页码、编号前缀与页码省略标记
type docxTOCHeadingEntry struct {
	title     string
	level     int
	bookmark  string
	page      int
	seqPrefix string
	omitPage  bool
}

// docxIndexSwitchSpec 保存从INDEX域指令解析出的多栏数、分隔符、字母标题模板、连续排、类型筛选、语言码与注音排序开关
type docxIndexSwitchSpec struct {
	columns    int
	entrySep   string
	pageSep    string
	rangeSep   string
	headingFmt string
	runIn      bool
	entryType  string
	lcid       string
	hasYomi    bool
	rawInstr   string
}

// docxTaskWriteEntry 保存写出word/tasks.xml所需的单条批注任务与锚点归属元数据
type docxTaskWriteEntry struct {
	durableID  string
	dateUTC    string
	author     string
	userID     string
	providerID string
	task       *WordCommentTask
}

// docxWriterState 维护单次DOCX整包序列化期间的部件关系、源包增量保真、图片去重、图表、SmartArt、修订、页眉页脚、跨段批注书签、字体与列表编号状态
type docxWriterState struct {
	ow                  *opcWriter
	srcPkg              *opcPackage
	nextDocPrID         int
	nextMediaID         int
	nextChartID         int
	nextEmbedID         int
	nextSmartArtID      int
	nextHeaderID        int
	nextFooterID        int
	nextBookmarkID      int
	nextRevID           int
	nextFontID          int
	nextControlID       int
	nextAltChunkID      int
	nextContentPartID   int
	nextParaID          uint32
	partRelSeq          map[string]int
	partRelCache        map[string]string
	reservedRelIDs      map[string]map[string]bool
	scannedSrcRels      map[string]bool
	mediaCache          map[string]string
	copiedSrcParts      map[string]string
	baseNumID           int
	baseAbstractID      int
	numDefs             []docxWriteNumDef
	numByListID         map[int]int
	activeAutoListKey   string
	activeAutoListNumID int
	hfRIDCache          map[*WordHeaderFooter]string
	commentReplies      map[int][]int
	commentParaIDs      []string
	usedCommentParaIDs  map[string]bool
	usedDurableIDs      map[string]bool
	emittedComments     map[int]bool
	activeComments      map[int]bool
	activeBookmarks     map[string]int
	commentEndPara      map[int]*WordParagraph
	effHeader           *WordHeaderFooter
	effFirstHeader      *WordHeaderFooter
	effEvenHeader       *WordHeaderFooter
	effFooter           *WordHeaderFooter
	effFirstFooter      *WordHeaderFooter
	effEvenFooter       *WordHeaderFooter
	bookmarkEndPara     map[string]*WordParagraph
	bookmarkMeta        map[string]WordBookmark
	people              []WordPerson
	paraAlias           map[*WordParagraph]*WordParagraph
	preserveNumbering   bool
	mergedNumbering     bool
	wroteThemePart      bool
	wroteFontTable      bool
	wroteGlossaryPart   bool
	glossaryPart        string
	wroteCustomXMLParts map[string]bool
	tocExtraBMs         map[*WordParagraph][]string
}

// docxTOCOverrides 保存写出期零整书深拷贝TOC刷新生成的只读覆写块与补充书签映射
type docxTOCOverrides struct {
	secBlocks    map[int][]WordBlock
	paraExtraBMs map[*WordParagraph][]string
	extraDocBMs  []WordBookmark
}

// NewWordDocument 创建包含单个标准A4节（595.28x841.89pt与Word默认边距）的空白WordDocument
// 返回: *WordDocument 新建文档实例
func NewWordDocument() *WordDocument {
	sec := docxDefaultSection()
	return &WordDocument{
		Properties: DocumentProperties{Application: "xiaoqidun/ooxgo"},
		Sections:   []*WordSection{&sec},
	}
}

// docxNormalizeSection 为零值页面尺寸与边距补全标准A4默认参数
// 入参: sec 原始节配置
// 返回: WordSection 补全默认几何参数后的节配置
func docxNormalizeSection(sec WordSection) WordSection {
	if sec.PageWidth <= 0 {
		sec.PageWidth = docxDefaultPageWidth
	}
	if sec.PageHeight <= 0 {
		sec.PageHeight = docxDefaultPageHeight
	}
	if !sec.HasMargins && sec.MarginTop == 0 && sec.MarginBottom == 0 {
		sec.MarginTop = docxDefaultMarginTop
		sec.MarginBottom = docxDefaultMarginBot
	}
	if !sec.HasMargins && sec.MarginLeft <= 0 && sec.MarginRight <= 0 {
		sec.MarginLeft = docxDefaultMarginLeft
		sec.MarginRight = docxDefaultMarginRight
	}
	if !sec.HasHeaderDist && sec.HeaderDist <= 0 {
		sec.HeaderDist = docxDefaultHeaderDist
	}
	if !sec.HasFooterDist && sec.FooterDist <= 0 {
		sec.FooterDist = docxDefaultFooterDist
	}
	return sec
}

// docxFiniteOrZero 过滤NaN与无穷浮点值，非有限值返回0
// 入参: v 浮点数值
// 返回: float64 有限浮点值
func docxFiniteOrZero(v float64) float64 {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return 0
	}
	return v
}

// docxRoundInt64 将有限浮点值安全四舍五入为int64并过滤NaN与无穷值
// 入参: v 浮点数值
// 返回: int64 安全舍入后的整数值
func docxRoundInt64(v float64) int64 {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return 0
	}
	if v > float64(math.MaxInt64/2) {
		return math.MaxInt64 / 2
	}
	if v < float64(math.MinInt64/2) {
		return math.MinInt64 / 2
	}
	return int64(math.Round(v))
}

// docxFormatFloat 将有限浮点值按指定小数位格式化为字符串并过滤NaN与无穷值
// 入参: v 浮点数值, prec 小数位数
// 返回: string 合法数值字符串
func docxFormatFloat(v float64, prec int) string {
	return strconv.FormatFloat(docxFiniteOrZero(v), 'f', prec, 64)
}

// docxPtToTwips 将磅值四舍五入转换为Word整数Twips单位
// 入参: pt 磅值
// 返回: int64 Twips整数值
func docxPtToTwips(pt float64) int64 {
	return docxRoundInt64(pt * twipsPerPt)
}

// docxPtToHalfPt 将磅值四舍五入转换为Word半磅单位
// 入参: pt 磅值
// 返回: int64 半磅整数值
func docxPtToHalfPt(pt float64) int64 {
	return docxRoundInt64(pt * halfPtPerPt)
}

// docxWriteInt 将十进制整数零堆分配写入字节缓冲区
// 入参: b 目标字节缓冲区, v 待写入整数
func docxWriteInt(b *bytes.Buffer, v int64) {
	var tmp [24]byte
	b.Write(strconv.AppendInt(tmp[:0], v, 10))
}

// writeXMLEscaped 将字符串按XML转义规则直接写入目标字节缓冲区并单遍过滤XML 1.0非法控制字符
// 入参: b 目标字节缓冲区, s 待转义字符串
func writeXMLEscaped(b *bytes.Buffer, s string) {
	last := 0
	n := len(s)
	for i := 0; i < n; i++ {
		ch := s[i]
		if ch >= 0x20 && ch != '&' && ch != '<' && ch != '>' && ch != '"' && ch != '\'' && ch != 0xEF {
			continue
		}
		if ch == 0xEF {
			if i+2 < n && s[i+1] == 0xBF && (s[i+2] == 0xBE || s[i+2] == 0xBF) {
				if i > last {
					b.WriteString(s[last:i])
				}
				i += 2
				last = i + 1
			}
			continue
		}
		if ch < 0x20 {
			if ch == '\t' || ch == '\n' || ch == '\r' {
				continue
			}
			if i > last {
				b.WriteString(s[last:i])
			}
			last = i + 1
			continue
		}
		if i > last {
			b.WriteString(s[last:i])
		}
		switch ch {
		case '&':
			b.WriteString("&amp;")
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '"':
			b.WriteString("&quot;")
		case '\'':
			b.WriteString("&apos;")
		}
		last = i + 1
	}
	if last < n {
		b.WriteString(s[last:])
	}
}

// docxColorToHighlight 将高亮背景色匹配至最接近的Word标准16色高亮名称
// 入参: c 目标颜色
// 返回: string 最接近的Word标准高亮色名
func docxColorToHighlight(c gfxgo.Color) string {
	r := int(math.Round(clamp01(float64(c.R)) * 255.0))
	g := int(math.Round(clamp01(float64(c.G)) * 255.0))
	b := int(math.Round(clamp01(float64(c.B)) * 255.0))
	bestName := "yellow"
	bestDist := 1 << 30
	for name, rgb := range docxHighlightColors {
		dr := r - int(rgb[0])
		dg := g - int(rgb[1])
		db := b - int(rgb[2])
		d := dr*dr + dg*dg + db*db
		if d < bestDist {
			bestDist = d
			bestName = name
		}
	}
	return bestName
}

// docxIsHeaderFooterPart 判断指定部件路径是否为页眉或页脚部件
// 入参: part OPC部件路径
// 返回: bool 是否为页眉或页脚部件
func docxIsHeaderFooterPart(part string) bool {
	base := strings.ToLower(path.Base(cleanOPCPartPath(part)))
	return strings.HasPrefix(base, "header") || strings.HasPrefix(base, "footer")
}

// docxIsTOCSDT 判断内容控件是否为TOC目录内容控件（同时兼容isTOC标记与公开TOCInstr字段）
// 入参: sdt 内容控件指针
// 返回: bool 是否为TOC内容控件
func docxIsTOCSDT(sdt *WordSDT) bool {
	return sdt != nil && (sdt.isTOC || strings.TrimSpace(sdt.TOCInstr) != "")
}

// docxUpdateTOCInstrMaxLevel 更新TOC域指令中的\o级别上限以响应显式传入的maxLevel调级请求，仅含\t/\f/\c/\a的非大纲TOC不强行注入\o
// 入参: instr 原TOC域指令字符串, maxLevel 目标最大标题级别（1-9）
// 返回: string 更新级别上限后的TOC域指令字符串
func docxUpdateTOCInstrMaxLevel(instr string, maxLevel int) string {
	lvl := max(1, min(maxLevel, 9))
	trimmed := strings.TrimSpace(instr)
	if trimmed == "" {
		return `TOC \o "1-` + strconv.Itoa(lvl) + `" \h \z \u`
	}
	toks := docxTokenizeFieldInstr(trimmed)
	var out []string
	updated := false
	hasNonOutline := false
	for i := 0; i < len(toks); i++ {
		t := toks[i]
		if len(t) >= 2 && t[0] == '\\' {
			sw := strings.ToLower(t[1:2])
			if sw == "o" {
				lo := 1
				if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
					rawRange := strings.TrimSpace(strings.Trim(toks[i+1], `"'`))
					if dash := strings.IndexByte(rawRange, '-'); dash >= 0 {
						if a, err := strconv.Atoi(strings.TrimSpace(rawRange[:dash])); err == nil && a >= 1 && a <= lvl {
							lo = a
						}
					} else if a, err := strconv.Atoi(rawRange); err == nil && a >= 1 && a <= lvl {
						lo = a
					}
					i++
				}
				out = append(out, `\o`, `"`+strconv.Itoa(lo)+`-`+strconv.Itoa(lvl)+`"`)
				updated = true
				continue
			}
			if sw == "t" || sw == "f" || sw == "c" || sw == "a" {
				hasNonOutline = true
			}
		}
		if strings.ContainsAny(t, " \t") && !(strings.HasPrefix(t, `"`) && strings.HasSuffix(t, `"`)) {
			out = append(out, `"`+t+`"`)
		} else {
			out = append(out, t)
		}
	}
	if !updated {
		if hasNonOutline {
			return trimmed
		}
		if len(out) > 0 {
			res := make([]string, 0, len(out)+2)
			res = append(res, out[0], `\o`, `"1-`+strconv.Itoa(lvl)+`"`)
			res = append(res, out[1:]...)
			out = res
		} else {
			return `TOC \o "1-` + strconv.Itoa(lvl) + `" \h \z \u`
		}
	}
	return strings.Join(out, " ")
}

// docxParseTOCSwitches 解析TOC域指令中的\o、\t、\f、\n与\c开关参数
// 入参: instr 原始TOC域指令字符串, fallbackMax 未指定\o时的默认最大级别
// 返回: docxTOCSwitchSpec 解析后的TOC开关规格
func docxParseTOCSwitches(instr string, fallbackMax int) docxTOCSwitchSpec {
	if fallbackMax <= 0 {
		fallbackMax = 3
	}
	if fallbackMax > 9 {
		fallbackMax = 9
	}
	spec := docxTOCSwitchSpec{
		minLevel: 1,
		maxLevel: fallbackMax,
		rawInstr: strings.TrimSpace(instr),
	}
	if spec.rawInstr == "" {
		spec.rawInstr = `TOC \o "1-` + strconv.Itoa(fallbackMax) + `" \h \z \u`
		spec.hasHyperlink = true
		return spec
	}
	parseRange := func(val string) (int, int, bool) {
		val = strings.TrimSpace(strings.Trim(val, `"'`))
		if val == "" {
			return 0, 0, false
		}
		if idx := strings.IndexByte(val, '-'); idx >= 0 {
			a, errA := strconv.Atoi(strings.TrimSpace(val[:idx]))
			b, errB := strconv.Atoi(strings.TrimSpace(val[idx+1:]))
			if errA == nil && errB == nil && a >= 1 && b >= a {
				return max(a, 1), min(b, 9), true
			}
			return 0, 0, false
		}
		if n, err := strconv.Atoi(val); err == nil && n >= 1 {
			n = min(n, 9)
			return n, n, true
		}
		return 0, 0, false
	}
	toks := docxTokenizeFieldInstr(spec.rawInstr)
	hasO := false
	for i := 0; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		sw := strings.ToLower(t[1:2])
		nextVal := ""
		if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
			nextVal = toks[i+1]
		}
		switch sw {
		case "o":
			if lo, hi, ok := parseRange(nextVal); ok {
				spec.minLevel = lo
				spec.maxLevel = hi
				hasO = true
				i++
			}
		case "t":
			if nextVal != "" {
				if spec.customStyles == nil {
					spec.customStyles = make(map[string]int)
				}
				parts := strings.Split(strings.Trim(nextVal, `"'`), ",")
				for k := 0; k+1 < len(parts); k += 2 {
					sn := strings.ToLower(strings.TrimSpace(parts[k]))
					if lv, err := strconv.Atoi(strings.TrimSpace(parts[k+1])); err == nil && sn != "" && lv >= 1 && lv <= 9 {
						spec.customStyles[sn] = lv
					}
				}
				if !hasO {
					spec.minLevel = 0
					spec.maxLevel = 0
				}
				i++
			}
		case "f":
			spec.useTC = true
			if nextVal != "" {
				spec.tcType = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				i++
			}
			if !hasO && len(spec.customStyles) == 0 {
				spec.minLevel = 0
				spec.maxLevel = 0
			}
		case "n":
			if lo, hi, ok := parseRange(nextVal); ok {
				spec.omitPageMin = lo
				spec.omitPageMax = hi
				i++
			} else {
				spec.omitAllPages = true
			}
		case "c":
			if nextVal != "" {
				spec.seqLabel = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				spec.minLevel = 0
				spec.maxLevel = 0
				i++
			}
		case "a":
			if nextVal != "" {
				spec.captionNoLabel = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				spec.minLevel = 0
				spec.maxLevel = 0
				i++
			}
		case "b":
			if nextVal != "" {
				spec.bookmarkScope = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				i++
			}
		case "p":
			if nextVal != "" {
				spec.pageSep = strings.Trim(nextVal, `"'`)
				i++
			}
		case "s":
			if nextVal != "" {
				spec.seqPrefix = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				i++
			}
		case "d":
			if nextVal != "" {
				spec.seqSep = strings.Trim(nextVal, `"'`)
				i++
			}
		case "h":
			spec.hasHyperlink = true
		case "l":
			if lo, hi, ok := parseRange(nextVal); ok {
				spec.tcMinLevel = lo
				spec.tcMaxLevel = hi
				i++
			}
		}
	}
	if spec.seqPrefix != "" && spec.seqSep == "" {
		spec.seqSep = "-"
	}
	return spec
}

// docxBuildTOCCacheBlocksWithStyles 根据TOC开关规格、标题条目与文档TOC1..TOC9样式定义生成目录缓存块列表
// 入参: entries 目录标题条目切片, title 目录标题文本, spec TOC开关规格, availW 正文可用宽度pt, styles 文档样式定义切片
// 返回: []WordBlock 目录缓存段落块切片
func docxBuildTOCCacheBlocksWithStyles(entries []docxTOCHeadingEntry, title string, spec docxTOCSwitchSpec, availW float64, styles []WordStyleDef) []WordBlock {
	if availW <= 72.0 {
		availW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	styleByLow := make(map[string]*WordStyleDef, len(styles))
	for i := range styles {
		if styles[i].ID != "" {
			styleByLow[strings.ToLower(strings.TrimSpace(styles[i].ID))] = &styles[i]
		}
		if styles[i].Name != "" {
			nk := strings.ToLower(strings.ReplaceAll(strings.TrimSpace(styles[i].Name), " ", ""))
			if _, exists := styleByLow[nk]; !exists {
				styleByLow[nk] = &styles[i]
			}
		}
	}
	lookupTOCStyle := func(id string) *WordStyleDef {
		return styleByLow[strings.ToLower(strings.TrimSpace(id))]
	}
	applyStyleToRun := func(r *WordRun, st *WordStyleDef) {
		if st == nil || st.Run == nil {
			return
		}
		if st.Run.FontFamily != "" {
			r.FontFamily = st.Run.FontFamily
		}
		if st.Run.FontSize > 0 {
			r.FontSize = st.Run.FontSize
		}
		if st.Run.Bold {
			r.Bold = true
		}
		if st.Run.Italic {
			r.Italic = true
		}
		if st.Run.Color != (gfxgo.Color{}) {
			r.Color = st.Run.Color
		}
	}
	instr := strings.TrimSpace(spec.rawInstr)
	if instr == "" {
		maxLvl := spec.maxLevel
		if maxLvl <= 0 {
			maxLvl = 3
		}
		instr = `TOC \o "1-` + strconv.Itoa(min(maxLvl, 9)) + `" \h \z \u`
	}
	var blocks []WordBlock
	if title != "" {
		spec1 := docxWriteHeadingSizes[1]
		titleRun := WordRun{
			Text:       title,
			FontFamily: "Calibri Light",
			FontSize:   16.0,
			Bold:       true,
			Color:      rgb8Color(0x2F, 0x54, 0x96),
		}
		titlePara := &WordParagraph{
			StyleID:     "TOCHeading",
			Align:       "left",
			SpaceBefore: spec1[1],
			SpaceAfter:  spec1[2],
			KeepNext:    true,
		}
		if st := lookupTOCStyle("TOCHeading"); st != nil {
			applyStyleToRun(&titleRun, st)
			if st.Paragraph != nil {
				if st.Paragraph.Align != "" {
					titlePara.Align = st.Paragraph.Align
				}
				if st.Paragraph.SpaceBefore > 0 {
					titlePara.SpaceBefore = st.Paragraph.SpaceBefore
				}
				if st.Paragraph.SpaceAfter > 0 {
					titlePara.SpaceAfter = st.Paragraph.SpaceAfter
				}
			}
		}
		titlePara.Runs = []WordRun{titleRun}
		blocks = append(blocks, WordBlock{Kind: "paragraph", Paragraph: titlePara})
	}
	if len(entries) == 0 {
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID: "TOC1",
				Runs: []WordRun{
					{Text: "目录", FieldInstr: instr, tocFieldRole: "single"},
				},
			},
		})
		return blocks
	}
	for i, ent := range entries {
		lvl := min(max(ent.level, 1), 9)
		sid := "TOC" + strconv.Itoa(lvl)
		st := lookupTOCStyle(sid)
		indent := float64(lvl-1) * 12.0
		spaceBefore := 0.0
		spaceAfter := 3.0
		align := "left"
		var tabs []WordTabStop
		if st != nil && st.Paragraph != nil {
			if st.Paragraph.IndentLeft > 0 || st.Paragraph.ExplicitIndentLeft {
				indent = st.Paragraph.IndentLeft
			}
			if st.Paragraph.SpaceBefore > 0 || st.Paragraph.ExplicitSpaceBefore {
				spaceBefore = st.Paragraph.SpaceBefore
			}
			if st.Paragraph.SpaceAfter > 0 || st.Paragraph.ExplicitSpaceAfter {
				spaceAfter = st.Paragraph.SpaceAfter
			}
			if st.Paragraph.Align != "" {
				align = st.Paragraph.Align
			}
			if len(st.Paragraph.TabStops) > 0 {
				tabs = append([]WordTabStop(nil), st.Paragraph.TabStops...)
			}
		}
		pageStr := strconv.Itoa(max(ent.page, 1))
		if ent.seqPrefix != "" {
			pageStr = ent.seqPrefix + spec.seqSep + pageStr
		}
		linkURI := ""
		pageRefInstr := "PAGEREF " + ent.bookmark
		if spec.hasHyperlink {
			linkURI = "#" + ent.bookmark
			pageRefInstr = "PAGEREF " + ent.bookmark + ` \h`
		}
		var runs []WordRun
		if i == 0 {
			runs = append(runs, WordRun{FieldInstr: instr, tocFieldRole: "begin"})
		}
		titleRun := WordRun{
			Text:       ent.title,
			LinkURI:    linkURI,
			FontFamily: "等线",
			FontSize:   10.5,
			Color:      gfxgo.Black,
		}
		applyStyleToRun(&titleRun, st)
		runs = append(runs, titleRun)
		if !ent.omitPage {
			if spec.pageSep != "" {
				sepRun := WordRun{Text: spec.pageSep, LinkURI: linkURI, FontFamily: titleRun.FontFamily, FontSize: titleRun.FontSize, Color: titleRun.Color}
				runs = append(runs, sepRun)
			} else {
				runs = append(runs, WordRun{Tab: true, LinkURI: linkURI})
				if len(tabs) == 0 {
					tabs = []WordTabStop{{Pos: availW, Align: "right", Leader: "dot"}}
				}
			}
			if ent.seqPrefix != "" {
				pfxRun := WordRun{Text: ent.seqPrefix + spec.seqSep, LinkURI: linkURI, FontFamily: "Calibri", FontSize: titleRun.FontSize, Color: titleRun.Color}
				runs = append(runs, pfxRun)
			}
			pgRun := WordRun{
				Text:       strconv.Itoa(max(ent.page, 1)),
				LinkURI:    linkURI,
				FieldInstr: pageRefInstr,
				FontFamily: "Calibri",
				FontSize:   10.5,
				Color:      gfxgo.Black,
			}
			applyStyleToRun(&pgRun, st)
			runs = append(runs, pgRun)
		}
		if i == len(entries)-1 {
			runs = append(runs, WordRun{tocFieldRole: "end"})
		}
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:     sid,
				Align:       align,
				SpaceBefore: spaceBefore,
				SpaceAfter:  spaceAfter,
				IndentLeft:  indent,
				TabStops:    tabs,
				Runs:        runs,
			},
		})
	}
	return blocks
}

// docxParagraphHeadingLevel 提取段落对应的1至9级标题大纲级别（非标题返回0）
// 入参: p 段落指针
// 返回: int 1至9级标题级别，非标题返回0
func docxParagraphHeadingLevel(p *WordParagraph) int {
	if p == nil {
		return 0
	}
	if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
		return p.OutlineLevel
	}
	sid := strings.ToLower(strings.TrimSpace(p.StyleID))
	if strings.HasPrefix(sid, "heading") {
		if n, err := strconv.Atoi(strings.TrimSpace(strings.TrimPrefix(sid, "heading"))); err == nil && n >= 1 && n <= 9 {
			return n
		}
	}
	return 0
}

// docxFormatParaID 将无符号32位整数格式化为8位大写十六进制合法w14:paraId字符串（范围00000001..7FFFFFFF）
// 入参: v 无符号32位标识值
// 返回: string 8位大写十六进制paraId
func docxFormatParaID(v uint32) string {
	v &= 0x7FFFFFFF
	if v == 0 {
		v = 1
	}
	return docxFormatHexUpper(uint64(v), 8)
}

// docxFormatHexUpper 使用栈上固定缓冲将无符号整数零分配格式化为定宽大写十六进制字符串
// 入参: v 待格式化无符号整数, width 目标十六进制字符宽度（<=16）
// 返回: string 补零后的大写十六进制字符串
func docxFormatHexUpper(v uint64, width int) string {
	const hexDigits = "0123456789ABCDEF"
	var buf [16]byte
	if width <= 0 || width > 16 {
		width = 8
	}
	for i := width - 1; i >= 0; i-- {
		buf[i] = hexDigits[v&0xF]
		v >>= 4
	}
	return string(buf[:width])
}

// docxWriteHexUpper 向字节缓冲区直接写入定宽大写十六进制数值以避免临时字符串分配
// 入参: b 目标字节缓冲区, v 待格式化无符号整数, width 目标十六进制宽度（<=16）
func docxWriteHexUpper(b *bytes.Buffer, v uint64, width int) {
	const hexDigits = "0123456789ABCDEF"
	var buf [16]byte
	if width <= 0 || width > 16 {
		width = 8
	}
	for i := width - 1; i >= 0; i-- {
		buf[i] = hexDigits[v&0xF]
		v >>= 4
	}
	b.Write(buf[:width])
}

// docxCommentExtIsConflict 判断单个扩展片段是否属于结构化托管的reactions或task扩展
// 入参: extXML 单个ext元素原始XML字节切片
// 返回: bool 是否为reactions或task冲突扩展
func docxCommentExtIsConflict(extXML []byte) bool {
	sc := acquireXMLScanner(extXML)
	defer releaseXMLScanner(sc)
	isRoot := true
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if isRoot {
			isRoot = false
			uri := strings.ToUpper(strings.TrimSpace(sc.attrValue("w16:uri")))
			if uri == "" {
				uri = strings.ToUpper(strings.TrimSpace(sc.attrValue("uri")))
			}
			if uri == docxExtURICommentReactions {
				return true
			}
			continue
		}
		switch strings.ToLower(string(sc.local)) {
		case "reactions", "reaction", "task", "commenttask":
			return true
		}
	}
	return false
}

// docxEncodeReactionType 将批注表情反应类型规范化为Microsoft [MS-OREACTXML]合法正整数reactionType(xsd:int)
// 入参: raw 原始反应类型文本（支持"1"或"like"/"heart"等常用名）
// 返回: string 合法正整数反应类型字符串
func docxEncodeReactionType(raw string) string {
	s := strings.TrimSpace(raw)
	if s == "" {
		return ""
	}
	if v, err := strconv.ParseInt(s, 10, 32); err == nil && v > 0 {
		return strconv.FormatInt(v, 10)
	}
	switch strings.ToLower(s) {
	case "like", "thumbsup", "thumbs_up":
		return "1"
	case "heart", "love":
		return "2"
	case "laugh", "haha":
		return "3"
	case "surprised", "wow":
		return "4"
	case "sad":
		return "5"
	case "angry":
		return "6"
	default:
		return "1"
	}
}

// docxEnsureSTGuid 校验并规范化为大写花括号ST_Guid格式，非法时按种子确定性生成合法ST_Guid
// 入参: raw 候选GUID字符串, seed 确定性生成种子
// 返回: string 合法大写ST_Guid字符串
func docxEnsureSTGuid(raw, seed string) string {
	s := strings.TrimSpace(raw)
	if len(s) == 36 && s[8] == '-' && s[13] == '-' && s[18] == '-' && s[23] == '-' {
		s = "{" + s + "}"
	}
	if len(s) == 38 && s[0] == '{' && s[37] == '}' && s[9] == '-' && s[14] == '-' && s[19] == '-' && s[24] == '-' {
		valid := true
		for i := 1; i < 37; i++ {
			if i == 9 || i == 14 || i == 19 || i == 24 {
				continue
			}
			c := s[i]
			if !((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f')) {
				valid = false
				break
			}
		}
		if valid {
			return strings.ToUpper(s)
		}
	}
	return strings.ToUpper(deterministicOPCItemUUID([]byte(seed), nil))
}

// docxNormalizeUTCDateTime 将候选时间规范化为合法xsd:dateTime UTC字符串（满足Word 365严格Schema校验要求）
// 入参: raw 候选时间文本, fallback 默认回退时间文本
// 返回: string 合法RFC3339 UTC时间字符串
func docxNormalizeUTCDateTime(raw, fallback string) string {
	s := strings.TrimSpace(raw)
	if s != "" {
		for _, layout := range []string{time.RFC3339Nano, time.RFC3339, "2006-01-02T15:04:05", "2006-01-02"} {
			if tm, err := time.Parse(layout, s); err == nil {
				return tm.UTC().Format("2006-01-02T15:04:05Z")
			}
		}
	}
	return fallback
}

// docxExtractNonConflictCommentExts 从原始w16cex:extLst中提取非reactions/task的保留ext片段与额外命名空间声明
// 入参: rawExt 原始保留扩展XML字节切片
// 返回: [][2]string 需保留到extLst根节点的额外xmlns声明, [][]byte 非冲突的ext原始XML片段切片
func docxExtractNonConflictCommentExts(rawExt []byte) ([][2]string, [][]byte) {
	rawExt = stripUTF8BOM(rawExt)
	if len(rawExt) == 0 {
		return nil, nil
	}
	sc := acquireXMLScanner(rawExt)
	defer releaseXMLScanner(sc)
	var extraNS [][2]string
	var kept [][]byte
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 0 && sc.isLocal("extLst") {
				for _, a := range sc.attrs {
					if bytes.HasPrefix(a.name, []byte("xmlns:")) && !bytes.Equal(a.name, []byte("xmlns:w16cex")) && !bytes.Equal(a.name, []byte("xmlns:w16")) && !bytes.Equal(a.name, []byte("xmlns:cr")) {
						extraNS = append(extraNS, [2]string{string(a.name), decodeXMLText(a.value)})
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
				continue
			}
			if (depth == 0 || depth == 1) && sc.isLocal("ext") {
				raw := sc.captureElementXML()
				if len(raw) > 0 && !docxCommentExtIsConflict(raw) {
					kept = append(kept, bytes.Clone(raw))
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth > 0 {
				depth--
			}
		}
	}
	return extraNS, kept
}

// docxWriteCommentExtMetadataXMLWithRootNS 按Microsoft [MS-OREACTXML]规范写出批注扩展XML并跳过已在根元素声明的第三方xmlns前缀
// 入参: b 目标字节缓冲区, reactions 批注表情反应切片, rawExt 原始保留扩展XML, rootNS 已声明在commentsExtensible根元素上的xmlns映射
func docxWriteCommentExtMetadataXMLWithRootNS(b *bytes.Buffer, reactions []WordCommentReaction, rawExt []byte, rootNS map[string]string) {
	var validReactions []WordCommentReaction
	for _, rx := range reactions {
		if rx.Type != "" {
			validReactions = append(validReactions, rx)
		}
	}
	extraNS, keptExts := docxExtractNonConflictCommentExts(rawExt)
	if len(validReactions) == 0 && len(keptExts) == 0 {
		return
	}
	b.WriteString(`<w16cex:extLst`)
	for _, ns := range extraNS {
		if rootNS != nil && rootNS[ns[0]] == ns[1] {
			continue
		}
		b.WriteByte(' ')
		b.WriteString(ns[0])
		b.WriteString(`="`)
		writeXMLEscaped(b, ns[1])
		b.WriteByte('"')
	}
	b.WriteByte('>')
	for _, ext := range keptExts {
		b.Write(ext)
	}
	if len(validReactions) > 0 {
		b.WriteString(`<w16:ext xmlns:w16="`)
		b.WriteString(docxNSW16)
		b.WriteString(`" w16:uri="`)
		b.WriteString(docxExtURICommentReactions)
		b.WriteString(`"><cr:reactions xmlns:cr="`)
		b.WriteString(docxNSCommentReactions)
		b.WriteString(`">`)
		for _, rx := range validReactions {
			b.WriteString(`<cr:reaction reactionType="`)
			writeXMLEscaped(b, docxEncodeReactionType(rx.Type))
			b.WriteByte('"')
			if len(rx.Users) == 0 {
				b.WriteString(`/>`)
				continue
			}
			b.WriteByte('>')
			for _, u := range rx.Users {
				b.WriteString(`<cr:reactionInfo`)
				if du := docxNormalizeUTCDateTime(u.DateUTC, ""); du != "" {
					b.WriteString(` dateUtc="`)
					writeXMLEscaped(b, du)
					b.WriteByte('"')
				}
				uid := u.UserID
				if uid == "" {
					uid = u.Email
				}
				if uid == "" {
					uid = u.Author
				}
				uname := u.Author
				if uname == "" {
					uname = uid
				}
				uprov := u.ProviderID
				if uprov == "" {
					uprov = "None"
				}
				if uid == "" && uname == "" {
					b.WriteString(`/>`)
					continue
				}
				b.WriteString(`><cr:user userId="`)
				writeXMLEscaped(b, uid)
				b.WriteString(`" userProvider="`)
				writeXMLEscaped(b, uprov)
				b.WriteString(`" userName="`)
				writeXMLEscaped(b, uname)
				b.WriteString(`"/></cr:reactionInfo>`)
			}
			b.WriteString(`</cr:reaction>`)
		}
		b.WriteString(`</cr:reactions></w16:ext>`)
	}
	b.WriteString(`</w16cex:extLst>`)
}

// docxFormatTaskCommentAnchorID 按Microsoft [MS-OTASKXML]规范将8位十六进制批注durableId转换为有符号32位十进制CommentAnchor标识
// 入参: durableID 批注durableId十六进制字符串
// 返回: string 有符号32位十进制标识串（无法按32位十六进制解析时返回原值）
func docxFormatTaskCommentAnchorID(durableID string) string {
	s := strings.TrimSpace(durableID)
	if v, err := strconv.ParseUint(s, 16, 32); err == nil {
		return strconv.FormatInt(int64(int32(uint32(v))), 10)
	}
	return s
}

// docxWriteDocumentTasksXML 按Microsoft [MS-OTASKXML]规范将批注关联任务序列化为word/tasks.xml部件字节
// 入参: b 目标字节缓冲区, entries 批注任务写出条目切片
func docxWriteDocumentTasksXML(b *bytes.Buffer, entries []docxTaskWriteEntry) {
	b.WriteString(docxXMLHeader)
	b.WriteString(`<t:Tasks xmlns:t="`)
	b.WriteString(docxNSTasks)
	b.WriteString(`">`)
	writeAttrUser := func(tag, userID, userName, userProvider string) {
		uid := userID
		if uid == "" {
			uid = userName
		}
		if uid == "" {
			uid = "unknown"
		}
		uname := userName
		if uname == "" {
			uname = uid
		}
		uprov := userProvider
		if uprov == "" {
			uprov = "None"
		}
		b.WriteByte('<')
		b.WriteString(tag)
		b.WriteString(` userId="`)
		writeXMLEscaped(b, uid)
		b.WriteString(`" userName="`)
		writeXMLEscaped(b, uname)
		b.WriteString(`" userProvider="`)
		writeXMLEscaped(b, uprov)
		b.WriteString(`"/>`)
	}
	usedTaskIDs := make(map[string]bool, len(entries))
	for idx, ent := range entries {
		tk := ent.task
		if tk == nil {
			continue
		}
		tid := docxEnsureSTGuid(tk.ID, "task:"+ent.durableID+":"+strconv.Itoa(idx))
		for seq := 1; usedTaskIDs[strings.ToUpper(tid)]; seq++ {
			tid = docxEnsureSTGuid("", "task:"+ent.durableID+":"+strconv.Itoa(idx)+":"+strconv.Itoa(seq))
		}
		usedTaskIDs[strings.ToUpper(tid)] = true
		evTime := docxNormalizeUTCDateTime(ent.dateUTC, "2026-01-01T00:00:00Z")
		b.WriteString(`<t:Task id="`)
		writeXMLEscaped(b, tid)
		b.WriteString(`"><t:Anchor><t:Comment id="`)
		writeXMLEscaped(b, docxFormatTaskCommentAnchorID(ent.durableID))
		b.WriteString(`"/></t:Anchor><t:History>`)
		evSeq := 0
		writeEvent := func(body func()) {
			evSeq++
			evID := docxEnsureSTGuid("", "taskev:"+tid+":"+strconv.Itoa(evSeq))
			b.WriteString(`<t:Event time="`)
			writeXMLEscaped(b, evTime)
			b.WriteString(`" id="`)
			writeXMLEscaped(b, evID)
			b.WriteString(`">`)
			writeAttrUser("t:Attribution", ent.userID, ent.author, ent.providerID)
			body()
			b.WriteString(`</t:Event>`)
		}
		writeEvent(func() {
			b.WriteString(`<t:Create/>`)
		})
		if tk.Title != "" {
			writeEvent(func() {
				b.WriteString(`<t:SetTitle title="`)
				writeXMLEscaped(b, tk.Title)
				b.WriteString(`"/>`)
			})
		}
		for _, u := range tk.AssignedTo {
			uid := u.UserID
			if uid == "" {
				uid = u.Email
			}
			if uid == "" && u.Author == "" {
				continue
			}
			writeEvent(func() {
				writeAttrUser("t:Assign", uid, u.Author, u.ProviderID)
			})
		}
		if tk.StartDate != "" || tk.DueDate != "" {
			sd := docxNormalizeUTCDateTime(tk.StartDate, "")
			dd := docxNormalizeUTCDateTime(tk.DueDate, "")
			if sd != "" || dd != "" {
				if sd != "" && dd != "" && dd < sd {
					dd = sd
				}
				writeEvent(func() {
					b.WriteString(`<t:Schedule`)
					if sd != "" {
						b.WriteString(` startDate="`)
						writeXMLEscaped(b, sd)
						b.WriteByte('"')
					}
					if dd != "" {
						b.WriteString(` dueDate="`)
						writeXMLEscaped(b, dd)
						b.WriteByte('"')
					}
					b.WriteString(`/>`)
				})
			}
		}
		if tk.Progress > 0 && tk.Progress < 100 {
			writeEvent(func() {
				b.WriteString(`<t:Progress percentComplete="`)
				docxWriteInt(b, int64(tk.Progress))
				b.WriteString(`"/>`)
			})
		}
		if tk.Completed || tk.Progress >= 100 {
			writeEvent(func() {
				b.WriteString(`<t:Progress percentComplete="100"/>`)
			})
		}
		if tk.Priority != 0 {
			pri := tk.Priority
			if pri < 0 {
				pri = 0
			} else if pri > 10 {
				pri = 10
			}
			writeEvent(func() {
				b.WriteString(`<t:Priority value="`)
				docxWriteInt(b, int64(pri))
				b.WriteString(`"/>`)
			})
		}
		b.WriteString(`</t:History></t:Task>`)
	}
	b.WriteString(`</t:Tasks>`)
}

// docxIsValidHexParaID 校验字符串是否为合法8位十六进制w14:paraId（范围00000001..7FFFFFFF）并返回大写规范形式
// 入参: s 候选paraId字符串
// 返回: string 8位大写十六进制paraId, bool 是否合法
func docxIsValidHexParaID(s string) (string, bool) {
	s = strings.TrimSpace(s)
	if len(s) != 8 {
		return "", false
	}
	for i := 0; i < 8; i++ {
		c := s[i]
		if !((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f')) {
			return "", false
		}
	}
	v, err := strconv.ParseUint(s, 16, 32)
	if err != nil || v == 0 || v > 0x7FFFFFFF {
		return "", false
	}
	return strings.ToUpper(s), true
}

// docxNormalizeValidDurableID 校验并将候选批注durableId规范化为合法非零8位大写十六进制ST_LongHexNumber
// 入参: s 候选durableId字符串
// 返回: string 8位大写十六进制durableId, bool 是否合法
func docxNormalizeValidDurableID(s string) (string, bool) {
	s = strings.TrimSpace(s)
	if len(s) == 0 || len(s) > 8 {
		return "", false
	}
	for i := 0; i < len(s); i++ {
		c := s[i]
		if !((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f')) {
			return "", false
		}
	}
	v, err := strconv.ParseUint(s, 16, 32)
	if err != nil || v == 0 {
		return "", false
	}
	return docxFormatHexUpper(v, 8), true
}

// docxSplitFieldParts 将包含{PAGE}/{NUMPAGES}/{SECTIONPAGES}/{SECTION}的文本切分为普通文本与标准Word域指令片段
// 入参: text 待拆分文本
// 返回: []docxWriteFieldPart 文本与域指令片段切片
func docxSplitFieldParts(text string) []docxWriteFieldPart {
	tokens := [4]struct{ tok, instr string }{
		{docxFieldPageToken, " PAGE "},
		{docxFieldNumPagesToken, " NUMPAGES "},
		{docxFieldSectionPagesToken, " SECTIONPAGES "},
		{docxFieldSectionToken, " SECTION "},
	}
	hasAny := false
	for _, tk := range tokens {
		if strings.Contains(text, tk.tok) {
			hasAny = true
			break
		}
	}
	if !hasAny {
		return []docxWriteFieldPart{{text: text}}
	}
	var parts []docxWriteFieldPart
	rem := text
	for len(rem) > 0 {
		bestPos := -1
		bestIdx := -1
		for i, tk := range tokens {
			if idx := strings.Index(rem, tk.tok); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				bestPos = idx
				bestIdx = i
			}
		}
		if bestPos < 0 {
			parts = append(parts, docxWriteFieldPart{text: rem})
			break
		}
		if bestPos > 0 {
			parts = append(parts, docxWriteFieldPart{text: rem[:bestPos]})
		}
		parts = append(parts, docxWriteFieldPart{instr: tokens[bestIdx].instr})
		rem = rem[bestPos+len(tokens[bestIdx].tok):]
	}
	return parts
}

// docxInferAutoListSpec 从静态列表标签推断真实自动编号格式（数字或项目符号）
// 入参: label 静态列表标签文本
// 返回: string 编号格式, string 级别文本模板, string 编号后缀类型
func docxInferAutoListSpec(label string) (numFmt, lvlText, suff string) {
	trimmed := strings.TrimRight(label, " \t")
	if trimmed == "" {
		return "", "", ""
	}
	suff = "nothing"
	if strings.HasSuffix(label, "\t") {
		suff = "tab"
	} else if len(trimmed) < len(label) {
		suff = "space"
	}
	if len(trimmed) >= 2 && trimmed[0] >= '1' && trimmed[0] <= '9' {
		sepIdx := -1
		for i := 0; i < len(trimmed); i++ {
			if trimmed[i] >= '0' && trimmed[i] <= '9' {
				continue
			}
			sepIdx = i
			break
		}
		if sepIdx > 0 {
			return "decimal", "%1" + trimmed[sepIdx:], suff
		}
	}
	if strings.HasPrefix(trimmed, "(") && strings.HasSuffix(trimmed, ")") && len(trimmed) > 2 {
		inner := trimmed[1 : len(trimmed)-1]
		isDig := true
		for _, r := range inner {
			if r < '0' || r > '9' {
				isDig = false
				break
			}
		}
		if isDig {
			return "decimal", "(%1)", suff
		}
	}
	return "bullet", trimmed, suff
}

// docxAlgSidFromName 将标准摘要算法名映射为ECMA-376的cryptAlgorithmSid整数值
// 入参: alg 摘要算法名称
// 返回: int ECMA-376算法编号
func docxAlgSidFromName(alg string) int {
	switch strings.ToUpper(strings.TrimSpace(alg)) {
	case "MD5":
		return 3
	case "SHA-1", "SHA1":
		return 4
	case "SHA-256", "SHA256":
		return 12
	case "SHA-384", "SHA384":
		return 13
	default:
		return 14
	}
}

// docxWriteProtectionAttrs 序列化保护哈希的ECMA-376加密算法、迭代次数、摘要与盐值XML属性
// 入参: b 目标字节缓冲区, ph 保护口令哈希结构
func docxWriteProtectionAttrs(b *bytes.Buffer, ph ProtectionHash) {
	if len(ph.Hash) == 0 {
		if ph.LegacyXOR != 0 {
			fmt.Fprintf(b, ` w:password="%04X"`, ph.LegacyXOR)
		}
		return
	}
	sid := docxAlgSidFromName(ph.Algorithm)
	spin := ph.SpinCount
	if spin < 0 {
		spin = 0
	}
	provType := "rsaAES"
	if sid == 3 || sid == 4 {
		provType = "rsaFull"
	}
	b.WriteString(` w:cryptProviderType="`)
	b.WriteString(provType)
	b.WriteString(`" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="`)
	docxWriteInt(b, int64(sid))
	b.WriteString(`" w:cryptSpinCount="`)
	docxWriteInt(b, int64(spin))
	b.WriteByte('"')
	b.WriteString(` w:hash="`)
	b.WriteString(base64.StdEncoding.EncodeToString(ph.Hash))
	b.WriteByte('"')
	if len(ph.Salt) > 0 {
		b.WriteString(` w:salt="`)
		b.WriteString(base64.StdEncoding.EncodeToString(ph.Salt))
		b.WriteByte('"')
	}
}

// docxTOCBlocksHaveRealEntry 判断目录块切片中是否已包含带PAGEREF域的真实目录条目缓存
// 入参: blocks 目录块切片
// 返回: bool 是否存在真实目录条目缓存
func docxTOCBlocksHaveRealEntry(blocks []WordBlock) bool {
	for _, tb := range blocks {
		if docxNormalizeBlockKind(tb) == "paragraph" && tb.Paragraph != nil {
			for _, r := range tb.Paragraph.Runs {
				if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "PAGEREF") {
					return true
				}
			}
		}
	}
	return false
}

// docxTOCBlocksHaveCachedContent 判断目录块切片中是否已包含可保留的缓存条目（PAGEREF域条目或标题段之外的非空静态条目）
// 入参: blocks 目录块切片, title 目录标题文本
// 返回: bool 是否存在可保留的缓存条目
func docxTOCBlocksHaveCachedContent(blocks []WordBlock, title string) bool {
	if docxTOCBlocksHaveRealEntry(blocks) {
		return true
	}
	title = strings.TrimSpace(title)
	for _, tb := range blocks {
		if docxNormalizeBlockKind(tb) != "paragraph" || tb.Paragraph == nil {
			continue
		}
		if txt := strings.TrimSpace(docxParagraphPlainText(tb.Paragraph)); txt != "" && txt != title {
			return true
		}
	}
	return false
}

// docxNeedsColdTOC 判断文档是否存在无缓存条目的TOC目录或开启了打开时域更新且含TOC目录
// 入参: d 文档对象指针
// 返回: bool 是否需要在只读渲染前自动冷启动生成TOC目录
func docxNeedsColdTOC(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for i, blk := range sec.Blocks {
			bk := docxNormalizeBlockKind(blk)
			if bk == "sdt" && docxIsTOCSDT(blk.SDT) {
				if d.UpdateFieldsOnOpen || len(blk.SDT.Blocks) == 0 || !docxTOCBlocksHaveRealEntry(blk.SDT.Blocks) {
					return true
				}
			}
			if bk == "paragraph" && blk.Paragraph != nil {
				hasTOCField := false
				hasPageRef := false
				for _, r := range blk.Paragraph.Runs {
					up := strings.ToUpper(strings.TrimSpace(r.FieldInstr))
					if strings.HasPrefix(up, "TOC") {
						hasTOCField = true
					}
					if strings.HasPrefix(up, "PAGEREF") {
						hasPageRef = true
					}
				}
				if hasTOCField {
					if d.UpdateFieldsOnOpen {
						return true
					}
					if !hasPageRef {
						nextHasTOC := i+1 < len(sec.Blocks) && docxNormalizeBlockKind(sec.Blocks[i+1]) == "paragraph" && sec.Blocks[i+1].Paragraph != nil && strings.HasPrefix(strings.ToUpper(sec.Blocks[i+1].Paragraph.StyleID), "TOC")
						if !nextHasTOC {
							return true
						}
					}
				}
			}
		}
	}
	return false
}

// docxHasIndexOrTOAField 判断文档中是否存在INDEX索引域或TOA引文目录域
// 入参: d 文档对象指针
// 返回: bool 是否存在INDEX或TOA域
func docxHasIndexOrTOAField(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, blk := range sec.Blocks {
			if docxNormalizeBlockKind(blk) == "paragraph" && blk.Paragraph != nil {
				for _, r := range blk.Paragraph.Runs {
					cmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
					if cmd == "INDEX" || cmd == "TOA" {
						return true
					}
				}
			}
		}
	}
	return false
}

// docxParseXEField 解析XE索引项域指令（支持主词:子词、\b、\i、\t交叉引用、\r书签范围、\f类型）
// 入参: instr 原始XE域指令
// 返回: string 主词条, string 子词条, bool 粗体页码, bool 斜体页码, string 交叉引用文本, string 书签范围名, string 索引类型, bool 是否有效XE域
func docxParseXEField(instr string) (mainEntry, subEntry string, bold, italic bool, crossRef, bmRange, entryType string, ok bool) {
	fp := docxParseFieldInstruction(instr)
	if fp.cmd != "XE" || len(fp.args) == 0 {
		return "", "", false, false, "", "", "", false
	}
	raw := strings.TrimSpace(strings.Join(fp.args, " "))
	if raw == "" {
		return "", "", false, false, "", "", "", false
	}
	if idx := strings.IndexByte(raw, ':'); idx >= 0 {
		mainEntry = strings.TrimSpace(raw[:idx])
		subEntry = strings.TrimSpace(raw[idx+1:])
	} else {
		mainEntry = raw
	}
	_, bold = fp.switches[`\b`]
	_, italic = fp.switches[`\i`]
	crossRef = strings.TrimSpace(fp.switches[`\t`])
	bmRange = strings.TrimSpace(fp.switches[`\r`])
	entryType = strings.TrimSpace(fp.switches[`\f`])
	return mainEntry, subEntry, bold, italic, crossRef, bmRange, entryType, mainEntry != ""
}

// docxParseIndexSwitches 解析INDEX域的\c多栏、\e分隔符、\h字母标题、\r连续排、\f类型筛选、\z语言码与\y注音排序开关
// 入参: instr 原始INDEX域指令
// 返回: docxIndexSwitchSpec 索引开关规格
func docxParseIndexSwitches(instr string) docxIndexSwitchSpec {
	spec := docxIndexSwitchSpec{
		columns:  2,
		entrySep: ", ",
		pageSep:  ", ",
		rangeSep: "-",
		rawInstr: strings.TrimSpace(instr),
	}
	fp := docxParseFieldInstruction(instr)
	if cv, ok := fp.switches[`\c`]; ok {
		if n, err := strconv.Atoi(strings.TrimSpace(cv)); err == nil && n >= 1 && n <= 4 {
			spec.columns = n
		}
	}
	if ev, ok := fp.switches[`\e`]; ok {
		spec.entrySep = ev
	}
	if lv, ok := fp.switches[`\l`]; ok {
		spec.pageSep = lv
	}
	if gv, ok := fp.switches[`\g`]; ok {
		spec.rangeSep = gv
	}
	if hv, ok := fp.switches[`\h`]; ok {
		spec.headingFmt = hv
	}
	if _, ok := fp.switches[`\r`]; ok {
		spec.runIn = true
	}
	if fv, ok := fp.switches[`\f`]; ok {
		spec.entryType = strings.TrimSpace(fv)
	}
	if zv, ok := fp.switches[`\z`]; ok {
		spec.lcid = strings.TrimSpace(zv)
	}
	if _, ok := fp.switches[`\y`]; ok {
		spec.hasYomi = true
	}
	return spec
}

// docxIndexLocaleFromLCID 按Word INDEX域\z语言码开关将十进制LCID或语言标签映射为区域标签与排序模式
// 入参: lcid \z开关参数值（如"1033"、"2052"、"1028"）
// 返回: string 区域标签, string 排序模式(unicode/pinyin/stroke), bool 是否解析为明确区域
func docxIndexLocaleFromLCID(lcid string) (string, string, bool) {
	s := strings.TrimSpace(strings.Trim(lcid, `"'`))
	if s == "" {
		return "", "", false
	}
	if n, err := strconv.Atoi(s); err == nil && n > 0 {
		switch n {
		case 1028:
			return "zh-TW", "stroke", true
		case 3076:
			return "zh-HK", "stroke", true
		case 5124:
			return "zh-MO", "stroke", true
		case 133124, 135172:
			return "zh-CN-u-co-stroke", "stroke", true
		case 2052:
			return "zh-CN", "pinyin", true
		case 4100:
			return "zh-SG", "pinyin", true
		case 132100, 197636:
			return "zh-TW", "pinyin", true
		case 1033:
			return "en-US", "unicode", true
		case 2057:
			return "en-GB", "unicode", true
		default:
			if n&0x3FF == 0x04 {
				sub := (n >> 10) & 0x3F
				if sub == 1 || sub == 3 || sub == 5 {
					return "zh-Hant", "stroke", true
				}
				return "zh-Hans", "pinyin", true
			}
			return "", "unicode", true
		}
	}
	return s, docxResolveCollationMode("", s), true
}

// docxIndexUnicodeHeading 生成Unicode字母序索引的分组标题（拉丁折叠大写、数字标点归"#"）
// 入参: r 条目首字符码点
// 返回: string 分组标题
func docxIndexUnicodeHeading(r rune) string {
	if unicode.Is(unicode.Latin, r) && unicode.IsLetter(r) {
		return strings.ToUpper(string(docxFoldLatinBase(r)))
	}
	if unicode.IsDigit(r) || !unicode.IsLetter(r) {
		return "#"
	}
	return string(unicode.ToUpper(r))
}

// docxParseTAField 解析TA引文项域指令（支持\l长引文、\s短引文、\c分类号）
// 入参: instr 原始TA域指令
// 返回: string 长引文文本, string 短引文标识, int 分类号（默认1）, bool 是否有效TA域
func docxParseTAField(instr string) (longCit, shortCit string, category int, ok bool) {
	fp := docxParseFieldInstruction(instr)
	if fp.cmd != "TA" {
		return "", "", 0, false
	}
	longCit = strings.TrimSpace(fp.switches[`\l`])
	shortCit = strings.TrimSpace(fp.switches[`\s`])
	if longCit == "" {
		longCit = shortCit
	}
	if longCit == "" && len(fp.args) > 0 {
		longCit = strings.TrimSpace(strings.Join(fp.args, " "))
	}
	category = 1
	if cv, okc := fp.switches[`\c`]; okc {
		if n, err := strconv.Atoi(strings.TrimSpace(cv)); err == nil && n >= 1 && n <= 16 {
			category = n
		}
	}
	return longCit, shortCit, category, longCit != ""
}

// docxFormatSortedPageList 将1基页码集合去重排序并把3个及以上连续页码合并为起止区间串
// 入参: pages 原始页码切片, pageSep 页码分隔符, rangeSep 区间连字符
// 返回: string 格式化后的页码列表文本
func docxFormatSortedPageList(pages []int, pageSep, rangeSep string) string {
	if len(pages) == 0 {
		return ""
	}
	cp := append([]int(nil), pages...)
	sort.Ints(cp)
	uniq := cp[:0]
	for _, p := range cp {
		if p > 0 && (len(uniq) == 0 || uniq[len(uniq)-1] != p) {
			uniq = append(uniq, p)
		}
	}
	if len(uniq) == 0 {
		return ""
	}
	var parts []string
	for i := 0; i < len(uniq); {
		j := i
		for j+1 < len(uniq) && uniq[j+1] == uniq[j]+1 {
			j++
		}
		if j-i >= 2 {
			parts = append(parts, strconv.Itoa(uniq[i])+rangeSep+strconv.Itoa(uniq[j]))
		} else {
			for k := i; k <= j; k++ {
				parts = append(parts, strconv.Itoa(uniq[k]))
			}
		}
		i = j + 1
	}
	return strings.Join(parts, pageSep)
}

// docxHasTOCSDT 判断文档中是否包含任意需要刷新页码缓存的TOC内容控件或裸TOC域
// 入参: d 文档对象指针
// 返回: bool 是否包含TOC目录
func docxHasTOCSDT(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, blk := range sec.Blocks {
			bk := docxNormalizeBlockKind(blk)
			if bk == "sdt" && docxIsTOCSDT(blk.SDT) {
				return true
			}
			if bk == "paragraph" && blk.Paragraph != nil {
				for _, r := range blk.Paragraph.Runs {
					if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
						return true
					}
				}
			}
		}
	}
	return false
}

// docxSectionTitlePg 判断文档节是否应写出<w:titlePg/>开关（尊重解析或显式关闭状态）
// 入参: sec 节配置对象
// 返回: bool 是否开启首页不同页眉页脚
func docxSectionTitlePg(sec WordSection) bool {
	if sec.DifferentFirst {
		return true
	}
	if sec.ExplicitDifferentFirst {
		return false
	}
	return sec.FirstHeader != nil || sec.FirstFooter != nil
}

// docxSectionEvenOdd 判断文档节是否应开启<w:evenAndOddHeaders/>开关（尊重解析或显式关闭状态）
// 入参: sec 节配置对象
// 返回: bool 是否开启奇偶页不同页眉页脚
func docxSectionEvenOdd(sec WordSection) bool {
	if sec.DifferentOddEven {
		return true
	}
	if sec.ExplicitDifferentOddEven {
		return false
	}
	return sec.EvenHeader != nil || sec.EvenFooter != nil
}

// docxBytesEndWithPara 判断序列化后的块级XML字节流末尾是否以合法<w:p>段落元素闭合
// 入参: raw 序列化后的块级XML字节切片
// 返回: bool 末尾是否为段落闭合标签
func docxBytesEndWithPara(raw []byte) bool {
	trimmed := bytes.TrimSpace(raw)
	for bytes.HasSuffix(trimmed, []byte(`</w:sdtContent></w:sdt>`)) {
		trimmed = bytes.TrimSpace(trimmed[:len(trimmed)-len(`</w:sdtContent></w:sdt>`)])
	}
	return bytes.HasSuffix(trimmed, []byte(`</w:p>`)) || bytes.HasSuffix(trimmed, []byte(`<w:p/>`))
}

// docxWriteSectPrBodyNodes 序列化不含页眉页脚引用的节页面与布局子节点（供sectPrChange旧属性快照与sectPr复用）
// 入参: b 目标字节缓冲区, sec 节属性对象
func docxWriteSectPrBodyNodes(b *bytes.Buffer, sec WordSection) {
	if sec.FootnoteProperties != nil {
		docxWriteNotePropsXML(b, "footnotePr", sec.FootnoteProperties)
	}
	if sec.EndnoteProperties != nil {
		docxWriteNotePropsXML(b, "endnotePr", sec.EndnoteProperties)
	}
	if sec.SectionType != "" {
		b.WriteString(`<w:type w:val="`)
		writeXMLEscaped(b, sec.SectionType)
		b.WriteString(`"/>`)
	}
	if sec.PageWidth > 0 || sec.PageHeight > 0 || sec.Landscape {
		pw := sec.PageWidth
		ph := sec.PageHeight
		if pw <= 0 {
			pw = docxDefaultPageWidth
		}
		if ph <= 0 {
			ph = docxDefaultPageHeight
		}
		b.WriteString(`<w:pgSz w:w="`)
		docxWriteInt(b, docxPtToTwips(pw))
		b.WriteString(`" w:h="`)
		docxWriteInt(b, docxPtToTwips(ph))
		b.WriteByte('"')
		if sec.Landscape {
			b.WriteString(` w:orient="landscape"`)
		}
		if sec.PaperCode > 0 {
			b.WriteString(` w:code="`)
			docxWriteInt(b, int64(sec.PaperCode))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.MarginTop != 0 || sec.MarginBottom != 0 || sec.MarginLeft != 0 || sec.MarginRight != 0 || sec.HeaderDist != 0 || sec.FooterDist != 0 || sec.Gutter != 0 {
		b.WriteString(`<w:pgMar w:top="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginTop))
		b.WriteString(`" w:right="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginRight))
		b.WriteString(`" w:bottom="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginBottom))
		b.WriteString(`" w:left="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginLeft))
		b.WriteString(`" w:header="`)
		docxWriteInt(b, docxPtToTwips(sec.HeaderDist))
		b.WriteString(`" w:footer="`)
		docxWriteInt(b, docxPtToTwips(sec.FooterDist))
		b.WriteString(`" w:gutter="`)
		docxWriteInt(b, docxPtToTwips(sec.Gutter))
		b.WriteString(`"/>`)
	}
	if sec.PageBorders != nil {
		pgb := sec.PageBorders
		b.WriteString(`<w:pgBorders`)
		if pgb.OffsetFrom != "" {
			b.WriteString(` w:offsetFrom="`)
			writeXMLEscaped(b, pgb.OffsetFrom)
			b.WriteByte('"')
		}
		if pgb.ZOrder != "" {
			b.WriteString(` w:zOrder="`)
			writeXMLEscaped(b, pgb.ZOrder)
			b.WriteByte('"')
		}
		if pgb.Display != "" {
			b.WriteString(` w:display="`)
			writeXMLEscaped(b, pgb.Display)
			b.WriteByte('"')
		}
		b.WriteString(`>`)
		docxWritePageBorderTag(b, "top", pgb.Borders[0], pgb.Styles[0], pgb.Art[0], pgb.ArtSize[0], pgb.Space[0], pgb.Shadow[0])
		docxWritePageBorderTag(b, "left", pgb.Borders[3], pgb.Styles[3], pgb.Art[3], pgb.ArtSize[3], pgb.Space[3], pgb.Shadow[3])
		docxWritePageBorderTag(b, "bottom", pgb.Borders[2], pgb.Styles[2], pgb.Art[2], pgb.ArtSize[2], pgb.Space[2], pgb.Shadow[2])
		docxWritePageBorderTag(b, "right", pgb.Borders[1], pgb.Styles[1], pgb.Art[1], pgb.ArtSize[1], pgb.Space[1], pgb.Shadow[1])
		b.WriteString(`</w:pgBorders>`)
	}
	if sec.LineNumbers != nil {
		ln := sec.LineNumbers
		b.WriteString(`<w:lnNumType`)
		if ln.CountBy > 0 {
			b.WriteString(` w:countBy="`)
			docxWriteInt(b, int64(ln.CountBy))
			b.WriteByte('"')
		}
		if ln.Start > 0 {
			b.WriteString(` w:start="`)
			docxWriteInt(b, int64(ln.Start-1))
			b.WriteByte('"')
		}
		if ln.Distance > 0 {
			b.WriteString(` w:distance="`)
			docxWriteInt(b, docxPtToTwips(ln.Distance))
			b.WriteByte('"')
		}
		if ln.Restart != "" {
			b.WriteString(` w:restart="`)
			writeXMLEscaped(b, ln.Restart)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.HasPageNumStart || sec.PageNumFormat != "" || sec.PageNumChapStyle > 0 || sec.PageNumChapSep != "" {
		b.WriteString(`<w:pgNumType`)
		if sec.PageNumFormat != "" {
			b.WriteString(` w:fmt="`)
			writeXMLEscaped(b, sec.PageNumFormat)
			b.WriteByte('"')
		}
		if sec.HasPageNumStart {
			b.WriteString(` w:start="`)
			docxWriteInt(b, int64(sec.PageNumStart))
			b.WriteByte('"')
		}
		if sec.PageNumChapStyle >= 1 && sec.PageNumChapStyle <= 9 {
			b.WriteString(` w:chapStyle="`)
			docxWriteInt(b, int64(sec.PageNumChapStyle))
			b.WriteByte('"')
		}
		if sec.PageNumChapSep != "" {
			b.WriteString(` w:chapSep="`)
			writeXMLEscaped(b, sec.PageNumChapSep)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.Columns != nil && (sec.Columns.Count > 1 || len(sec.Columns.Cols) > 1) {
		cols := sec.Columns
		b.WriteString(`<w:cols`)
		if cols.Count > 1 {
			b.WriteString(` w:num="`)
			docxWriteInt(b, int64(cols.Count))
			b.WriteByte('"')
		}
		if cols.Space > 0 {
			b.WriteString(` w:space="`)
			docxWriteInt(b, docxPtToTwips(cols.Space))
			b.WriteByte('"')
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(` w:equalWidth="0"`)
		}
		if cols.Separator {
			b.WriteString(` w:sep="1"`)
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(`>`)
			for _, col := range cols.Cols {
				b.WriteString(`<w:col w:w="`)
				docxWriteInt(b, docxPtToTwips(col.Width))
				b.WriteString(`" w:space="`)
				docxWriteInt(b, docxPtToTwips(col.Space))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:cols>`)
		} else {
			b.WriteString(`/>`)
		}
	}
	if sec.FormProtection {
		b.WriteString(`<w:formProt/>`)
	}
	if sec.VerticalAlign != "" {
		b.WriteString(`<w:vAlign w:val="`)
		writeXMLEscaped(b, sec.VerticalAlign)
		b.WriteString(`"/>`)
	}
	if sec.NoEndnote {
		b.WriteString(`<w:noEndnote/>`)
	}
	if docxSectionTitlePg(sec) {
		b.WriteString(`<w:titlePg/>`)
	}
	if sec.TextDirection != "" {
		b.WriteString(`<w:textDirection w:val="`)
		writeXMLEscaped(b, sec.TextDirection)
		b.WriteString(`"/>`)
	}
	if sec.RTL {
		b.WriteString(`<w:bidi/>`)
	}
	if sec.RTLGutter {
		b.WriteString(`<w:rtlGutter/>`)
	}
	if sec.DocGrid != nil && (sec.DocGrid.LinePitch > 0 || sec.DocGrid.Type != "") {
		b.WriteString(`<w:docGrid`)
		if sec.DocGrid.Type != "" {
			b.WriteString(` w:type="`)
			writeXMLEscaped(b, sec.DocGrid.Type)
			b.WriteByte('"')
		}
		if sec.DocGrid.LinePitch > 0 {
			b.WriteString(` w:linePitch="`)
			docxWriteInt(b, docxPtToTwips(sec.DocGrid.LinePitch))
			b.WriteByte('"')
		}
		if sec.DocGrid.CharSpace != 0 {
			b.WriteString(` w:charSpace="`)
			docxWriteInt(b, docxRoundInt64(sec.DocGrid.CharSpace*4096.0))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
}

// docxWriteRevChangeTag 写出ECMA-376格式或结构属性修订变更标签及其变更前旧属性快照（覆盖rPrChange/pPrChange/tblPrChange/trPrChange/tcPrChange/sectPrChange）
// 入参: b 目标字节缓冲区, tag 变更元素本地名, innerTag 内层属性元素本地名, rev 修订元数据指针
func docxWriteRevChangeTag(b *bytes.Buffer, tag, innerTag string, rev *WordRevision) {
	if rev == nil {
		return
	}
	id := rev.ID
	if id <= 0 {
		id = 1
	}
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteString(` w:id="`)
	docxWriteInt(b, int64(id))
	b.WriteByte('"')
	if rev.Author != "" {
		b.WriteString(` w:author="`)
		writeXMLEscaped(b, rev.Author)
		b.WriteByte('"')
	}
	if rev.Date != "" {
		b.WriteString(` w:date="`)
		writeXMLEscaped(b, rev.Date)
		b.WriteByte('"')
	}
	b.WriteByte('>')
	var inner bytes.Buffer
	switch strings.ToLower(tag) {
	case "rprchange":
		if rev.PrevRun != nil {
			cp := *rev.PrevRun
			cp.FormatRevision = nil
			cp.Revision = nil
			docxWriteRPr(&inner, cp)
		}
	case "pprchange":
		if rev.PrevParagraph != nil {
			cp := *rev.PrevParagraph
			cp.Revision = nil
			if cp.Align != "" {
				cp.ExplicitAlign = true
			}
			var ppr bytes.Buffer
			if cp.StyleID != "" {
				ppr.WriteString(`<w:pStyle w:val="`)
				writeXMLEscaped(&ppr, cp.StyleID)
				ppr.WriteString(`"/>`)
			}
			docxWritePPrBody(&ppr, &cp, false, cp.ListID, cp.ListLevel)
			if ppr.Len() > 0 {
				inner.WriteString(`<w:pPr>`)
				inner.Write(ppr.Bytes())
				inner.WriteString(`</w:pPr>`)
			}
		}
	case "tblprchange":
		if rev.PrevTable != nil {
			cp := *rev.PrevTable
			cp.Revision = nil
			var tpr bytes.Buffer
			if cp.StyleID != "" {
				tpr.WriteString(`<w:tblStyle w:val="`)
				writeXMLEscaped(&tpr, cp.StyleID)
				tpr.WriteString(`"/>`)
			}
			var body bytes.Buffer
			docxWriteStyleTblPr(&body, &cp)
			raw := body.String()
			if strings.HasPrefix(raw, "<w:tblPr>") && strings.HasSuffix(raw, "</w:tblPr>") {
				tpr.WriteString(raw[len("<w:tblPr>") : len(raw)-len("</w:tblPr>")])
			}
			if tpr.Len() > 0 {
				inner.WriteString(`<w:tblPr>`)
				inner.Write(tpr.Bytes())
				inner.WriteString(`</w:tblPr>`)
			}
		}
	case "trprchange":
		if rev.PrevRow != nil {
			pr := rev.PrevRow
			var trp bytes.Buffer
			if pr.GridBefore > 0 {
				trp.WriteString(`<w:gridBefore w:val="`)
				docxWriteInt(&trp, int64(pr.GridBefore))
				trp.WriteString(`"/>`)
			}
			if pr.GridAfter > 0 {
				trp.WriteString(`<w:gridAfter w:val="`)
				docxWriteInt(&trp, int64(pr.GridAfter))
				trp.WriteString(`"/>`)
			}
			if pr.WidthBefore > 0 {
				trp.WriteString(`<w:wBefore w:w="`)
				docxWriteInt(&trp, docxPtToTwips(pr.WidthBefore))
				trp.WriteString(`" w:type="dxa"/>`)
			}
			if pr.WidthAfter > 0 {
				trp.WriteString(`<w:wAfter w:w="`)
				docxWriteInt(&trp, docxPtToTwips(pr.WidthAfter))
				trp.WriteString(`" w:type="dxa"/>`)
			}
			if pr.CantSplit {
				trp.WriteString(`<w:cantSplit/>`)
			}
			if pr.Height > 0 {
				rule := "atLeast"
				if pr.ExactHeight {
					rule = "exact"
				}
				trp.WriteString(`<w:trHeight w:val="`)
				docxWriteInt(&trp, docxPtToTwips(pr.Height))
				trp.WriteString(`" w:hRule="`)
				trp.WriteString(rule)
				trp.WriteString(`"/>`)
			}
			if pr.IsHeader {
				trp.WriteString(`<w:tblHeader/>`)
			}
			if trp.Len() > 0 {
				inner.WriteString(`<w:trPr>`)
				inner.Write(trp.Bytes())
				inner.WriteString(`</w:trPr>`)
			}
		}
	case "tcprchange":
		if rev.PrevCell != nil {
			cp := *rev.PrevCell
			cp.Revision = nil
			var tcp bytes.Buffer
			if cp.WidthPct > 0 {
				tcp.WriteString(`<w:tcW w:w="`)
				docxWriteInt(&tcp, docxRoundInt64(cp.WidthPct*5000.0))
				tcp.WriteString(`" w:type="pct"/>`)
			} else if cp.Width > 0 {
				tcp.WriteString(`<w:tcW w:w="`)
				docxWriteInt(&tcp, docxPtToTwips(cp.Width))
				tcp.WriteString(`" w:type="dxa"/>`)
			}
			if cp.ColSpan > 1 {
				tcp.WriteString(`<w:gridSpan w:val="`)
				docxWriteInt(&tcp, int64(cp.ColSpan))
				tcp.WriteString(`"/>`)
			}
			var body bytes.Buffer
			docxWriteStyleTcPr(&body, &cp)
			raw := body.String()
			if strings.HasPrefix(raw, "<w:tcPr>") && strings.HasSuffix(raw, "</w:tcPr>") {
				tcp.WriteString(raw[len("<w:tcPr>") : len(raw)-len("</w:tcPr>")])
			}
			if tcp.Len() > 0 {
				inner.WriteString(`<w:tcPr>`)
				inner.Write(tcp.Bytes())
				inner.WriteString(`</w:tcPr>`)
			}
		}
	case "sectprchange":
		if rev.PrevSection != nil {
			cp := *rev.PrevSection
			cp.Revision = nil
			var sp bytes.Buffer
			docxWriteSectPrBodyNodes(&sp, cp)
			if sp.Len() > 0 {
				inner.WriteString(`<w:sectPr>`)
				inner.Write(sp.Bytes())
				inner.WriteString(`</w:sectPr>`)
			}
		}
	}
	if inner.Len() > 0 {
		b.Write(inner.Bytes())
	} else {
		b.WriteString(`<w:`)
		b.WriteString(innerTag)
		b.WriteString(`/>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(tag)
	b.WriteByte('>')
}

// docxHasValidEmbeddedFonts 判断文档是否包含至少一条有效的内嵌字体资源
// 入参: d 文档对象指针
// 返回: bool 是否存在有效内嵌字体
func docxHasValidEmbeddedFonts(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, ef := range d.EmbeddedFonts {
		if strings.TrimSpace(ef.Family) != "" && len(ef.Data) > 0 {
			return true
		}
	}
	return false
}

// docxIsPlainSFNT 检测字节切片头部是否为单字面明文TrueType/OpenType/SFNT字体签名（严格排除ttcf集合）
// 入参: data 待检测字体字节切片
// 返回: bool 是否为单字面明文SFNT字体
func docxIsPlainSFNT(data []byte) bool {
	if len(data) < 4 {
		return false
	}
	if data[0] == 0x00 && data[1] == 0x01 && data[2] == 0x00 && data[3] == 0x00 {
		return true
	}
	tag := string(data[:4])
	return tag == "OTTO" || tag == "true"
}

// docxIsTTC 检测字节切片头部是否为TrueType字体集合(ttcf)签名
// 入参: data 待检测字体字节切片
// 返回: bool 是否为TTC字体集合
func docxIsTTC(data []byte) bool {
	return len(data) >= 12 && string(data[:4]) == "ttcf"
}

// docxSelectTTCFaceIndex 按目标字体族名与粗斜体样式从TTC集合中匹配最佳字面索引
// 入参: data TTC字体原始字节, family 目标字体族名, style 目标样式字符串
// 返回: int 选中的零基字面索引
func docxSelectTTCFaceIndex(data []byte, family, style string) int {
	faces, err := basefont.ReadFaces(data)
	if err != nil || len(faces) == 0 {
		return 0
	}
	wantFam := strings.ToLower(strings.TrimSpace(family))
	stLow := strings.ToLower(strings.TrimSpace(style))
	wantBold := strings.Contains(stLow, "bold")
	wantItalic := strings.Contains(stLow, "italic")
	bestIdx := 0
	bestScore := -1
	for _, fi := range faces {
		score := 0
		if wantFam != "" {
			matched := strings.EqualFold(strings.TrimSpace(fi.Family), wantFam) ||
				strings.EqualFold(strings.TrimSpace(fi.TypographicFamily), wantFam) ||
				strings.EqualFold(strings.TrimSpace(fi.FullName), wantFam) ||
				strings.EqualFold(strings.TrimSpace(fi.PostScriptName), wantFam)
			if !matched {
				for _, nm := range fi.Names {
					if strings.EqualFold(strings.TrimSpace(nm), wantFam) {
						matched = true
						break
					}
				}
			}
			if matched {
				score += 100
			} else if strings.Contains(strings.ToLower(fi.FullName), wantFam) || strings.Contains(strings.ToLower(fi.Family), wantFam) {
				score += 40
			}
		}
		if fi.Bold == wantBold {
			score += 20
		}
		if fi.Italic == wantItalic {
			score += 10
		}
		if score > bestScore {
			bestScore = score
			bestIdx = fi.Index
		}
	}
	return bestIdx
}

// docxExtractTTCSingleFace 从TTC字体集合中无损提取指定字面索引并重装为标准单字面SFNT字节
// 入参: data TTC原始字节, faceIndex 零基字面索引
// 返回: []byte 单字面SFNT字节切片, bool 是否提取成功
func docxExtractTTCSingleFace(data []byte, faceIndex int) ([]byte, bool) {
	if !docxIsTTC(data) {
		return nil, false
	}
	cnt, err := basefont.FileCount(data)
	if err != nil || faceIndex < 0 || faceIndex >= cnt {
		return nil, false
	}
	off := int(binary.BigEndian.Uint32(data[12+faceIndex*4:]))
	if off < 0 || off+12 > len(data) {
		return nil, false
	}
	sfntTag := data[off : off+4]
	if !docxIsPlainSFNT(sfntTag) {
		return nil, false
	}
	tables, err := basefont.FileTables(data, faceIndex)
	if err != nil || len(tables) == 0 {
		return nil, false
	}
	tags := make([]string, 0, len(tables))
	for tag := range tables {
		if len(tag) == 4 {
			tags = append(tags, tag)
		}
	}
	sort.Strings(tags)
	numTables := len(tags)
	if numTables == 0 || numTables > 0xFFFF {
		return nil, false
	}
	calcChecksum := func(b []byte) uint32 {
		var sum uint32
		n := len(b)
		for i := 0; i+4 <= n; i += 4 {
			sum += binary.BigEndian.Uint32(b[i : i+4])
		}
		if rem := n % 4; rem > 0 {
			var tail [4]byte
			copy(tail[:], b[n-rem:])
			sum += binary.BigEndian.Uint32(tail[:])
		}
		return sum
	}
	headerSize := 12 + numTables*16
	totalSize := headerSize
	for _, tag := range tags {
		totalSize += (len(tables[tag]) + 3) &^ 3
	}
	out := make([]byte, totalSize)
	copy(out[0:4], sfntTag)
	binary.BigEndian.PutUint16(out[4:6], uint16(numTables))
	maxPow2 := 1
	entrySelector := 0
	for maxPow2*2 <= numTables {
		maxPow2 *= 2
		entrySelector++
	}
	searchRange := maxPow2 * 16
	rangeShift := numTables*16 - searchRange
	binary.BigEndian.PutUint16(out[6:8], uint16(searchRange))
	binary.BigEndian.PutUint16(out[8:10], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[10:12], uint16(rangeShift))
	curOff := headerSize
	headOff := -1
	for i, tag := range tags {
		raw := bytes.Clone(tables[tag])
		if tag == "head" && len(raw) >= 12 {
			raw[8], raw[9], raw[10], raw[11] = 0, 0, 0, 0
			headOff = curOff
		}
		csum := calcChecksum(raw)
		rec := 12 + i*16
		copy(out[rec:rec+4], tag)
		binary.BigEndian.PutUint32(out[rec+4:rec+8], csum)
		binary.BigEndian.PutUint32(out[rec+8:rec+12], uint32(curOff))
		binary.BigEndian.PutUint32(out[rec+12:rec+16], uint32(len(raw)))
		copy(out[curOff:curOff+len(raw)], raw)
		curOff += (len(raw) + 3) &^ 3
	}
	if headOff >= 0 && headOff+12 <= len(out) {
		adj := uint32(0xB1B0AFBA) - calcChecksum(out)
		binary.BigEndian.PutUint32(out[headOff+8:headOff+12], adj)
	}
	return out, true
}

// docxParseStrictODTTFGUID 严格校验并规范化ODTTF混淆GUID，仅接受含完整16字节十六进制密钥的输入
// 入参: raw 原始GUID文本
// 返回: string 规范化大写大括号GUID, [16]byte 16字节密钥数组, bool 是否提取成功
func docxParseStrictODTTFGUID(raw string) (string, [16]byte, bool) {
	var key [16]byte
	clean := strings.TrimSpace(raw)
	if len(clean) >= 2 && clean[0] == '{' && clean[len(clean)-1] == '}' {
		clean = clean[1 : len(clean)-1]
	}
	clean = strings.ReplaceAll(clean, "-", "")
	if len(clean) != 32 {
		return "", key, false
	}
	if _, err := hex.Decode(key[:], []byte(clean)); err != nil {
		return "", key, false
	}
	up := strings.ToUpper(clean)
	formatted := "{" + up[0:8] + "-" + up[8:12] + "-" + up[12:16] + "-" + up[16:20] + "-" + up[20:32] + "}"
	return formatted, key, true
}

// docxNormalizeODTTFGUID 规范化ODTTF字体GUID为标准大写带大括号格式；已有混淆数据遇非严格32位十六进制GUID时绝不覆写派生新密钥
// 入参: raw 原始GUID文本, seed 确定性派生种子字节（仅用于明文SFNT首次派生）
// 返回: string 规范化后的GUID字符串, [16]byte 16字节密钥数组, bool 是否成功
func docxNormalizeODTTFGUID(raw string, seed []byte) (string, [16]byte, bool) {
	if formatted, key, ok := docxParseStrictODTTFGUID(raw); ok {
		return formatted, key, true
	}
	var key [16]byte
	if len(seed) == 0 {
		return "", key, false
	}
	if strings.TrimSpace(raw) != "" && !docxIsPlainSFNT(seed) {
		return "", key, false
	}
	if !docxIsPlainSFNT(seed) && strings.TrimSpace(raw) == "" {
		return "", key, false
	}
	sum := sha256.Sum256(seed)
	copy(key[:], sum[:16])
	key[6] = (key[6] & 0x0F) | 0x40
	key[8] = (key[8] & 0x3F) | 0x80
	up := strings.ToUpper(hex.EncodeToString(key[:]))
	formatted := "{" + up[0:8] + "-" + up[8:12] + "-" + up[12:16] + "-" + up[16:20] + "-" + up[20:32] + "}"
	return formatted, key, true
}

// docxObfuscateODTTF 按ECMA-376 Part 2第14.2.1节将单字面明文SFNT字体前32字节与16字节GUID逆序异或生成标准ODTTF字节
// 入参: data 单字面明文SFNT字体字节切片, guid 可选GUID字符串（为空时确定性生成）
// 返回: []byte 混淆后ODTTF字节切片, string 规范化GUID字符串, bool 是否完成混淆
func docxObfuscateODTTF(data []byte, guid string) ([]byte, string, bool) {
	if !docxIsPlainSFNT(data) || len(data) < 32 {
		return data, strings.TrimSpace(guid), false
	}
	formatted, _, ok := docxNormalizeODTTFGUID(guid, data)
	if !ok {
		return data, strings.TrimSpace(guid), false
	}
	out, err := basefont.ObfuscateODTTF(data, formatted)
	if err != nil {
		return data, strings.TrimSpace(guid), false
	}
	return out, formatted, true
}

// ooxmlCollectXMLTextRunes 从指定XML字节中收集全部<t>/<v>文本节点字符加入用字集合
// 入参: raw XML原始字节, used 已用字符集合
func ooxmlCollectXMLTextRunes(raw []byte, used map[rune]bool) {
	if len(raw) == 0 {
		return
	}
	sc := newXMLScanner(raw)
	inText := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if sc.isLocal("t") || sc.isLocal("v") {
				inText++
			}
		case xmlEnd:
			if (sc.isLocal("t") || sc.isLocal("v")) && inText > 0 {
				inText--
			}
		case xmlText:
			if inText > 0 {
				for _, ch := range sc.textValue() {
					used[ch] = true
				}
			}
		}
	}
}

// ooxmlCollectChartRunes 收集图表标题、坐标轴标题、系列名称、分类标签及透传XML中的全部用字集合
// 入参: ch 图表模型指针, used 已用字符集合
func ooxmlCollectChartRunes(ch *Chart, used map[rune]bool) {
	if ch == nil {
		return
	}
	addStr := func(s string) {
		for _, r := range s {
			used[r] = true
		}
	}
	addStr(ch.Title)
	addStr(ch.CategoryAxis.Title)
	addStr(ch.ValueAxis.Title)
	if ch.SecondaryValueAxis != nil {
		addStr(ch.SecondaryValueAxis.Title)
	}
	for _, ser := range ch.Series {
		addStr(ser.Name)
		for _, cat := range ser.Categories {
			addStr(cat)
		}
		for _, lvl := range ser.CategoryLevels {
			for _, cat := range lvl {
				addStr(cat)
			}
		}
	}
	if len(ch.RawXML) > 0 {
		ooxmlCollectXMLTextRunes(ch.RawXML, used)
	}
}

// ooxmlCollectSmartArtRunes 收集SmartArt资源包中DataXML或DrawingXML的全部文本字符
// 入参: parts SmartArt自包含资源包指针, used 已用字符集合
func ooxmlCollectSmartArtRunes(parts *SmartArtParts, used map[rune]bool) {
	if parts == nil {
		return
	}
	if len(parts.DataXML) > 0 {
		ooxmlCollectXMLTextRunes(parts.DataXML, used)
	} else if len(parts.DrawingXML) > 0 {
		ooxmlCollectXMLTextRunes(parts.DrawingXML, used)
	}
}

// docxCollectRunesFromBlocks 递归收集块切片中全部段落、表格、SDT、Ruby、Math、VML、SmartArt、Chart、形状与列表标签用字集合
// 入参: blocks 文档块切片, used 已用字符集合
func docxCollectRunesFromBlocks(blocks []WordBlock, used map[rune]bool) {
	addStr := func(s string) {
		for _, ch := range s {
			used[ch] = true
		}
	}
	var collectRuns func(runs []WordRun)
	var collectShape func(sh *WordShape)
	collectShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		docxCollectRunesFromBlocks(sh.Blocks, used)
		for _, ch := range sh.Children {
			collectShape(ch)
		}
	}
	collectRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			addStr(r.Text)
			if r.SDT != nil {
				collectRuns(r.SDT.Runs)
			}
			if r.Ruby != nil {
				collectRuns(r.Ruby.Base)
				collectRuns(r.Ruby.RubyText)
			}
			if r.Math != nil {
				addStr(r.Math.PlainText())
			}
			if r.Shape != nil {
				collectShape(r.Shape)
			}
			if r.VML != nil {
				for _, tb := range r.VML.textBoxes {
					docxCollectRunesFromBlocks(tb, used)
				}
				if len(r.VML.RawXML) > 0 {
					ooxmlCollectXMLTextRunes(r.VML.RawXML, used)
				}
			}
			if r.SmartArt != nil {
				if r.SmartArt.Parts != nil {
					ooxmlCollectSmartArtRunes(r.SmartArt.Parts, used)
				} else if r.SmartArt.pkg != nil && r.SmartArt.dataRID != "" {
					srcPart := r.SmartArt.sourcePart
					if srcPart == "" {
						srcPart = "word/document.xml"
					}
					if tgt, ok := r.SmartArt.pkg.resolveRel(srcPart, r.SmartArt.dataRID); ok && tgt != "" {
						if raw, err := r.SmartArt.pkg.readPart(tgt); err == nil {
							ooxmlCollectXMLTextRunes(raw, used)
						}
					}
				}
			}
			if r.Chart != nil && r.Chart.Chart != nil {
				ooxmlCollectChartRunes(r.Chart.Chart, used)
			}
			if len(r.IfTrueRuns) > 0 {
				collectRuns(r.IfTrueRuns)
			}
			if len(r.IfFalseRuns) > 0 {
				collectRuns(r.IfFalseRuns)
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			addStr(p.ListLabel)
			if p.MathPara != nil {
				addStr(p.MathPara.PlainText())
			}
			collectRuns(p.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxCollectRunesFromBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, used)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxCollectRunesFromBlocks(blocks[i].SDT.Blocks, used)
		}
	}
}

// docxCollectDocumentRunes 收集整份Word文档正文、页眉页脚、脚注、尾注与批注中的全部用字集合
// 入参: d Word文档对象
// 返回: map[rune]bool 文档用字集合
func docxCollectDocumentRunes(d *WordDocument) map[rune]bool {
	used := make(map[rune]bool, 128)
	if d == nil {
		return used
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxCollectRunesFromBlocks(sec.Blocks, used)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				docxCollectRunesFromBlocks(hf.Blocks, used)
			}
		}
	}
	for i := range d.Footnotes {
		docxCollectRunesFromBlocks(d.Footnotes[i].Blocks, used)
	}
	for i := range d.Endnotes {
		docxCollectRunesFromBlocks(d.Endnotes[i].Blocks, used)
	}
	for i := range d.Comments {
		docxCollectRunesFromBlocks(d.Comments[i].Blocks, used)
	}
	return used
}

// docxExtractSFNTFontMeta 从明文SFNT字体解析fontTable所需的panose1、charset、family、pitch与sig元信息（不可解析时提供标准默认值）
// 入参: data 字体原始字节切片
// 返回: string panose1十六进制, string charset十六进制, string family族类, string pitch字距类型, [6]string sig六段十六进制
func docxExtractSFNTFontMeta(data []byte) (string, string, string, string, [6]string) {
	panose := "020B0604020202020204"
	charset := "00"
	family := "swiss"
	pitch := "variable"
	sig := [6]string{"E0002EFF", "C000785B", "00000009", "00000000", "000001FF", "00000000"}
	if !docxIsPlainSFNT(data) || len(data) < 12 {
		return panose, charset, family, pitch, sig
	}
	readU16 := func(off int) uint16 {
		return uint16(data[off])<<8 | uint16(data[off+1])
	}
	readU32 := func(off int) uint32 {
		return uint32(data[off])<<24 | uint32(data[off+1])<<16 | uint32(data[off+2])<<8 | uint32(data[off+3])
	}
	numTables := int(readU16(4))
	if 12+uint64(numTables)*16 > uint64(len(data)) {
		return panose, charset, family, pitch, sig
	}
	var os2Off, os2Len, postOff, postLen int
	for i := 0; i < numTables; i++ {
		rec := 12 + i*16
		tag := string(data[rec : rec+4])
		offU := uint64(readU32(rec + 8))
		lnU := uint64(readU32(rec + 12))
		if offU == 0 || lnU == 0 || offU > uint64(len(data)) || lnU > uint64(len(data))-offU {
			continue
		}
		if tag == "OS/2" {
			os2Off, os2Len = int(offU), int(lnU)
		} else if tag == "post" {
			postOff, postLen = int(offU), int(lnU)
		}
	}
	if os2Off > 0 && os2Len >= 58 {
		panBytes := data[os2Off+32 : os2Off+42]
		panose = strings.ToUpper(hex.EncodeToString(panBytes))
		switch panBytes[0] {
		case 2:
			if panBytes[1] >= 11 && panBytes[1] <= 15 {
				family = "swiss"
			} else {
				family = "roman"
			}
		case 3:
			family = "script"
		case 4:
			family = "decorative"
		case 5:
			family = "modern"
		default:
			family = "auto"
		}
		if panBytes[3] == 9 {
			pitch = "fixed"
		}
		usb0 := readU32(os2Off + 42)
		usb1 := readU32(os2Off + 46)
		usb2 := readU32(os2Off + 50)
		usb3 := readU32(os2Off + 54)
		var csb0, csb1 uint32
		if os2Len >= 86 {
			csb0 = readU32(os2Off + 78)
			csb1 = readU32(os2Off + 82)
		}
		sig = [6]string{
			docxFormatHexUpper(uint64(usb0), 8),
			docxFormatHexUpper(uint64(usb1), 8),
			docxFormatHexUpper(uint64(usb2), 8),
			docxFormatHexUpper(uint64(usb3), 8),
			docxFormatHexUpper(uint64(csb0), 8),
			docxFormatHexUpper(uint64(csb1), 8),
		}
		if csb0&(1<<18) != 0 {
			charset = "86"
		} else if csb0&(1<<17) != 0 {
			charset = "80"
		} else if csb0&(1<<20) != 0 {
			charset = "88"
		} else if csb0&(1<<19) != 0 {
			charset = "81"
		}
	}
	if postOff > 0 && postLen >= 16 {
		if readU32(postOff+12) != 0 {
			pitch = "fixed"
		}
	}
	return panose, charset, family, pitch, sig
}

// docxHasSubsetEmbeddedFonts 判断文档是否包含至少一个显式启用子集裁剪的有效内嵌字体
// 入参: d Word文档对象
// 返回: bool 是否至少存在一个Subset为true的有效内嵌字体
func docxHasSubsetEmbeddedFonts(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, ef := range d.EmbeddedFonts {
		if strings.TrimSpace(ef.Family) != "" && len(ef.Data) > 0 && ef.Subset {
			return true
		}
	}
	return false
}

// docxWritePageBorderTag 序列化页面四周边框元素并支持艺术型装饰边框（ECMA-376 1pt单位）、阴影与间距属性
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针, style 常规边框线型名, art 艺术边框名称, artSizePt 艺术边框尺寸pt, spacePt 边框间距pt, shadow 是否启用阴影
func docxWritePageBorderTag(b *bytes.Buffer, tag string, st *SceneStroke, style, art string, artSizePt, spacePt float64, shadow bool) {
	if strings.TrimSpace(art) != "" {
		szPt := artSizePt
		if szPt <= 0 && st != nil && st.Width > 0 {
			szPt = st.Width
		}
		if szPt <= 0 {
			szPt = 12.0
		}
		sz := docxRoundInt64(szPt)
		if sz < 1 {
			sz = 1
		}
		if sz > 31 {
			sz = 31
		}
		clr := "auto"
		if st != nil && st.Paint.Kind == ScenePaintSolid {
			clr = formatHexRGB(st.Paint.Color)
		}
		sp := docxRoundInt64(math.Max(docxFiniteOrZero(spacePt), 0))
		b.WriteString(`<w:`)
		b.WriteString(tag)
		b.WriteString(` w:val="`)
		writeXMLEscaped(b, strings.TrimSpace(art))
		b.WriteString(`" w:sz="`)
		docxWriteInt(b, sz)
		b.WriteString(`" w:space="`)
		docxWriteInt(b, sp)
		b.WriteString(`" w:color="`)
		b.WriteString(clr)
		if shadow {
			b.WriteString(`" w:shadow="1"/>`)
		} else {
			b.WriteString(`"/>`)
		}
		return
	}
	docxWriteBorderTagWithShadow(b, tag, st, style, false, spacePt, shadow)
}

// docxWriteBorderTagWithShadow 序列化带可选w:shadow="1"属性的Word边框XML元素
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针, style 边框线型名, explicitNone 是否显式写出无边框, spacePt 边框间距pt, shadow 是否启用阴影
func docxWriteBorderTagWithShadow(b *bytes.Buffer, tag string, st *SceneStroke, style string, explicitNone bool, spacePt float64, shadow bool) {
	if !shadow || st == nil {
		docxWriteBorderTagEx(b, tag, st, style, explicitNone, spacePt)
		return
	}
	var tmp bytes.Buffer
	docxWriteBorderTagEx(&tmp, tag, st, style, explicitNone, spacePt)
	raw := tmp.Bytes()
	if bytes.HasSuffix(raw, []byte("/>")) {
		b.Write(raw[:len(raw)-2])
		b.WriteString(` w:shadow="1"/>`)
		return
	}
	b.Write(raw)
}

// docxScanBlockSpanEnds 预扫描同级块流（含表格与SDT）中每个批注ID与书签的最终结束段落指针，确保跨段起止标签全流唯一
// 入参: blocks 同级块流切片, expandComments 展开子回复批注ID的回调函数
// 返回: map[int]*WordParagraph 批注ID至末段指针映射, map[string]*WordParagraph 书签名至末段指针映射
func docxScanBlockSpanEnds(blocks []WordBlock, expandComments func([]int) []int) (map[int]*WordParagraph, map[string]*WordParagraph) {
	cEnd := make(map[int]*WordParagraph)
	bEnd := make(map[string]*WordParagraph)
	var walkRuns func(p *WordParagraph, runs []WordRun)
	walkRuns = func(p *WordParagraph, runs []WordRun) {
		for i := range runs {
			for _, cid := range expandComments(runs[i].CommentIDs) {
				if cid >= 0 {
					cEnd[cid] = p
				}
			}
			for _, bm := range runs[i].BookmarkNames {
				if bm != "" {
					bEnd[bm] = p
				}
			}
			if runs[i].SDT != nil {
				walkRuns(p, runs[i].SDT.Runs)
			}
		}
	}
	var walk func(blks []WordBlock)
	walk = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph == nil {
					continue
				}
				p := blk.Paragraph
				for _, cid := range expandComments(p.CommentIDs) {
					if cid >= 0 {
						cEnd[cid] = p
					}
				}
				for _, bm := range p.Bookmarks {
					if bm != "" {
						bEnd[bm] = p
					}
				}
				walkRuns(p, p.Runs)
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walk(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					walk(blk.SDT.Blocks)
				}
			}
		}
	}
	walk(blocks)
	return cEnd, bEnd
}

// docxWriteWordShd 按ECMA-376规范写出纯色或图案底纹<w:shd>元素
// 入参: b 目标字节缓冲区, shd 纯色底纹指针, paint 图案或渐变底纹画刷指针
func docxWriteWordShd(b *bytes.Buffer, shd *gfxgo.Color, paint *ScenePaint) {
	if paint != nil && paint.Kind == ScenePaintPattern {
		var val string
		var bg gfxgo.Color
		if paint.Extra != nil {
			val = paint.Extra.Pattern
			bg = paint.Extra.BackgroundColor
		}
		switch strings.ToLower(val) {
		case "lthorz", "horz":
			val = "horzStripe"
		case "ltvert", "vert":
			val = "vertStripe"
		case "ltdndiag", "ltdndag", "ltdiag":
			val = "thinReverseDiagStripe"
		case "dkdndiag", "dndag", "dndiag":
			val = "reverseDiagStripe"
		case "ltupdiag", "updiag":
			val = "diagStripe"
		case "smgrid", "lggrid", "cross":
			val = "horzCross"
		case "diagcross", "trellis":
			val = "diagCross"
		case "":
			val = "pct25"
		}
		b.WriteString(`<w:shd w:val="`)
		writeXMLEscaped(b, val)
		b.WriteString(`" w:color="`)
		if paint.Color.A > 0 {
			b.WriteString(formatHexRGB(paint.Color))
		} else {
			b.WriteString("auto")
		}
		b.WriteString(`" w:fill="`)
		if bg.A > 0 {
			b.WriteString(formatHexRGB(bg))
		} else if shd != nil {
			b.WriteString(formatHexRGB(*shd))
		} else {
			b.WriteString("auto")
		}
		b.WriteString(`"/>`)
		return
	}
	if shd != nil {
		b.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		b.WriteString(formatHexRGB(*shd))
		b.WriteString(`"/>`)
	}
}

// docxWriteNotePropsXML 写出文档级或节级<w:footnotePr>或<w:endnotePr>注释格式配置元素
// 入参: b 目标字节缓冲区, tag 元素本地名(footnotePr或endnotePr), np 注释属性配置指针
func docxWriteNotePropsXML(b *bytes.Buffer, tag string, np *WordNoteProperties) {
	if np == nil || (np.Position == "" && np.NumberFormat == "" && np.Start <= 0 && np.Restart == "") {
		return
	}
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteByte('>')
	if np.Position != "" {
		b.WriteString(`<w:pos w:val="`)
		writeXMLEscaped(b, np.Position)
		b.WriteString(`"/>`)
	}
	if np.NumberFormat != "" {
		b.WriteString(`<w:numFmt w:val="`)
		writeXMLEscaped(b, np.NumberFormat)
		b.WriteString(`"/>`)
	}
	if np.Start > 0 {
		b.WriteString(`<w:numStart w:val="`)
		docxWriteInt(b, int64(np.Start))
		b.WriteString(`"/>`)
	}
	if np.Restart != "" {
		b.WriteString(`<w:numRestart w:val="`)
		writeXMLEscaped(b, np.Restart)
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(tag)
	b.WriteByte('>')
}

// docxWriteTableLookXML 写出表格条件格式开关<w:tblLook>元素（同时兼容位掩码与布尔属性）
// 入参: b 目标字节缓冲区, lk 表格条件格式开关指针
func docxWriteTableLookXML(b *bytes.Buffer, lk *WordTableLook) {
	if lk == nil {
		return
	}
	var mask uint16
	b01 := func(v bool) string {
		if v {
			return "1"
		}
		return "0"
	}
	if lk.FirstRow {
		mask |= 0x0020
	}
	if lk.LastRow {
		mask |= 0x0040
	}
	if lk.FirstCol {
		mask |= 0x0080
	}
	if lk.LastCol {
		mask |= 0x0100
	}
	if lk.NoHBand {
		mask |= 0x0200
	}
	if lk.NoVBand {
		mask |= 0x0400
	}
	b.WriteString(`<w:tblLook w:val="`)
	docxWriteHexUpper(b, uint64(mask), 4)
	b.WriteString(`" w:firstRow="`)
	b.WriteString(b01(lk.FirstRow))
	b.WriteString(`" w:lastRow="`)
	b.WriteString(b01(lk.LastRow))
	b.WriteString(`" w:firstColumn="`)
	b.WriteString(b01(lk.FirstCol))
	b.WriteString(`" w:lastColumn="`)
	b.WriteString(b01(lk.LastCol))
	b.WriteString(`" w:noHBand="`)
	b.WriteString(b01(lk.NoHBand))
	b.WriteString(`" w:noVBand="`)
	b.WriteString(b01(lk.NoVBand))
	b.WriteString(`"/>`)
}

// docxWriteDMLAdjustValues 按确定性键序写出DrawingML预设几何调节值列表<a:avLst>
// 入参: b 目标字节缓冲区, av 调节值名称至数值的映射
func docxWriteDMLAdjustValues(b *bytes.Buffer, av map[string]float64) {
	if len(av) == 0 {
		b.WriteString(`<a:avLst/>`)
		return
	}
	keys := make([]string, 0, len(av))
	for k := range av {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	b.WriteString(`<a:avLst>`)
	for _, k := range keys {
		b.WriteString(`<a:gd name="`)
		writeXMLEscaped(b, k)
		b.WriteString(`" fmla="val `)
		docxWriteInt(b, docxRoundInt64(av[k]))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:avLst>`)
}

// docxWriteDMLEffects 将SceneEffects序列化为DrawingML<a:effectLst>视觉效果节点
// 入参: b 目标字节缓冲区, eff 视觉效果集合指针
func docxWriteDMLEffects(b *bytes.Buffer, eff *SceneEffects) {
	if eff == nil || (eff.OuterShadow == nil && eff.InnerShadow == nil && eff.Glow == nil && eff.Reflection == nil && eff.SoftEdge == nil && eff.Blur == nil) {
		return
	}
	b.WriteString(`<a:effectLst>`)
	if eff.Blur != nil && eff.Blur.Radius > 0 {
		b.WriteString(`<a:blur rad="`)
		docxWriteInt(b, ptToEMU(eff.Blur.Radius))
		b.WriteString(`"/>`)
	}
	if eff.Glow != nil && eff.Glow.Radius > 0 {
		b.WriteString(`<a:glow rad="`)
		docxWriteInt(b, ptToEMU(eff.Glow.Radius))
		b.WriteString(`">`)
		docxWriteDMLColor(b, eff.Glow.Color)
		b.WriteString(`</a:glow>`)
	}
	if eff.InnerShadow != nil {
		s := eff.InnerShadow
		b.WriteString(`<a:innerShdw blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Blur), 0)))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Distance), 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, docxRoundInt64(s.Direction*60000.0))
		b.WriteString(`">`)
		docxWriteDMLColor(b, s.Color)
		b.WriteString(`</a:innerShdw>`)
	}
	if eff.OuterShadow != nil {
		s := eff.OuterShadow
		b.WriteString(`<a:outerShdw blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Blur), 0)))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Distance), 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, docxRoundInt64(s.Direction*60000.0))
		b.WriteByte('"')
		if !math.IsNaN(s.ScaleX) && !math.IsInf(s.ScaleX, 0) && s.ScaleX != 0 && math.Abs(s.ScaleX-1.0) > 0.005 {
			b.WriteString(` sx="`)
			docxWriteInt(b, docxRoundInt64(s.ScaleX*100000.0))
			b.WriteByte('"')
		}
		if !math.IsNaN(s.ScaleY) && !math.IsInf(s.ScaleY, 0) && s.ScaleY != 0 && math.Abs(s.ScaleY-1.0) > 0.005 {
			b.WriteString(` sy="`)
			docxWriteInt(b, docxRoundInt64(s.ScaleY*100000.0))
			b.WriteByte('"')
		}
		b.WriteByte('>')
		docxWriteDMLColor(b, s.Color)
		b.WriteString(`</a:outerShdw>`)
	}
	if eff.Reflection != nil {
		r := eff.Reflection
		b.WriteString(`<a:reflection blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(r.Blur), 0)))
		b.WriteString(`" stA="`)
		docxWriteInt(b, docxRoundInt64(clamp01(r.StartAlpha)*100000.0))
		b.WriteString(`" endA="`)
		docxWriteInt(b, docxRoundInt64(clamp01(r.EndAlpha)*100000.0))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(r.Distance), 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, docxRoundInt64(r.Direction*60000.0))
		b.WriteString(`" fadeDir="`)
		docxWriteInt(b, docxRoundInt64(r.FadeDirection*60000.0))
		b.WriteString(`" sy="-100000"/>`)
	}
	if eff.SoftEdge != nil && eff.SoftEdge.Radius > 0 {
		b.WriteString(`<a:softEdge rad="`)
		docxWriteInt(b, ptToEMU(eff.SoftEdge.Radius))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:effectLst>`)
}

// docxWriteDMLBlipEffects 在<a:blip>内部写出全部标准DrawingML像素特效与Office2010+a14调色/艺术滤镜扩展
// 入参: b 目标字节缓冲区, ie 图片像素效果配置指针
func docxWriteDMLBlipEffects(b *bytes.Buffer, ie *SceneImageEffects) {
	docxWriteDMLBlipEffectsWithSVG(b, ie, "")
}

// docxWriteDMLBlipEffectsWithSVG 在<a:blip>内部写出全部标准DrawingML像素特效并在单一<a:extLst>中合并a14扩展与svgBlip扩展
// 入参: b 目标字节缓冲区, ie 图片像素效果配置指针, svgRID 可选SVG扩展关系ID
func docxWriteDMLBlipEffectsWithSVG(b *bytes.Buffer, ie *SceneImageEffects, svgRID string) {
	if ie == nil && svgRID == "" {
		return
	}
	if ie != nil {
		if ie.HasAlphaBiLevel {
			b.WriteString(`<a:alphaBiLevel thresh="`)
			docxWriteInt(b, docxRoundInt64(clamp01(ie.AlphaBiLevel)*100000.0))
			b.WriteString(`"/>`)
		}
		if ie.AlphaCeiling {
			b.WriteString(`<a:alphaCeiling/>`)
		}
		if ie.AlphaFloor {
			b.WriteString(`<a:alphaFloor/>`)
		}
		if ie.AlphaInvert {
			b.WriteString(`<a:alphaInv/>`)
		}
		if ie.HasAlphaModulate && ie.AlphaModulateFixed >= 0 && ie.AlphaModulateFixed < 0.999 {
			b.WriteString(`<a:alphaModFix amt="`)
			docxWriteInt(b, docxRoundInt64(clamp01(ie.AlphaModulateFixed)*100000.0))
			b.WriteString(`"/>`)
		}
		if ie.HasAlphaReplace {
			b.WriteString(`<a:alphaRepl a="`)
			docxWriteInt(b, docxRoundInt64(clamp01(ie.AlphaReplace)*100000.0))
			b.WriteString(`"/>`)
		}
		if ie.HasBiLevel {
			b.WriteString(`<a:biLevel thresh="`)
			docxWriteInt(b, docxRoundInt64(clamp01(ie.BiLevel)*100000.0))
			b.WriteString(`"/>`)
		}
		if ie.BlurRadius > 0 {
			b.WriteString(`<a:blur rad="`)
			docxWriteInt(b, ptToEMU(ie.BlurRadius))
			b.WriteByte('"')
			if ie.BlurGrow != nil {
				if *ie.BlurGrow {
					b.WriteString(` grow="1"`)
				} else {
					b.WriteString(` grow="0"`)
				}
			}
			b.WriteString(`/>`)
		}
		if ie.ColorFrom != nil && ie.ColorTo != nil {
			b.WriteString(`<a:clrChange><a:clrFrom>`)
			docxWriteDMLColor(b, *ie.ColorFrom)
			b.WriteString(`</a:clrFrom><a:clrTo>`)
			docxWriteDMLColor(b, *ie.ColorTo)
			b.WriteString(`</a:clrTo></a:clrChange>`)
		}
		if ie.ColorReplace != nil {
			b.WriteString(`<a:clrRepl>`)
			docxWriteDMLColor(b, *ie.ColorReplace)
			b.WriteString(`</a:clrRepl>`)
		}
		if ie.HasDuotone {
			b.WriteString(`<a:duotone>`)
			docxWriteDMLColor(b, ie.Duotone[0])
			docxWriteDMLColor(b, ie.Duotone[1])
			b.WriteString(`</a:duotone>`)
		}
		if ie.FillOverlayColor != nil {
			blend := strings.TrimSpace(ie.FillOverlayBlend)
			if blend == "" {
				blend = "over"
			}
			b.WriteString(`<a:fillOverlay blend="`)
			writeXMLEscaped(b, blend)
			b.WriteString(`"><a:solidFill>`)
			docxWriteDMLColor(b, *ie.FillOverlayColor)
			b.WriteString(`</a:solidFill></a:fillOverlay>`)
		}
		if ie.Grayscale {
			b.WriteString(`<a:grayscl/>`)
		}
		if ie.HasHSL {
			b.WriteString(`<a:hsl hue="`)
			docxWriteInt(b, docxRoundInt64(ie.HSLHue*60000.0))
			b.WriteString(`" sat="`)
			docxWriteInt(b, docxRoundInt64(ie.HSLSaturation*100000.0))
			b.WriteString(`" lum="`)
			docxWriteInt(b, docxRoundInt64(ie.HSLLuminance*100000.0))
			b.WriteString(`"/>`)
		}
		if ie.Luminance != 0 || ie.Contrast != 0 {
			b.WriteString(`<a:lum`)
			if ie.Luminance != 0 {
				b.WriteString(` bright="`)
				docxWriteInt(b, docxRoundInt64(ie.Luminance*100000.0))
				b.WriteByte('"')
			}
			if ie.Contrast != 0 {
				b.WriteString(` contrast="`)
				docxWriteInt(b, docxRoundInt64(ie.Contrast*100000.0))
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		if ie.HasTint {
			b.WriteString(`<a:tint hue="`)
			docxWriteInt(b, docxRoundInt64(ie.TintHue*60000.0))
			b.WriteString(`" amt="`)
			docxWriteInt(b, docxRoundInt64(ie.TintAmount*100000.0))
			b.WriteString(`"/>`)
		}
	}
	validArt := false
	if ie != nil && strings.HasPrefix(ie.ArtisticEffect, "artistic") && len(ie.ArtisticEffect) > len("artistic") {
		validArt = true
		for i := 0; i < len(ie.ArtisticEffect); i++ {
			c := ie.ArtisticEffect[i]
			if !((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) {
				validArt = false
				break
			}
		}
	}
	hasA14 := ie != nil && (ie.HasBrightnessContrast || ie.HasSaturation || ie.HasColorTemperature || ie.HasSharpenSoften || ie.HasBackgroundRemoval || validArt)
	if !hasA14 && svgRID != "" {
		var tmp []byte
		tmp = appendSVGBlipExtXML(tmp, svgRID)
		b.Write(tmp)
		return
	}
	if hasA14 || svgRID != "" {
		b.WriteString(`<a:extLst>`)
		if hasA14 {
			b.WriteString(`<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer>`)
			if ie.HasBrightnessContrast {
				b.WriteString(`<a14:imgEffect><a14:brightnessContrast bright="`)
				docxWriteInt(b, docxRoundInt64(ie.Brightness*100000.0))
				b.WriteString(`" contrast="`)
				docxWriteInt(b, docxRoundInt64(ie.BrightnessContrast*100000.0))
				b.WriteString(`"/></a14:imgEffect>`)
			}
			if ie.HasSaturation {
				b.WriteString(`<a14:imgEffect><a14:saturation sat="`)
				docxWriteInt(b, docxRoundInt64(math.Max(0, docxFiniteOrZero(ie.Saturation))*100000.0))
				b.WriteString(`"/></a14:imgEffect>`)
			}
			if ie.HasColorTemperature && ie.ColorTemperature > 0 {
				b.WriteString(`<a14:imgEffect><a14:colorTemperature colorTemp="`)
				docxWriteInt(b, docxRoundInt64(ie.ColorTemperature))
				b.WriteString(`"/></a14:imgEffect>`)
			}
			if ie.HasSharpenSoften {
				b.WriteString(`<a14:imgEffect><a14:sharpenSoften amount="`)
				docxWriteInt(b, docxRoundInt64(ie.SharpenSoften*100000.0))
				b.WriteString(`"/></a14:imgEffect>`)
			}
			if ie.HasBackgroundRemoval {
				b.WriteString(`<a14:imgEffect><a14:backgroundRemoval l="`)
				docxWriteInt(b, docxRoundInt64(clamp01(ie.BackgroundRemovalRect.Min.X)*100000.0))
				b.WriteString(`" t="`)
				docxWriteInt(b, docxRoundInt64(clamp01(ie.BackgroundRemovalRect.Min.Y)*100000.0))
				b.WriteString(`" r="`)
				docxWriteInt(b, docxRoundInt64(clamp01(1.0-ie.BackgroundRemovalRect.Max.X)*100000.0))
				b.WriteString(`" b="`)
				docxWriteInt(b, docxRoundInt64(clamp01(1.0-ie.BackgroundRemovalRect.Max.Y)*100000.0))
				b.WriteString(`"/></a14:imgEffect>`)
			}
			if validArt {
				b.WriteString(`<a14:imgEffect><a14:`)
				b.WriteString(ie.ArtisticEffect)
				if ie.ArtisticTransparency > 0 {
					b.WriteString(` trans="`)
					docxWriteInt(b, docxRoundInt64(clamp01(ie.ArtisticTransparency)*100000.0))
					b.WriteByte('"')
				}
				if ie.ArtisticRadius > 0 {
					b.WriteString(` radius="`)
					docxWriteInt(b, docxRoundInt64(ie.ArtisticRadius))
					b.WriteByte('"')
				}
				if ie.ArtisticAmount != 0 {
					b.WriteString(` detail="`)
					docxWriteInt(b, docxRoundInt64(ie.ArtisticAmount))
					b.WriteByte('"')
				}
				if ie.ArtisticScale > 0 {
					b.WriteString(` scaling="`)
					docxWriteInt(b, docxRoundInt64(ie.ArtisticScale))
					b.WriteByte('"')
				}
				if ie.ArtisticCrackSpace > 0 {
					b.WriteString(` crackSpacing="`)
					docxWriteInt(b, docxRoundInt64(ie.ArtisticCrackSpace))
					b.WriteByte('"')
				}
				b.WriteString(`/></a14:imgEffect>`)
			}
			b.WriteString(`</a14:imgLayer></a14:imgProps></a:ext>`)
		}
		if svgRID != "" {
			b.WriteString(`<a:ext uri="`)
			b.WriteString(docxSVGExtURI)
			b.WriteString(`"><asvg:svgBlip xmlns:asvg="`)
			b.WriteString(docxNSSVGBlip)
			b.WriteString(`" r:embed="`)
			b.WriteString(svgRID)
			b.WriteString(`"/></a:ext>`)
		}
		b.WriteString(`</a:extLst>`)
	}
}

// docxWriteDMLCustomGeom 将gfxgo.Path及可选CustomTextRect序列化为DrawingML<a:custGeom>节点
// 入参: b 目标字节缓冲区, path 自定义矢量路径指针, textRect 可选内嵌文本矩形指针, w 形状宽度pt, h 形状高度pt
func docxWriteDMLCustomGeom(b *bytes.Buffer, path *gfxgo.Path, textRect *gfxgo.Rect, w, h float64) {
	pw := max(ptToEMU(w), 1)
	ph := max(ptToEMU(h), 1)
	b.WriteString(`<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>`)
	if textRect != nil && !textRect.Empty() {
		b.WriteString(`<a:rect l="`)
		docxWriteInt(b, ptToEMU(textRect.Min.X))
		b.WriteString(`" t="`)
		docxWriteInt(b, ptToEMU(textRect.Min.Y))
		b.WriteString(`" r="`)
		docxWriteInt(b, ptToEMU(textRect.Max.X))
		b.WriteString(`" b="`)
		docxWriteInt(b, ptToEMU(textRect.Max.Y))
		b.WriteString(`"/>`)
	} else {
		b.WriteString(`<a:rect l="l" t="t" r="r" b="b"/>`)
	}
	b.WriteString(`<a:pathLst><a:path w="`)
	docxWriteInt(b, pw)
	b.WriteString(`" h="`)
	docxWriteInt(b, ph)
	b.WriteString(`">`)
	curves := path.ToCurves(0.25)
	for seg := range curves.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			b.WriteString(`<a:moveTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/></a:moveTo>`)
		case gfxgo.VerbLine:
			b.WriteString(`<a:lnTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/></a:lnTo>`)
		case gfxgo.VerbQuad:
			b.WriteString(`<a:quadBezTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P1.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P1.Y))
			b.WriteString(`"/></a:quadBezTo>`)
		case gfxgo.VerbCubic:
			b.WriteString(`<a:cubicBezTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P1.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P1.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P2.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P2.Y))
			b.WriteString(`"/></a:cubicBezTo>`)
		case gfxgo.VerbClose:
			b.WriteString(`<a:close/>`)
		}
	}
	b.WriteString(`</a:path></a:pathLst></a:custGeom>`)
}

// docxWriteW14Color 写出Word 2010+扩展<w14:srgbClr>颜色与可选透明度节点
// 入参: b 目标字节缓冲区, c 颜色值
func docxWriteW14Color(b *bytes.Buffer, c gfxgo.Color) {
	b.WriteString(`<w14:srgbClr val="`)
	b.WriteString(formatHexRGB(c))
	b.WriteString(`">`)
	if !math.IsNaN(float64(c.A)) && c.A < 0.999 {
		b.WriteString(`<w14:alpha val="`)
		docxWriteInt(b, docxRoundInt64(clamp01(float64(c.A))*100000.0))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w14:srgbClr>`)
}

// docxWriteW14TextProps 在<w:rPr>内写出Word 2010+文字轮廓、高级渐变/纯色填充与阴影/发光/倒影特效
// 入参: b 目标字节缓冲区, fill 文字高级填充指针, stroke 文字描边轮廓指针, eff 文字视觉特效指针
func docxWriteW14TextProps(b *bytes.Buffer, fill *ScenePaint, stroke *SceneStroke, eff *SceneEffects) {
	if stroke != nil && stroke.Width > 0 && stroke.Paint.Kind != ScenePaintNone {
		b.WriteString(`<w14:textOutline w14:w="`)
		docxWriteInt(b, ptToEMU(stroke.Width))
		b.WriteString(`">`)
		if stroke.Paint.Kind == ScenePaintSolid {
			b.WriteString(`<w14:solidFill>`)
			docxWriteW14Color(b, stroke.Paint.Color)
			b.WriteString(`</w14:solidFill>`)
		}
		b.WriteString(`</w14:textOutline>`)
	}
	if fill != nil {
		switch fill.Kind {
		case ScenePaintSolid:
			b.WriteString(`<w14:textFill><w14:solidFill>`)
			docxWriteW14Color(b, fill.Color)
			b.WriteString(`</w14:solidFill></w14:textFill>`)
		case ScenePaintLinear:
			b.WriteString(`<w14:textFill><w14:gradFill><w14:gsLst>`)
			var startPt, endPt gfxgo.Point
			if fill.Extra != nil {
				for _, st := range fill.Extra.Stops {
					b.WriteString(`<w14:gs w14:pos="`)
					docxWriteInt(b, docxRoundInt64(clamp01(st.Offset)*100000.0))
					b.WriteString(`">`)
					docxWriteW14Color(b, st.Color)
					b.WriteString(`</w14:gs>`)
				}
				startPt, endPt = fill.Extra.Start, fill.Extra.End
			}
			ang := math.Atan2(endPt.Y-startPt.Y, endPt.X-startPt.X) * 180.0 / math.Pi
			if ang < 0 {
				ang += 360.0
			}
			b.WriteString(`</w14:gsLst><w14:lin w14:ang="`)
			docxWriteInt(b, docxRoundInt64(ang*60000.0))
			b.WriteString(`" w14:scaled="1"/></w14:gradFill></w14:textFill>`)
		case ScenePaintNone:
			b.WriteString(`<w14:textFill><w14:noFill/></w14:textFill>`)
		}
	}
	if eff != nil {
		if eff.OuterShadow != nil {
			s := eff.OuterShadow
			b.WriteString(`<w14:shadow w14:blurRad="`)
			docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Blur), 0)))
			b.WriteString(`" w14:dist="`)
			docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(s.Distance), 0)))
			b.WriteString(`" w14:dir="`)
			docxWriteInt(b, docxRoundInt64(s.Direction*60000.0))
			b.WriteString(`">`)
			docxWriteW14Color(b, s.Color)
			b.WriteString(`</w14:shadow>`)
		}
		if eff.Reflection != nil {
			r := eff.Reflection
			b.WriteString(`<w14:reflection w14:blurRad="`)
			docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(r.Blur), 0)))
			b.WriteString(`" w14:stA="`)
			docxWriteInt(b, docxRoundInt64(clamp01(r.StartAlpha)*100000.0))
			b.WriteString(`" w14:endA="`)
			docxWriteInt(b, docxRoundInt64(clamp01(r.EndAlpha)*100000.0))
			b.WriteString(`" w14:dist="`)
			docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(r.Distance), 0)))
			b.WriteString(`" w14:dir="`)
			docxWriteInt(b, docxRoundInt64(r.Direction*60000.0))
			b.WriteString(`" w14:fadeDir="`)
			docxWriteInt(b, docxRoundInt64(r.FadeDirection*60000.0))
			b.WriteString(`" w14:sy="-100000"/>`)
		}
		if eff.Glow != nil && eff.Glow.Radius > 0 {
			b.WriteString(`<w14:glow w14:rad="`)
			docxWriteInt(b, ptToEMU(eff.Glow.Radius))
			b.WriteString(`">`)
			docxWriteW14Color(b, eff.Glow.Color)
			b.WriteString(`</w14:glow>`)
		}
	}
}

// docxWriteW14OpenType 将OpenType高级排版特性序列化为w14:*命名空间子元素
// 入参: b 目标字节缓冲区, ot OpenType特性配置指针
func docxWriteW14OpenType(b *bytes.Buffer, ot *OpenTypeFeatures) {
	if ot == nil {
		return
	}
	if ot.Ligatures != "" {
		b.WriteString(`<w14:ligatures w14:val="`)
		writeXMLEscaped(b, ot.Ligatures)
		b.WriteString(`"/>`)
	}
	if ot.NumForm != "" {
		b.WriteString(`<w14:numForm w14:val="`)
		writeXMLEscaped(b, ot.NumForm)
		b.WriteString(`"/>`)
	}
	if ot.NumSpacing != "" {
		b.WriteString(`<w14:numSpacing w14:val="`)
		writeXMLEscaped(b, ot.NumSpacing)
		b.WriteString(`"/>`)
	}
	if ot.StylisticSetMask != 0 {
		b.WriteString(`<w14:stylisticSets>`)
		for i := 0; i < 20; i++ {
			if (ot.StylisticSetMask & (1 << uint(i))) != 0 {
				b.WriteString(`<w14:styleSet w14:id="`)
				docxWriteInt(b, int64(i+1))
				b.WriteString(`" w14:val="1"/>`)
			}
		}
		b.WriteString(`</w14:stylisticSets>`)
	}
	if ot.ContextualAlts != nil {
		if *ot.ContextualAlts {
			b.WriteString(`<w14:cntxtAlts w14:val="1"/>`)
		} else {
			b.WriteString(`<w14:cntxtAlts w14:val="0"/>`)
		}
	}
}

// docxWritePPrBody 按ECMA-376 CT_PPr严格XSD顺序序列化段落属性主体子元素（供样式表与正文段落共用）
// 入参: ppr 目标字节缓冲区, p 段落属性指针, includeStyleID 是否写出pStyle, numID 列表编号ID, ilvl 列表层级
func docxWritePPrBody(ppr *bytes.Buffer, p *WordParagraph, includeStyleID bool, numID, ilvl int) {
	if p == nil {
		return
	}
	pd := p.parsedDirect
	if !includeStyleID {
		pd = nil
	}
	boolPtrEq := func(ptr *bool, hasOrig, orig bool) bool {
		if ptr == nil {
			return !hasOrig
		}
		return hasOrig && *ptr == orig
	}
	if includeStyleID && p.StyleID != "" {
		ppr.WriteString(`<w:pStyle w:val="`)
		writeXMLEscaped(ppr, p.StyleID)
		ppr.WriteString(`"/>`)
	}
	if p.KeepNext && (pd == nil || pd.hasKeepNext || p.KeepNext != pd.keepNext) {
		ppr.WriteString(`<w:keepNext/>`)
	} else if pd != nil && !p.KeepNext && pd.keepNext {
		ppr.WriteString(`<w:keepNext w:val="0"/>`)
	}
	if p.KeepLines && (pd == nil || pd.hasKeepLines || p.KeepLines != pd.keepLines) {
		ppr.WriteString(`<w:keepLines/>`)
	} else if pd != nil && !p.KeepLines && pd.keepLines {
		ppr.WriteString(`<w:keepLines w:val="0"/>`)
	}
	if p.PageBreakBefore && (pd == nil || pd.hasPageBreakBefore || p.PageBreakBefore != pd.pageBreakBefore) {
		ppr.WriteString(`<w:pageBreakBefore/>`)
	} else if pd != nil && !p.PageBreakBefore && pd.pageBreakBefore {
		ppr.WriteString(`<w:pageBreakBefore w:val="0"/>`)
	}
	if p.DropCap != nil && (pd == nil || pd.hasDropCap || p.DropCap != pd.dropCap) {
		ppr.WriteString(`<w:framePr w:dropCap="`)
		writeXMLEscaped(ppr, p.DropCap.Type)
		ppr.WriteString(`" w:lines="`)
		docxWriteInt(ppr, int64(max(p.DropCap.Lines, 1)))
		ppr.WriteByte('"')
		if p.DropCap.HorizontalSpace > 0 {
			ppr.WriteString(` w:hSpace="`)
			docxWriteInt(ppr, docxPtToTwips(p.DropCap.HorizontalSpace))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	} else if p.Frame != nil && (pd == nil || pd.hasFrame || p.Frame != pd.frame) {
		fr := p.Frame
		ppr.WriteString(`<w:framePr`)
		if fr.Width > 0 {
			ppr.WriteString(` w:w="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Width))
			ppr.WriteByte('"')
		}
		if fr.Height > 0 {
			ppr.WriteString(` w:h="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Height))
			ppr.WriteByte('"')
		}
		if fr.HeightRule != "" {
			ppr.WriteString(` w:hRule="`)
			writeXMLEscaped(ppr, fr.HeightRule)
			ppr.WriteByte('"')
		}
		if fr.HorizontalSpace > 0 {
			ppr.WriteString(` w:hSpace="`)
			docxWriteInt(ppr, docxPtToTwips(fr.HorizontalSpace))
			ppr.WriteByte('"')
		}
		if fr.VerticalSpace > 0 {
			ppr.WriteString(` w:vSpace="`)
			docxWriteInt(ppr, docxPtToTwips(fr.VerticalSpace))
			ppr.WriteByte('"')
		}
		if fr.Wrap != "" {
			ppr.WriteString(` w:wrap="`)
			writeXMLEscaped(ppr, fr.Wrap)
			ppr.WriteByte('"')
		}
		if fr.HorizontalAnchor != "" {
			ppr.WriteString(` w:hAnchor="`)
			writeXMLEscaped(ppr, fr.HorizontalAnchor)
			ppr.WriteByte('"')
		}
		if fr.VerticalAnchor != "" {
			ppr.WriteString(` w:vAnchor="`)
			writeXMLEscaped(ppr, fr.VerticalAnchor)
			ppr.WriteByte('"')
		}
		if fr.HasX {
			ppr.WriteString(` w:x="`)
			docxWriteInt(ppr, docxPtToTwips(fr.X))
			ppr.WriteByte('"')
		}
		if fr.HorizontalAlign != "" {
			ppr.WriteString(` w:xAlign="`)
			writeXMLEscaped(ppr, fr.HorizontalAlign)
			ppr.WriteByte('"')
		}
		if fr.HasY {
			ppr.WriteString(` w:y="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Y))
			ppr.WriteByte('"')
		}
		if fr.VerticalAlign != "" {
			ppr.WriteString(` w:yAlign="`)
			writeXMLEscaped(ppr, fr.VerticalAlign)
			ppr.WriteByte('"')
		}
		if fr.LockAnchor {
			ppr.WriteString(` w:anchorLock="1"`)
		}
		ppr.WriteString(`/>`)
	}
	if p.WidowControl != nil && (pd == nil || pd.hasWidowControl || !boolPtrEq(p.WidowControl, pd.hasWidowVal, pd.widowVal)) {
		if *p.WidowControl {
			ppr.WriteString(`<w:widowControl/>`)
		} else {
			ppr.WriteString(`<w:widowControl w:val="0"/>`)
		}
	}
	if numID > 0 {
		ppr.WriteString(`<w:numPr><w:ilvl w:val="`)
		docxWriteInt(ppr, int64(max(0, min(ilvl, 8))))
		ppr.WriteString(`"/><w:numId w:val="`)
		docxWriteInt(ppr, int64(numID))
		ppr.WriteString(`"/></w:numPr>`)
	}
	if p.SuppressLineNumbers && (pd == nil || pd.hasSuppressLineNums || p.SuppressLineNumbers != pd.suppressLineNums) {
		ppr.WriteString(`<w:suppressLineNumbers/>`)
	}
	var emitBdr [4]bool
	hasAnyBdr := false
	for i := 0; i < 4; i++ {
		if p.Borders[i] != nil || p.ExplicitBorders[i] {
			if pd == nil || pd.hasBorders[i] || p.Borders[i] != pd.borders[i] || p.BorderStyles[i] != pd.borderStyles[i] {
				emitBdr[i] = true
				hasAnyBdr = true
			}
		}
	}
	emitBetween := p.BorderBetween != nil && (pd == nil || pd.hasBorderBetween || p.BorderBetween != pd.borderBetween)
	emitBar := p.BorderBar != nil && (pd == nil || pd.hasBorderBar || p.BorderBar != pd.borderBar)
	if emitBetween || emitBar {
		hasAnyBdr = true
	}
	if hasAnyBdr {
		ppr.WriteString(`<w:pBdr>`)
		if emitBdr[0] {
			docxWriteBorderTagWithShadow(ppr, "top", p.Borders[0], p.BorderStyles[0], p.ExplicitBorders[0], p.BorderSpace[0], p.BorderShadow[0])
		}
		if emitBdr[3] {
			docxWriteBorderTagWithShadow(ppr, "left", p.Borders[3], p.BorderStyles[3], p.ExplicitBorders[3], p.BorderSpace[3], p.BorderShadow[3])
		}
		if emitBdr[2] {
			docxWriteBorderTagWithShadow(ppr, "bottom", p.Borders[2], p.BorderStyles[2], p.ExplicitBorders[2], p.BorderSpace[2], p.BorderShadow[2])
		}
		if emitBdr[1] {
			docxWriteBorderTagWithShadow(ppr, "right", p.Borders[1], p.BorderStyles[1], p.ExplicitBorders[1], p.BorderSpace[1], p.BorderShadow[1])
		}
		if emitBetween {
			docxWriteBorderTagEx(ppr, "between", p.BorderBetween, p.BorderBetweenStyle, false, p.BorderBetweenSpace)
		}
		if emitBar {
			docxWriteBorderTagEx(ppr, "bar", p.BorderBar, p.BorderBarStyle, false, p.BorderBarSpace)
		}
		ppr.WriteString(`</w:pBdr>`)
	}
	shdChanged := pd == nil || pd.hasShading || p.ShadingPaint != pd.shadingPaint || (p.Shading != nil) != pd.hasShadingVal || (p.Shading != nil && *p.Shading != pd.shading)
	if shdChanged {
		docxWriteWordShd(ppr, p.Shading, p.ShadingPaint)
	}
	if len(p.TabStops) > 0 && (pd == nil || pd.hasTabs || len(p.TabStops) != pd.tabCount) {
		ppr.WriteString(`<w:tabs>`)
		for _, ts := range p.TabStops {
			al := ts.Align
			if al == "" {
				al = "left"
			}
			ppr.WriteString(`<w:tab w:val="`)
			writeXMLEscaped(ppr, al)
			ppr.WriteByte('"')
			if ts.Leader != "" && ts.Leader != "none" {
				ppr.WriteString(` w:leader="`)
				writeXMLEscaped(ppr, ts.Leader)
				ppr.WriteByte('"')
			}
			ppr.WriteString(` w:pos="`)
			docxWriteInt(ppr, docxPtToTwips(ts.Pos))
			ppr.WriteString(`"/>`)
		}
		ppr.WriteString(`</w:tabs>`)
	}
	if p.SuppressAutoHyphens && (pd == nil || pd.hasSuppressAutoHyph || p.SuppressAutoHyphens != pd.suppressAutoHyph) {
		ppr.WriteString(`<w:suppressAutoHyphens/>`)
	}
	if p.Kinsoku != nil && (pd == nil || pd.hasKinsoku || !boolPtrEq(p.Kinsoku, pd.hasKinsokuVal, pd.kinsokuVal)) {
		if *p.Kinsoku {
			ppr.WriteString(`<w:kinsoku w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:kinsoku w:val="0"/>`)
		}
	}
	if p.WordWrap != nil && (pd == nil || pd.hasWordWrap || !boolPtrEq(p.WordWrap, pd.hasWordWrapVal, pd.wordWrapVal)) {
		if *p.WordWrap {
			ppr.WriteString(`<w:wordWrap w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:wordWrap w:val="0"/>`)
		}
	}
	if p.HangingPunct != nil && (pd == nil || pd.hasHangingPunct || !boolPtrEq(p.HangingPunct, pd.hasHangPunctVal, pd.hangPunctVal)) {
		if *p.HangingPunct {
			ppr.WriteString(`<w:overflowPunct w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:overflowPunct w:val="0"/>`)
		}
	}
	if p.TopLinePunct != nil && (pd == nil || pd.hasTopLinePunct || !boolPtrEq(p.TopLinePunct, pd.hasTopLineVal, pd.topLineVal)) {
		if *p.TopLinePunct {
			ppr.WriteString(`<w:topLinePunct w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:topLinePunct w:val="0"/>`)
		}
	}
	if p.AutoSpaceDE != nil && (pd == nil || pd.hasAutoSpaceDE || !boolPtrEq(p.AutoSpaceDE, pd.hasAutoDEVal, pd.autoDEVal)) {
		if *p.AutoSpaceDE {
			ppr.WriteString(`<w:autoSpaceDE w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:autoSpaceDE w:val="0"/>`)
		}
	}
	if p.AutoSpaceDN != nil && (pd == nil || pd.hasAutoSpaceDN || !boolPtrEq(p.AutoSpaceDN, pd.hasAutoDNVal, pd.autoDNVal)) {
		if *p.AutoSpaceDN {
			ppr.WriteString(`<w:autoSpaceDN w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:autoSpaceDN w:val="0"/>`)
		}
	}
	if p.RTL && (pd == nil || pd.hasRTL || p.RTL != pd.rtl) {
		ppr.WriteString(`<w:bidi/>`)
	}
	if p.AdjustRightIndent != nil && (pd == nil || pd.hasAdjustRight || !boolPtrEq(p.AdjustRightIndent, pd.hasAdjustRightVal, pd.adjustRightVal)) {
		if *p.AdjustRightIndent {
			ppr.WriteString(`<w:adjustRightInd w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:adjustRightInd w:val="0"/>`)
		}
	}
	if p.SnapToGrid != nil && (pd == nil || pd.hasSnapToGrid || !boolPtrEq(p.SnapToGrid, pd.hasSnapVal, pd.snapVal)) {
		if *p.SnapToGrid {
			ppr.WriteString(`<w:snapToGrid w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:snapToGrid w:val="0"/>`)
		}
	}
	emitSB := (p.SpaceBefore > 0 || p.ExplicitSpaceBefore) && (pd == nil || pd.hasSpaceBefore || math.Abs(p.SpaceBefore-pd.spaceBefore) > 0.01)
	emitSBLines := p.SpaceBeforeLines > 0 && (pd == nil || pd.hasSpaceBeforeLines || math.Abs(p.SpaceBeforeLines-pd.spaceBeforeLines) > 0.001)
	emitBeforeAuto := p.BeforeAutoSpacing != nil && (pd == nil || pd.hasBeforeAuto || !boolPtrEq(p.BeforeAutoSpacing, pd.hasBeforeAutoVal, pd.beforeAutoVal))
	emitSA := (p.SpaceAfter > 0 || p.ExplicitSpaceAfter) && (pd == nil || pd.hasSpaceAfter || math.Abs(p.SpaceAfter-pd.spaceAfter) > 0.01)
	emitSALines := p.SpaceAfterLines > 0 && (pd == nil || pd.hasSpaceAfterLines || math.Abs(p.SpaceAfterLines-pd.spaceAfterLines) > 0.001)
	emitAfterAuto := p.AfterAutoSpacing != nil && (pd == nil || pd.hasAfterAuto || !boolPtrEq(p.AfterAutoSpacing, pd.hasAfterAutoVal, pd.afterAutoVal))
	emitLine := (p.LineSpacing > 0 || p.LineRule != "") && (pd == nil || pd.hasLine || math.Abs(p.LineSpacing-pd.lineSpacing) > 0.001 || p.LineRule != pd.lineRule)
	if emitSB || emitSBLines || emitBeforeAuto || emitSA || emitSALines || emitAfterAuto || emitLine {
		ppr.WriteString(`<w:spacing`)
		if emitSB {
			ppr.WriteString(` w:before="`)
			docxWriteInt(ppr, docxPtToTwips(p.SpaceBefore))
			ppr.WriteByte('"')
		}
		if emitSBLines {
			ppr.WriteString(` w:beforeLines="`)
			docxWriteInt(ppr, docxRoundInt64(p.SpaceBeforeLines*100.0))
			ppr.WriteByte('"')
		}
		if emitBeforeAuto {
			if *p.BeforeAutoSpacing {
				ppr.WriteString(` w:beforeAutospacing="1"`)
			} else {
				ppr.WriteString(` w:beforeAutospacing="0"`)
			}
		}
		if emitSA {
			ppr.WriteString(` w:after="`)
			docxWriteInt(ppr, docxPtToTwips(p.SpaceAfter))
			ppr.WriteByte('"')
		}
		if emitSALines {
			ppr.WriteString(` w:afterLines="`)
			docxWriteInt(ppr, docxRoundInt64(p.SpaceAfterLines*100.0))
			ppr.WriteByte('"')
		}
		if emitAfterAuto {
			if *p.AfterAutoSpacing {
				ppr.WriteString(` w:afterAutospacing="1"`)
			} else {
				ppr.WriteString(` w:afterAutospacing="0"`)
			}
		}
		if emitLine && p.LineSpacing > 0 {
			switch p.LineRule {
			case "exact":
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="exact"`)
			case "atLeast":
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="atLeast"`)
			default:
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, docxRoundInt64(p.LineSpacing*240.0))
				ppr.WriteString(`" w:lineRule="auto"`)
			}
		}
		ppr.WriteString(`/>`)
	}
	emitIndL := (p.IndentLeft != 0 || p.ExplicitIndentLeft) && (pd == nil || pd.hasIndentLeft || math.Abs(p.IndentLeft-pd.indentLeft) > 0.01)
	emitLeftCh := p.LeftChars != 0 && (pd == nil || pd.hasLeftChars || math.Abs(p.LeftChars-pd.leftChars) > 0.001)
	emitIndR := (p.IndentRight != 0 || p.ExplicitIndentRight) && (pd == nil || pd.hasIndentRight || math.Abs(p.IndentRight-pd.indentRight) > 0.01)
	emitRightCh := p.RightChars != 0 && (pd == nil || pd.hasRightChars || math.Abs(p.RightChars-pd.rightChars) > 0.001)
	emitFirst := (p.FirstLine != 0 || p.ExplicitFirstLine) && (pd == nil || pd.hasFirstLine || math.Abs(p.FirstLine-pd.firstLine) > 0.01)
	emitHangCh := p.HangingChars != 0 && (pd == nil || pd.hasHangingChars || math.Abs(p.HangingChars-pd.hangingChars) > 0.001)
	emitFirstCh := p.FirstLineChars != 0 && (pd == nil || pd.hasFirstLineChars || math.Abs(p.FirstLineChars-pd.firstLineChars) > 0.001)
	if emitIndL || emitLeftCh || emitIndR || emitRightCh || emitFirst || emitHangCh || emitFirstCh {
		ppr.WriteString(`<w:ind`)
		if emitIndL {
			ppr.WriteString(` w:left="`)
			docxWriteInt(ppr, docxPtToTwips(p.IndentLeft))
			ppr.WriteByte('"')
		}
		if emitLeftCh {
			ppr.WriteString(` w:leftChars="`)
			docxWriteInt(ppr, docxRoundInt64(p.LeftChars*100.0))
			ppr.WriteByte('"')
		}
		if emitIndR {
			ppr.WriteString(` w:right="`)
			docxWriteInt(ppr, docxPtToTwips(p.IndentRight))
			ppr.WriteByte('"')
		}
		if emitRightCh {
			ppr.WriteString(` w:rightChars="`)
			docxWriteInt(ppr, docxRoundInt64(p.RightChars*100.0))
			ppr.WriteByte('"')
		}
		if emitFirst {
			if p.FirstLine > 0 || (p.ExplicitFirstLine && p.FirstLine == 0 && p.HangingChars == 0) {
				ppr.WriteString(` w:firstLine="`)
				docxWriteInt(ppr, docxPtToTwips(p.FirstLine))
				ppr.WriteByte('"')
			} else if p.FirstLine < 0 {
				ppr.WriteString(` w:hanging="`)
				docxWriteInt(ppr, docxPtToTwips(-p.FirstLine))
				ppr.WriteByte('"')
			}
		}
		if emitHangCh {
			ppr.WriteString(` w:hangingChars="`)
			docxWriteInt(ppr, docxRoundInt64(p.HangingChars*100.0))
			ppr.WriteByte('"')
		} else if emitFirstCh {
			ppr.WriteString(` w:firstLineChars="`)
			docxWriteInt(ppr, docxRoundInt64(p.FirstLineChars*100.0))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	}
	if pd == nil || pd.hasContextualSp || p.ContextualSpacing != pd.contextualSpacing {
		if p.ContextualSpacing {
			ppr.WriteString(`<w:contextualSpacing/>`)
		} else if p.ExplicitContextualSpacing || (pd != nil && pd.contextualSpacing) {
			ppr.WriteString(`<w:contextualSpacing w:val="0"/>`)
		}
	}
	if p.MirrorIndents && (pd == nil || pd.hasMirrorIndents || p.MirrorIndents != pd.mirrorIndents) {
		ppr.WriteString(`<w:mirrorIndents/>`)
	}
	if p.Align != "" && (p.Align != "left" || p.ExplicitAlign) && (pd == nil || pd.hasAlign || p.Align != pd.align) {
		jc := p.Align
		if jc == "justify" {
			jc = "both"
		}
		ppr.WriteString(`<w:jc w:val="`)
		writeXMLEscaped(ppr, jc)
		ppr.WriteString(`"/>`)
	}
	if p.TextVerticalAlign != "" && (pd == nil || pd.hasTextVAlign || p.TextVerticalAlign != pd.textVAlign) {
		ppr.WriteString(`<w:textAlignment w:val="`)
		writeXMLEscaped(ppr, p.TextVerticalAlign)
		ppr.WriteString(`"/>`)
	}
	if p.TextBoxTightWrap != "" && (pd == nil || pd.hasTextBoxTightWrap || p.TextBoxTightWrap != pd.textBoxTightWrap) {
		ppr.WriteString(`<w:textboxTightWrap w:val="`)
		writeXMLEscaped(ppr, p.TextBoxTightWrap)
		ppr.WriteString(`"/>`)
	}
	if pd == nil || pd.hasOutlineLevel || p.OutlineLevel != pd.outlineLevel {
		if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
			ppr.WriteString(`<w:outlineLvl w:val="`)
			docxWriteInt(ppr, int64(p.OutlineLevel-1))
			ppr.WriteString(`"/>`)
		} else if p.ExplicitOutlineLevel {
			ppr.WriteString(`<w:outlineLvl w:val="9"/>`)
		}
	}
	if p.DivID > 0 && (pd == nil || pd.hasDivID || p.DivID != pd.divID) {
		ppr.WriteString(`<w:divId w:val="`)
		docxWriteInt(ppr, int64(p.DivID))
		ppr.WriteString(`"/>`)
	}
	if p.Collapsed {
		ppr.WriteString(`<w15:collapsed/>`)
	}
}

// docxWriteStylePPr 序列化样式定义中的<w:pPr>段落样式属性（严格遵循ECMA-376顺序）
// 入参: b 目标字节缓冲区, p 段落样式模板指针
func docxWriteStylePPr(b *bytes.Buffer, p *WordParagraph) {
	if p == nil {
		return
	}
	var ppr bytes.Buffer
	docxWritePPrBody(&ppr, p, false, p.ListID, p.ListLevel)
	if p.Revision != nil && strings.EqualFold(p.Revision.Type, "pPrChange") {
		docxWriteRevChangeTag(&ppr, "pPrChange", "pPr", p.Revision)
	}
	if ppr.Len() > 0 {
		b.WriteString(`<w:pPr>`)
		b.Write(ppr.Bytes())
		b.WriteString(`</w:pPr>`)
	}
}

// docxWriteStyleTblPr 序列化样式定义中的<w:tblPr>表格样式属性（含tblW、tblLayout、tblLook与RTL）
// 入参: b 目标字节缓冲区, tbl 表格样式模板指针
func docxWriteStyleTblPr(b *bytes.Buffer, tbl *WordTable) {
	if tbl == nil {
		return
	}
	var tpr bytes.Buffer
	if tbl.RTL {
		tpr.WriteString(`<w:bidiVisual/>`)
	}
	if tbl.WidthType == "pct" && tbl.Width > 0 {
		tpr.WriteString(`<w:tblW w:w="`)
		docxWriteInt(&tpr, docxRoundInt64(tbl.Width*5000.0))
		tpr.WriteString(`" w:type="pct"/>`)
	} else if tbl.Width > 0 {
		tpr.WriteString(`<w:tblW w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.Width))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Align != "" {
		tpr.WriteString(`<w:jc w:val="`)
		writeXMLEscaped(&tpr, tbl.Align)
		tpr.WriteString(`"/>`)
	}
	if tbl.CellSpacing > 0 {
		tpr.WriteString(`<w:tblCellSpacing w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.CellSpacing))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Indent != 0 {
		tpr.WriteString(`<w:tblInd w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.Indent))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
	hasBdr := false
	for i := 0; i < 6; i++ {
		if tbl.Borders[i] != nil || tbl.ExplicitBorders[i] {
			hasBdr = true
			break
		}
	}
	if hasBdr {
		tpr.WriteString(`<w:tblBorders>`)
		docxWriteBorderTagEx(&tpr, "top", tbl.Borders[0], tbl.BorderStyles[0], tbl.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&tpr, "left", tbl.Borders[3], tbl.BorderStyles[3], tbl.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&tpr, "bottom", tbl.Borders[2], tbl.BorderStyles[2], tbl.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&tpr, "right", tbl.Borders[1], tbl.BorderStyles[1], tbl.ExplicitBorders[1], 0)
		docxWriteBorderTagEx(&tpr, "insideH", tbl.Borders[4], tbl.BorderStyles[4], tbl.ExplicitBorders[4], 0)
		docxWriteBorderTagEx(&tpr, "insideV", tbl.Borders[5], tbl.BorderStyles[5], tbl.ExplicitBorders[5], 0)
		tpr.WriteString(`</w:tblBorders>`)
	}
	docxWriteWordShd(&tpr, tbl.Shading, tbl.ShadingPaint)
	if tbl.HasLayout {
		if tbl.LayoutFixed {
			tpr.WriteString(`<w:tblLayout w:type="fixed"/>`)
		} else {
			tpr.WriteString(`<w:tblLayout w:type="autofit"/>`)
		}
	}
	if tbl.HasDefaultPadding[0] || tbl.HasDefaultPadding[1] || tbl.HasDefaultPadding[2] || tbl.HasDefaultPadding[3] {
		tpr.WriteString(`<w:tblCellMar>`)
		if tbl.HasDefaultPadding[0] {
			tpr.WriteString(`<w:top w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[0]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[3] {
			tpr.WriteString(`<w:left w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[3]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[2] {
			tpr.WriteString(`<w:bottom w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[2]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[1] {
			tpr.WriteString(`<w:right w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[1]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		tpr.WriteString(`</w:tblCellMar>`)
	}
	if tbl.Look != nil {
		docxWriteTableLookXML(&tpr, tbl.Look)
	}
	if tpr.Len() > 0 {
		b.WriteString(`<w:tblPr>`)
		b.Write(tpr.Bytes())
		b.WriteString(`</w:tblPr>`)
	}
}

// docxWriteStyleTcPr 序列化样式定义中的<w:tcPr>单元格样式属性（含边框、边距、底纹、文本方向与垂直对齐）
// 入参: b 目标字节缓冲区, cell 单元格样式模板指针
func docxWriteStyleTcPr(b *bytes.Buffer, cell *WordTableCell) {
	if cell == nil {
		return
	}
	var tcpr bytes.Buffer
	hasBdr := cell.DiagTLBR != nil || cell.DiagBLTR != nil
	for i := 0; i < 4; i++ {
		if cell.Borders[i] != nil || cell.ExplicitBorders[i] {
			hasBdr = true
			break
		}
	}
	if hasBdr {
		tcpr.WriteString(`<w:tcBorders>`)
		docxWriteBorderTagEx(&tcpr, "top", cell.Borders[0], cell.BorderStyles[0], cell.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&tcpr, "left", cell.Borders[3], cell.BorderStyles[3], cell.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&tcpr, "bottom", cell.Borders[2], cell.BorderStyles[2], cell.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&tcpr, "right", cell.Borders[1], cell.BorderStyles[1], cell.ExplicitBorders[1], 0)
		if cell.DiagTLBR != nil {
			docxWriteBorderTagEx(&tcpr, "tl2br", cell.DiagTLBR, cell.DiagTLBRStyle, false, 0)
		}
		if cell.DiagBLTR != nil {
			docxWriteBorderTagEx(&tcpr, "tr2bl", cell.DiagBLTR, cell.DiagBLTRStyle, false, 0)
		}
		tcpr.WriteString(`</w:tcBorders>`)
	}
	docxWriteWordShd(&tcpr, cell.Shading, cell.ShadingPaint)
	if cell.NoWrap {
		tcpr.WriteString(`<w:noWrap/>`)
	}
	if cell.HasPadding[0] || cell.HasPadding[1] || cell.HasPadding[2] || cell.HasPadding[3] ||
		cell.Padding[0] > 0 || cell.Padding[1] > 0 || cell.Padding[2] > 0 || cell.Padding[3] > 0 {
		tcpr.WriteString(`<w:tcMar>`)
		if cell.HasPadding[0] || cell.Padding[0] > 0 {
			tcpr.WriteString(`<w:top w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[0]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[3] || cell.Padding[3] > 0 {
			tcpr.WriteString(`<w:left w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[3]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[2] || cell.Padding[2] > 0 {
			tcpr.WriteString(`<w:bottom w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[2]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[1] || cell.Padding[1] > 0 {
			tcpr.WriteString(`<w:right w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[1]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		tcpr.WriteString(`</w:tcMar>`)
	}
	if cell.TextDirection != "" {
		tcpr.WriteString(`<w:textDirection w:val="`)
		writeXMLEscaped(&tcpr, cell.TextDirection)
		tcpr.WriteString(`"/>`)
	}
	if cell.FitText {
		tcpr.WriteString(`<w:tcFitText/>`)
	}
	if cell.VerticalAlign != "" {
		tcpr.WriteString(`<w:vAlign w:val="`)
		writeXMLEscaped(&tcpr, cell.VerticalAlign)
		tcpr.WriteString(`"/>`)
	}
	if cell.HideMark {
		tcpr.WriteString(`<w:hideMark/>`)
	}
	if tcpr.Len() > 0 {
		b.WriteString(`<w:tcPr>`)
		b.Write(tcpr.Bytes())
		b.WriteString(`</w:tcPr>`)
	}
}

// docxWriteStyleTrPr 序列化样式定义中的<w:trPr>表格行样式属性
// 入参: b 目标字节缓冲区, row 表格行样式模板指针
func docxWriteStyleTrPr(b *bytes.Buffer, row *WordTableRow) {
	if row == nil {
		return
	}
	var tr bytes.Buffer
	if row.GridBefore > 0 {
		tr.WriteString(`<w:gridBefore w:val="`)
		docxWriteInt(&tr, int64(row.GridBefore))
		tr.WriteString(`"/>`)
	}
	if row.GridAfter > 0 {
		tr.WriteString(`<w:gridAfter w:val="`)
		docxWriteInt(&tr, int64(row.GridAfter))
		tr.WriteString(`"/>`)
	}
	if row.CantSplit {
		tr.WriteString(`<w:cantSplit/>`)
	}
	if row.Height > 0 {
		rule := "atLeast"
		if row.ExactHeight {
			rule = "exact"
		}
		tr.WriteString(`<w:trHeight w:val="`)
		docxWriteInt(&tr, docxPtToTwips(row.Height))
		tr.WriteString(`" w:hRule="`)
		tr.WriteString(rule)
		tr.WriteString(`"/>`)
	}
	if row.IsHeader {
		tr.WriteString(`<w:tblHeader/>`)
	}
	if tr.Len() > 0 {
		b.WriteString(`<w:trPr>`)
		b.Write(tr.Bytes())
		b.WriteString(`</w:trPr>`)
	}
}

// docxWriteLatentStylesXML 序列化word/styles.xml中的<w:latentStyles>潜在样式全局默认与例外表
// 入参: b 目标字节缓冲区, ls 潜在样式配置指针
func docxWriteLatentStylesXML(b *bytes.Buffer, ls *WordLatentStyles) {
	if ls == nil {
		return
	}
	if len(ls.RawXML) > 0 {
		b.Write(ls.RawXML)
		return
	}
	b01 := func(v bool) string {
		if v {
			return "1"
		}
		return "0"
	}
	b.WriteString(`<w:latentStyles w:defLockedState="`)
	b.WriteString(b01(ls.DefaultLockedState))
	b.WriteString(`" w:defUIPriority="`)
	docxWriteInt(b, int64(ls.DefaultUIPriority))
	b.WriteString(`" w:defSemiHidden="`)
	b.WriteString(b01(ls.DefaultSemiHidden))
	b.WriteString(`" w:defUnhideWhenUsed="`)
	b.WriteString(b01(ls.DefaultUnhideWhenUsed))
	b.WriteString(`" w:defQFormat="`)
	b.WriteString(b01(ls.DefaultQuickFormat))
	b.WriteByte('"')
	if ls.Count > 0 {
		b.WriteString(` w:count="`)
		docxWriteInt(b, int64(ls.Count))
		b.WriteByte('"')
	}
	if len(ls.Exceptions) == 0 {
		b.WriteString(`/>`)
		return
	}
	b.WriteByte('>')
	for _, ex := range ls.Exceptions {
		if ex.Name == "" {
			continue
		}
		b.WriteString(`<w:lsdException w:name="`)
		writeXMLEscaped(b, ex.Name)
		b.WriteByte('"')
		if ex.Locked != nil {
			b.WriteString(` w:locked="`)
			b.WriteString(b01(*ex.Locked))
			b.WriteByte('"')
		}
		if ex.UIPriority != nil {
			b.WriteString(` w:uiPriority="`)
			docxWriteInt(b, int64(*ex.UIPriority))
			b.WriteByte('"')
		}
		if ex.SemiHidden != nil {
			b.WriteString(` w:semiHidden="`)
			b.WriteString(b01(*ex.SemiHidden))
			b.WriteByte('"')
		}
		if ex.UnhideWhenUsed != nil {
			b.WriteString(` w:unhideWhenUsed="`)
			b.WriteString(b01(*ex.UnhideWhenUsed))
			b.WriteByte('"')
		}
		if ex.QuickFormat != nil {
			b.WriteString(` w:qFormat="`)
			b.WriteString(b01(*ex.QuickFormat))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	b.WriteString(`</w:latentStyles>`)
}

// docxBuildStyleElemXML 将单个WordStyleDef序列化为<w:style>完整XML节点（含link/uiPriority/semiHidden/locked/trPr/tblStylePr）
// 入参: st 自定义样式定义
// 返回: []byte 序列化后的style元素XML字节
func docxBuildStyleElemXML(st WordStyleDef) []byte {
	var b bytes.Buffer
	typ := strings.ToLower(strings.TrimSpace(st.Type))
	if typ == "" {
		typ = "paragraph"
	}
	b.WriteString(`<w:style w:type="`)
	writeXMLEscaped(&b, typ)
	b.WriteByte('"')
	if st.IsDefault {
		b.WriteString(` w:default="1"`)
	}
	b.WriteString(` w:styleId="`)
	writeXMLEscaped(&b, st.ID)
	b.WriteString(`">`)
	name := st.Name
	if name == "" {
		name = st.ID
	}
	b.WriteString(`<w:name w:val="`)
	writeXMLEscaped(&b, name)
	b.WriteString(`"/>`)
	if st.BasedOn != "" {
		b.WriteString(`<w:basedOn w:val="`)
		writeXMLEscaped(&b, st.BasedOn)
		b.WriteString(`"/>`)
	}
	if st.Next != "" {
		b.WriteString(`<w:next w:val="`)
		writeXMLEscaped(&b, st.Next)
		b.WriteString(`"/>`)
	}
	if st.Link != "" {
		b.WriteString(`<w:link w:val="`)
		writeXMLEscaped(&b, st.Link)
		b.WriteString(`"/>`)
	}
	if st.HasUIPriority {
		b.WriteString(`<w:uiPriority w:val="`)
		docxWriteInt(&b, int64(st.UIPriority))
		b.WriteString(`"/>`)
	}
	if st.SemiHidden {
		b.WriteString(`<w:semiHidden/>`)
	}
	if st.UnhideWhenUsed {
		b.WriteString(`<w:unhideWhenUsed/>`)
	}
	if !st.HasQuickFormat || st.QuickFormat {
		b.WriteString(`<w:qFormat/>`)
	}
	if st.Locked {
		b.WriteString(`<w:locked/>`)
	}
	if st.Paragraph != nil {
		docxWriteStylePPr(&b, st.Paragraph)
	}
	if st.Run != nil {
		docxWriteRPr(&b, *st.Run)
	}
	if st.Table != nil {
		docxWriteStyleTblPr(&b, st.Table)
	}
	if st.Row != nil {
		docxWriteStyleTrPr(&b, st.Row)
	}
	if st.Cell != nil {
		docxWriteStyleTcPr(&b, st.Cell)
	}
	for _, cond := range st.TableConds {
		if cond.Type == "" {
			continue
		}
		b.WriteString(`<w:tblStylePr w:type="`)
		writeXMLEscaped(&b, cond.Type)
		b.WriteString(`">`)
		if cond.Paragraph != nil {
			docxWriteStylePPr(&b, cond.Paragraph)
		}
		if cond.Run != nil {
			docxWriteRPr(&b, *cond.Run)
		}
		if cond.Table != nil {
			docxWriteStyleTblPr(&b, cond.Table)
		}
		if cond.Row != nil {
			docxWriteStyleTrPr(&b, cond.Row)
		}
		if cond.Cell != nil {
			docxWriteStyleTcPr(&b, cond.Cell)
		}
		b.WriteString(`</w:tblStylePr>`)
	}
	b.WriteString(`</w:style>`)
	return b.Bytes()
}

// docxWriteDocDefaultsXML 序列化word/styles.xml的<w:docDefaults>节点
// 入参: b 目标字节缓冲区, defaults 文档默认段落与字符属性指针
func docxWriteDocDefaultsXML(b *bytes.Buffer, defaults *WordDocDefaults) {
	b.WriteString(`<w:docDefaults><w:rPrDefault>`)
	if defaults != nil && defaults.Run != nil {
		docxWriteRPr(b, *defaults.Run)
	} else {
		b.WriteString(`<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="等线" w:cs="Calibri"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>`)
	}
	b.WriteString(`</w:rPrDefault><w:pPrDefault>`)
	if defaults != nil && defaults.Paragraph != nil {
		docxWriteStylePPr(b, defaults.Paragraph)
	} else {
		b.WriteString(`<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>`)
	}
	b.WriteString(`</w:pPrDefault></w:docDefaults>`)
}

// docxMergeStylesXML 在PreserveOriginal模式下将修改后的样式、删除样式、docDefaults与latentStyles增量合并回原包styles.xml
// 入参: orig 原包word/styles.xml字节, custom 当前文档样式切片, modified 本次显式新增或覆盖的styleId集合, deleted 本次显式删除的styleId集合, defaults 文档默认属性指针, replaceDefaults 是否替换docDefaults, latent 潜在样式指针, replaceLatent 是否替换latentStyles
// 返回: []byte 增量合并后的styles.xml字节
func docxMergeStylesXML(orig []byte, custom []WordStyleDef, modified map[string]bool, deleted map[string]bool, defaults *WordDocDefaults, replaceDefaults bool, latent *WordLatentStyles, replaceLatent bool) []byte {
	orig = stripUTF8BOM(orig)
	if len(orig) == 0 {
		return docxBuildStylesXMLWithCustom(custom, defaults, latent)
	}
	if len(modified) == 0 && len(deleted) == 0 && !replaceDefaults && !replaceLatent {
		return orig
	}
	deletedLow := make(map[string]bool, len(deleted))
	for k, v := range deleted {
		if v && strings.TrimSpace(k) != "" {
			deletedLow[strings.ToLower(strings.TrimSpace(k))] = true
		}
	}
	modifiedLow := make(map[string]bool, len(modified))
	for k, v := range modified {
		if v && strings.TrimSpace(k) != "" {
			modifiedLow[strings.ToLower(strings.TrimSpace(k))] = true
		}
	}
	byIDLow := make(map[string]WordStyleDef, len(modifiedLow))
	var order []string
	for _, st := range custom {
		lowID := strings.ToLower(strings.TrimSpace(st.ID))
		if lowID != "" && modifiedLow[lowID] && !deletedLow[lowID] {
			if _, seen := byIDLow[lowID]; !seen {
				order = append(order, lowID)
			}
			byIDLow[lowID] = st
		}
	}
	isDropOrReplace := func(sid string) bool {
		low := strings.ToLower(strings.TrimSpace(sid))
		if _, hit := byIDLow[low]; hit {
			return true
		}
		return deletedLow[low]
	}
	type byteSpan struct {
		start   int
		end     int
		replace []byte
	}
	var spans []byteSpan
	hasDocDef := false
	hasLatent := false
	sc := newXMLScanner(orig)
	for sc.next() {
		if sc.kind == xmlStart {
			if sc.isLocal("style") {
				sid := sc.attrValue("styleId")
				if isDropOrReplace(sid) {
					spStart := sc.tagStart
					sc.skipElement()
					spans = append(spans, byteSpan{start: spStart, end: sc.pos})
				}
			} else if replaceDefaults && sc.isLocal("docDefaults") {
				hasDocDef = true
				spStart := sc.tagStart
				sc.skipElement()
				var db bytes.Buffer
				docxWriteDocDefaultsXML(&db, defaults)
				spans = append(spans, byteSpan{start: spStart, end: sc.pos, replace: db.Bytes()})
			} else if replaceLatent && sc.isLocal("latentStyles") {
				hasLatent = true
				spStart := sc.tagStart
				sc.skipElement()
				var lb bytes.Buffer
				docxWriteLatentStylesXML(&lb, latent)
				spans = append(spans, byteSpan{start: spStart, end: sc.pos, replace: lb.Bytes()})
			}
		} else if sc.kind == xmlSelfClose {
			if sc.isLocal("style") {
				sid := sc.attrValue("styleId")
				if isDropOrReplace(sid) {
					spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos})
				}
			} else if replaceDefaults && sc.isLocal("docDefaults") {
				hasDocDef = true
				var db bytes.Buffer
				docxWriteDocDefaultsXML(&db, defaults)
				spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos, replace: db.Bytes()})
			} else if replaceLatent && sc.isLocal("latentStyles") {
				hasLatent = true
				var lb bytes.Buffer
				docxWriteLatentStylesXML(&lb, latent)
				spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos, replace: lb.Bytes()})
			}
		}
	}
	var cleaned bytes.Buffer
	cleaned.Grow(len(orig) + len(order)*256 + 512)
	cursor := 0
	for _, sp := range spans {
		if sp.start > cursor && sp.start <= len(orig) {
			cleaned.Write(orig[cursor:sp.start])
		}
		if len(sp.replace) > 0 {
			cleaned.Write(sp.replace)
		}
		if sp.end > cursor {
			cursor = sp.end
		}
	}
	if cursor < len(orig) {
		cleaned.Write(orig[cursor:])
	}
	data := cleaned.Bytes()
	needDef := replaceDefaults && !hasDocDef && defaults != nil
	needLat := replaceLatent && !hasLatent && latent != nil
	if needDef || needLat || len(order) > 0 {
		rootSc := newXMLScanner(data)
		for rootSc.next() {
			if rootSc.kind == xmlSelfClose && rootSc.isLocal("styles") {
				rawTag := data[rootSc.tagStart:rootSc.pos]
				tagName := string(rootSc.rawName)
				var exp bytes.Buffer
				exp.Write(data[:rootSc.tagStart])
				exp.Write(rawTag[:len(rawTag)-2])
				exp.WriteByte('>')
				exp.WriteString("</")
				exp.WriteString(tagName)
				exp.WriteByte('>')
				exp.Write(data[rootSc.pos:])
				data = exp.Bytes()
				break
			}
			if rootSc.kind == xmlStart && rootSc.isLocal("styles") {
				break
			}
		}
	}
	if needDef || needLat {
		stylesOpenEnd := -1
		docDefEnd := -1
		posSc := newXMLScanner(data)
		depth := 0
		for posSc.next() {
			switch posSc.kind {
			case xmlStart:
				if depth == 0 && posSc.isLocal("styles") {
					stylesOpenEnd = posSc.pos
					depth++
				} else if depth == 1 && posSc.isLocal("docDefaults") {
					posSc.skipElement()
					docDefEnd = posSc.pos
				} else {
					depth++
				}
			case xmlSelfClose:
				if depth == 1 && posSc.isLocal("docDefaults") {
					docDefEnd = posSc.pos
				}
			case xmlEnd:
				if depth > 0 {
					depth--
				}
			}
		}
		if stylesOpenEnd >= 0 {
			if needDef && needLat {
				var prep bytes.Buffer
				prep.Write(data[:stylesOpenEnd])
				docxWriteDocDefaultsXML(&prep, defaults)
				docxWriteLatentStylesXML(&prep, latent)
				prep.Write(data[stylesOpenEnd:])
				data = prep.Bytes()
			} else if needDef {
				var prep bytes.Buffer
				prep.Write(data[:stylesOpenEnd])
				docxWriteDocDefaultsXML(&prep, defaults)
				prep.Write(data[stylesOpenEnd:])
				data = prep.Bytes()
			} else if needLat {
				insertAt := stylesOpenEnd
				if docDefEnd > stylesOpenEnd {
					insertAt = docDefEnd
				}
				var prep bytes.Buffer
				prep.Write(data[:insertAt])
				docxWriteLatentStylesXML(&prep, latent)
				prep.Write(data[insertAt:])
				data = prep.Bytes()
			}
		}
	}
	merged := data
	if len(order) > 0 {
		idx := -1
		endSc := newXMLScanner(data)
		depth := 0
		for endSc.next() {
			switch endSc.kind {
			case xmlStart:
				depth++
			case xmlEnd:
				if depth == 1 && endSc.isLocal("styles") {
					idx = endSc.tagStart
				}
				if depth > 0 {
					depth--
				}
			}
		}
		if idx >= 0 {
			var out bytes.Buffer
			out.Grow(len(data) + len(order)*256 + 64)
			out.Write(data[:idx])
			for _, id := range order {
				out.Write(docxBuildStyleElemXML(byIDLow[id]))
			}
			out.Write(data[idx:])
			merged = out.Bytes()
		}
	}
	needW14 := bytes.Contains(merged, []byte("<w14:"))
	needW15 := bytes.Contains(merged, []byte("<w15:"))
	needW := bytes.Contains(merged, []byte("<w:"))
	if needW14 || needW15 || needW {
		rootSc := newXMLScanner(merged)
		for rootSc.next() {
			if rootSc.kind == xmlStart && rootSc.isLocal("styles") {
				for _, a := range rootSc.attrs {
					if bytes.Equal(a.name, []byte("xmlns:w")) {
						needW = false
					} else if bytes.Equal(a.name, []byte("xmlns:w14")) {
						needW14 = false
					} else if bytes.Equal(a.name, []byte("xmlns:w15")) {
						needW15 = false
					}
				}
				if !needW && !needW14 && !needW15 {
					break
				}
				openEnd := rootSc.pos - 1
				if openEnd > 0 && openEnd < len(merged) && merged[openEnd] == '>' {
					var inj bytes.Buffer
					inj.Grow(len(merged) + 192)
					inj.Write(merged[:openEnd])
					if needW {
						inj.WriteString(` xmlns:w="`)
						inj.WriteString(docxNSWord)
						inj.WriteByte('"')
					}
					if needW14 {
						inj.WriteString(` xmlns:w14="`)
						inj.WriteString(docxNSW14)
						inj.WriteByte('"')
					}
					if needW15 {
						inj.WriteString(` xmlns:w15="`)
						inj.WriteString(docxNSW15)
						inj.WriteByte('"')
					}
					inj.Write(merged[openEnd:])
					return inj.Bytes()
				}
				break
			}
		}
	}
	return merged
}

// docxMergeNumberingXML 在PreserveOriginal模式下将重构的numbering.xml与原包合并并按CT_AbstractNum顺序保留未建模元数据
// 入参: orig 原包word/numbering.xml字节, rebuilt 重构生成的word/numbering.xml字节
// 返回: []byte 保留原未建模元数据后的numbering.xml字节
func docxMergeNumberingXML(orig, rebuilt []byte) []byte {
	orig = stripUTF8BOM(orig)
	rebuilt = stripUTF8BOM(rebuilt)
	if len(orig) == 0 || len(rebuilt) == 0 {
		return rebuilt
	}
	type absMeta struct {
		nsid         string
		tmpl         string
		name         string
		styleLink    string
		numStyleLink string
	}
	metaByAbs := make(map[int]absMeta)
	sc := newXMLScanner(orig)
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("abstractNum") {
			continue
		}
		absID, ok := parseIntBytes(attrOrEmpty(sc, "abstractNumId"))
		if !ok {
			continue
		}
		var m absMeta
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 && (sc.isLocal("nsid") || sc.isLocal("tmpl") || sc.isLocal("name") || sc.isLocal("styleLink") || sc.isLocal("numStyleLink")) {
					loc := string(sc.local)
					st := sc.tagStart
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					ed := sc.pos
					if st >= 0 && ed > st && ed <= len(orig) {
						raw := string(orig[st:ed])
						switch loc {
						case "nsid":
							m.nsid = raw
						case "tmpl":
							m.tmpl = raw
						case "name":
							m.name = raw
						case "styleLink":
							m.styleLink = raw
						case "numStyleLink":
							m.numStyleLink = raw
						}
					}
					continue
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		if m.nsid != "" || m.tmpl != "" || m.name != "" || m.styleLink != "" || m.numStyleLink != "" {
			metaByAbs[int(absID)] = m
		}
	}
	if len(metaByAbs) == 0 {
		return rebuilt
	}
	var out bytes.Buffer
	out.Grow(len(rebuilt) + len(metaByAbs)*128)
	cursor := 0
	sc2 := newXMLScanner(rebuilt)
	for sc2.next() {
		if sc2.kind != xmlStart || !sc2.isLocal("abstractNum") {
			continue
		}
		absID, ok := parseIntBytes(attrOrEmpty(sc2, "abstractNumId"))
		if !ok {
			continue
		}
		m, exists := metaByAbs[int(absID)]
		if !exists {
			continue
		}
		openEnd := sc2.pos
		var curNsid, curMulti, curTmpl, curName, curStyleLink, curNumStyleLink string
		var tailChildren []byte
		closeStart := -1
		elemEnd := -1
		depth := 1
		for depth > 0 && sc2.next() {
			switch sc2.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					loc := string(sc2.local)
					st := sc2.tagStart
					if sc2.kind == xmlStart {
						sc2.skipElement()
					}
					ed := sc2.pos
					if st >= 0 && ed > st && ed <= len(rebuilt) {
						raw := rebuilt[st:ed]
						switch loc {
						case "nsid":
							curNsid = string(raw)
						case "multiLevelType":
							curMulti = string(raw)
						case "tmpl":
							curTmpl = string(raw)
						case "name":
							curName = string(raw)
						case "styleLink":
							curStyleLink = string(raw)
						case "numStyleLink":
							curNumStyleLink = string(raw)
						default:
							tailChildren = append(tailChildren, raw...)
						}
					}
					continue
				}
				if sc2.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
				if depth == 0 {
					closeStart = sc2.tagStart
					elemEnd = sc2.pos
				}
			}
		}
		if openEnd < cursor || closeStart < openEnd || elemEnd > len(rebuilt) {
			continue
		}
		out.Write(rebuilt[cursor:openEnd])
		if curNsid != "" {
			out.WriteString(curNsid)
		} else if m.nsid != "" {
			out.WriteString(m.nsid)
		}
		if curMulti != "" {
			out.WriteString(curMulti)
		}
		if curTmpl != "" {
			out.WriteString(curTmpl)
		} else if m.tmpl != "" {
			out.WriteString(m.tmpl)
		}
		if curName != "" {
			out.WriteString(curName)
		} else if m.name != "" {
			out.WriteString(m.name)
		}
		if curStyleLink != "" {
			out.WriteString(curStyleLink)
		} else if m.styleLink != "" {
			out.WriteString(m.styleLink)
		}
		if curNumStyleLink != "" {
			out.WriteString(curNumStyleLink)
		} else if m.numStyleLink != "" {
			out.WriteString(m.numStyleLink)
		}
		out.Write(tailChildren)
		out.Write(rebuilt[closeStart:elemEnd])
		cursor = elemEnd
	}
	if cursor < len(rebuilt) {
		out.Write(rebuilt[cursor:])
	}
	return out.Bytes()
}

// docxDocumentHasPageBackground 判断文档或任意节是否设置了页面背景
// 入参: d 文档对象指针
// 返回: bool 是否存在页面背景
func docxDocumentHasPageBackground(d *WordDocument) bool {
	if d == nil {
		return false
	}
	if d.PageBackground != nil {
		return true
	}
	for _, sec := range d.Sections {
		if sec != nil && sec.Background != nil {
			return true
		}
	}
	return false
}

// docxMergeSettingsXMLWithRel 在PreserveOriginal模式下按ECMA-376 CT_Settings严格顺序增量合并settings.xml并支持邮件合并外部数据源关系注册
// 入参: orig 原包word/settings.xml字节, d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶, addExtRel 可选外部关系注册回调
// 返回: []byte 增量合并后的settings.xml字节
func docxMergeSettingsXMLWithRel(orig []byte, d *WordDocument, evenOdd, gutterTop bool, addExtRel func(relType, target string) string) []byte {
	orig = stripUTF8BOM(orig)
	if len(orig) == 0 {
		return docxBuildSettingsXMLDocWithRel(d, evenOdd, gutterTop, addExtRel)
	}
	replaceTags := map[string]bool{
		"writeProtection":            true,
		"documentProtection":         true,
		"mirrorMargins":              true,
		"bordersDoNotSurroundHeader": true,
		"bordersDoNotSurroundFooter": true,
		"gutterAtTop":                true,
		"evenAndOddHeaders":          true,
		"trackRevisions":             true,
		"updateFields":               true,
		"defaultTabStop":             true,
		"displayBackgroundShape":     true,
	}
	if d != nil {
		replaceTags["autoHyphenation"] = true
		replaceTags["hyphenationZone"] = true
		replaceTags["consecutiveHyphenLimit"] = true
		replaceTags["doNotHyphenateCaps"] = true
		replaceTags["characterSpacingControl"] = true
		replaceTags["noLineBreaksBefore"] = true
		replaceTags["noLineBreaksAfter"] = true
		replaceTags["themeFontLang"] = true
		replaceTags["footnotePr"] = true
		replaceTags["endnotePr"] = true
		replaceTags["docVars"] = true
		replaceTags["mailMerge"] = true
		replaceTags["mathPr"] = true
		if d.compatModified {
			replaceTags["compat"] = true
		}
		if d.hasOrigSnapshot || docxHasValidEmbeddedFonts(d) {
			replaceTags["embedTrueTypeFonts"] = true
			replaceTags["saveSubsetFonts"] = true
		}
	}
	type settingsNode struct {
		local string
		raw   []byte
	}
	var keptNodes []settingsNode
	rootOpenEnd := -1
	rootCloseStart := -1
	rootIsSelf := false
	rootTagStart := -1
	rootTagName := "w:settings"
	sc := newXMLScanner(orig)
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if depth == 0 && sc.isLocal("settings") {
				rootTagStart = sc.tagStart
				rootOpenEnd = sc.pos
				rootTagName = string(sc.rawName)
				depth++
				continue
			}
			if depth == 1 {
				loc := string(sc.local)
				spStart := sc.tagStart
				sc.skipElement()
				if !replaceTags[loc] {
					keptNodes = append(keptNodes, settingsNode{local: loc, raw: orig[spStart:sc.pos]})
				}
				continue
			}
			depth++
		case xmlSelfClose:
			if depth == 0 && sc.isLocal("settings") {
				rootTagStart = sc.tagStart
				rootOpenEnd = sc.pos
				rootTagName = string(sc.rawName)
				rootIsSelf = true
				continue
			}
			if depth == 1 {
				loc := string(sc.local)
				if !replaceTags[loc] {
					keptNodes = append(keptNodes, settingsNode{local: loc, raw: orig[sc.tagStart:sc.pos]})
				}
			}
		case xmlEnd:
			if depth == 1 && sc.isLocal("settings") {
				rootCloseStart = sc.tagStart
			}
			if depth > 0 {
				depth--
			}
		}
	}
	if rootOpenEnd < 0 {
		return orig
	}
	var head []byte
	var tail []byte
	if rootIsSelf {
		var hBuf bytes.Buffer
		hBuf.Write(orig[:rootTagStart])
		rawTag := orig[rootTagStart:rootOpenEnd]
		hBuf.Write(rawTag[:len(rawTag)-2])
		hBuf.WriteByte('>')
		head = hBuf.Bytes()
		var tBuf bytes.Buffer
		tBuf.WriteString("</")
		tBuf.WriteString(rootTagName)
		tBuf.WriteByte('>')
		tBuf.Write(orig[rootOpenEnd:])
		tail = tBuf.Bytes()
	} else {
		if rootCloseStart < rootOpenEnd {
			return orig
		}
		head = orig[:rootOpenEnd]
		tail = orig[rootCloseStart:]
	}
	var genBuf bytes.Buffer
	docxWriteSettingsBodyNodesWithRel(&genBuf, d, evenOdd, gutterTop, false, d != nil && d.compatModified, addExtRel)
	genBytes := genBuf.Bytes()
	if len(genBytes) > 0 {
		var wrap bytes.Buffer
		wrap.WriteString("<root>")
		wrap.Write(genBytes)
		wrap.WriteString("</root>")
		wBytes := wrap.Bytes()
		gsc := newXMLScanner(wBytes)
		gDepth := 0
		for gsc.next() {
			switch gsc.kind {
			case xmlStart:
				if gDepth == 1 {
					loc := string(gsc.local)
					st := gsc.tagStart
					gsc.skipElement()
					keptNodes = append(keptNodes, settingsNode{local: loc, raw: wBytes[st:gsc.pos]})
					continue
				}
				gDepth++
			case xmlSelfClose:
				if gDepth == 1 {
					keptNodes = append(keptNodes, settingsNode{local: string(gsc.local), raw: wBytes[gsc.tagStart:gsc.pos]})
				}
			case xmlEnd:
				if gDepth > 0 {
					gDepth--
				}
			}
		}
	}
	nodeOrder := func(loc string) int {
		if ord, ok := docxSettingsElementOrder[loc]; ok {
			return ord
		}
		return 10000
	}
	sort.SliceStable(keptNodes, func(i, j int) bool {
		return nodeOrder(keptNodes[i].local) < nodeOrder(keptNodes[j].local)
	})
	needW := bytes.Contains(genBytes, []byte("<w:")) && !bytes.Contains(head, []byte("xmlns:w="))
	needM := (bytes.Contains(genBytes, []byte("<m:")) || (d != nil && d.MathProperties != nil)) && !bytes.Contains(head, []byte("xmlns:m="))
	needR := (bytes.Contains(genBytes, []byte("r:id=")) || (d != nil && d.MailMerge != nil && (d.MailMerge.DataSource != "" || d.MailMerge.HeaderSource != "") && addExtRel != nil)) && !bytes.Contains(head, []byte("xmlns:r="))
	if needW || needM || needR {
		openEnd := -1
		rootSc := newXMLScanner(head)
		for rootSc.next() {
			if rootSc.kind == xmlStart {
				openEnd = rootSc.pos - 1
				break
			}
		}
		if openEnd > 0 && openEnd < len(head) && head[openEnd] == '>' {
			var injected bytes.Buffer
			injected.Grow(len(head) + 216)
			injected.Write(head[:openEnd])
			if needW {
				injected.WriteString(` xmlns:w="`)
				injected.WriteString(docxNSWord)
				injected.WriteByte('"')
			}
			if needM {
				injected.WriteString(` xmlns:m="`)
				injected.WriteString(docxNSMath)
				injected.WriteByte('"')
			}
			if needR {
				injected.WriteString(` xmlns:r="`)
				injected.WriteString(docxNSRel)
				injected.WriteByte('"')
			}
			injected.Write(head[openEnd:])
			head = injected.Bytes()
		}
	}
	var out bytes.Buffer
	out.Grow(len(head) + len(genBytes) + len(orig) + 64)
	out.Write(head)
	for _, nd := range keptNodes {
		out.Write(nd.raw)
	}
	out.Write(tail)
	return out.Bytes()
}

// docxWriteSettingsBodyNodesWithRel 按ECMA-376 CT_Settings严格顺序序列化settings.xml主体子节点并支持通过外部关系回调写出mailMerge数据源r:id引用
// 入参: b 目标字节缓冲区, d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶, writeDefaults 是否附加默认zoom与扩展节点, writeCompat 是否写出compat兼容节点, addExtRel 可选外部关系注册回调
func docxWriteSettingsBodyNodesWithRel(b *bytes.Buffer, d *WordDocument, evenOdd, gutterTop, writeDefaults, writeCompat bool, addExtRel func(relType, target string) string) {
	if d != nil && d.Protection != nil {
		pr := d.Protection
		if pr.WriteProtect || pr.WriteProtectRecommended || len(pr.WriteHash.Hash) > 0 || pr.WriteHash.LegacyXOR != 0 || len(pr.WritePassword) > 0 {
			wh := pr.WriteHash
			if len(wh.Hash) == 0 && wh.LegacyXOR == 0 && len(pr.WritePassword) > 0 {
				if gen, err := hashProtectionPassword(pr.WritePassword, "SHA-512", 100000); err == nil {
					wh = gen
				}
			}
			b.WriteString(`<w:writeProtection`)
			if pr.WriteProtectRecommended {
				b.WriteString(` w:recommended="1"`)
			}
			docxWriteProtectionAttrs(b, wh)
			b.WriteString(`/>`)
		}
	}
	if writeDefaults {
		b.WriteString(`<w:zoom w:percent="100"/>`)
	}
	if d != nil && d.DisplayBackgroundShape != nil {
		if *d.DisplayBackgroundShape {
			b.WriteString(`<w:displayBackgroundShape/>`)
		} else {
			b.WriteString(`<w:displayBackgroundShape w:val="0"/>`)
		}
	} else if docxDocumentHasPageBackground(d) {
		b.WriteString(`<w:displayBackgroundShape/>`)
	}
	if docxHasValidEmbeddedFonts(d) {
		b.WriteString(`<w:embedTrueTypeFonts/>`)
		if docxHasSubsetEmbeddedFonts(d) {
			b.WriteString(`<w:saveSubsetFonts/>`)
		}
	}
	if d != nil && d.MirrorMargins {
		b.WriteString(`<w:mirrorMargins/>`)
	}
	if d != nil && d.compatBordersDoNotSurroundHeader {
		b.WriteString(`<w:bordersDoNotSurroundHeader/>`)
	}
	if d != nil && d.compatBordersDoNotSurroundFooter {
		b.WriteString(`<w:bordersDoNotSurroundFooter/>`)
	}
	if gutterTop {
		b.WriteString(`<w:gutterAtTop/>`)
	}
	if d != nil && d.MailMerge != nil {
		mm := d.MailMerge
		b.WriteString(`<w:mailMerge>`)
		if mm.MainDocumentType != "" {
			b.WriteString(`<w:mainDocumentType w:val="`)
			writeXMLEscaped(b, mm.MainDocumentType)
			b.WriteString(`"/>`)
		}
		if mm.LinkToQuery {
			b.WriteString(`<w:linkToQuery/>`)
		}
		if mm.DataType != "" {
			b.WriteString(`<w:dataType w:val="`)
			writeXMLEscaped(b, mm.DataType)
			b.WriteString(`"/>`)
		}
		if mm.ConnectString != "" {
			b.WriteString(`<w:connectString w:val="`)
			writeXMLEscaped(b, mm.ConnectString)
			b.WriteString(`"/>`)
		}
		if mm.Query != "" {
			b.WriteString(`<w:query w:val="`)
			writeXMLEscaped(b, mm.Query)
			b.WriteString(`"/>`)
		}
		if mm.DataSource != "" {
			if addExtRel != nil {
				rid := addExtRel(docxRelTypeMailMergeSource, mm.DataSource)
				b.WriteString(`<w:dataSource r:id="`)
				writeXMLEscaped(b, rid)
				b.WriteString(`"/>`)
			} else {
				b.WriteString(`<w:dataSource r:id="`)
				writeXMLEscaped(b, mm.DataSource)
				b.WriteString(`"/>`)
			}
		}
		if mm.HeaderSource != "" {
			if addExtRel != nil {
				rid := addExtRel(docxRelTypeMailMergeHeaderSource, mm.HeaderSource)
				b.WriteString(`<w:headerSource r:id="`)
				writeXMLEscaped(b, rid)
				b.WriteString(`"/>`)
			} else {
				b.WriteString(`<w:headerSource r:id="`)
				writeXMLEscaped(b, mm.HeaderSource)
				b.WriteString(`"/>`)
			}
		}
		if mm.AddressFieldName != "" {
			b.WriteString(`<w:addressFieldName w:val="`)
			writeXMLEscaped(b, mm.AddressFieldName)
			b.WriteString(`"/>`)
		}
		if mm.MailSubject != "" {
			b.WriteString(`<w:mailSubject w:val="`)
			writeXMLEscaped(b, mm.MailSubject)
			b.WriteString(`"/>`)
		}
		if mm.ActiveRecord > 0 {
			b.WriteString(`<w:activeRecord w:val="`)
			docxWriteInt(b, int64(mm.ActiveRecord))
			b.WriteString(`"/>`)
		}
		if mm.ViewMergedData {
			b.WriteString(`<w:viewMergedData/>`)
		}
		b.WriteString(`</w:mailMerge>`)
	}
	if d != nil && d.TrackRevisions {
		b.WriteString(`<w:trackRevisions/>`)
	}
	if d != nil && d.Protection != nil {
		pr := d.Protection
		hasEditProt := pr.Enforcement || len(pr.Hash.Hash) > 0 || pr.Hash.LegacyXOR != 0 || len(pr.Password) > 0 ||
			(pr.Edit != "" && !pr.WriteProtect && !pr.WriteProtectRecommended && len(pr.WriteHash.Hash) == 0 && pr.WriteHash.LegacyXOR == 0 && len(pr.WritePassword) == 0)
		if hasEditProt {
			edit := pr.Edit
			if edit == "" {
				edit = "readOnly"
			}
			ph := pr.Hash
			if len(ph.Hash) == 0 && ph.LegacyXOR == 0 && len(pr.Password) > 0 {
				if gen, err := hashProtectionPassword(pr.Password, "SHA-512", 100000); err == nil {
					ph = gen
				}
			}
			b.WriteString(`<w:documentProtection w:edit="`)
			writeXMLEscaped(b, edit)
			b.WriteByte('"')
			if pr.Enforcement || len(ph.Hash) > 0 || ph.LegacyXOR != 0 {
				b.WriteString(` w:enforcement="1"`)
			}
			docxWriteProtectionAttrs(b, ph)
			b.WriteString(`/>`)
		}
	}
	ts := docxDefaultTabStop
	if d != nil && d.DefaultTabStop > 0 {
		ts = d.DefaultTabStop
	}
	b.WriteString(`<w:defaultTabStop w:val="`)
	docxWriteInt(b, docxPtToTwips(ts))
	b.WriteString(`"/>`)
	if d != nil && d.AutoHyphenation {
		b.WriteString(`<w:autoHyphenation/>`)
	}
	if d != nil && d.ConsecutiveHyphenLimit > 0 {
		b.WriteString(`<w:consecutiveHyphenLimit w:val="`)
		docxWriteInt(b, int64(d.ConsecutiveHyphenLimit))
		b.WriteString(`"/>`)
	}
	if d != nil && d.HyphenationZone > 0 {
		b.WriteString(`<w:hyphenationZone w:val="`)
		docxWriteInt(b, docxPtToTwips(d.HyphenationZone))
		b.WriteString(`"/>`)
	}
	if d != nil && d.DoNotHyphenateCaps {
		b.WriteString(`<w:doNotHyphenateCaps/>`)
	}
	if evenOdd {
		b.WriteString(`<w:evenAndOddHeaders/>`)
	}
	if d != nil && d.CharacterSpacingControl != "" {
		b.WriteString(`<w:characterSpacingControl w:val="`)
		writeXMLEscaped(b, d.CharacterSpacingControl)
		b.WriteString(`"/>`)
	}
	if d != nil && d.NoLineBreaksAfter != "" {
		b.WriteString(`<w:noLineBreaksAfter w:val="`)
		writeXMLEscaped(b, d.NoLineBreaksAfter)
		b.WriteString(`"/>`)
	}
	if d != nil && d.NoLineBreaksBefore != "" {
		b.WriteString(`<w:noLineBreaksBefore w:val="`)
		writeXMLEscaped(b, d.NoLineBreaksBefore)
		b.WriteString(`"/>`)
	}
	if d != nil && d.UpdateFieldsOnOpen {
		b.WriteString(`<w:updateFields w:val="true"/>`)
	}
	if d != nil && d.FootnoteProperties != nil {
		docxWriteNotePropsXML(b, "footnotePr", d.FootnoteProperties)
	}
	if d != nil && d.EndnoteProperties != nil {
		docxWriteNotePropsXML(b, "endnotePr", d.EndnoteProperties)
	}
	if writeCompat {
		b.WriteString(`<w:compat>`)
		if d != nil {
			if d.compatUseSingleBorderforContiguous {
				b.WriteString(`<w:useSingleBorderforContiguousCells/>`)
			}
			if d.compatNoTabHangInd {
				b.WriteString(`<w:noTabHangInd/>`)
			}
			if d.compatNoLeading {
				b.WriteString(`<w:noLeading/>`)
			}
			if d.compatSpaceForUL {
				b.WriteString(`<w:spaceForUL/>`)
			}
			if d.compatNoColumnBalance {
				b.WriteString(`<w:noColumnBalance/>`)
			}
			if d.compatBalanceSingleByteDoubleByteWidth {
				b.WriteString(`<w:balanceSingleByteDoubleByteWidth/>`)
			}
			if d.compatUlTrailSpace {
				b.WriteString(`<w:ulTrailSpace/>`)
			}
			if d.doNotExpandShiftReturn {
				b.WriteString(`<w:doNotExpandShiftReturn/>`)
			} else if d.compatExplicitMask&docxCompatExpDoNotExpandShiftReturn != 0 {
				b.WriteString(`<w:doNotExpandShiftReturn w:val="0"/>`)
			}
			if d.compatSpacingInWholePoints {
				b.WriteString(`<w:spacingInWholePoints/>`)
			}
			if d.compatSuppressTopSpacing {
				b.WriteString(`<w:suppressTopSpacing/>`)
			}
			if d.compatSuppressTopSpacingWP {
				b.WriteString(`<w:suppressTopSpacingWP/>`)
			}
			if d.compatSuppressSpBfAfterPgBrk {
				b.WriteString(`<w:suppressSpBfAfterPgBrk/>`)
			}
			if d.compatMWSmallCaps {
				b.WriteString(`<w:mwSmallCaps/>`)
			}
			if d.compatUsePrinterMetrics {
				b.WriteString(`<w:usePrinterMetrics/>`)
			}
			if d.compatWrapTrailSpaces {
				b.WriteString(`<w:wrapTrailSpaces/>`)
			}
			if d.compatFootnoteLayoutLikeWW8 {
				b.WriteString(`<w:footnoteLayoutLikeWW8/>`)
			} else if d.compatExplicitMask&docxCompatExpFootnoteLayoutWW8 != 0 {
				b.WriteString(`<w:footnoteLayoutLikeWW8 w:val="0"/>`)
			}
			if d.compatForgetLastTabAlignment {
				b.WriteString(`<w:forgetLastTabAlignment/>`)
			}
			if d.compatAdjustLineHeightInTable {
				b.WriteString(`<w:adjustLineHeightInTable/>`)
			}
			if d.compatAutoSpaceLikeWord95 {
				b.WriteString(`<w:autoSpaceLikeWord95/>`)
			}
			if d.compatNoSpaceRaiseLower {
				b.WriteString(`<w:noSpaceRaiseLower/>`)
			}
			if d.dontUseHTMLAutoSpacing {
				b.WriteString(`<w:doNotUseHTMLParagraphAutoSpacing/>`)
			}
			if d.compatLayoutRawTableWidth {
				b.WriteString(`<w:layoutRawTableWidth/>`)
			}
			if d.compatLayoutTableRowsApart {
				b.WriteString(`<w:layoutTableRowsApart/>`)
			}
			if d.compatUseWord97LineBreakRules {
				b.WriteString(`<w:useWord97LineBreakRules/>`)
			}
			if d.compatDoNotBreakWrappedTables {
				b.WriteString(`<w:doNotBreakWrappedTables/>`)
			}
			if d.compatApplyBreakingRules {
				b.WriteString(`<w:applyBreakingRules/>`)
			} else if d.compatExplicitMask&docxCompatExpApplyBreakingRules != 0 {
				b.WriteString(`<w:applyBreakingRules w:val="0"/>`)
			}
			if d.compatDoNotUseEastAsianBreakRules {
				b.WriteString(`<w:doNotUseEastAsianBreakRules/>`)
			}
			if d.compatUseWord2002TableStyleRules {
				b.WriteString(`<w:useWord2002TableStyleRules/>`)
			} else if d.compatExplicitMask&docxCompatExpUseWord2002TblRules != 0 {
				b.WriteString(`<w:useWord2002TableStyleRules w:val="0"/>`)
			}
			if d.compatGrowAutofit {
				b.WriteString(`<w:growAutofit/>`)
			}
			if d.compatUseFELayout {
				b.WriteString(`<w:useFELayout/>`)
			}
			if d.compatDoNotUseIndentAsNumberingTabStop {
				b.WriteString(`<w:doNotUseIndentAsNumberingTabStop/>`)
			}
			if d.compatAllowSpaceOfSameStyleInTable {
				b.WriteString(`<w:allowSpaceOfSameStyleInTable/>`)
			}
			if d.compatDontGrowAutofit {
				b.WriteString(`<w:doNotAutofitConstrainedTables/>`)
			}
			if d.compatAutofitToFirstFixedWidthCell {
				b.WriteString(`<w:autofitToFirstFixedWidthCell/>`)
			}
			if d.compatUnderlineTabInNumList {
				b.WriteString(`<w:underlineTabInNumList/>`)
			}
			if d.compatDisplayHangulFixedWidth {
				b.WriteString(`<w:displayHangulFixedWidth/>`)
			}
			if d.compatSplitPgBreakAndParaMark {
				b.WriteString(`<w:splitPgBreakAndParaMark/>`)
			}
			if d.compatDoNotBreakConstrainedForcedTable {
				b.WriteString(`<w:doNotBreakConstrainedForcedTable/>`)
			}
		}
		compatMode := 15
		if d != nil && d.compatibilityMode > 0 {
			compatMode = d.compatibilityMode
		}
		b.WriteString(`<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="`)
		docxWriteInt(b, int64(compatMode))
		b.WriteString(`"/>`)
		if d != nil {
			if d.compatOverrideTableStyleFontSizeAndJustification {
				b.WriteString(`<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`)
			}
			if d.compatDoNotFlipMirrorIndents {
				b.WriteString(`<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`)
			}
			if d.compatUseWord2013TrackBottomHyphenation {
				b.WriteString(`<w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`)
			} else if d.compatExplicitMask&docxCompatExpTrackBottomHyphen != 0 {
				b.WriteString(`<w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="0"/>`)
			}
			if d.compatDifferentiateMultirowTableHeaders {
				b.WriteString(`<w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`)
			} else if d.compatExplicitMask&docxCompatExpDiffMultirowHeaders != 0 {
				b.WriteString(`<w:compatSetting w:name="differentiateMultirowTableHeaders" w:uri="http://schemas.microsoft.com/office/word" w:val="0"/>`)
			}
			if d.compatExactOnTop {
				b.WriteString(`<w:compatSetting w:name="exactOnTop" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`)
			}
			for _, cs := range d.compatSettings {
				if cs.name == "" {
					continue
				}
				b.WriteString(`<w:compatSetting w:name="`)
				writeXMLEscaped(b, cs.name)
				if cs.uri != "" {
					b.WriteString(`" w:uri="`)
					writeXMLEscaped(b, cs.uri)
				}
				b.WriteString(`" w:val="`)
				writeXMLEscaped(b, cs.val)
				b.WriteString(`"/>`)
			}
		}
		b.WriteString(`</w:compat>`)
		if writeDefaults && d != nil && d.footnoteColumns > 0 {
			b.WriteString(`<w15:footnoteColumns w:val="`)
			docxWriteInt(b, int64(d.footnoteColumns))
			b.WriteString(`"/>`)
		}
	}
	if d != nil && len(d.DocVars) > 0 {
		keys := make([]string, 0, len(d.DocVars))
		for k := range d.DocVars {
			if k != "" {
				keys = append(keys, k)
			}
		}
		sort.Strings(keys)
		if len(keys) > 0 {
			b.WriteString(`<w:docVars>`)
			for _, k := range keys {
				b.WriteString(`<w:docVar w:name="`)
				writeXMLEscaped(b, k)
				b.WriteString(`" w:val="`)
				writeXMLEscaped(b, d.DocVars[k])
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:docVars>`)
		}
	}
	if d != nil && d.MathProperties != nil {
		if raw := MarshalOMMLPropertiesXML(d.MathProperties); len(raw) > 0 {
			b.Write(raw)
		}
	}
	if d != nil && (d.ThemeFontLang != "" || d.ThemeFontLangEastAsia != "" || d.ThemeFontLangBIDI != "") {
		b.WriteString(`<w:themeFontLang`)
		if d.ThemeFontLang != "" {
			b.WriteString(` w:val="`)
			writeXMLEscaped(b, d.ThemeFontLang)
			b.WriteByte('"')
		}
		if d.ThemeFontLangEastAsia != "" {
			b.WriteString(` w:eastAsia="`)
			writeXMLEscaped(b, d.ThemeFontLangEastAsia)
			b.WriteByte('"')
		}
		if d.ThemeFontLangBIDI != "" {
			b.WriteString(` w:bidi="`)
			writeXMLEscaped(b, d.ThemeFontLangBIDI)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if d != nil && len(d.rawSettingsExtXML) > 0 && writeDefaults {
		b.Write(d.rawSettingsExtXML)
	}
}

// docxBuildStylesXMLWithCustom 生成含docDefaults、latentStyles、内置样式与全部自定义WordStyleDef的word/styles.xml消除StyleID悬空引用
// 入参: custom 自定义样式定义切片, defaults 可选文档默认段落与字符属性指针, latent 可选潜在样式表指针
// 返回: []byte 样式表XML字节切片
func docxBuildStylesXMLWithCustom(custom []WordStyleDef, defaults *WordDocDefaults, latent *WordLatentStyles) []byte {
	customByIDLow := make(map[string]WordStyleDef, len(custom))
	hasDefaultByType := make(map[string]bool)
	for _, c := range custom {
		lowID := strings.ToLower(strings.TrimSpace(c.ID))
		if lowID == "" {
			continue
		}
		customByIDLow[lowID] = c
		if c.IsDefault {
			typ := strings.ToLower(strings.TrimSpace(c.Type))
			if typ == "" {
				typ = "paragraph"
			}
			hasDefaultByType[typ] = true
		}
	}
	emittedLow := make(map[string]bool)
	emittedDefaultType := make(map[string]bool)
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:styles xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:w14="`)
	b.WriteString(docxNSW14)
	b.WriteString(`" xmlns:w15="`)
	b.WriteString(docxNSW15)
	b.WriteString(`">`)
	docxWriteDocDefaultsXML(&b, defaults)
	docxWriteLatentStylesXML(&b, latent)
	if _, ov := customByIDLow["normal"]; !ov {
		if !hasDefaultByType["paragraph"] {
			b.WriteString(`<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`)
			emittedDefaultType["paragraph"] = true
		} else {
			b.WriteString(`<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`)
		}
		emittedLow["normal"] = true
	}
	for lvl := 1; lvl <= 6; lvl++ {
		id := "Heading" + strconv.Itoa(lvl)
		lowID := strings.ToLower(id)
		if _, ov := customByIDLow[lowID]; ov {
			continue
		}
		spec := docxWriteHeadingSizes[lvl]
		name := "heading " + strconv.Itoa(lvl)
		b.WriteString(`<w:style w:type="paragraph" w:styleId="`)
		b.WriteString(id)
		b.WriteString(`">`)
		b.WriteString(`<w:name w:val="`)
		b.WriteString(name)
		b.WriteString(`"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>`)
		b.WriteString(`<w:pPr><w:keepNext/><w:keepLines/>`)
		b.WriteString(`<w:spacing w:before="`)
		docxWriteInt(&b, docxPtToTwips(spec[1]))
		b.WriteString(`" w:after="`)
		docxWriteInt(&b, docxPtToTwips(spec[2]))
		b.WriteString(`"/>`)
		b.WriteString(`<w:outlineLvl w:val="`)
		docxWriteInt(&b, int64(lvl-1))
		b.WriteString(`"/></w:pPr>`)
		b.WriteString(`<w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:eastAsia="等线 Light"/><w:b/>`)
		if lvl <= 2 {
			b.WriteString(`<w:color w:val="2F5496"/>`)
		} else {
			b.WriteString(`<w:color w:val="1F3763"/>`)
		}
		hp := strconv.FormatInt(docxPtToHalfPt(spec[0]), 10)
		b.WriteString(`<w:sz w:val="`)
		b.WriteString(hp)
		b.WriteString(`"/><w:szCs w:val="`)
		b.WriteString(hp)
		b.WriteString(`"/></w:rPr></w:style>`)
		emittedLow[lowID] = true
	}
	if _, ov := customByIDLow["defaultparagraphfont"]; !ov {
		if !hasDefaultByType["character"] {
			b.WriteString(`<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>`)
			emittedDefaultType["character"] = true
		} else {
			b.WriteString(`<w:style w:type="character" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>`)
		}
		emittedLow["defaultparagraphfont"] = true
	}
	if _, ov := customByIDLow["hyperlink"]; !ov {
		b.WriteString(`<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>`)
		emittedLow["hyperlink"] = true
	}
	if _, ov := customByIDLow["tablenormal"]; !ov {
		if !hasDefaultByType["table"] {
			b.WriteString(`<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>`)
			emittedDefaultType["table"] = true
		} else {
			b.WriteString(`<w:style w:type="table" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>`)
		}
		emittedLow["tablenormal"] = true
	}
	if _, ov := customByIDLow["tablegrid"]; !ov {
		b.WriteString(`<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>`)
		b.WriteString(`<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`</w:tblBorders></w:tblPr></w:style>`)
		emittedLow["tablegrid"] = true
	}
	for _, st := range custom {
		lowID := strings.ToLower(strings.TrimSpace(st.ID))
		if lowID == "" || emittedLow[lowID] {
			continue
		}
		emittedLow[lowID] = true
		stOut := st
		if stOut.IsDefault {
			typ := strings.ToLower(strings.TrimSpace(stOut.Type))
			if typ == "" {
				typ = "paragraph"
			}
			if emittedDefaultType[typ] {
				stOut.IsDefault = false
			} else {
				emittedDefaultType[typ] = true
			}
		}
		b.Write(docxBuildStyleElemXML(stOut))
	}
	b.WriteString(`</w:styles>`)
	return b.Bytes()
}

// docxBuildSettingsXMLDocWithRel 按完整WordDocument生成word/settings.xml并支持邮件合并外部数据源关系注册
// 入参: d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶, addExtRel 可选外部关系注册回调
// 返回: []byte 文档设置XML字节切片
func docxBuildSettingsXMLDocWithRel(d *WordDocument, evenOdd, gutterTop bool, addExtRel func(relType, target string) string) []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:settings xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`" xmlns:m="`)
	b.WriteString(docxNSMath)
	if d != nil && d.footnoteColumns > 0 {
		b.WriteString(`" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml`)
	}
	b.WriteString(`">`)
	docxWriteSettingsBodyNodesWithRel(&b, d, evenOdd, gutterTop, true, true, addExtRel)
	b.WriteString(`</w:settings>`)
	return b.Bytes()
}

// docxWriteBorderTagEx 将单个SceneStroke或显式无边框序列化为Word边框XML元素（支持20+线型与space）
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针, style 边框线型名, explicitNone 是否显式写出无边框, spacePt 边框间距，单位pt
func docxWriteBorderTagEx(b *bytes.Buffer, tag string, st *SceneStroke, style string, explicitNone bool, spacePt float64) {
	if st == nil {
		if explicitNone {
			b.WriteString(`<w:`)
			b.WriteString(tag)
			b.WriteString(` w:val="none" w:sz="0" w:space="0" w:color="auto"/>`)
		}
		return
	}
	val := strings.TrimSpace(style)
	if val == "" {
		val = "single"
		switch st.compound() {
		case "dbl":
			val = "double"
		case "tri":
			val = "triple"
		case "thickThin":
			val = "thickThinSmallGap"
		case "thinThick":
			val = "thinThickSmallGap"
		default:
			dash := st.dash()
			if len(dash) >= 6 {
				val = "dotDotDash"
			} else if len(dash) >= 4 {
				val = "dotDash"
			} else if len(dash) >= 2 {
				if dash[0] <= st.Width*1.5 {
					val = "dotted"
				} else {
					val = "dashed"
				}
			}
		}
	}
	sz := docxRoundInt64(st.Width * 8.0)
	if val == "double" || val == "thickThinSmallGap" || val == "thinThickSmallGap" {
		sz = docxRoundInt64(st.Width * 8.0 / 2.2)
	} else if val == "triple" {
		sz = docxRoundInt64(st.Width * 8.0 / 3.0)
	}
	if sz < 2 {
		sz = 2
	}
	clr := "000000"
	if st.Paint.Kind == ScenePaintSolid {
		clr = formatHexRGB(st.Paint.Color)
	}
	sp := strconv.FormatInt(docxRoundInt64(math.Max(docxFiniteOrZero(spacePt), 0)), 10)
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteString(` w:val="`)
	writeXMLEscaped(b, val)
	b.WriteString(`" w:sz="`)
	docxWriteInt(b, sz)
	b.WriteString(`" w:space="`)
	b.WriteString(sp)
	b.WriteString(`" w:color="`)
	b.WriteString(clr)
	b.WriteString(`"/>`)
}

// docxWriteDMLColor 写出DrawingML的<a:srgbClr>颜色及可选Alpha透明度子元素
// 入参: b 目标字节缓冲区, c 颜色值
func docxWriteDMLColor(b *bytes.Buffer, c gfxgo.Color) {
	b.WriteString(`<a:srgbClr val="`)
	b.WriteString(formatHexRGB(c))
	b.WriteString(`">`)
	if !math.IsNaN(float64(c.A)) && c.A < 0.999 {
		alpha := docxRoundInt64(clamp01(float64(c.A)) * 100000.0)
		b.WriteString(`<a:alpha val="`)
		docxWriteInt(b, alpha)
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:srgbClr>`)
}

// docxWriteDMLFill 写出DrawingML纯色、线性/径向/路径渐变或图案填充XML节点
// 入参: b 目标字节缓冲区, paint 填充画刷定义指针
func docxWriteDMLFill(b *bytes.Buffer, paint *ScenePaint) {
	if paint == nil {
		b.WriteString(`<a:noFill/>`)
		return
	}
	switch paint.Kind {
	case ScenePaintSolid:
		b.WriteString(`<a:solidFill>`)
		docxWriteDMLColor(b, paint.Color)
		b.WriteString(`</a:solidFill>`)
	case ScenePaintLinear:
		b.WriteString(`<a:gradFill><a:gsLst>`)
		var startPt, endPt gfxgo.Point
		if paint.Extra != nil {
			for _, st := range paint.Extra.Stops {
				pos := docxRoundInt64(clamp01(st.Offset) * 100000.0)
				b.WriteString(`<a:gs pos="`)
				docxWriteInt(b, pos)
				b.WriteString(`">`)
				docxWriteDMLColor(b, st.Color)
				b.WriteString(`</a:gs>`)
			}
			startPt, endPt = paint.Extra.Start, paint.Extra.End
		}
		b.WriteString(`</a:gsLst>`)
		ang := math.Atan2(endPt.Y-startPt.Y, endPt.X-startPt.X) * 180.0 / math.Pi
		if ang < 0 {
			ang += 360.0
		}
		b.WriteString(`<a:lin ang="`)
		docxWriteInt(b, docxRoundInt64(ang*60000.0))
		b.WriteString(`" scaled="1"/></a:gradFill>`)
	case ScenePaintRadial, ScenePaintPathGradient:
		b.WriteString(`<a:gradFill><a:gsLst>`)
		pt := ""
		if paint.Extra != nil {
			for _, st := range paint.Extra.Stops {
				pos := docxRoundInt64(clamp01(st.Offset) * 100000.0)
				b.WriteString(`<a:gs pos="`)
				docxWriteInt(b, pos)
				b.WriteString(`">`)
				docxWriteDMLColor(b, st.Color)
				b.WriteString(`</a:gs>`)
			}
			pt = paint.Extra.PathType
		}
		b.WriteString(`</a:gsLst>`)
		if pt == "" {
			pt = "circle"
		}
		b.WriteString(`<a:path path="`)
		writeXMLEscaped(b, pt)
		b.WriteString(`"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>`)
	case ScenePaintPattern:
		pat := ""
		var bg gfxgo.Color
		if paint.Extra != nil {
			pat = paint.Extra.Pattern
			bg = paint.Extra.BackgroundColor
		}
		if pat == "" {
			pat = "pct50"
		}
		b.WriteString(`<a:pattFill prst="`)
		writeXMLEscaped(b, pat)
		b.WriteString(`"><a:fgClr>`)
		docxWriteDMLColor(b, paint.Color)
		b.WriteString(`</a:fgClr><a:bgClr>`)
		docxWriteDMLColor(b, bg)
		b.WriteString(`</a:bgClr></a:pattFill>`)
	default:
		b.WriteString(`<a:noFill/>`)
	}
}

// docxWriteDMLStroke 写出DrawingML完整<a:ln>描边（含线宽/线帽/复合线/对齐/渐变/虚线/连接/起止箭头）
// 入参: b 目标字节缓冲区, st 描边样式指针
func docxWriteDMLStroke(b *bytes.Buffer, st *SceneStroke) {
	if st == nil || st.Paint.Kind == ScenePaintNone || st.Width <= 0 {
		return
	}
	b.WriteString(`<a:ln w="`)
	docxWriteInt(b, ptToEMU(st.Width))
	b.WriteByte('"')
	switch st.Cap {
	case gfxgo.CapRound:
		b.WriteString(` cap="rnd"`)
	case gfxgo.CapSquare:
		b.WriteString(` cap="sq"`)
	default:
		b.WriteString(` cap="flat"`)
	}
	if cmpd := st.compound(); cmpd != "" {
		b.WriteString(` cmpd="`)
		writeXMLEscaped(b, cmpd)
		b.WriteByte('"')
	}
	if algn := st.align(); algn != "" {
		b.WriteString(` algn="`)
		writeXMLEscaped(b, algn)
		b.WriteByte('"')
	}
	b.WriteString(`>`)
	docxWriteDMLFill(b, &st.Paint)
	if dash := st.dash(); len(dash) >= 2 {
		if len(dash) == 2 && dash[0] <= st.Width*1.5 {
			b.WriteString(`<a:prstDash val="sysDot"/>`)
		} else if len(dash) == 2 {
			b.WriteString(`<a:prstDash val="dash"/>`)
		} else if len(dash) == 4 {
			b.WriteString(`<a:prstDash val="dashDot"/>`)
		} else {
			b.WriteString(`<a:custDash>`)
			for i := 0; i+1 < len(dash); i += 2 {
				d := docxRoundInt64((dash[i] / math.Max(st.Width, 0.25)) * 100000.0)
				sp := docxRoundInt64((dash[i+1] / math.Max(st.Width, 0.25)) * 100000.0)
				b.WriteString(`<a:ds d="`)
				docxWriteInt(b, d)
				b.WriteString(`" sp="`)
				docxWriteInt(b, sp)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</a:custDash>`)
		}
	}
	switch st.Join {
	case gfxgo.JoinRound:
		b.WriteString(`<a:round/>`)
	case gfxgo.JoinBevel:
		b.WriteString(`<a:bevel/>`)
	default:
		if st.MiterLimit > 0 {
			b.WriteString(`<a:miter lim="`)
			docxWriteInt(b, docxRoundInt64(st.MiterLimit*100000.0))
			b.WriteString(`"/>`)
		}
	}
	if he := st.headEnd(); he != nil && he.Type != "" && he.Type != "none" {
		b.WriteString(`<a:headEnd type="`)
		writeXMLEscaped(b, he.Type)
		b.WriteByte('"')
		if he.Width != "" {
			b.WriteString(` w="`)
			writeXMLEscaped(b, he.Width)
			b.WriteByte('"')
		}
		if he.Length != "" {
			b.WriteString(` len="`)
			writeXMLEscaped(b, he.Length)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if te := st.tailEnd(); te != nil && te.Type != "" && te.Type != "none" {
		b.WriteString(`<a:tailEnd type="`)
		writeXMLEscaped(b, te.Type)
		b.WriteByte('"')
		if te.Width != "" {
			b.WriteString(` w="`)
			writeXMLEscaped(b, te.Width)
			b.WriteByte('"')
		}
		if te.Length != "" {
			b.WriteString(` len="`)
			writeXMLEscaped(b, te.Length)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	b.WriteString(`</a:ln>`)
}

// docxWriteRPr 将WordRun完整格式属性就地写入目标缓冲（空属性零回退零局部缓冲分配）
// 入参: b 目标字节缓冲区, r 文本片段属性来源
func docxWriteRPr(b *bytes.Buffer, r WordRun) {
	mark := b.Len()
	b.WriteString(`<w:rPr>`)
	bodyStart := b.Len()
	docxWriteRPrInner(b, r)
	if b.Len() == bodyStart {
		b.Truncate(mark)
		return
	}
	b.WriteString(`</w:rPr>`)
}

// docxWriteRPrInner 将WordRun的<w:rPr>内部子元素按ECMA-376顺序直接写入目标缓冲
// 入参: inner 目标字节缓冲区, r 文本片段属性来源
func docxWriteRPrInner(inner *bytes.Buffer, r WordRun) {
	pd := r.parsedDirect
	if r.StyleID != "" {
		inner.WriteString(`<w:rStyle w:val="`)
		writeXMLEscaped(inner, r.StyleID)
		inner.WriteString(`"/>`)
	}
	fontModified := !r.fromParsedStyle || (r.FontFamily != "" && r.FontFamily != r.parsedFontFamily)
	hasThemeFont := (r.FontASCIITheme != "" && (pd == nil || pd.hasASCIITheme || r.FontASCIITheme != pd.fontASCIITheme)) ||
		(r.FontHighANSITheme != "" && (pd == nil || pd.hasHighANSITheme || r.FontHighANSITheme != pd.fontHighANSITheme)) ||
		(r.FontEastAsiaTheme != "" && (pd == nil || pd.hasEATheme || r.FontEastAsiaTheme != pd.fontEastAsiaTheme)) ||
		(r.FontCSTheme != "" && (pd == nil || pd.hasCSTheme || r.FontCSTheme != pd.fontCSTheme))
	hasDirectFont := r.directFontASCII || r.directFontHighANSI || r.directFontEA || r.directFontCS
	if fontModified || hasThemeFont || hasDirectFont {
		var fa, fha, fea, fcs string
		if fontModified {
			fa = r.FontASCII
			if fa == "" {
				fa = r.FontFamily
			}
			fha = r.FontHighANSI
			if fha == "" {
				fha = fa
			}
			fea = r.FontEastAsia
			if fea == "" {
				fea = r.FontFamily
			}
			fcs = r.FontCS
			if fcs == "" {
				fcs = fa
			}
		} else {
			if r.directFontASCII {
				fa = r.FontASCII
			}
			if r.directFontHighANSI {
				fha = r.FontHighANSI
			}
			if r.directFontEA {
				fea = r.FontEastAsia
			}
			if r.directFontCS {
				fcs = r.FontCS
			}
		}
		if r.FontASCIITheme != "" {
			fa = ""
		}
		if r.FontHighANSITheme != "" {
			fha = ""
		}
		if r.FontEastAsiaTheme != "" {
			fea = ""
		}
		if r.FontCSTheme != "" {
			fcs = ""
		}
		if fa != "" || fha != "" || fea != "" || fcs != "" || hasThemeFont {
			inner.WriteString(`<w:rFonts`)
			if fa != "" {
				inner.WriteString(` w:ascii="`)
				writeXMLEscaped(inner, fa)
				inner.WriteByte('"')
			}
			if r.FontASCIITheme != "" && (pd == nil || pd.hasASCIITheme || r.FontASCIITheme != pd.fontASCIITheme) {
				inner.WriteString(` w:asciiTheme="`)
				writeXMLEscaped(inner, r.FontASCIITheme)
				inner.WriteByte('"')
			}
			if fha != "" {
				inner.WriteString(` w:hAnsi="`)
				writeXMLEscaped(inner, fha)
				inner.WriteByte('"')
			}
			if r.FontHighANSITheme != "" && (pd == nil || pd.hasHighANSITheme || r.FontHighANSITheme != pd.fontHighANSITheme) {
				inner.WriteString(` w:hAnsiTheme="`)
				writeXMLEscaped(inner, r.FontHighANSITheme)
				inner.WriteByte('"')
			}
			if fea != "" {
				inner.WriteString(` w:eastAsia="`)
				writeXMLEscaped(inner, fea)
				inner.WriteByte('"')
			}
			if r.FontEastAsiaTheme != "" && (pd == nil || pd.hasEATheme || r.FontEastAsiaTheme != pd.fontEastAsiaTheme) {
				inner.WriteString(` w:eastAsiaTheme="`)
				writeXMLEscaped(inner, r.FontEastAsiaTheme)
				inner.WriteByte('"')
			}
			if fcs != "" {
				inner.WriteString(` w:cs="`)
				writeXMLEscaped(inner, fcs)
				inner.WriteByte('"')
			}
			if r.FontCSTheme != "" && (pd == nil || pd.hasCSTheme || r.FontCSTheme != pd.fontCSTheme) {
				inner.WriteString(` w:cstheme="`)
				writeXMLEscaped(inner, r.FontCSTheme)
				inner.WriteByte('"')
			}
			inner.WriteString(`/>`)
		}
	}
	emitBold := pd == nil || pd.hasBold || r.Bold != pd.bold
	emitBoldCS := (pd == nil && (r.BoldCS || r.ExplicitBoldCS)) || (pd != nil && (pd.hasBoldCS || r.BoldCS != pd.boldCS))
	if emitBold {
		if r.Bold {
			inner.WriteString(`<w:b/>`)
			if !r.fromParsedStyle && !r.BoldCS && !r.ExplicitBoldCS {
				inner.WriteString(`<w:bCs/>`)
			}
		} else if r.ExplicitBold || (pd != nil && (pd.hasBold || pd.bold)) {
			inner.WriteString(`<w:b w:val="0"/>`)
			if !r.fromParsedStyle && !r.BoldCS && !r.ExplicitBoldCS {
				inner.WriteString(`<w:bCs w:val="0"/>`)
			}
		}
	}
	if emitBoldCS {
		if r.BoldCS {
			inner.WriteString(`<w:bCs/>`)
		} else {
			inner.WriteString(`<w:bCs w:val="0"/>`)
		}
	}
	emitItalic := pd == nil || pd.hasItalic || r.Italic != pd.italic
	emitItalicCS := (pd == nil && (r.ItalicCS || r.ExplicitItalicCS)) || (pd != nil && (pd.hasItalicCS || r.ItalicCS != pd.italicCS))
	if emitItalic {
		if r.Italic {
			inner.WriteString(`<w:i/>`)
			if !r.fromParsedStyle && !r.ItalicCS && !r.ExplicitItalicCS {
				inner.WriteString(`<w:iCs/>`)
			}
		} else if r.ExplicitItalic || (pd != nil && (pd.hasItalic || pd.italic)) {
			inner.WriteString(`<w:i w:val="0"/>`)
			if !r.fromParsedStyle && !r.ItalicCS && !r.ExplicitItalicCS {
				inner.WriteString(`<w:iCs w:val="0"/>`)
			}
		}
	}
	if emitItalicCS {
		if r.ItalicCS {
			inner.WriteString(`<w:iCs/>`)
		} else {
			inner.WriteString(`<w:iCs w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasCaps || r.Caps != pd.caps {
		if r.Caps {
			inner.WriteString(`<w:caps/>`)
		} else if r.ExplicitCaps || (pd != nil && (pd.hasCaps || pd.caps)) {
			inner.WriteString(`<w:caps w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasSmallCaps || r.SmallCaps != pd.smallCaps {
		if r.SmallCaps {
			inner.WriteString(`<w:smallCaps/>`)
		} else if r.ExplicitSmallCaps || (pd != nil && (pd.hasSmallCaps || pd.smallCaps)) {
			inner.WriteString(`<w:smallCaps w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasStrike || r.Strikeout != pd.strike {
		if r.Strikeout {
			inner.WriteString(`<w:strike/>`)
		} else if r.ExplicitStrikeout || (pd != nil && (pd.hasStrike || pd.strike)) {
			inner.WriteString(`<w:strike w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasDoubleStrike || r.DoubleStrike != pd.doubleStrike {
		if r.DoubleStrike {
			inner.WriteString(`<w:dstrike/>`)
		} else if r.ExplicitDoubleStrike || (pd != nil && (pd.hasDoubleStrike || pd.doubleStrike)) {
			inner.WriteString(`<w:dstrike w:val="0"/>`)
		}
	}
	if r.Outline && (pd == nil || pd.hasOutline || r.Outline != pd.outline) {
		inner.WriteString(`<w:outline/>`)
	}
	if r.Shadow && (pd == nil || pd.hasShadow || r.Shadow != pd.shadow) {
		inner.WriteString(`<w:shadow/>`)
	}
	if pd == nil || pd.hasEmboss || r.Emboss != pd.emboss {
		if r.Emboss {
			inner.WriteString(`<w:emboss/>`)
		} else if r.ExplicitEmboss || (pd != nil && (pd.hasEmboss || pd.emboss)) {
			inner.WriteString(`<w:emboss w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasImprint || r.Imprint != pd.imprint {
		if r.Imprint {
			inner.WriteString(`<w:imprint/>`)
		} else if r.ExplicitImprint || (pd != nil && (pd.hasImprint || pd.imprint)) {
			inner.WriteString(`<w:imprint w:val="0"/>`)
		}
	}
	if r.SnapToGrid != nil && (pd == nil || pd.hasSnapToGrid || !pd.hasSnapVal || *r.SnapToGrid != pd.snapVal) {
		if *r.SnapToGrid {
			inner.WriteString(`<w:snapToGrid w:val="1"/>`)
		} else {
			inner.WriteString(`<w:snapToGrid w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasHidden || r.Hidden != pd.hidden {
		if r.Hidden {
			inner.WriteString(`<w:vanish/>`)
		} else if r.ExplicitHidden || (pd != nil && (pd.hasHidden || pd.hidden)) {
			inner.WriteString(`<w:vanish w:val="0"/>`)
		}
	}
	if pd == nil || pd.hasWebHidden || r.WebHidden != pd.webHidden {
		if r.WebHidden {
			inner.WriteString(`<w:webHidden/>`)
		} else if r.ExplicitWebHidden || (pd != nil && (pd.hasWebHidden || pd.webHidden)) {
			inner.WriteString(`<w:webHidden w:val="0"/>`)
		}
	}
	colorChanged := !r.fromParsedStyle || r.Color != r.parsedColor
	if r.ColorAuto && (pd == nil || r.directColor || colorChanged) {
		inner.WriteString(`<w:color w:val="auto"/>`)
	} else if r.ThemeColor != "" && (!r.fromParsedStyle || !colorChanged) {
		val := "auto"
		if r.Color.A > 0 {
			val = formatHexRGB(r.Color)
		}
		inner.WriteString(`<w:color w:val="`)
		inner.WriteString(val)
		inner.WriteString(`" w:themeColor="`)
		writeXMLEscaped(inner, r.ThemeColor)
		inner.WriteByte('"')
		if r.ThemeTint != "" {
			inner.WriteString(` w:themeTint="`)
			writeXMLEscaped(inner, r.ThemeTint)
			inner.WriteByte('"')
		}
		if r.ThemeShade != "" {
			inner.WriteString(` w:themeShade="`)
			writeXMLEscaped(inner, r.ThemeShade)
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	} else if (colorChanged || r.directColor) && r.Color.A > 0 {
		inner.WriteString(`<w:color w:val="`)
		inner.WriteString(formatHexRGB(r.Color))
		inner.WriteString(`"/>`)
	}
	if r.CharSpacing != 0 && (pd == nil || pd.hasCharSpacing || math.Abs(r.CharSpacing-pd.charSpacing) > 0.001) {
		inner.WriteString(`<w:spacing w:val="`)
		docxWriteInt(inner, docxPtToTwips(r.CharSpacing))
		inner.WriteString(`"/>`)
	}
	if r.CharScaleX > 0 && math.Abs(r.CharScaleX-1.0) > 0.005 && (pd == nil || pd.hasCharScaleX || math.Abs(r.CharScaleX-pd.charScaleX) > 0.005) {
		inner.WriteString(`<w:w w:val="`)
		docxWriteInt(inner, docxRoundInt64(r.CharScaleX*100.0))
		inner.WriteString(`"/>`)
	}
	if r.Kern > 0 && (pd == nil || pd.hasKern || math.Abs(r.Kern-pd.kern) > 0.01) {
		inner.WriteString(`<w:kern w:val="`)
		docxWriteInt(inner, docxPtToHalfPt(r.Kern))
		inner.WriteString(`"/>`)
	}
	if r.Position != 0 && (pd == nil || pd.hasPosition || math.Abs(r.Position-pd.position) > 0.01) {
		inner.WriteString(`<w:position w:val="`)
		docxWriteInt(inner, docxPtToHalfPt(r.Position))
		inner.WriteString(`"/>`)
	}
	emitSize := r.FontSize > 0 && (!r.fromParsedStyle || r.directFontSize || math.Abs(r.FontSize-r.parsedFontSize) > 0.01)
	emitSizeCS := r.FontSizeCS > 0 && (!r.fromParsedStyle || r.directFontSizeCS || math.Abs(r.FontSizeCS-r.parsedFontSizeCS) > 0.01)
	if emitSize {
		hp := docxPtToHalfPt(r.FontSize)
		inner.WriteString(`<w:sz w:val="`)
		docxWriteInt(inner, hp)
		inner.WriteString(`"/>`)
		if !r.fromParsedStyle && r.FontSizeCS <= 0 {
			inner.WriteString(`<w:szCs w:val="`)
			docxWriteInt(inner, hp)
			inner.WriteString(`"/>`)
		}
	}
	if emitSizeCS {
		inner.WriteString(`<w:szCs w:val="`)
		docxWriteInt(inner, docxPtToHalfPt(r.FontSizeCS))
		inner.WriteString(`"/>`)
	}
	if r.Highlight != nil && (pd == nil || pd.hasHighlight || !pd.hasHighlightVal || *r.Highlight != pd.highlight) {
		inner.WriteString(`<w:highlight w:val="`)
		inner.WriteString(docxColorToHighlight(*r.Highlight))
		inner.WriteString(`"/>`)
	}
	underColorChanged := pd == nil || pd.hasUnderColor || (r.UnderlineColor != nil) != pd.hasUnderColorVal || (r.UnderlineColor != nil && *r.UnderlineColor != pd.underlineColor)
	if pd == nil || pd.hasUnderline || r.Underline != pd.underline || r.UnderlineStyle != pd.underlineStyle || underColorChanged {
		if r.Underline || (r.UnderlineStyle != "" && r.UnderlineStyle != "none") {
			uVal, _ := docxNormalizeUnderlineStyle(r.UnderlineStyle)
			if uVal == "" {
				uVal = "single"
			}
			inner.WriteString(`<w:u w:val="`)
			inner.WriteString(uVal)
			inner.WriteByte('"')
			if r.UnderlineColor != nil {
				inner.WriteString(` w:color="`)
				inner.WriteString(formatHexRGB(*r.UnderlineColor))
				inner.WriteByte('"')
			}
			inner.WriteString(`/>`)
		} else if r.ExplicitUnderline || r.UnderlineStyle == "none" || (pd != nil && (pd.hasUnderline || pd.underline)) {
			inner.WriteString(`<w:u w:val="none"/>`)
		}
	}
	if r.Border != nil && (pd == nil || pd.hasBorder || !pd.hasBorderVal || r.Border != pd.borderStroke) {
		docxWriteBorderTagEx(inner, "bdr", r.Border, "", false, 0)
	}
	if pd == nil || pd.hasShading || r.ShadingPaint != pd.shadingPaint || (r.Shading != nil) != pd.hasShadingVal || (r.Shading != nil && *r.Shading != pd.shading) {
		docxWriteWordShd(inner, r.Shading, r.ShadingPaint)
	}
	if r.FitText > 0 && (pd == nil || pd.hasFitText || math.Abs(r.FitText-pd.fitText) > 0.01 || r.FitTextID != pd.fitTextID) {
		inner.WriteString(`<w:fitText w:val="`)
		docxWriteInt(inner, docxPtToTwips(r.FitText))
		inner.WriteByte('"')
		if r.FitTextID != 0 {
			inner.WriteString(` w:id="`)
			docxWriteInt(inner, int64(r.FitTextID))
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if pd == nil || pd.hasVertAlign || r.Superscript != pd.superscript || r.Subscript != pd.subscript {
		if r.Superscript {
			inner.WriteString(`<w:vertAlign w:val="superscript"/>`)
		} else if r.Subscript {
			inner.WriteString(`<w:vertAlign w:val="subscript"/>`)
		}
	}
	if r.RTL && (pd == nil || pd.hasRTL || r.RTL != pd.rtl) {
		inner.WriteString(`<w:rtl/>`)
	}
	if emVal := docxNormalizeEmphasisMark(r.EmphasisMark); emVal != "" && (pd == nil || pd.hasEm || r.EmphasisMark != pd.em) {
		inner.WriteString(`<w:em w:val="`)
		inner.WriteString(emVal)
		inner.WriteString(`"/>`)
	}
	if r.Lang != "" && (pd == nil || pd.hasLang || r.Lang != pd.lang) {
		low := strings.ToLower(r.Lang)
		inner.WriteString(`<w:lang`)
		if strings.HasPrefix(low, "zh") || strings.HasPrefix(low, "ja") || strings.HasPrefix(low, "ko") {
			inner.WriteString(` w:eastAsia="`)
			writeXMLEscaped(inner, r.Lang)
			inner.WriteByte('"')
		} else if strings.HasPrefix(low, "ar") || strings.HasPrefix(low, "he") || strings.HasPrefix(low, "fa") || strings.HasPrefix(low, "ur") {
			inner.WriteString(` w:bidi="`)
			writeXMLEscaped(inner, r.Lang)
			inner.WriteByte('"')
		} else {
			inner.WriteString(` w:val="`)
			writeXMLEscaped(inner, r.Lang)
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if (r.EastAsianVert || r.EastAsianCombine) && (pd == nil || pd.hasEALayout || r.EastAsianVert != pd.eaVert || r.EastAsianVertCompress != pd.eaVertCompress || r.EastAsianCombine != pd.eaCombine || r.EastAsianCombineBrackets != pd.eaCombineBrackets || r.EastAsianLayoutID != pd.eaLayoutID) {
		inner.WriteString(`<w:eastAsianLayout`)
		if r.EastAsianLayoutID != 0 {
			inner.WriteString(` w:id="`)
			docxWriteInt(inner, int64(r.EastAsianLayoutID))
			inner.WriteByte('"')
		}
		if r.EastAsianVert {
			inner.WriteString(` w:vert="1"`)
			if r.EastAsianVertCompress {
				inner.WriteString(` w:vertCompress="1"`)
			}
		}
		if r.EastAsianCombine {
			inner.WriteString(` w:combine="1"`)
			if r.EastAsianCombineBrackets != "" {
				inner.WriteString(` w:combineBrackets="`)
				writeXMLEscaped(inner, r.EastAsianCombineBrackets)
				inner.WriteByte('"')
			}
		}
		inner.WriteString(`/>`)
	}
	if pd == nil || pd.hasTextFill || pd.hasTextStroke || pd.hasTextEffects || r.Fill != pd.textFill || r.Stroke != pd.textStroke || r.Effects != pd.textEffects {
		docxWriteW14TextProps(inner, r.Fill, r.Stroke, r.Effects)
	}
	if pd == nil || pd.hasOpenType || r.OpenType != pd.openType {
		docxWriteW14OpenType(inner, r.OpenType)
	}
	if r.FormatRevision != nil {
		docxWriteRevChangeTag(inner, "rPrChange", "rPr", r.FormatRevision)
	}
	if len(r.rawRPrExtLstXML) > 0 {
		inner.Write(r.rawRPrExtLstXML)
	}
}

// docxCollectAllSDTs 递归收集文档各节正文、表格行/单元格、页眉页脚、脚注、尾注、批注、文本框与AltChunk内的全部内容控件指针
// 入参: d 文档对象指针
// 返回: []*WordSDT 去重后的内容控件指针切片
func docxCollectAllSDTs(d *WordDocument) []*WordSDT {
	if d == nil {
		return nil
	}
	seen := make(map[*WordSDT]bool)
	var out []*WordSDT
	addSDT := func(s *WordSDT) {
		for cur := s; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			out = append(out, cur)
		}
	}
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	var walkBlocks func(blks []WordBlock)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for j := range runs {
			if runs[j].SDT != nil {
				addSDT(runs[j].SDT)
				walkRuns(runs[j].SDT.Runs)
				walkBlocks(runs[j].SDT.Blocks)
			}
			if runs[j].Shape != nil {
				walkShape(runs[j].Shape)
			}
			if runs[j].VML != nil && len(runs[j].VML.textBoxes) > 0 {
				keys := runs[j].VML.textBoxOrder
				if len(keys) == 0 {
					keys = make([]string, 0, len(runs[j].VML.textBoxes))
					for k := range runs[j].VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
				}
				for _, k := range keys {
					walkBlocks(runs[j].VML.textBoxes[k])
				}
			}
			if runs[j].Ruby != nil {
				walkRuns(runs[j].Ruby.Base)
				walkRuns(runs[j].Ruby.RubyText)
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph != nil {
					walkRuns(blk.Paragraph.Runs)
				}
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						row := &blk.Table.Rows[ri]
						if row.SDT != nil {
							addSDT(row.SDT)
						}
						for ci := range row.Cells {
							cell := &row.Cells[ci]
							if cell.SDT != nil {
								addSDT(cell.SDT)
							}
							walkBlocks(cell.Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					addSDT(blk.SDT)
					walkBlocks(blk.SDT.Blocks)
					walkRuns(blk.SDT.Runs)
				}
			case "altChunk":
				if blk.AltChunk != nil {
					walkBlocks(blk.AltChunk.Blocks)
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	for i := range d.Footnotes {
		walkBlocks(d.Footnotes[i].Blocks)
	}
	for i := range d.Endnotes {
		walkBlocks(d.Endnotes[i].Blocks)
	}
	for i := range d.Comments {
		walkBlocks(d.Comments[i].Blocks)
	}
	for _, sep := range [][]WordBlock{d.FootnoteSeparator, d.FootnoteContinuationSeparator, d.FootnoteContinuationNotice, d.EndnoteSeparator, d.EndnoteContinuationSeparator, d.EndnoteContinuationNotice} {
		walkBlocks(sep)
	}
	return out
}

// docxParseTCField 解析TC目录项域指令的条目文本、类型开关\f、级别开关\l与省略页码开关\n
// 入参: instr TC域指令文本
// 返回: string 条目文本, string 类型标识, int 级别, bool 是否省略页码, bool 是否为合法TC域
func docxParseTCField(instr string) (string, string, int, bool, bool) {
	toks := docxTokenizeFieldInstr(instr)
	if len(toks) < 2 || !strings.EqualFold(toks[0], "TC") {
		return "", "", 0, false, false
	}
	title := strings.TrimSpace(toks[1])
	tcType := ""
	lvl := 1
	omitPage := false
	for i := 2; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		switch strings.ToLower(t[1:2]) {
		case "f":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				tcType = strings.TrimSpace(toks[i+1])
				i++
			}
		case "l":
			if i+1 < len(toks) {
				if n, err := strconv.Atoi(strings.TrimSpace(toks[i+1])); err == nil && n >= 1 && n <= 9 {
					lvl = n
					i++
				}
			}
		case "n":
			omitPage = true
		}
	}
	return title, tcType, lvl, omitPage, title != ""
}

// docxParagraphHasSEQLabel 判断段落是否包含指定标识符的SEQ序列域（用于TOC \c图表目录）
// 入参: p 段落指针, label 目标SEQ标识符
// 返回: bool 是否命中对应SEQ题注段落
func docxParagraphHasSEQLabel(p *WordParagraph, label string) bool {
	if p == nil || label == "" {
		return false
	}
	for _, r := range p.Runs {
		toks := docxTokenizeFieldInstr(r.FieldInstr)
		if len(toks) >= 2 && strings.EqualFold(toks[0], "SEQ") && strings.EqualFold(toks[1], label) {
			return true
		}
	}
	return false
}

// docxApplyMergeFieldInstr 按记录字典求值MERGEFIELD域指令（支持\b前缀、\f后缀与\*大小写转换开关）
// 入参: instr MERGEFIELD域指令, rec 当前记录键值映射
// 返回: string 替换后的文本, bool 是否成功匹配为MERGEFIELD域
func docxApplyMergeFieldInstr(instr string, rec map[string]string) (string, bool) {
	toks := docxTokenizeFieldInstr(instr)
	if len(toks) < 2 || !strings.EqualFold(toks[0], "MERGEFIELD") {
		return "", false
	}
	fieldName := strings.TrimSpace(toks[1])
	if fieldName == "" {
		return "", false
	}
	val, ok := rec[fieldName]
	if !ok {
		for k, v := range rec {
			if strings.EqualFold(k, fieldName) {
				val = v
				ok = true
				break
			}
		}
	}
	var prefix, suffix, fmtMode string
	for i := 2; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		switch strings.ToLower(t[1:2]) {
		case "b":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				prefix = toks[i+1]
				i++
			}
		case "f":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				suffix = toks[i+1]
				i++
			}
		case "*":
			if i+1 < len(toks) {
				fmtMode = strings.ToLower(strings.TrimSpace(toks[i+1]))
				i++
			}
		}
	}
	if !ok || val == "" {
		return "", true
	}
	switch fmtMode {
	case "upper":
		val = strings.ToUpper(val)
	case "lower":
		val = strings.ToLower(val)
	case "firstcap":
		rs := []rune(val)
		if len(rs) > 0 {
			val = strings.ToUpper(string(rs[0])) + string(rs[1:])
		}
	case "caps":
		words := strings.Fields(val)
		for wi, wd := range words {
			rs := []rune(wd)
			if len(rs) > 0 {
				words[wi] = strings.ToUpper(string(rs[0])) + strings.ToLower(string(rs[1:]))
			}
		}
		val = strings.Join(words, " ")
	}
	return prefix + val + suffix, true
}

// docxMergeChartWithRecord 将邮件合并记录应用到内嵌图表标题、坐标轴、系列名、分类与自定义标签中的{{field}}或«field»占位符
// 入参: wc Word内嵌图表指针, rec 记录字段映射
func docxMergeChartWithRecord(wc *WordChart, rec map[string]string) {
	if wc == nil || wc.Chart == nil || len(rec) == 0 {
		return
	}
	keys := make([]string, 0, len(rec)*2)
	repl := make(map[string]string, len(rec)*2)
	for k, v := range rec {
		if k == "" {
			continue
		}
		k1 := "{{" + k + "}}"
		k2 := "«" + k + "»"
		keys = append(keys, k1, k2)
		repl[k1] = v
		repl[k2] = v
	}
	if len(keys) == 0 {
		return
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	docxReplaceChartText(wc, keys, repl)
}

// docxMergeFieldsInBlocks 递归替换块列表及其内嵌Run、形状、文本框与图表中的合并域
// 入参: blocks 文档块切片, rec 合并记录键值映射
func docxMergeFieldsInBlocks(blocks []WordBlock, rec map[string]string) {
	var processRuns func(runs []WordRun)
	var processShape func(sh *WordShape)
	processShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		docxMergeFieldsInBlocks(sh.Blocks, rec)
		for _, ch := range sh.ChildCharts {
			docxMergeChartWithRecord(ch, rec)
		}
		for _, ch := range sh.Children {
			processShape(ch)
		}
	}
	processRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			if r.FieldInstr != "" {
				if val, matched := docxApplyMergeFieldInstr(r.FieldInstr, rec); matched {
					r.Text = val
					r.FieldInstr = ""
					r.FieldFormat = ""
				}
			}
			if r.SDT != nil {
				processRuns(r.SDT.Runs)
				docxMergeFieldsInBlocks(r.SDT.Blocks, rec)
			}
			if r.Shape != nil {
				processShape(r.Shape)
			}
			if r.VML != nil {
				for k, blks := range r.VML.textBoxes {
					docxMergeFieldsInBlocks(blks, rec)
					r.VML.textBoxes[k] = blks
				}
			}
			if r.Chart != nil {
				docxMergeChartWithRecord(r.Chart, rec)
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch docxNormalizeBlockKind(*blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				processRuns(blk.Paragraph.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxMergeFieldsInBlocks(blk.Table.Rows[ri].Cells[ci].Blocks, rec)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				docxMergeFieldsInBlocks(blk.SDT.Blocks, rec)
				processRuns(blk.SDT.Runs)
			}
		}
	}
}

// docxReplaceFieldBookmarkArg 按词法边界精准替换PAGEREF/REF/NOTEREF/HYPERLINK域指令中的目标书签参数，避免误改命令名或其他子串
// 入参: instr 原始域指令字符串, bmMap 旧书签名到新书签名的重映射表
// 返回: string 替换后的域指令字符串
func docxReplaceFieldBookmarkArg(instr string, bmMap map[string]string) string {
	if instr == "" || len(bmMap) == 0 {
		return instr
	}
	type instrTok struct {
		start  int
		end    int
		val    string
		quoted bool
	}
	var toks []instrTok
	i := 0
	for i < len(instr) {
		for i < len(instr) && (instr[i] == ' ' || instr[i] == '\t' || instr[i] == '\r' || instr[i] == '\n') {
			i++
		}
		if i >= len(instr) {
			break
		}
		st := i
		if instr[i] == '"' {
			i++
			var sb strings.Builder
			for i < len(instr) && instr[i] != '"' {
				if instr[i] == '\\' && i+1 < len(instr) && (instr[i+1] == '"' || instr[i+1] == '\\') {
					i++
				}
				sb.WriteByte(instr[i])
				i++
			}
			if i < len(instr) && instr[i] == '"' {
				i++
			}
			toks = append(toks, instrTok{start: st, end: i, val: sb.String(), quoted: true})
		} else {
			for i < len(instr) && instr[i] != ' ' && instr[i] != '\t' && instr[i] != '\r' && instr[i] != '\n' {
				i++
			}
			toks = append(toks, instrTok{start: st, end: i, val: instr[st:i]})
		}
	}
	if len(toks) < 2 {
		return instr
	}
	cmd := strings.ToUpper(toks[0].val)
	replaceAt := func(tk instrTok, newVal string) string {
		rep := newVal
		if tk.quoted {
			rep = `"` + strings.ReplaceAll(strings.ReplaceAll(newVal, `\`, `\\`), `"`, `\"`) + `"`
		}
		return instr[:tk.start] + rep + instr[tk.end:]
	}
	switch cmd {
	case "PAGEREF", "REF", "NOTEREF":
		for ti := 1; ti < len(toks); ti++ {
			if !toks[ti].quoted && strings.HasPrefix(toks[ti].val, `\`) {
				continue
			}
			if nn, ok := bmMap[toks[ti].val]; ok {
				return replaceAt(toks[ti], nn)
			}
			break
		}
	case "HYPERLINK":
		for ti := 1; ti < len(toks); ti++ {
			if !toks[ti].quoted && strings.EqualFold(toks[ti].val, `\l`) && ti+1 < len(toks) {
				if nn, ok := bmMap[toks[ti+1].val]; ok {
					return replaceAt(toks[ti+1], nn)
				}
				return instr
			}
		}
		for ti := 1; ti < len(toks); ti++ {
			if !toks[ti].quoted && strings.HasPrefix(toks[ti].val, `\`) {
				continue
			}
			if strings.HasPrefix(toks[ti].val, "#") {
				if nn, ok := bmMap[strings.TrimPrefix(toks[ti].val, "#")]; ok {
					return replaceAt(toks[ti], "#"+nn)
				}
			} else if nn, ok := bmMap[toks[ti].val]; ok {
				return replaceAt(toks[ti], nn)
			}
			break
		}
	}
	return instr
}

// docxRemapBlocksIDs 递归重映射块流内的列表ID、批注ID、脚注尾注ID与书签名（供AppendDocument无冲突合并使用）
// 入参: blocks 块流切片, listMap 列表ID映射, cmtMap 批注ID映射, fnMap 脚注ID映射, enMap 尾注ID映射, bmMap 书签名映射
func docxRemapBlocksIDs(blocks []WordBlock, listMap, cmtMap, fnMap, enMap map[int]int, bmMap map[string]string) {
	remapInts := func(ids []int, m map[int]int) []int {
		if len(ids) == 0 || len(m) == 0 {
			return ids
		}
		out := make([]int, len(ids))
		for i, id := range ids {
			if nid, ok := m[id]; ok {
				out[i] = nid
			} else {
				out[i] = id
			}
		}
		return out
	}
	remapBMs := func(names []string) []string {
		if len(names) == 0 || len(bmMap) == 0 {
			return names
		}
		out := make([]string, len(names))
		for i, nm := range names {
			if nn, ok := bmMap[nm]; ok {
				out[i] = nn
			} else {
				out[i] = nm
			}
		}
		return out
	}
	var remapRuns func(runs []WordRun)
	remapRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			r.CommentIDs = remapInts(r.CommentIDs, cmtMap)
			r.BookmarkNames = remapBMs(r.BookmarkNames)
			if r.FootnoteID > 0 {
				if nid, ok := fnMap[r.FootnoteID]; ok {
					r.FootnoteID = nid
				}
			}
			if r.EndnoteID > 0 {
				if nid, ok := enMap[r.EndnoteID]; ok {
					r.EndnoteID = nid
				}
			}
			if r.LinkAnchor != "" {
				if nn, ok := bmMap[r.LinkAnchor]; ok {
					r.LinkAnchor = nn
				}
			}
			if strings.HasPrefix(r.LinkURI, "#") {
				anc := strings.TrimPrefix(r.LinkURI, "#")
				if nn, ok := bmMap[anc]; ok {
					r.LinkURI = "#" + nn
				}
			}
			if r.FieldInstr != "" && len(bmMap) > 0 {
				r.FieldInstr = docxReplaceFieldBookmarkArg(r.FieldInstr, bmMap)
			}
			if r.SDT != nil {
				remapRuns(r.SDT.Runs)
				docxRemapBlocksIDs(r.SDT.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
			}
			if r.Ruby != nil {
				remapRuns(r.Ruby.Base)
				remapRuns(r.Ruby.RubyText)
			}
			if r.Shape != nil {
				var remapShape func(sh *WordShape)
				remapShape = func(sh *WordShape) {
					if sh == nil {
						return
					}
					docxRemapBlocksIDs(sh.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
					for _, ch := range sh.Children {
						remapShape(ch)
					}
				}
				remapShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				for _, blks := range r.VML.textBoxes {
					docxRemapBlocksIDs(blks, listMap, cmtMap, fnMap, enMap, bmMap)
				}
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch docxNormalizeBlockKind(*blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				p := blk.Paragraph
				if p.ListID > 0 {
					if nid, ok := listMap[p.ListID]; ok {
						p.ListID = nid
					}
				}
				p.CommentIDs = remapInts(p.CommentIDs, cmtMap)
				p.Bookmarks = remapBMs(p.Bookmarks)
				remapRuns(p.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxRemapBlocksIDs(blk.Table.Rows[ri].Cells[ci].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				docxRemapBlocksIDs(blk.SDT.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
				remapRuns(blk.SDT.Runs)
			}
		}
	}
}

// docxCollectBookmarksInBlocks 收集块流中段落、Run、SDT与形状文本框携带的全部书签名集合
// 入参: blocks 块流切片, out 目标书签名集合
func docxCollectBookmarksInBlocks(blocks []WordBlock, out map[string]bool) {
	var collectRuns func(runs []WordRun)
	var collectShape func(sh *WordShape)
	collectShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		docxCollectBookmarksInBlocks(sh.Blocks, out)
		for _, ch := range sh.Children {
			collectShape(ch)
		}
	}
	collectRuns = func(runs []WordRun) {
		for _, r := range runs {
			for _, bm := range r.BookmarkNames {
				if bm != "" {
					out[bm] = true
				}
			}
			if r.SDT != nil {
				collectRuns(r.SDT.Runs)
				docxCollectBookmarksInBlocks(r.SDT.Blocks, out)
			}
			if r.Shape != nil {
				collectShape(r.Shape)
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch docxNormalizeBlockKind(*blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				for _, bm := range blk.Paragraph.Bookmarks {
					if bm != "" {
						out[bm] = true
					}
				}
				collectRuns(blk.Paragraph.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxCollectBookmarksInBlocks(blk.Table.Rows[ri].Cells[ci].Blocks, out)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				collectRuns(blk.SDT.Runs)
				docxCollectBookmarksInBlocks(blk.SDT.Blocks, out)
			}
		}
	}
}

// docxCollectDocumentBookmarks 收集整份文档正文、全部页眉页脚及脚注尾注批注中的书签名集合
// 入参: d 目标文档指针, out 书签名集合
func docxCollectDocumentBookmarks(d *WordDocument, out map[string]bool) {
	if d == nil {
		return
	}
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			out[bm.Name] = true
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxCollectBookmarksInBlocks(sec.Blocks, out)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxCollectBookmarksInBlocks(hf.Blocks, out)
			}
		}
	}
	for i := range d.Footnotes {
		docxCollectBookmarksInBlocks(d.Footnotes[i].Blocks, out)
	}
	for i := range d.Endnotes {
		docxCollectBookmarksInBlocks(d.Endnotes[i].Blocks, out)
	}
	for i := range d.Comments {
		docxCollectBookmarksInBlocks(d.Comments[i].Blocks, out)
	}
}

// docxMergeDocContent 将源文档克隆体的节、脚注、尾注、批注与书签重编号合并追加至目标文档（无ID与书签冲突）
// 入参: dst 目标文档指针, cp 待合并的源文档克隆体指针, listMap 列表ID映射表, breakOnContinuous 首节为continuous时是否强制分页
func docxMergeDocContent(dst, cp *WordDocument, listMap map[int]int, breakOnContinuous bool) {
	maxFN := 0
	for _, n := range dst.Footnotes {
		if n.ID > maxFN {
			maxFN = n.ID
		}
	}
	fnMap := make(map[int]int, len(cp.Footnotes))
	for i := range cp.Footnotes {
		oldID := cp.Footnotes[i].ID
		maxFN++
		cp.Footnotes[i].ID = maxFN
		if oldID > 0 {
			fnMap[oldID] = maxFN
		}
	}
	maxEN := 0
	for _, n := range dst.Endnotes {
		if n.ID > maxEN {
			maxEN = n.ID
		}
	}
	enMap := make(map[int]int, len(cp.Endnotes))
	for i := range cp.Endnotes {
		oldID := cp.Endnotes[i].ID
		maxEN++
		cp.Endnotes[i].ID = maxEN
		if oldID > 0 {
			enMap[oldID] = maxEN
		}
	}
	maxCmt := -1
	usedParaIDs := make(map[string]bool, len(dst.Comments))
	for _, c := range dst.Comments {
		if c.ID > maxCmt {
			maxCmt = c.ID
		}
		if c.ParaID != "" {
			usedParaIDs[strings.ToUpper(strings.TrimSpace(c.ParaID))] = true
		}
	}
	if maxCmt < 0 {
		maxCmt = 0
	}
	cmtMap := make(map[int]int, len(cp.Comments))
	paraIDMap := make(map[string]string, len(cp.Comments))
	nextParaSeq := uint32(0x20000001 + len(dst.Comments)*16)
	for i := range cp.Comments {
		oldID := cp.Comments[i].ID
		maxCmt++
		cp.Comments[i].ID = maxCmt
		if oldID >= 0 {
			cmtMap[oldID] = maxCmt
		}
		oldPID := strings.ToUpper(strings.TrimSpace(cp.Comments[i].ParaID))
		if oldPID != "" && usedParaIDs[oldPID] {
			for {
				cand := docxFormatParaID(nextParaSeq)
				nextParaSeq++
				if nextParaSeq == 0 {
					nextParaSeq = 1
				}
				if !usedParaIDs[cand] {
					usedParaIDs[cand] = true
					paraIDMap[oldPID] = cand
					cp.Comments[i].ParaID = cand
					break
				}
			}
		} else if oldPID != "" {
			usedParaIDs[oldPID] = true
		}
	}
	for i := range cp.Comments {
		pp := strings.ToUpper(strings.TrimSpace(cp.Comments[i].ParentParaID))
		if np, ok := paraIDMap[pp]; ok {
			cp.Comments[i].ParentParaID = np
		}
	}
	usedBMs := make(map[string]bool, len(dst.Bookmarks))
	docxCollectDocumentBookmarks(dst, usedBMs)
	otherBMs := make(map[string]bool, len(cp.Bookmarks))
	docxCollectDocumentBookmarks(cp, otherBMs)
	bmMap := make(map[string]string)
	for nm := range otherBMs {
		if usedBMs[nm] {
			for k := 2; ; k++ {
				cand := nm + "_" + strconv.Itoa(k)
				if !usedBMs[cand] && !otherBMs[cand] {
					usedBMs[cand] = true
					bmMap[nm] = cand
					break
				}
			}
		} else {
			usedBMs[nm] = true
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for si, sec := range cp.Sections {
		if sec == nil {
			continue
		}
		docxRemapBlocksIDs(sec.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxRemapBlocksIDs(hf.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
			}
		}
		if len(dst.Sections) > 0 && si == 0 && (sec.SectionType == "" || (breakOnContinuous && strings.EqualFold(sec.SectionType, "continuous"))) {
			sec.SectionType = "nextPage"
		}
		dst.Sections = append(dst.Sections, sec)
	}
	for i := range cp.Footnotes {
		docxRemapBlocksIDs(cp.Footnotes[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Footnotes = append(dst.Footnotes, cp.Footnotes[i])
	}
	for i := range cp.Endnotes {
		docxRemapBlocksIDs(cp.Endnotes[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Endnotes = append(dst.Endnotes, cp.Endnotes[i])
	}
	for i := range cp.Comments {
		docxRemapBlocksIDs(cp.Comments[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Comments = append(dst.Comments, cp.Comments[i])
	}
	for _, bm := range cp.Bookmarks {
		if nn, ok := bmMap[bm.Name]; ok {
			bm.Name = nn
		}
		dst.Bookmarks = append(dst.Bookmarks, bm)
	}
}

// docxIsWatermarkRun 判断单个Run是否为由SetWatermark或Word标准生成的水印对象
// 入参: r 文本片段对象
// 返回: bool 是否为水印Run
func docxIsWatermarkRun(r WordRun) bool {
	if r.VML != nil && len(r.VML.RawXML) > 0 {
		raw := string(r.VML.RawXML)
		if strings.Contains(raw, "PowerPlusWaterMarkObject") || strings.Contains(raw, "WordPictureWatermark") {
			return true
		}
	}
	if r.Image != nil && r.Image.BehindDoc && strings.HasPrefix(r.Image.Alt, "WordPictureWatermark") {
		return true
	}
	return false
}

// docxStripWatermarkBlocks 从页眉块流中移除所有水印Run及因移除水印而变空的段落
// 入参: blocks 原始块流切片
// 返回: []WordBlock 移除水印后的块流切片
func docxStripWatermarkBlocks(blocks []WordBlock) []WordBlock {
	if len(blocks) == 0 {
		return blocks
	}
	out := make([]WordBlock, 0, len(blocks))
	for _, blk := range blocks {
		if docxNormalizeBlockKind(blk) == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			hasWM := false
			for _, r := range p.Runs {
				if docxIsWatermarkRun(r) {
					hasWM = true
					break
				}
			}
			if !hasWM {
				out = append(out, blk)
				continue
			}
			kept := make([]WordRun, 0, len(p.Runs))
			for _, r := range p.Runs {
				if !docxIsWatermarkRun(r) {
					kept = append(kept, r)
				}
			}
			if len(kept) == 0 && p.MathPara == nil && p.ListLabel == "" {
				continue
			}
			p.Runs = kept
		}
		out = append(out, blk)
	}
	return out
}

// docxRunHasPreservableContent 判断单个Run是否包含任意非空文本或不可静默丢弃的功能性元素
// 入参: r 待检查Run
// 返回: bool 是否具备应保留的内容或功能语义
func docxRunHasPreservableContent(r WordRun) bool {
	return strings.TrimSpace(r.Text) != "" || r.Image != nil || r.Shape != nil || r.Chart != nil || r.Math != nil || r.VML != nil || r.Ruby != nil || r.SmartArt != nil || r.SDT != nil || r.FormField != nil || r.Control != nil || r.SignatureLine != nil || r.Tab || r.PosTab != nil || r.Break || r.PageBreak || r.ColumnBreak || r.FootnoteID > 0 || r.EndnoteID > 0 || r.IsFootnoteRef || r.IsEndnoteRef || len(r.BookmarkNames) > 0 || len(r.CommentIDs) > 0 || len(r.MoveRanges) > 0 || len(r.EditableRanges) > 0 || r.FieldInstr != "" || r.DeletedFieldInstr || len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0 || r.tocFieldRole != "" || r.contentPartRelID != "" || len(r.contentPartData) > 0 || r.pointBookmark
}

// docxRunIsPlainPlaceholderText 判断Run是否为可参与跨Run连续占位符拼接的纯文本Run（排除Tab/Break/Image等功能元素）
// 入参: r 待检查Run
// 返回: bool 是否为纯文本Run
func docxRunIsPlainPlaceholderText(r WordRun) bool {
	return !r.Tab && r.PosTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.FormField == nil && r.Control == nil && r.SignatureLine == nil && r.contentPartRelID == "" && len(r.contentPartData) == 0 && !r.pointBookmark && r.FootnoteID == 0 && r.EndnoteID == 0 && !r.IsFootnoteRef && !r.IsEndnoteRef && r.FieldInstr == "" && !r.DeletedFieldInstr && len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 && r.tocFieldRole == ""
}

// docxIsKnownNestedFieldInstr 判断花括号内部指令文本是否为标准Word嵌套子域指令
// 入参: inner 去除外层花括号并修剪空白后的子指令文本
// 返回: bool 是否识别为嵌套子域
func docxIsKnownNestedFieldInstr(inner string) bool {
	s := strings.TrimSpace(inner)
	if s == "" {
		return false
	}
	if strings.HasPrefix(s, "=") {
		return true
	}
	end := 0
	for end < len(s) && ((s[end] >= 'a' && s[end] <= 'z') || (s[end] >= 'A' && s[end] <= 'Z')) {
		end++
	}
	if end == 0 {
		return false
	}
	if end < len(s) && s[end] != ' ' && s[end] != '\t' && s[end] != '\r' && s[end] != '\n' && s[end] != '\\' {
		return false
	}
	switch strings.ToUpper(s[:end]) {
	case "IF", "COMPARE", "AUTOTEXT", "PAGE", "NUMPAGES", "NUMWORDS", "NUMCHARS", "SECTION", "SECTIONPAGES", "REF", "PAGEREF", "STYLEREF", "NOTEREF", "DOCPROPERTY", "DOCVARIABLE", "MERGEFIELD", "MERGEREC", "MERGESEQ", "SEQ", "SET", "DATE", "TIME", "CREATEDATE", "SAVEDATE", "PRINTDATE", "AUTHOR", "TITLE", "SUBJECT", "KEYWORDS", "COMMENTS", "FILENAME", "LASTSAVEDBY", "REVNUM", "EDITTIME", "QUOTE", "SYMBOL", "HYPERLINK", "AUTONUM", "AUTONUMLGL", "AUTONUMOUT", "LISTNUM", "EQ":
		return true
	}
	return false
}

// docxSplitParagraphByPlaceholder 按占位符将单个段落切分为前缀段落与后缀段落（不跨Tab/Break/Image误匹配并保留全部功能性Run）
// 入参: p 原始段落指针, placeholder 占位符字符串
// 返回: *WordParagraph 前缀段落（为空则nil）, *WordParagraph 后缀段落（为空则nil）, bool 是否命中占位符
func docxSplitParagraphByPlaceholder(p *WordParagraph, placeholder string) (*WordParagraph, *WordParagraph, bool) {
	if p == nil || placeholder == "" {
		return nil, nil, false
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var preRuns, sufRuns []WordRun
	matched := false
	i := 0
	for i < len(p.Runs) {
		if !docxRunIsPlainPlaceholderText(p.Runs[i]) {
			r := p.Runs[i]
			if r.Text != "" {
				if pos := strings.Index(r.Text, placeholder); pos >= 0 {
					endPos := pos + len(placeholder)
					for k := 0; k < i; k++ {
						preRuns = append(preRuns, docxCloneRun(p.Runs[k]))
					}
					pr := docxCloneRun(r)
					pr.Text = r.Text[:pos]
					pr.Break = false
					pr.BreakClear = ""
					pr.PageBreak = false
					pr.ColumnBreak = false
					pr.Image = nil
					pr.Shape = nil
					pr.Chart = nil
					pr.SmartArt = nil
					pr.VML = nil
					pr.Control = nil
					pr.SignatureLine = nil
					if docxRunHasPreservableContent(pr) {
						preRuns = append(preRuns, pr)
					}
					sr := docxCloneRun(r)
					sr.Text = r.Text[endPos:]
					sr.Tab = false
					sr.PosTab = nil
					sr.FootnoteID = 0
					sr.EndnoteID = 0
					sr.IsFootnoteRef = false
					sr.IsEndnoteRef = false
					sr.Ruby = nil
					sr.Math = nil
					sr.FormField = nil
					sr.SDT = nil
					sr.FieldInstr = ""
					sr.FieldFormat = ""
					sr.DeletedFieldInstr = false
					sr.tocFieldRole = ""
					sr.BookmarkNames = nil
					sr.CommentIDs = nil
					sr.MoveRanges = nil
					sr.EditableRanges = nil
					if docxRunHasPreservableContent(sr) {
						sufRuns = append(sufRuns, sr)
					}
					for k := i + 1; k < len(p.Runs); k++ {
						sufRuns = append(sufRuns, docxCloneRun(p.Runs[k]))
					}
					matched = true
					break
				}
			}
			i++
			continue
		}
		segStart := i
		var sb strings.Builder
		spans := make([]runSpan, 0, 4)
		for i < len(p.Runs) && docxRunIsPlainPlaceholderText(p.Runs[i]) {
			st := sb.Len()
			if p.Runs[i].Text != "" {
				sb.WriteString(p.Runs[i].Text)
			}
			spans = append(spans, runSpan{idx: i, start: st, end: sb.Len()})
			i++
		}
		segEnd := i
		full := sb.String()
		pos := strings.Index(full, placeholder)
		if pos < 0 {
			continue
		}
		endPos := pos + len(placeholder)
		for k := 0; k < segStart; k++ {
			preRuns = append(preRuns, docxCloneRun(p.Runs[k]))
		}
		for _, sp := range spans {
			r := p.Runs[sp.idx]
			if sp.start == sp.end {
				if sp.start <= pos {
					preRuns = append(preRuns, docxCloneRun(r))
				} else {
					sufRuns = append(sufRuns, docxCloneRun(r))
				}
				continue
			}
			if sp.end <= pos {
				preRuns = append(preRuns, docxCloneRun(r))
			} else if sp.start >= endPos {
				sufRuns = append(sufRuns, docxCloneRun(r))
			} else {
				if pos > sp.start {
					pr := docxCloneRun(r)
					pr.Text = r.Text[:pos-sp.start]
					preRuns = append(preRuns, pr)
				} else if len(r.BookmarkNames) > 0 || len(r.CommentIDs) > 0 || len(r.MoveRanges) > 0 || len(r.EditableRanges) > 0 {
					pr := docxCloneRun(r)
					pr.Text = ""
					preRuns = append(preRuns, pr)
				}
				if endPos < sp.end {
					sr := docxCloneRun(r)
					sr.Text = r.Text[endPos-sp.start:]
					sufRuns = append(sufRuns, sr)
				}
			}
		}
		for k := segEnd; k < len(p.Runs); k++ {
			sufRuns = append(sufRuns, docxCloneRun(p.Runs[k]))
		}
		matched = true
		break
	}
	if !matched {
		return nil, nil, false
	}
	var preP, sufP *WordParagraph
	if len(preRuns) > 0 {
		hasContent := false
		for _, r := range preRuns {
			if docxRunHasPreservableContent(r) {
				hasContent = true
				break
			}
		}
		if hasContent {
			cp := docxCloneParagraph(p)
			cp.Runs = preRuns
			preP = cp
		}
	}
	if len(sufRuns) > 0 {
		hasContent := false
		for _, r := range sufRuns {
			if docxRunHasPreservableContent(r) {
				hasContent = true
				break
			}
		}
		if hasContent {
			cp := docxCloneParagraph(p)
			cp.Runs = sufRuns
			sufP = cp
		}
	}
	return preP, sufP, true
}

// docxReplacePlaceholderInBlockSlice 递归将块切片中命中占位符的段落替换为指定块序列
// 入参: blocks 原始块切片, placeholder 占位符字符串, replacement 待插入块切片
// 返回: []WordBlock 替换后的块切片, int 命中次数
func docxReplacePlaceholderInBlockSlice(blocks []WordBlock, placeholder string, replacement []WordBlock) ([]WordBlock, int) {
	if len(blocks) == 0 || placeholder == "" {
		return blocks, 0
	}
	total := 0
	out := make([]WordBlock, 0, len(blocks))
	for _, blk := range blocks {
		switch docxNormalizeBlockKind(blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				cur := blk.Paragraph
				matchedAny := false
				var acc []WordBlock
				for {
					pre, suf, ok := docxSplitParagraphByPlaceholder(cur, placeholder)
					if !ok {
						if matchedAny && cur != nil {
							acc = append(acc, WordBlock{Kind: "paragraph", Paragraph: cur})
						}
						break
					}
					matchedAny = true
					total++
					if pre != nil {
						acc = append(acc, WordBlock{Kind: "paragraph", Paragraph: pre})
					}
					acc = append(acc, docxCloneBlocks(replacement)...)
					if suf == nil {
						cur = nil
						break
					}
					cur = suf
				}
				if matchedAny {
					out = append(out, acc...)
					continue
				}
			}
			out = append(out, blk)
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						nb, cnt := docxReplacePlaceholderInBlockSlice(blk.Table.Rows[ri].Cells[ci].Blocks, placeholder, replacement)
						blk.Table.Rows[ri].Cells[ci].Blocks = nb
						total += cnt
					}
				}
			}
			out = append(out, blk)
		case "sdt":
			if blk.SDT != nil {
				nb, cnt := docxReplacePlaceholderInBlockSlice(blk.SDT.Blocks, placeholder, replacement)
				blk.SDT.Blocks = nb
				total += cnt
			}
			out = append(out, blk)
		default:
			out = append(out, blk)
		}
	}
	return out, total
}

// docxInsertParaRelative 在块流树中定位target段落并在其前或后插入新段落
// 入参: blks 块流切片指针, target 目标参考段落, inserted 待插入新段落, after 是否插在target之后
// 返回: bool 是否找到target并完成插入
func docxInsertParaRelative(blks *[]WordBlock, target *WordParagraph, inserted *WordParagraph, after bool) bool {
	if blks == nil {
		return false
	}
	list := *blks
	for i := range list {
		switch docxNormalizeBlockKind(list[i]) {
		case "paragraph":
			if list[i].Paragraph == target {
				pos := i
				if after {
					pos = i + 1
				}
				nb := WordBlock{Kind: "paragraph", Paragraph: inserted}
				list = append(list, WordBlock{})
				copy(list[pos+1:], list[pos:])
				list[pos] = nb
				*blks = list
				return true
			}
		case "table":
			if list[i].Table != nil {
				for ri := range list[i].Table.Rows {
					for ci := range list[i].Table.Rows[ri].Cells {
						if docxInsertParaRelative(&list[i].Table.Rows[ri].Cells[ci].Blocks, target, inserted, after) {
							return true
						}
					}
				}
			}
		case "sdt":
			if list[i].SDT != nil {
				if docxInsertParaRelative(&list[i].SDT.Blocks, target, inserted, after) {
					return true
				}
			}
		}
	}
	return false
}

// docxSplitOMathParaXML 从原始OMML字节中剥离oMathPara外壳并将根命名空间声明下推至每个独立单根oMath元素
// 入参: raw 原始OMML XML字节切片
// 返回: [][]byte 单根oMath XML字节切片列表
func docxSplitOMathParaXML(raw []byte) [][]byte {
	trimmed := bytes.TrimSpace(stripUTF8BOM(raw))
	if len(trimmed) == 0 {
		return nil
	}
	sc := newXMLScanner(trimmed)
	rootIsPara := false
	var rootNSAttrs []xmlAttr
	var mathFrags [][]byte
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 0 {
				if !sc.isLocal("oMathPara") {
					if sc.tagStart > 0 && sc.tagStart < len(trimmed) {
						return [][]byte{bytes.Clone(trimmed[sc.tagStart:])}
					}
					return [][]byte{bytes.Clone(trimmed)}
				}
				rootIsPara = true
				for _, a := range sc.attrs {
					if bytes.Equal(a.name, []byte("xmlns")) || bytes.HasPrefix(a.name, []byte("xmlns:")) {
						rootNSAttrs = append(rootNSAttrs, xmlAttr{name: bytes.Clone(a.name), value: bytes.Clone(a.value)})
					}
				}
				if sc.kind == xmlStart {
					depth = 1
				}
				continue
			}
			if rootIsPara && depth == 1 && sc.isLocal("oMath") {
				st := sc.tagStart
				openEnd := sc.pos
				hasNS := make(map[string]bool, len(rootNSAttrs))
				for _, a := range sc.attrs {
					if bytes.Equal(a.name, []byte("xmlns")) || bytes.HasPrefix(a.name, []byte("xmlns:")) {
						hasNS[string(a.name)] = true
					}
				}
				isSelf := sc.kind == xmlSelfClose
				if !isSelf {
					sc.skipElement()
				}
				ed := sc.pos
				if st >= 0 && ed > st && ed <= len(trimmed) {
					var missing []xmlAttr
					for _, ra := range rootNSAttrs {
						if !hasNS[string(ra.name)] {
							missing = append(missing, ra)
						}
					}
					if len(missing) == 0 {
						mathFrags = append(mathFrags, bytes.Clone(trimmed[st:ed]))
					} else {
						insAt := openEnd - 1
						if isSelf && openEnd-st >= 2 && trimmed[openEnd-2] == '/' {
							insAt = openEnd - 2
						}
						var fb bytes.Buffer
						fb.Write(trimmed[st:insAt])
						for _, ma := range missing {
							fb.WriteByte(' ')
							fb.Write(ma.name)
							fb.WriteString(`="`)
							fb.Write(ma.value)
							fb.WriteByte('"')
						}
						fb.Write(trimmed[insAt:ed])
						mathFrags = append(mathFrags, fb.Bytes())
					}
				}
				continue
			}
			if sc.kind == xmlStart {
				sc.skipElement()
			}
		case xmlEnd:
			if depth > 0 {
				depth--
			}
		}
	}
	if !rootIsPara {
		return [][]byte{bytes.Clone(trimmed)}
	}
	return mathFrags
}

// docxDemoteMathParaToInline 将块级MathFormula降级解包为一个或多个合法单根内联oMath的MathFormula对象切片
// 入参: m 块级数学公式指针
// 返回: []*MathFormula 解包后的内联数学公式切片
func docxDemoteMathParaToInline(m *MathFormula) []*MathFormula {
	if m == nil {
		return nil
	}
	ndRoot := m.resolvedNode()
	if ndRoot != nil && ndRoot.Kind == ommlKindMathPara {
		nodes := ommlUnwrapMathParaNodes(ndRoot)
		if len(nodes) > 0 {
			out := make([]*MathFormula, 0, len(nodes))
			for _, nd := range nodes {
				raw := marshalOMMLNode(nd)
				out = append(out, &MathFormula{
					Display:    false,
					Align:      m.Align,
					RawXML:     raw,
					node:       nd,
					parsedRaw:  bytes.Clone(raw),
					origRawXML: bytes.Clone(raw),
				})
			}
			return out
		}
	}
	if len(m.RawXML) > 0 {
		frags := docxSplitOMathParaXML(m.RawXML)
		if len(frags) == 0 {
			return nil
		}
		out := make([]*MathFormula, 0, len(frags))
		for _, fg := range frags {
			var nd *ommlNode
			var parsedRaw []byte
			if len(frags) == 1 && ndRoot != nil && ndRoot.Kind != ommlKindMathPara {
				nd = ndRoot
				parsedRaw = bytes.Clone(fg)
			}
			out = append(out, &MathFormula{
				Display:    false,
				Align:      m.Align,
				RawXML:     fg,
				node:       nd,
				parsedRaw:  parsedRaw,
				origRawXML: bytes.Clone(fg),
			})
		}
		return out
	}
	cp := docxCloneMath(m)
	cp.Display = false
	return []*MathFormula{cp}
}

// docxAllocUniqueCommentParaID 扫描已有批注ParaID集合并分配全局无碰撞的8位大写十六进制合法paraId（00000001..7FFFFFFF）
// 入参: comments 已有批注切片
// 返回: string 无碰撞8位大写十六进制paraId
func docxAllocUniqueCommentParaID(comments []WordComment) string {
	used := make(map[string]bool, len(comments))
	var maxVal uint32 = 0x10000000
	hitCeiling := false
	for _, c := range comments {
		if pid, ok := docxIsValidHexParaID(c.ParaID); ok {
			used[pid] = true
			if v, err := strconv.ParseUint(pid, 16, 32); err == nil {
				uv := uint32(v)
				if uv == 0x7FFFFFFF {
					hitCeiling = true
				} else if uv > maxVal {
					maxVal = uv
				}
			}
		}
	}
	var seq uint32
	if hitCeiling || maxVal >= 0x7FFFFFFF {
		seq = 1
	} else {
		seq = maxVal + 1
	}
	for i := 0; i <= len(used)+4; i++ {
		if seq == 0 || seq > 0x7FFFFFFF {
			seq = 1
		}
		cand := docxFormatHexUpper(uint64(seq), 8)
		if !used[cand] {
			return cand
		}
		seq++
	}
	return "00000001"
}

// docxApplyOMathParaAlignXML 在已有oMathPara原始XML根元素内注入或覆盖对齐属性oMathParaPr/jc
// 入参: raw 根元素为oMathPara的OMML XML字节切片, align 目标对齐方式（left/right/center/centerGroup）
// 返回: []byte 注入或更新对齐属性后的OMML XML字节切片
func docxApplyOMathParaAlignXML(raw []byte, align string) []byte {
	align = strings.TrimSpace(align)
	if len(raw) == 0 || align == "" {
		return raw
	}
	sc := newXMLScanner(raw)
	rootOpenStart := -1
	rootOpenEnd := -1
	rootSelf := false
	rootName := ""
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if !sc.isLocal("oMathPara") {
				return raw
			}
			rootOpenStart = sc.tagStart
			rootOpenEnd = sc.pos
			rootSelf = sc.kind == xmlSelfClose
			rootName = string(sc.rawName)
			break
		}
	}
	if rootOpenStart < 0 || rootOpenEnd < 0 {
		return raw
	}
	pfx := ""
	if colon := strings.IndexByte(rootName, ':'); colon >= 0 {
		pfx = rootName[:colon+1]
	}
	var jcBuf bytes.Buffer
	jcBuf.WriteByte('<')
	jcBuf.WriteString(pfx)
	jcBuf.WriteString("jc ")
	jcBuf.WriteString(pfx)
	jcBuf.WriteString(`val="`)
	writeXMLEscaped(&jcBuf, align)
	jcBuf.WriteString(`"/>`)
	jcElem := jcBuf.Bytes()
	var prBuf bytes.Buffer
	prBuf.WriteByte('<')
	prBuf.WriteString(pfx)
	prBuf.WriteString("oMathParaPr>")
	prBuf.Write(jcElem)
	prBuf.WriteString("</")
	prBuf.WriteString(pfx)
	prBuf.WriteString("oMathParaPr>")
	prElem := prBuf.Bytes()
	if rootSelf {
		endIdx := rootOpenEnd - 2
		if endIdx < rootOpenStart {
			return raw
		}
		var out bytes.Buffer
		out.Write(raw[:endIdx])
		out.WriteByte('>')
		out.Write(prElem)
		out.WriteString("</")
		out.WriteString(rootName)
		out.WriteByte('>')
		out.Write(raw[rootOpenEnd:])
		return out.Bytes()
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlSelfClose:
			if depth == 1 && sc.isLocal("oMathParaPr") {
				var out bytes.Buffer
				out.Write(raw[:sc.tagStart])
				out.Write(prElem)
				out.Write(raw[sc.pos:])
				return out.Bytes()
			}
		case xmlStart:
			if depth == 1 && sc.isLocal("oMathParaPr") {
				prOpenEnd := sc.pos
				prDepth := 1
				for prDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlEnd:
						prDepth--
					case xmlStart, xmlSelfClose:
						if prDepth == 1 && sc.isLocal("jc") {
							jcStart := sc.tagStart
							if sc.kind == xmlStart {
								sc.skipElement()
							}
							var out bytes.Buffer
							out.Write(raw[:jcStart])
							out.Write(jcElem)
							out.Write(raw[sc.pos:])
							return out.Bytes()
						}
						if sc.kind == xmlStart {
							prDepth++
						}
					}
				}
				var out bytes.Buffer
				out.Write(raw[:prOpenEnd])
				out.Write(jcElem)
				out.Write(raw[prOpenEnd:])
				return out.Bytes()
			}
			sc.skipElement()
		}
	}
	var out bytes.Buffer
	out.Write(raw[:rootOpenEnd])
	out.Write(prElem)
	out.Write(raw[rootOpenEnd:])
	return out.Bytes()
}

// docxMarshalWordMath 按RawXML用户修改优先、其次node、再其次RawXML的优先级序列化MathFormula并按需包裹块级容器与对齐属性
// 入参: m 数学公式对象, display 是否输出块级公式容器
// 返回: []byte 序列化后的OMML字节
func docxMarshalWordMath(m *MathFormula, display bool) []byte {
	if m == nil {
		return nil
	}
	align := strings.TrimSpace(m.Align)
	var raw []byte
	fromRaw := false
	if len(m.RawXML) > 0 && (m.node == nil || !bytes.Equal(m.RawXML, m.origRawXML)) {
		raw = m.RawXML
		fromRaw = true
	} else if nd := m.resolvedNode(); nd != nil {
		if display {
			if nd.Kind != ommlKindMathPara {
				raw = marshalOMMLNode(&ommlNode{
					Kind:     ommlKindMathPara,
					JC:       align,
					HasJC:    align != "",
					Children: []*ommlNode{nd},
				})
			} else if align != "" && (!nd.HasJC || nd.JC != align) {
				cp := *nd
				cp.JC = align
				cp.HasJC = true
				raw = marshalOMMLNode(&cp)
			} else {
				raw = marshalOMMLNode(nd)
			}
		} else {
			raw = marshalOMMLNodeInline(nd)
		}
	} else if len(m.RawXML) > 0 {
		raw = m.RawXML
		fromRaw = true
	}
	if len(raw) == 0 {
		return nil
	}
	if !fromRaw {
		return raw
	}
	trimmed := bytes.TrimSpace(stripUTF8BOM(raw))
	if len(trimmed) == 0 {
		return nil
	}
	if !display {
		frags := docxSplitOMathParaXML(trimmed)
		if len(frags) == 0 {
			return nil
		}
		if len(frags) == 1 {
			return frags[0]
		}
		var out bytes.Buffer
		for _, fg := range frags {
			out.Write(fg)
		}
		return out.Bytes()
	}
	rootIsPara := false
	elemStart := 0
	sc := newXMLScanner(trimmed)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			elemStart = sc.tagStart
			rootIsPara = sc.isLocal("oMathPara")
			break
		}
	}
	if elemStart > 0 && elemStart < len(trimmed) {
		trimmed = trimmed[elemStart:]
	}
	if rootIsPara {
		if align != "" {
			return docxApplyOMathParaAlignXML(trimmed, align)
		}
		return trimmed
	}
	var buf bytes.Buffer
	buf.WriteString(`<m:oMathPara>`)
	if align != "" {
		buf.WriteString(`<m:oMathParaPr><m:jc m:val="`)
		writeXMLEscaped(&buf, align)
		buf.WriteString(`"/></m:oMathParaPr>`)
	}
	buf.Write(trimmed)
	buf.WriteString(`</m:oMathPara>`)
	return buf.Bytes()
}

// docxWriteMarkRPr 就地序列化<w:pPr>内的段落标记<w:rPr>（含段落标记插入/删除/移动修订）
// 入参: b 目标缓冲区, r 段落标记Run属性, s 写出状态指针
func docxWriteMarkRPr(b *bytes.Buffer, r WordRun, s *docxWriterState) {
	mark := b.Len()
	b.WriteString(`<w:rPr>`)
	bodyStart := b.Len()
	if r.Revision != nil {
		rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
		tag := ""
		switch rt {
		case "ins":
			tag = "ins"
		case "del":
			tag = "del"
		case "movefrom":
			tag = "moveFrom"
		case "moveto":
			tag = "moveTo"
		}
		if tag != "" {
			rid := r.Revision.ID
			if rid <= 0 {
				s.nextRevID++
				rid = s.nextRevID
			} else if rid > s.nextRevID {
				s.nextRevID = rid
			}
			b.WriteString(`<w:`)
			b.WriteString(tag)
			b.WriteString(` w:id="`)
			docxWriteInt(b, int64(rid))
			b.WriteByte('"')
			if r.Revision.Author != "" {
				b.WriteString(` w:author="`)
				writeXMLEscaped(b, r.Revision.Author)
				b.WriteByte('"')
			}
			if r.Revision.Date != "" {
				b.WriteString(` w:date="`)
				writeXMLEscaped(b, r.Revision.Date)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
	}
	docxWriteRPrInner(b, r)
	if b.Len() == bodyStart {
		b.Truncate(mark)
		return
	}
	b.WriteString(`</w:rPr>`)
}

// docxFormatCnfStyleBits 将12位表格条件格式掩码编码为ECMA-376标准12字符0/1位串
// 入参: bits 条件样式位掩码
// 返回: string 12位二进制字符串
func docxFormatCnfStyleBits(bits uint16) string {
	var buf [12]byte
	for i := 0; i < 12; i++ {
		if bits&(1<<uint(i)) != 0 {
			buf[i] = '1'
		} else {
			buf[i] = '0'
		}
	}
	return string(buf[:])
}

// docxWritePermRanges 序列化<w:permStart>与<w:permEnd>区域编辑权限标签
// 入参: b 目标缓冲区, ranges 权限范围标记切片
func docxWritePermRanges(b *bytes.Buffer, ranges []WordEditableRange) {
	for _, pr := range ranges {
		if pr.End {
			b.WriteString(`<w:permEnd w:id="`)
			docxWriteInt(b, int64(pr.ID))
			b.WriteString(`"/>`)
			continue
		}
		b.WriteString(`<w:permStart w:id="`)
		docxWriteInt(b, int64(pr.ID))
		b.WriteByte('"')
		if pr.EditorGroup != "" {
			b.WriteString(` w:edGrp="`)
			writeXMLEscaped(b, pr.EditorGroup)
			b.WriteByte('"')
		}
		if pr.Editor != "" {
			b.WriteString(` w:ed="`)
			writeXMLEscaped(b, pr.Editor)
			b.WriteByte('"')
		}
		if pr.ColFirst > 0 {
			b.WriteString(` w:colFirst="`)
			docxWriteInt(b, int64(pr.ColFirst))
			b.WriteByte('"')
		}
		if pr.ColLast > 0 {
			b.WriteString(` w:colLast="`)
			docxWriteInt(b, int64(pr.ColLast))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
}

// docxWriteSignatureLineRun 序列化数字签名行<o:signatureline>内嵌VML Run
// 入参: b 目标缓冲区, sl 签名行元数据指针
func docxWriteSignatureLineRun(b *bytes.Buffer, sl *WordSignatureLine) {
	if sl == nil {
		return
	}
	b.WriteString(`<w:r><w:pict><v:shape style="width:192pt;height:96pt"><o:signatureline v:ext="edit"`)
	if sl.ID != "" {
		b.WriteString(` id="`)
		writeXMLEscaped(b, sl.ID)
		b.WriteByte('"')
	}
	if sl.ProviderID != "" {
		b.WriteString(` provid="`)
		writeXMLEscaped(b, sl.ProviderID)
		b.WriteByte('"')
	}
	if sl.SuggestedSigner != "" {
		b.WriteString(` o:suggestedsigner="`)
		writeXMLEscaped(b, sl.SuggestedSigner)
		b.WriteByte('"')
	}
	if sl.SuggestedSigner2 != "" {
		b.WriteString(` o:suggestedsigner2="`)
		writeXMLEscaped(b, sl.SuggestedSigner2)
		b.WriteByte('"')
	}
	if sl.SuggestedSignerEmail != "" {
		b.WriteString(` o:suggestedsigneremail="`)
		writeXMLEscaped(b, sl.SuggestedSignerEmail)
		b.WriteByte('"')
	}
	if sl.SigningInstructions != "" {
		b.WriteString(` signinginstructions="`)
		writeXMLEscaped(b, sl.SigningInstructions)
		b.WriteByte('"')
	}
	if sl.ShowSignDate {
		b.WriteString(` showsigndate="t"`)
	}
	if sl.AllowComments {
		b.WriteString(` allowcomments="t"`)
	}
	b.WriteString(`/></v:shape></w:pict></w:r>`)
}

// docxRelTargetPath 计算目标OPC部件相对于源OPC部件目录的相对关系路径
// 入参: sourcePart 源部件路径, targetPart 目标部件路径
// 返回: string OPC相对路径
func docxRelTargetPath(sourcePart, targetPart string) string {
	srcDir := path.Dir(cleanOPCPartPath(sourcePart))
	dst := cleanOPCPartPath(targetPart)
	if srcDir == "." || srcDir == "" {
		return dst
	}
	srcSegs := strings.Split(srcDir, "/")
	dstSegs := strings.Split(dst, "/")
	common := 0
	for common < len(srcSegs) && common < len(dstSegs) && strings.EqualFold(srcSegs[common], dstSegs[common]) {
		common++
	}
	var out []string
	for i := common; i < len(srcSegs); i++ {
		out = append(out, "..")
	}
	out = append(out, dstSegs[common:]...)
	return strings.Join(out, "/")
}

// docxPinyinInitial 返回单个字符用于中文索引与引文分组的拼音首字母（折叠拉丁变音字母为大写、数字与标点符号归"#"）
// 入参: r Unicode码点
// 返回: string 大写分组首字母
func docxPinyinInitial(r rune) string {
	if unicode.Is(unicode.Latin, r) && unicode.IsLetter(r) {
		folded := docxFoldLatinBase(r)
		if folded >= 'a' && folded <= 'z' {
			return string(folded - ('a' - 'A'))
		}
		return string(unicode.ToUpper(folded))
	}
	if py, ok := docxPinyinTable[r]; ok && len(py) > 0 {
		return strings.ToUpper(py[:1])
	}
	if unicode.IsDigit(r) || unicode.IsPunct(r) || unicode.IsSymbol(r) {
		return "#"
	}
	return string(unicode.ToUpper(r))
}

// docxPinyinSortKey 生成支持中英文混排的汉语拼音排序键
// 入参: s 待排序词条文本
// 返回: string 归一化排序键
func docxPinyinSortKey(s string) string {
	var sb strings.Builder
	sb.Grow(len(s) * 2)
	for _, r := range s {
		if unicode.IsSpace(r) {
			continue
		}
		if py, ok := docxPinyinTable[r]; ok {
			sb.WriteString(py)
			sb.WriteByte(' ')
		} else if r >= 'A' && r <= 'Z' {
			sb.WriteRune(unicode.ToLower(r))
		} else {
			sb.WriteRune(r)
		}
	}
	sb.WriteByte(0)
	sb.WriteString(s)
	return sb.String()
}

// docxTOACategoryName 返回引文表TOA标准分类号（1..16）对应的默认类别名称
// 入参: cat 分类号（1..16）
// 返回: string 类别显示名称
func docxTOACategoryName(cat int) string {
	if cat >= 1 && cat < len(docxTOACategoryNames) {
		return docxTOACategoryNames[cat]
	}
	return "Category " + strconv.Itoa(cat)
}

// docxLCSPairs 计算两个字符串切片的最长公共子序列配对索引表
// 入参: a 源序列, b 目标序列
// 返回: [][2]int 匹配项(ai,bi)递增索引对切片
func docxLCSPairs(a, b []string) [][2]int {
	m, n := len(a), len(b)
	if m == 0 || n == 0 {
		return nil
	}
	if int64(m)*int64(n) > 250000 {
		var greedy [][2]int
		bi := 0
		for ai := 0; ai < m && bi < n; ai++ {
			for k := bi; k < n && k < bi+32; k++ {
				if a[ai] == b[k] {
					greedy = append(greedy, [2]int{ai, k})
					bi = k + 1
					break
				}
			}
		}
		return greedy
	}
	dp := make([]int, (m+1)*(n+1))
	stride := n + 1
	for i := m - 1; i >= 0; i-- {
		row := i * stride
		nextRow := (i + 1) * stride
		for j := n - 1; j >= 0; j-- {
			if a[i] == b[j] {
				dp[row+j] = dp[nextRow+j+1] + 1
			} else if dp[nextRow+j] >= dp[row+j+1] {
				dp[row+j] = dp[nextRow+j]
			} else {
				dp[row+j] = dp[row+j+1]
			}
		}
	}
	var pairs [][2]int
	i, j := 0, 0
	for i < m && j < n {
		if a[i] == b[j] {
			pairs = append(pairs, [2]int{i, j})
			i++
			j++
		} else if dp[(i+1)*stride+j] >= dp[i*stride+j+1] {
			i++
		} else {
			j++
		}
	}
	return pairs
}

// docxTokenizeCompareRuns 将Run切片拆解为词/字级原子比较单元并保留原始Run格式与全部不可变特殊对象
// 入参: runs 原始Run切片
// 返回: []string 比较键切片, []WordRun 对应原子Run切片
func docxTokenizeCompareRuns(runs []WordRun) ([]string, []WordRun) {
	var keys []string
	var units []WordRun
	for _, r := range runs {
		isSpecial := r.Tab || r.PosTab != nil || r.Break || r.PageBreak || r.ColumnBreak ||
			r.Image != nil || r.Shape != nil || r.Math != nil || r.Chart != nil ||
			r.SmartArt != nil || r.VML != nil || r.SDT != nil || r.Ruby != nil ||
			r.FormField != nil || r.Control != nil || r.SignatureLine != nil ||
			r.FootnoteID > 0 || r.EndnoteID > 0 || r.IsFootnoteRef || r.IsEndnoteRef ||
			r.FieldInstr != "" || r.DeletedFieldInstr || r.tocFieldRole != "" || len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0
		if isSpecial {
			var kb strings.Builder
			kb.WriteString("\x00OBJ:")
			if r.Tab {
				kb.WriteString("TAB;")
			}
			if r.PosTab != nil {
				kb.WriteString("PTAB:")
				kb.WriteString(r.PosTab.Align)
				kb.WriteByte(':')
				kb.WriteString(r.PosTab.RelativeTo)
				kb.WriteByte(':')
				kb.WriteString(r.PosTab.Leader)
				kb.WriteByte(';')
			}
			if r.Break {
				kb.WriteString("BR:")
				kb.WriteString(r.BreakClear)
				kb.WriteByte(';')
			}
			if r.PageBreak {
				kb.WriteString("PB;")
			}
			if r.ColumnBreak {
				kb.WriteString("CB;")
			}
			if r.Image != nil {
				sum := sha256.Sum256(r.Image.Data)
				kb.WriteString("IMG:")
				kb.WriteString(hex.EncodeToString(sum[:8]))
				if len(r.Image.SVGData) > 0 {
					ssum := sha256.Sum256(r.Image.SVGData)
					kb.WriteByte(':')
					kb.WriteString(hex.EncodeToString(ssum[:8]))
				}
				kb.WriteByte(';')
			}
			if r.Shape != nil {
				kb.WriteString("SHP:")
				kb.WriteString(docxShapeCompareSig(r.Shape))
				kb.WriteByte(';')
			}
			if r.Math != nil {
				kb.WriteString("MTH:")
				kb.WriteString(r.Math.PlainText())
				if len(r.Math.RawXML) > 0 {
					msum := sha256.Sum256(r.Math.RawXML)
					kb.WriteByte(':')
					kb.WriteString(hex.EncodeToString(msum[:8]))
				}
				kb.WriteByte(';')
			}
			if r.Chart != nil {
				kb.WriteString("CHT:")
				kb.WriteString(r.Chart.PartPath)
				if r.Chart.Chart != nil {
					kb.WriteByte(':')
					kb.WriteString(string(r.Chart.Chart.Type))
					kb.WriteByte(':')
					kb.WriteString(r.Chart.Chart.Title)
					kb.WriteByte(':')
					kb.WriteString(strconv.Itoa(len(r.Chart.Chart.Series)))
					if len(r.Chart.Chart.RawXML) > 0 {
						csum := sha256.Sum256(r.Chart.Chart.RawXML)
						kb.WriteByte(':')
						kb.WriteString(hex.EncodeToString(csum[:8]))
					}
				}
				kb.WriteByte(';')
			}
			if r.SmartArt != nil {
				kb.WriteString("SMT:")
				kb.WriteString(r.SmartArt.Alt)
				kb.WriteByte(':')
				kb.WriteString(r.SmartArt.dataRID)
				if r.SmartArt.Parts != nil && len(r.SmartArt.Parts.DataXML) > 0 {
					ssum := sha256.Sum256(r.SmartArt.Parts.DataXML)
					kb.WriteByte(':')
					kb.WriteString(hex.EncodeToString(ssum[:8]))
				}
				kb.WriteByte(';')
			}
			if r.VML != nil {
				vsum := sha256.Sum256(r.VML.RawXML)
				kb.WriteString("VML:")
				kb.WriteString(r.VML.OLEProgID)
				kb.WriteByte(':')
				kb.WriteString(hex.EncodeToString(vsum[:8]))
				kb.WriteByte(';')
			}
			if r.SDT != nil {
				kb.WriteString("SDT:")
				kb.WriteString(r.SDT.Tag)
				kb.WriteByte(':')
				kb.WriteString(r.SDT.Type)
				kb.WriteByte(':')
				kb.WriteString(docxSDTPlainText(r.SDT))
				kb.WriteByte(';')
			}
			if r.Ruby != nil {
				kb.WriteString("RBY:")
				for _, br := range r.Ruby.Base {
					kb.WriteString(br.Text)
				}
				kb.WriteByte(':')
				for _, tr := range r.Ruby.RubyText {
					kb.WriteString(tr.Text)
				}
				kb.WriteByte(';')
			}
			if r.FormField != nil {
				kb.WriteString("FF:")
				kb.WriteString(r.FormField.Type)
				kb.WriteByte(':')
				kb.WriteString(r.FormField.Name)
				kb.WriteByte(':')
				kb.WriteString(r.FormField.TextValue)
				kb.WriteByte(':')
				kb.WriteString(strconv.FormatBool(r.FormField.Checked))
				kb.WriteByte(';')
			}
			if r.Control != nil {
				kb.WriteString("CTL:")
				kb.WriteString(r.Control.Name)
				kb.WriteByte(':')
				kb.WriteString(r.Control.ShapeID)
				kb.WriteByte(':')
				kb.WriteString(r.Control.PartPath)
				if len(r.Control.Data) > 0 {
					csum := sha256.Sum256(r.Control.Data)
					kb.WriteByte(':')
					kb.WriteString(hex.EncodeToString(csum[:8]))
				}
				kb.WriteByte(';')
			}
			if r.SignatureLine != nil {
				kb.WriteString("SIG:")
				kb.WriteString(r.SignatureLine.ID)
				kb.WriteByte(':')
				kb.WriteString(r.SignatureLine.SuggestedSigner)
				kb.WriteByte(';')
			}
			if r.FootnoteID > 0 {
				kb.WriteString("FN:")
				kb.WriteString(strconv.Itoa(r.FootnoteID))
				kb.WriteByte(':')
				kb.WriteString(r.NoteCustomMark)
				kb.WriteByte(';')
			}
			if r.EndnoteID > 0 {
				kb.WriteString("EN:")
				kb.WriteString(strconv.Itoa(r.EndnoteID))
				kb.WriteByte(':')
				kb.WriteString(r.NoteCustomMark)
				kb.WriteByte(';')
			}
			if r.IsFootnoteRef {
				kb.WriteString("FNREF;")
			}
			if r.IsEndnoteRef {
				kb.WriteString("ENREF;")
			}
			if r.FieldInstr != "" {
				kb.WriteString("FLD:")
				kb.WriteString(r.FieldInstr)
				if r.FieldFormat != "" {
					kb.WriteByte(':')
					kb.WriteString(r.FieldFormat)
				}
				kb.WriteByte(';')
			}
			if r.LinkURI != "" {
				kb.WriteString("LNK:")
				kb.WriteString(r.LinkURI)
				kb.WriteByte(';')
			}
			if r.tocFieldRole != "" {
				kb.WriteString("TOC:")
				kb.WriteString(r.tocFieldRole)
				kb.WriteByte(';')
			}
			if r.Text != "" {
				kb.WriteString("TXT:")
				kb.WriteString(r.Text)
			}
			keys = append(keys, kb.String())
			units = append(units, docxCloneRun(r))
			continue
		}
		if r.Text == "" {
			if r.FieldInstr != "" || r.LinkURI != "" || len(r.BookmarkNames) > 0 || len(r.CommentIDs) > 0 || len(r.MoveRanges) > 0 || len(r.EditableRanges) > 0 {
				key := "\x00META:" + r.FieldInstr + "|" + r.LinkURI + "|" + strings.Join(r.BookmarkNames, ",")
				keys = append(keys, key)
				units = append(units, docxCloneRun(r))
			}
			continue
		}
		rs := []rune(r.Text)
		i := 0
		for i < len(rs) {
			start := i
			c := rs[i]
			if unicode.IsSpace(c) {
				for i < len(rs) && unicode.IsSpace(rs[i]) {
					i++
				}
			} else if c < 128 && (unicode.IsLetter(c) || unicode.IsDigit(c) || c == '_') {
				for i < len(rs) && rs[i] < 128 && (unicode.IsLetter(rs[i]) || unicode.IsDigit(rs[i]) || rs[i] == '_') {
					i++
				}
			} else {
				i++
			}
			tok := string(rs[start:i])
			u := docxCloneRun(r)
			u.Text = tok
			key := tok
			if r.LinkURI != "" {
				key = "\x00LNK:" + r.LinkURI + ":" + tok
			}
			keys = append(keys, key)
			units = append(units, u)
		}
	}
	return keys, units
}

// docxMergeConsecutiveDiffRuns 将相邻且修订、格式与锚点属性完全一致的文本Run紧凑合并
// 入参: runs 原子Diff后Run切片
// 返回: []WordRun 合并后Run切片
func docxMergeConsecutiveDiffRuns(runs []WordRun) []WordRun {
	if len(runs) <= 1 {
		return runs
	}
	out := make([]WordRun, 0, len(runs))
	for _, r := range runs {
		if len(out) > 0 && out[len(out)-1].Text != "" && r.Text != "" && docxRunsCanMerge(out[len(out)-1], r) {
			out[len(out)-1].Text += r.Text
			continue
		}
		out = append(out, r)
	}
	return out
}

// docxMathCompareSig 生成公式对象的比对摘要键（含文本与原始OMML哈希）
// 入参: m 公式对象指针
// 返回: string 公式比对摘要键
func docxMathCompareSig(m *MathFormula) string {
	if m == nil {
		return ""
	}
	var sb strings.Builder
	sb.WriteString(m.PlainText())
	if len(m.RawXML) > 0 {
		sum := sha256.Sum256(m.RawXML)
		sb.WriteByte(':')
		sb.WriteString(hex.EncodeToString(sum[:8]))
	}
	return sb.String()
}

// docxShapeCompareSig 递归生成形状及其段落、块与子形状的比对摘要键
// 入参: sh 形状指针
// 返回: string 形状比对摘要键
func docxShapeCompareSig(sh *WordShape) string {
	if sh == nil {
		return ""
	}
	var sb strings.Builder
	sb.WriteString(sh.PresetGeometry)
	sb.WriteByte(':')
	sb.WriteString(docxBlocksCompareSig(sh.Blocks))
	for _, ch := range sh.Children {
		sb.WriteByte('[')
		sb.WriteString(docxShapeCompareSig(ch))
		sb.WriteByte(']')
	}
	return sb.String()
}

// docxParagraphCompareSig 生成包含文本、图片、公式、图表、域、超链接与脚注的段落完整比对摘要键
// 入参: p 段落指针
// 返回: string 段落完整比对摘要键
func docxParagraphCompareSig(p *WordParagraph) string {
	if p == nil {
		return ""
	}
	var sb strings.Builder
	if p.MathPara != nil {
		sb.WriteString("MP:")
		sb.WriteString(docxMathCompareSig(p.MathPara))
		sb.WriteByte('|')
	}
	keys, _ := docxTokenizeCompareRuns(p.Runs)
	for i, k := range keys {
		if i > 0 {
			sb.WriteByte('\x1f')
		}
		sb.WriteString(k)
	}
	return sb.String()
}

// docxBlocksCompareSig 生成块切片的完整结构化比对摘要键
// 入参: blks 块切片
// 返回: string 块切片摘要键
func docxBlocksCompareSig(blks []WordBlock) string {
	var sb strings.Builder
	for i, b := range blks {
		if i > 0 {
			sb.WriteByte('\x1e')
		}
		sb.WriteString(docxBlockCompareSig(b))
	}
	return sb.String()
}

// docxBlockCompareSig 生成用于块级结构化Diff的完整摘要签名键（覆盖非文本对象、公式、域与超链接）
// 入参: blk 文档块
// 返回: string 块摘要签名
func docxBlockCompareSig(blk WordBlock) string {
	bk := docxNormalizeBlockKind(blk)
	switch bk {
	case "paragraph":
		if blk.Paragraph != nil {
			return "P:" + docxParagraphCompareSig(blk.Paragraph)
		}
	case "table":
		if blk.Table != nil {
			var sb strings.Builder
			sb.WriteString("T:")
			for _, row := range blk.Table.Rows {
				for _, c := range row.Cells {
					sb.WriteString(docxBlocksCompareSig(c.Blocks))
					sb.WriteByte('\t')
				}
				sb.WriteByte('\n')
			}
			return sb.String()
		}
	case "sdt":
		if blk.SDT != nil {
			var sb strings.Builder
			sb.WriteString("S:")
			sb.WriteString(blk.SDT.Tag)
			sb.WriteByte(':')
			sb.WriteString(blk.SDT.Type)
			sb.WriteByte(':')
			sb.WriteString(strconv.FormatBool(blk.SDT.Checked))
			sb.WriteByte(':')
			sb.WriteString(blk.SDT.FullDate)
			sb.WriteByte('|')
			sb.WriteString(docxBlocksCompareSig(blk.SDT.Blocks))
			if len(blk.SDT.Runs) > 0 {
				sb.WriteByte('|')
				sb.WriteString(docxParagraphCompareSig(&WordParagraph{Runs: blk.SDT.Runs}))
			}
			return sb.String()
		}
	case "altChunk":
		if blk.AltChunk != nil {
			sum := sha256.Sum256(blk.AltChunk.Data)
			return "A:" + blk.AltChunk.ContentType + ":" + hex.EncodeToString(sum[:8])
		}
	}
	return bk
}

// docxMarkBlockRevision 为整个块内所有文本Run与段落/表格行标记统一修订（del或ins）
// 入参: blk 块指针, revType 修订类型（del或ins）, author 修订作者, date 修订日期, nextID 自增修订ID指针
func docxMarkBlockRevision(blk *WordBlock, revType, author, date string, nextID *int) {
	if blk == nil {
		return
	}
	id := *nextID
	*nextID++
	mkRev := func() *WordRevision {
		return &WordRevision{Type: revType, ID: id, Author: author, Date: date}
	}
	if blk.Paragraph != nil {
		p := blk.Paragraph
		var markRuns func(runs []WordRun)
		markRuns = func(runs []WordRun) {
			for i := range runs {
				runs[i].Revision = mkRev()
				if runs[i].SDT != nil {
					for bi := range runs[i].SDT.Blocks {
						docxMarkBlockRevision(&runs[i].SDT.Blocks[bi], revType, author, date, nextID)
					}
					markRuns(runs[i].SDT.Runs)
				}
			}
		}
		markRuns(p.Runs)
		if p.MarkRun == nil {
			p.MarkRun = &WordRun{}
		}
		p.MarkRun.Revision = mkRev()
	}
	if blk.Table != nil {
		for ri := range blk.Table.Rows {
			blk.Table.Rows[ri].Revision = mkRev()
			for ci := range blk.Table.Rows[ri].Cells {
				for bi := range blk.Table.Rows[ri].Cells[ci].Blocks {
					docxMarkBlockRevision(&blk.Table.Rows[ri].Cells[ci].Blocks[bi], revType, author, date, nextID)
				}
			}
		}
	}
	if blk.SDT != nil {
		for bi := range blk.SDT.Blocks {
			docxMarkBlockRevision(&blk.SDT.Blocks[bi], revType, author, date, nextID)
		}
		for ri := range blk.SDT.Runs {
			blk.SDT.Runs[ri].Revision = mkRev()
		}
	}
}

// docxCloneDocShell 克隆文档样式、主题、列表、属性与全局设置外壳（不含正文节内容）
// 入参: d 源文档指针
// 返回: *WordDocument 克隆后的外壳文档指针
func docxCloneDocShell(d *WordDocument) *WordDocument {
	if d == nil {
		return NewWordDocument()
	}
	cp := docxCloneDocument(d)
	cp.Sections = nil
	cp.Footnotes = nil
	cp.Endnotes = nil
	cp.Comments = nil
	cp.Bookmarks = nil
	cp.SDTs = nil
	cp.srcPkg = nil
	cp.srcMainPart = ""
	cp.hasOrigSnapshot = false
	cp.origNumberingXML = nil
	return cp
}

// docxAttachUsedAuxToDoc 根据目标文档中各节实际引用的脚注、尾注、批注（含子回复链）与书签从源文档提取对应辅助条目并重建SDTs
// 入参: src 源文档指针, dst 目标子文档指针
func docxAttachUsedAuxToDoc(src, dst *WordDocument) {
	if src == nil || dst == nil {
		return
	}
	usedFN := make(map[int]bool)
	usedEN := make(map[int]bool)
	usedCM := make(map[int]bool)
	usedBM := make(map[string]bool)
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	var walkBlocks func(blks []WordBlock)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for _, r := range runs {
			if r.FootnoteID > 0 {
				usedFN[r.FootnoteID] = true
			}
			if r.EndnoteID > 0 {
				usedEN[r.EndnoteID] = true
			}
			for _, cid := range r.CommentIDs {
				usedCM[cid] = true
			}
			for _, bm := range r.BookmarkNames {
				if bm != "" {
					usedBM[bm] = true
				}
			}
			if r.SDT != nil {
				walkRuns(r.SDT.Runs)
				walkBlocks(r.SDT.Blocks)
			}
			if r.Shape != nil {
				walkShape(r.Shape)
			}
			if r.VML != nil {
				for _, vblks := range r.VML.textBoxes {
					walkBlocks(vblks)
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for _, b := range blks {
			if b.Paragraph != nil {
				for _, cid := range b.Paragraph.CommentIDs {
					usedCM[cid] = true
				}
				for _, bm := range b.Paragraph.Bookmarks {
					if bm != "" {
						usedBM[bm] = true
					}
				}
				walkRuns(b.Paragraph.Runs)
			}
			if b.Table != nil {
				for _, row := range b.Table.Rows {
					for _, cell := range row.Cells {
						walkBlocks(cell.Blocks)
					}
				}
			}
			if b.SDT != nil {
				walkBlocks(b.SDT.Blocks)
				walkRuns(b.SDT.Runs)
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range dst.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	hasFN := make(map[int]bool)
	hasEN := make(map[int]bool)
	hasCM := make(map[int]bool)
	activeParaIDs := make(map[string]bool)
	for added := true; added; {
		added = false
		for _, fn := range src.Footnotes {
			if usedFN[fn.ID] && !hasFN[fn.ID] {
				hasFN[fn.ID] = true
				cp := WordNote{ID: fn.ID, Type: fn.Type, Blocks: docxCloneBlocks(fn.Blocks)}
				dst.Footnotes = append(dst.Footnotes, cp)
				walkBlocks(cp.Blocks)
				added = true
			}
		}
		for _, en := range src.Endnotes {
			if usedEN[en.ID] && !hasEN[en.ID] {
				hasEN[en.ID] = true
				cp := WordNote{ID: en.ID, Type: en.Type, Blocks: docxCloneBlocks(en.Blocks)}
				dst.Endnotes = append(dst.Endnotes, cp)
				walkBlocks(cp.Blocks)
				added = true
			}
		}
		for _, cm := range src.Comments {
			if hasCM[cm.ID] {
				continue
			}
			pp := strings.ToUpper(strings.TrimSpace(cm.ParentParaID))
			if usedCM[cm.ID] || (pp != "" && activeParaIDs[pp]) {
				hasCM[cm.ID] = true
				c := cm
				c.Blocks = docxCloneBlocks(cm.Blocks)
				dst.Comments = append(dst.Comments, c)
				if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
					activeParaIDs[pid] = true
				}
				walkBlocks(c.Blocks)
				added = true
			}
		}
	}
	for _, bm := range src.Bookmarks {
		if usedBM[bm.Name] {
			dst.Bookmarks = append(dst.Bookmarks, bm)
		}
	}
	dst.SDTs = docxCollectAllSDTs(dst)
}

// docxEqualListDef 判断两个编号列表定义的结构与级别配置是否等价
// 入参: a 列表定义A, b 列表定义B
// 返回: bool 是否等价
func docxEqualListDef(a, b WordListDef) bool {
	if a.MultiLevel != b.MultiLevel || a.NumStyleLink != b.NumStyleLink || a.StyleLink != b.StyleLink || len(a.Levels) != len(b.Levels) || len(a.Overrides) != len(b.Overrides) {
		return false
	}
	for i := range a.Levels {
		la, lb := a.Levels[i], b.Levels[i]
		if la.Level != lb.Level || la.Start != lb.Start || la.Format != lb.Format || la.Text != lb.Text || la.Suffix != lb.Suffix || la.IndentLeft != lb.IndentLeft || la.FirstLine != lb.FirstLine || la.FontFamily != lb.FontFamily || la.IsLegal != lb.IsLegal || la.Align != lb.Align || la.ParagraphStyleID != lb.ParagraphStyleID {
			return false
		}
	}
	for i := range a.Overrides {
		oa, ob := a.Overrides[i], b.Overrides[i]
		if oa.Level != ob.Level || (oa.StartOverride == nil) != (ob.StartOverride == nil) {
			return false
		}
		if oa.StartOverride != nil && *oa.StartOverride != *ob.StartOverride {
			return false
		}
	}
	return true
}

// docxRewriteDocCompareIDs 递归改写文档内全部段落与Run引用的列表、脚注、尾注与批注ID以防Compare碰撞
// 入参: doc 目标文档指针, listRemap 列表ID重映射表, fnRemap 脚注ID重映射表, enRemap 尾注ID重映射表, cmRemap 批注ID重映射表
func docxRewriteDocCompareIDs(doc *WordDocument, listRemap, fnRemap, enRemap, cmRemap map[int]int) {
	if doc == nil || (len(listRemap) == 0 && len(fnRemap) == 0 && len(enRemap) == 0 && len(cmRemap) == 0) {
		return
	}
	remapInts := func(ids []int, m map[int]int) []int {
		if len(ids) == 0 || len(m) == 0 {
			return ids
		}
		out := make([]int, 0, len(ids))
		for _, id := range ids {
			if nid, ok := m[id]; ok {
				id = nid
			}
			out = docxAppendUniqueInt(out, id)
		}
		return out
	}
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	var walkBlocks func(blks []WordBlock)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			if nid, ok := fnRemap[r.FootnoteID]; ok {
				r.FootnoteID = nid
			}
			if nid, ok := enRemap[r.EndnoteID]; ok {
				r.EndnoteID = nid
			}
			if len(r.CommentIDs) > 0 && len(cmRemap) > 0 {
				r.CommentIDs = remapInts(r.CommentIDs, cmRemap)
			}
			if r.SDT != nil {
				walkRuns(r.SDT.Runs)
				walkBlocks(r.SDT.Blocks)
			}
			if r.Shape != nil {
				walkShape(r.Shape)
			}
			if r.VML != nil {
				for k, vblks := range r.VML.textBoxes {
					walkBlocks(vblks)
					r.VML.textBoxes[k] = vblks
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].Paragraph != nil {
				p := blks[i].Paragraph
				if nid, ok := listRemap[p.ListID]; ok {
					p.ListID = nid
				}
				if len(p.CommentIDs) > 0 && len(cmRemap) > 0 {
					p.CommentIDs = remapInts(p.CommentIDs, cmRemap)
				}
				walkRuns(p.Runs)
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					for ci := range blks[i].Table.Rows[ri].Cells {
						walkBlocks(blks[i].Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if blks[i].SDT != nil {
				walkBlocks(blks[i].SDT.Blocks)
				walkRuns(blks[i].SDT.Runs)
			}
		}
	}
	if len(listRemap) > 0 {
		for i := range doc.Styles {
			if doc.Styles[i].Paragraph != nil {
				if nid, ok := listRemap[doc.Styles[i].Paragraph.ListID]; ok {
					doc.Styles[i].Paragraph.ListID = nid
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range doc.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	for i := range doc.Footnotes {
		walkBlocks(doc.Footnotes[i].Blocks)
	}
	for i := range doc.Endnotes {
		walkBlocks(doc.Endnotes[i].Blocks)
	}
	for i := range doc.Comments {
		walkBlocks(doc.Comments[i].Blocks)
	}
}

// docxPrepareCompareOther 合并目标对比文档缺失的样式与编号列表并对碰撞的列表、脚注、尾注与批注ID及ParaID执行无冲突重编号
// 入参: out 基准比对输出文档指针, otherWork 目标文档独立工作副本指针
func docxPrepareCompareOther(out, otherWork *WordDocument) {
	if out == nil || otherWork == nil {
		return
	}
	listByID := make(map[int]WordListDef, len(out.Lists))
	maxListID := 0
	for _, ld := range out.Lists {
		listByID[ld.ID] = ld
		if ld.ID > maxListID {
			maxListID = ld.ID
		}
	}
	for _, ld := range otherWork.Lists {
		if ld.ID > maxListID {
			maxListID = ld.ID
		}
	}
	listRemap := make(map[int]int)
	for i := range otherWork.Lists {
		ld := otherWork.Lists[i]
		if existing, hit := listByID[ld.ID]; hit {
			if docxEqualListDef(existing, ld) {
				continue
			}
			maxListID++
			newID := maxListID
			listRemap[ld.ID] = newID
			ld.ID = newID
			otherWork.Lists[i].ID = newID
			out.Lists = append(out.Lists, docxCloneListDef(ld))
			listByID[newID] = ld
		} else {
			out.Lists = append(out.Lists, docxCloneListDef(ld))
			listByID[ld.ID] = ld
		}
	}
	fnByID := make(map[int]WordNote, len(out.Footnotes))
	maxFNID := 0
	for _, n := range out.Footnotes {
		fnByID[n.ID] = n
		if n.ID > maxFNID {
			maxFNID = n.ID
		}
	}
	for _, n := range otherWork.Footnotes {
		if n.ID > maxFNID {
			maxFNID = n.ID
		}
	}
	fnRemap := make(map[int]int)
	for i := range otherWork.Footnotes {
		n := &otherWork.Footnotes[i]
		if existing, hit := fnByID[n.ID]; hit {
			if len(existing.Blocks) == len(n.Blocks) && docxBlocksPlainText(existing.Blocks) == docxBlocksPlainText(n.Blocks) {
				continue
			}
			maxFNID++
			fnRemap[n.ID] = maxFNID
			n.ID = maxFNID
		}
	}
	enByID := make(map[int]WordNote, len(out.Endnotes))
	maxENID := 0
	for _, n := range out.Endnotes {
		enByID[n.ID] = n
		if n.ID > maxENID {
			maxENID = n.ID
		}
	}
	for _, n := range otherWork.Endnotes {
		if n.ID > maxENID {
			maxENID = n.ID
		}
	}
	enRemap := make(map[int]int)
	for i := range otherWork.Endnotes {
		n := &otherWork.Endnotes[i]
		if existing, hit := enByID[n.ID]; hit {
			if len(existing.Blocks) == len(n.Blocks) && docxBlocksPlainText(existing.Blocks) == docxBlocksPlainText(n.Blocks) {
				continue
			}
			maxENID++
			enRemap[n.ID] = maxENID
			n.ID = maxENID
		}
	}
	cmByID := make(map[int]WordComment, len(out.Comments))
	outParaIDs := make(map[string]bool, len(out.Comments))
	allUsedParaIDs := make(map[string]bool, len(out.Comments)+len(otherWork.Comments))
	maxCMID := 0
	for _, c := range out.Comments {
		cmByID[c.ID] = c
		if c.ID > maxCMID {
			maxCMID = c.ID
		}
		if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
			outParaIDs[pid] = true
			allUsedParaIDs[pid] = true
		}
	}
	for _, c := range otherWork.Comments {
		if c.ID > maxCMID {
			maxCMID = c.ID
		}
		if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
			allUsedParaIDs[pid] = true
		}
	}
	cmRemap := make(map[int]int)
	paraIDRemap := make(map[string]string)
	paraSeq := uint32(1)
	allocParaID := func() string {
		for {
			cand := "3" + docxFormatHexUpper(uint64((uint32(maxCMID)+paraSeq)&0x0FFFFFFF), 7)
			paraSeq++
			if cand != "00000000" && cand != "7FFFFFFF" && !allUsedParaIDs[cand] {
				allUsedParaIDs[cand] = true
				outParaIDs[cand] = true
				return cand
			}
		}
	}
	for i := range otherWork.Comments {
		c := &otherWork.Comments[i]
		oldPID := strings.ToUpper(strings.TrimSpace(c.ParaID))
		if existing, hit := cmByID[c.ID]; hit {
			if existing.Author == c.Author && docxBlocksPlainText(existing.Blocks) == docxBlocksPlainText(c.Blocks) {
				existPID := strings.ToUpper(strings.TrimSpace(existing.ParaID))
				if oldPID != "" && existPID != "" && oldPID != existPID {
					paraIDRemap[oldPID] = existPID
				}
				continue
			}
			maxCMID++
			cmRemap[c.ID] = maxCMID
			c.ID = maxCMID
		}
		if oldPID != "" {
			if outParaIDs[oldPID] {
				cand := allocParaID()
				paraIDRemap[oldPID] = cand
				c.ParaID = cand
			} else {
				outParaIDs[oldPID] = true
			}
		}
	}
	if len(paraIDRemap) > 0 {
		for i := range otherWork.Comments {
			pp := strings.ToUpper(strings.TrimSpace(otherWork.Comments[i].ParentParaID))
			if np, ok := paraIDRemap[pp]; ok {
				otherWork.Comments[i].ParentParaID = np
			}
		}
	}
	docxRewriteDocCompareIDs(otherWork, listRemap, fnRemap, enRemap, cmRemap)
	existingStyle := make(map[string]bool, len(out.Styles))
	for _, st := range out.Styles {
		if low := strings.ToLower(strings.TrimSpace(st.ID)); low != "" {
			existingStyle[low] = true
		}
	}
	for _, st := range otherWork.Styles {
		low := strings.ToLower(strings.TrimSpace(st.ID))
		if low != "" && !existingStyle[low] {
			existingStyle[low] = true
			out.Styles = append(out.Styles, st)
			if out.modifiedStyles == nil {
				out.modifiedStyles = make(map[string]bool)
			}
			out.modifiedStyles[st.ID] = true
		}
	}
}

// docxMarkHeaderFooterRevision 为页眉或页脚内全部块标记统一修订类型
// 入参: hf 页眉或页脚指针, revType 修订类型（del或ins）, author 修订作者, date 修订日期, nextID 自增修订ID指针
func docxMarkHeaderFooterRevision(hf *WordHeaderFooter, revType, author, date string, nextID *int) {
	if hf == nil {
		return
	}
	for bi := range hf.Blocks {
		docxMarkBlockRevision(&hf.Blocks[bi], revType, author, date, nextID)
	}
}

// docxMergeReferencedAuxForCompare 将Compare结果文档引用的目标文档脚注、尾注、批注与书签补齐至输出文档防悬空引用
// 入参: out 比对结果文档指针, otherWork 已完成防碰撞重编号的目标文档副本指针
func docxMergeReferencedAuxForCompare(out, otherWork *WordDocument) {
	if out == nil || otherWork == nil {
		return
	}
	usedFN := make(map[int]bool)
	usedEN := make(map[int]bool)
	usedCM := make(map[int]bool)
	usedBM := make(map[string]bool)
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	var walkBlocks func(blks []WordBlock)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for _, r := range runs {
			if r.FootnoteID > 0 {
				usedFN[r.FootnoteID] = true
			}
			if r.EndnoteID > 0 {
				usedEN[r.EndnoteID] = true
			}
			for _, cid := range r.CommentIDs {
				usedCM[cid] = true
			}
			for _, bm := range r.BookmarkNames {
				if bm != "" {
					usedBM[bm] = true
				}
			}
			if r.SDT != nil {
				walkRuns(r.SDT.Runs)
				walkBlocks(r.SDT.Blocks)
			}
			if r.Shape != nil {
				walkShape(r.Shape)
			}
			if r.VML != nil {
				for _, vblks := range r.VML.textBoxes {
					walkBlocks(vblks)
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for _, b := range blks {
			if b.Paragraph != nil {
				for _, bm := range b.Paragraph.Bookmarks {
					if bm != "" {
						usedBM[bm] = true
					}
				}
				for _, cid := range b.Paragraph.CommentIDs {
					usedCM[cid] = true
				}
				walkRuns(b.Paragraph.Runs)
			}
			if b.Table != nil {
				for _, row := range b.Table.Rows {
					for _, cell := range row.Cells {
						walkBlocks(cell.Blocks)
					}
				}
			}
			if b.SDT != nil {
				walkBlocks(b.SDT.Blocks)
				walkRuns(b.SDT.Runs)
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range out.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	hasFN := make(map[int]bool, len(out.Footnotes))
	for _, n := range out.Footnotes {
		hasFN[n.ID] = true
		walkBlocks(n.Blocks)
	}
	hasEN := make(map[int]bool, len(out.Endnotes))
	for _, n := range out.Endnotes {
		hasEN[n.ID] = true
		walkBlocks(n.Blocks)
	}
	hasCM := make(map[int]bool, len(out.Comments))
	activeParaIDs := make(map[string]bool)
	for _, c := range out.Comments {
		hasCM[c.ID] = true
		if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
			activeParaIDs[pid] = true
		}
		walkBlocks(c.Blocks)
	}
	for added := true; added; {
		added = false
		for _, n := range otherWork.Footnotes {
			if usedFN[n.ID] && !hasFN[n.ID] {
				hasFN[n.ID] = true
				cp := WordNote{ID: n.ID, Type: n.Type, Blocks: docxCloneBlocks(n.Blocks)}
				out.Footnotes = append(out.Footnotes, cp)
				walkBlocks(cp.Blocks)
				added = true
			}
		}
		for _, n := range otherWork.Endnotes {
			if usedEN[n.ID] && !hasEN[n.ID] {
				hasEN[n.ID] = true
				cp := WordNote{ID: n.ID, Type: n.Type, Blocks: docxCloneBlocks(n.Blocks)}
				out.Endnotes = append(out.Endnotes, cp)
				walkBlocks(cp.Blocks)
				added = true
			}
		}
		for _, c := range otherWork.Comments {
			if hasCM[c.ID] {
				continue
			}
			pp := strings.ToUpper(strings.TrimSpace(c.ParentParaID))
			if usedCM[c.ID] || (pp != "" && activeParaIDs[pp]) {
				hasCM[c.ID] = true
				cp := c
				cp.Blocks = docxCloneBlocks(c.Blocks)
				out.Comments = append(out.Comments, cp)
				if pid := strings.ToUpper(strings.TrimSpace(cp.ParaID)); pid != "" {
					activeParaIDs[pid] = true
				}
				walkBlocks(cp.Blocks)
				added = true
			}
		}
	}
	hasBM := make(map[string]bool, len(out.Bookmarks))
	maxBMID := 0
	for _, bm := range out.Bookmarks {
		if low := strings.ToLower(strings.TrimSpace(bm.Name)); low != "" {
			hasBM[low] = true
		}
		if id, err := strconv.Atoi(strings.TrimSpace(bm.ID)); err == nil && id > maxBMID {
			maxBMID = id
		}
	}
	for _, bm := range otherWork.Bookmarks {
		low := strings.ToLower(strings.TrimSpace(bm.Name))
		if low != "" && usedBM[bm.Name] && !hasBM[low] {
			hasBM[low] = true
			maxBMID++
			out.Bookmarks = append(out.Bookmarks, WordBookmark{ID: strconv.Itoa(maxBMID), Name: bm.Name})
		}
	}
	for name := range usedBM {
		low := strings.ToLower(strings.TrimSpace(name))
		if low != "" && !hasBM[low] {
			hasBM[low] = true
			maxBMID++
			out.Bookmarks = append(out.Bookmarks, WordBookmark{ID: strconv.Itoa(maxBMID), Name: name})
		}
	}
	out.SDTs = docxCollectAllSDTs(out)
}

// docxBlocksHaveTOCField 判断块流中是否已包含TOC复杂域角色或TOC域指令以防重复包裹
// 入参: blocks 块列表
// 返回: bool 是否已含TOC域标记
func docxBlocksHaveTOCField(blocks []WordBlock) bool {
	for _, blk := range blocks {
		if blk.Paragraph != nil {
			for _, r := range blk.Paragraph.Runs {
				if r.tocFieldRole != "" {
					return true
				}
				if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
					return true
				}
			}
		} else if blk.SDT != nil && docxBlocksHaveTOCField(blk.SDT.Blocks) {
			return true
		}
	}
	return false
}

// docxWrapBlocksWithTOCField 以非侵入浅拷贝方式将静态目录段落包裹于标准多段复杂TOC域内并返回副本至原段落指针映射
// 入参: blocks 目录内容控件原始块列表, instr TOC域指令字符串
// 返回: []WordBlock 包裹复杂域起止标记后的块列表, map[*WordParagraph]*WordParagraph 副本指针至原段落指针映射
func docxWrapBlocksWithTOCField(blocks []WordBlock, instr string) ([]WordBlock, map[*WordParagraph]*WordParagraph) {
	firstPara := -1
	lastPara := -1
	for i := range blocks {
		if docxNormalizeBlockKind(blocks[i]) == "paragraph" && blocks[i].Paragraph != nil {
			if firstPara < 0 {
				firstPara = i
			}
			lastPara = i
		}
	}
	if firstPara < 0 {
		return blocks, nil
	}
	if firstPara < lastPara && strings.EqualFold(strings.TrimSpace(blocks[firstPara].Paragraph.StyleID), "TOCHeading") {
		for i := firstPara + 1; i <= lastPara; i++ {
			if docxNormalizeBlockKind(blocks[i]) == "paragraph" && blocks[i].Paragraph != nil {
				firstPara = i
				break
			}
		}
	}
	wrapped := append([]WordBlock(nil), blocks...)
	alias := make(map[*WordParagraph]*WordParagraph, 2)
	if firstPara == lastPara {
		origP := wrapped[firstPara].Paragraph
		pCopy := *origP
		newRuns := make([]WordRun, 0, len(pCopy.Runs)+2)
		newRuns = append(newRuns, WordRun{FieldInstr: instr, tocFieldRole: "begin"})
		newRuns = append(newRuns, pCopy.Runs...)
		newRuns = append(newRuns, WordRun{tocFieldRole: "end"})
		pCopy.Runs = newRuns
		wrapped[firstPara].Paragraph = &pCopy
		alias[&pCopy] = origP
		return wrapped, alias
	}
	origFirst := wrapped[firstPara].Paragraph
	firstCopy := *origFirst
	firstRuns := make([]WordRun, 0, len(firstCopy.Runs)+1)
	firstRuns = append(firstRuns, WordRun{FieldInstr: instr, tocFieldRole: "begin"})
	firstRuns = append(firstRuns, firstCopy.Runs...)
	firstCopy.Runs = firstRuns
	wrapped[firstPara].Paragraph = &firstCopy
	alias[&firstCopy] = origFirst
	origLast := wrapped[lastPara].Paragraph
	lastCopy := *origLast
	lastRuns := make([]WordRun, 0, len(lastCopy.Runs)+1)
	lastRuns = append(lastRuns, lastCopy.Runs...)
	lastRuns = append(lastRuns, WordRun{tocFieldRole: "end"})
	lastCopy.Runs = lastRuns
	wrapped[lastPara].Paragraph = &lastCopy
	alias[&lastCopy] = origLast
	return wrapped, alias
}

// docxParagraphRuneLen 计算段落内所有Run的Unicode字符总长度
// 入参: p 段落指针
// 返回: int rune总长度
func docxParagraphRuneLen(p *WordParagraph) int {
	if p == nil {
		return 0
	}
	n := 0
	for _, r := range p.Runs {
		n += len([]rune(r.Text))
	}
	return n
}

// docxCloneRunFormatOnly 仅深拷贝Run的字符格式与范围元数据，清除所有非文本对象与控制符
// 入参: r 源文本片段
// 返回: WordRun 仅含格式属性的空文本片段
func docxCloneRunFormatOnly(r WordRun) WordRun {
	cp := docxCloneRun(r)
	cp.Text = ""
	docxStripRunPrefixObjects(&cp)
	docxStripRunSuffixObjects(&cp)
	return cp
}

// docxCloneRunTextStyleTemplate 克隆Run纯字符样式模板并彻底清空所有非文本载荷、修订与范围标记
// 入参: r 源文本片段
// 返回: WordRun 仅保留文本格式属性的干净模板Run
func docxCloneRunTextStyleTemplate(r WordRun) WordRun {
	cp := docxCloneRunFormatOnly(r)
	cp.Revision = nil
	cp.FormatRevision = nil
	cp.outerRevisions = nil
	cp.BookmarkNames = nil
	cp.CommentIDs = nil
	cp.MoveRanges = nil
	cp.EditableRanges = nil
	cp.AdvanceX = 0
	cp.AdvanceY = 0
	return cp
}

// docxNextSDTID 遍历全文档全部内容控件并分配不碰撞的新SDT整数ID字符串
// 入参: d 目标文档指针
// 返回: string 新分配的唯一SDT ID字符串
func docxNextSDTID(d *WordDocument) string {
	maxID := 100000
	if d != nil {
		for _, s := range docxCollectAllSDTs(d) {
			if s == nil {
				continue
			}
			if v, err := strconv.Atoi(strings.TrimSpace(s.ID)); err == nil && v > maxID {
				maxID = v
			}
		}
	}
	return strconv.Itoa(maxID + 1)
}

// docxExtractPreservedNonEmbedFonts 从原包fontTable.xml提取不在新写出字体族集合中的非内嵌<w:font>节点并剔除残留<w:embed*>引用
// 入参: origXML 原包fontTable.xml字节, skipFamilies 小写字体族名跳过集合
// 返回: [][]byte 可安全合并保留的<w:font>原始片段切片
func docxExtractPreservedNonEmbedFonts(origXML []byte, skipFamilies map[string]bool) [][]byte {
	origXML = stripUTF8BOM(origXML)
	if len(origXML) == 0 {
		return nil
	}
	stripEmbeds := func(fontFrag []byte) []byte {
		fontFrag = stripUTF8BOM(fontFrag)
		type span struct{ start, end int }
		var drops []span
		sc := newXMLScanner(fontFrag)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("embedRegular") || sc.isLocal("embedBold") || sc.isLocal("embedItalic") || sc.isLocal("embedBoldItalic") {
				st := sc.tagStart
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				drops = append(drops, span{start: st, end: sc.pos})
			}
		}
		if len(drops) == 0 {
			return bytes.Clone(fontFrag)
		}
		var out bytes.Buffer
		pos := 0
		for _, dr := range drops {
			if dr.start > pos {
				out.Write(fontFrag[pos:dr.start])
			}
			if dr.end > pos {
				pos = dr.end
			}
		}
		if pos < len(fontFrag) {
			out.Write(fontFrag[pos:])
		}
		return out.Bytes()
	}
	var kept [][]byte
	sc := newXMLScanner(origXML)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if !sc.isLocal("font") {
			continue
		}
		st := sc.tagStart
		famLow := strings.ToLower(strings.TrimSpace(sc.attrValue("name")))
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		if famLow != "" && skipFamilies[famLow] {
			continue
		}
		frag := stripEmbeds(origXML[st:sc.pos])
		if len(frag) > 0 {
			kept = append(kept, frag)
		}
	}
	return kept
}

// docxWriteFieldBeginTag 写出复杂域起始<w:fldChar w:fldCharType="begin">并按需附带w:fldLock与w:dirty属性
// 入参: b 目标缓冲区, r 携带域属性标记的WordRun, selfClose true时写出自闭合</w:r>，false时保持开标签以便追加ffData
func docxWriteFieldBeginTag(b *bytes.Buffer, r WordRun, selfClose bool) {
	b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"`)
	if r.FieldLocked {
		b.WriteString(` w:fldLock="true"`)
	}
	if r.FieldDirty {
		b.WriteString(` w:dirty="true"`)
	}
	if selfClose {
		b.WriteString(`/></w:r>`)
	} else {
		b.WriteByte('>')
	}
}

// docxStripRunPrefixObjects 清除Run中位于文本之前或替代文本的非文本对象属性以防切分重复复制
// 入参: r 目标Run指针
func docxStripRunPrefixObjects(r *WordRun) {
	if r == nil {
		return
	}
	r.Tab = false
	r.PosTab = nil
	r.FootnoteID = 0
	r.EndnoteID = 0
	r.NoteCustomMark = ""
	r.NoteCustomMarkFollows = false
	r.IsFootnoteRef = false
	r.IsEndnoteRef = false
	r.Ruby = nil
	r.Math = nil
	r.FormField = nil
	r.SDT = nil
	r.FieldInstr = ""
	r.FieldFormat = ""
	r.FieldLocked = false
	r.FieldDirty = false
	r.DeletedFieldInstr = false
	r.IfTrueRuns = nil
	r.IfFalseRuns = nil
	r.tocFieldRole = ""
	r.fieldResultLen = 0
}

// docxStripRunSuffixObjects 清除Run中位于文本之后的嵌入对象与分隔符属性以防切分重复复制
// 入参: r 目标Run指针
func docxStripRunSuffixObjects(r *WordRun) {
	if r == nil {
		return
	}
	r.Image = nil
	r.Shape = nil
	r.Chart = nil
	r.SmartArt = nil
	r.VML = nil
	r.Control = nil
	r.SignatureLine = nil
	r.Break = false
	r.BreakClear = ""
	r.ColumnBreak = false
	r.PageBreak = false
	r.contentPartRelID = ""
	r.contentPartRelType = ""
	r.contentPartPath = ""
	r.contentPartData = nil
	r.pointBookmark = false
}

// docxSplitAndTagParaRange 按0基rune起止区间[startOff,endOff)切分段落Run并对区间内Run执行回调标记（防非文本对象重复克隆、保护原子域完整并同步富文本IF域fieldResultLen）
// 入参: p 目标段落指针, startOff 起始rune偏移, endOff 结束rune偏移, tagFn 命中Run标记回调函数
// 返回: error 越界错误
func docxSplitAndTagParaRange(p *WordParagraph, startOff, endOff int, tagFn func(r *WordRun)) error {
	if p == nil {
		return ErrNilArgument
	}
	total := docxParagraphRuneLen(p)
	if startOff < 0 || endOff < startOff || endOff > total {
		return fmt.Errorf("%w: rune range [%d,%d) out of [0,%d]", ErrOutOfRange, startOff, endOff, total)
	}
	if len(p.Runs) == 0 {
		r := WordRun{}
		tagFn(&r)
		p.Runs = []WordRun{r}
		return nil
	}
	isRichIfHead := func(r WordRun) bool {
		return (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF")
	}
	isAtomicFieldRun := func(r WordRun) bool {
		return !isRichIfHead(r) && (strings.TrimSpace(r.FieldInstr) != "" || r.FormField != nil || r.tocFieldRole != "")
	}
	if startOff == endOff {
		pos := 0
		out := make([]WordRun, 0, len(p.Runs)+1)
		inserted := false
		for i := 0; i < len(p.Runs); {
			if isRichIfHead(p.Runs[i]) {
				span := p.Runs[i].fieldResultLen
				if span <= 0 {
					span = 1
				}
				if i+span > len(p.Runs) {
					span = len(p.Runs) - i
				}
				groupOutStart := -1
				groupOutCount := 0
				for g := 0; g < span; g++ {
					r := p.Runs[i+g]
					rs := []rune(r.Text)
					if !inserted && startOff >= pos && startOff <= pos+len(rs) {
						cut := startOff - pos
						anchor := docxCloneRunFormatOnly(r)
						tagFn(&anchor)
						if cut == 0 {
							if g == 0 {
								out = append(out, anchor)
								groupOutStart = len(out)
								out = append(out, r)
								groupOutCount++
							} else {
								if groupOutStart < 0 {
									groupOutStart = len(out)
								}
								out = append(out, anchor, r)
								groupOutCount += 2
							}
						} else if cut == len(rs) {
							if groupOutStart < 0 {
								groupOutStart = len(out)
							}
							out = append(out, r, anchor)
							if g == span-1 {
								groupOutCount++
							} else {
								groupOutCount += 2
							}
						} else {
							if groupOutStart < 0 {
								groupOutStart = len(out)
							}
							lr := docxCloneRun(r)
							lr.Text = string(rs[:cut])
							docxStripRunSuffixObjects(&lr)
							rr := docxCloneRun(r)
							rr.Text = string(rs[cut:])
							docxStripRunPrefixObjects(&rr)
							out = append(out, lr, anchor, rr)
							groupOutCount += 3
						}
						inserted = true
					} else {
						if groupOutStart < 0 {
							groupOutStart = len(out)
						}
						out = append(out, r)
						groupOutCount++
					}
					pos += len(rs)
				}
				if groupOutStart >= 0 && groupOutStart < len(out) {
					out[groupOutStart].fieldResultLen = groupOutCount
				}
				i += span
				continue
			}
			r := p.Runs[i]
			rs := []rune(r.Text)
			if !inserted && startOff >= pos && startOff <= pos+len(rs) {
				cut := startOff - pos
				anchor := docxCloneRunFormatOnly(r)
				tagFn(&anchor)
				if isAtomicFieldRun(r) {
					if cut == len(rs) && len(rs) > 0 {
						out = append(out, r, anchor)
					} else {
						out = append(out, anchor, r)
					}
				} else if cut == 0 {
					out = append(out, anchor, r)
				} else if cut == len(rs) {
					out = append(out, r, anchor)
				} else {
					lr := docxCloneRun(r)
					lr.Text = string(rs[:cut])
					docxStripRunSuffixObjects(&lr)
					rr := docxCloneRun(r)
					rr.Text = string(rs[cut:])
					docxStripRunPrefixObjects(&rr)
					out = append(out, lr, anchor, rr)
				}
				inserted = true
			} else {
				out = append(out, r)
			}
			pos += len(rs)
			i++
		}
		p.Runs = out
		return nil
	}
	splitSingleRun := func(r WordRun, rStart, rEnd int, rs []rune) []WordRun {
		if rEnd <= startOff || rStart >= endOff {
			return []WordRun{r}
		}
		cutL := max(startOff-rStart, 0)
		cutR := min(endOff-rStart, len(rs))
		if cutL == 0 && cutR == len(rs) {
			mid := docxCloneRun(r)
			tagFn(&mid)
			return []WordRun{mid}
		}
		var parts []WordRun
		if cutL > 0 {
			pre := docxCloneRun(r)
			pre.Text = string(rs[:cutL])
			parts = append(parts, pre)
		}
		mid := docxCloneRun(r)
		mid.Text = string(rs[cutL:cutR])
		tagFn(&mid)
		parts = append(parts, mid)
		if cutR < len(rs) {
			suf := docxCloneRun(r)
			suf.Text = string(rs[cutR:])
			parts = append(parts, suf)
		}
		for pi := range parts {
			if pi > 0 {
				docxStripRunPrefixObjects(&parts[pi])
			}
			if pi < len(parts)-1 {
				docxStripRunSuffixObjects(&parts[pi])
			}
		}
		return parts
	}
	pos := 0
	out := make([]WordRun, 0, len(p.Runs)+2)
	for i := 0; i < len(p.Runs); {
		if isRichIfHead(p.Runs[i]) {
			span := p.Runs[i].fieldResultLen
			if span <= 0 {
				span = 1
			}
			if i+span > len(p.Runs) {
				span = len(p.Runs) - i
			}
			groupOutStart := len(out)
			for g := 0; g < span; g++ {
				r := p.Runs[i+g]
				rs := []rune(r.Text)
				rStart := pos
				rEnd := pos + len(rs)
				pos = rEnd
				out = append(out, splitSingleRun(r, rStart, rEnd, rs)...)
			}
			if groupOutStart < len(out) {
				out[groupOutStart].fieldResultLen = len(out) - groupOutStart
			}
			i += span
			continue
		}
		r := p.Runs[i]
		rs := []rune(r.Text)
		rStart := pos
		rEnd := pos + len(rs)
		pos = rEnd
		if isAtomicFieldRun(r) {
			if rEnd <= startOff || rStart >= endOff {
				out = append(out, r)
			} else {
				mid := docxCloneRun(r)
				tagFn(&mid)
				out = append(out, mid)
			}
			i++
			continue
		}
		out = append(out, splitSingleRun(r, rStart, rEnd, rs)...)
		i++
	}
	p.Runs = out
	return nil
}

// docxCollectOrderedBodyParas 按文档阅读顺序收集所有正文、表格、SDT与文本框内的段落指针序列
// 入参: d 文档对象指针
// 返回: []*WordParagraph 顺序段落指针切片
func docxCollectOrderedBodyParas(d *WordDocument) []*WordParagraph {
	var out []*WordParagraph
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	var walk func(blks []WordBlock)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			walk(sh.Blocks)
		}
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				walk(runs[i].SDT.Blocks)
				walkRuns(runs[i].SDT.Runs)
			}
			if runs[i].Shape != nil {
				walkShape(runs[i].Shape)
			}
			if runs[i].VML != nil && len(runs[i].VML.textBoxes) > 0 {
				if len(runs[i].VML.textBoxOrder) > 0 {
					for _, k := range runs[i].VML.textBoxOrder {
						walk(runs[i].VML.textBoxes[k])
					}
				} else {
					keys := make([]string, 0, len(runs[i].VML.textBoxes))
					for k := range runs[i].VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
					for _, k := range keys {
						walk(runs[i].VML.textBoxes[k])
					}
				}
			}
		}
	}
	walk = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].Paragraph != nil {
				out = append(out, blks[i].Paragraph)
				walkRuns(blks[i].Paragraph.Runs)
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					for ci := range blks[i].Table.Rows[ri].Cells {
						walk(blks[i].Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if blks[i].SDT != nil {
				walk(blks[i].SDT.Blocks)
				walkRuns(blks[i].SDT.Runs)
			}
		}
	}
	if d != nil {
		for _, sec := range d.Sections {
			if sec != nil {
				walk(sec.Blocks)
			}
		}
	}
	return out
}

// docxReplaceRunSpanWithRuns 在连续纯文本Run切片上跨Run定位target并替换为富文本Run切片
// 入参: runs 连续纯文本Run切片, target 目标匹配子串, repl 富文本替换Run切片, tracked 是否留痕, author 修订作者, date 修订日期, nextID 自增修订ID指针
// 返回: []WordRun 替换后Run切片, int 实际替换次数
func docxReplaceRunSpanWithRuns(runs []WordRun, target string, repl []WordRun, tracked bool, author, date string, nextID *int) ([]WordRun, int) {
	if len(runs) == 0 || target == "" {
		return runs, 0
	}
	cur := append([]WordRun(nil), runs...)
	count := 0
	searchFrom := 0
	replTextLen := 0
	for _, rr := range repl {
		replTextLen += len(rr.Text)
	}
	for {
		var sb strings.Builder
		starts := make([]int, len(cur))
		ends := make([]int, len(cur))
		for i, r := range cur {
			starts[i] = sb.Len()
			if !tracked || r.Revision == nil || !strings.EqualFold(strings.TrimSpace(r.Revision.Type), "del") {
				sb.WriteString(r.Text)
			}
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if searchFrom >= len(joined) {
			break
		}
		relPos := strings.Index(joined[searchFrom:], target)
		if relPos < 0 {
			break
		}
		bestPos := searchFrom + relPos
		matchEnd := bestPos + len(target)
		delID, insID := 0, 0
		if tracked {
			delID = *nextID
			*nextID++
			insID = *nextID
			*nextID++
		}
		next := make([]WordRun, 0, len(cur)+len(repl)+2)
		inserted := false
		for i, r := range cur {
			if starts[i] == ends[i] || ends[i] <= bestPos || starts[i] >= matchEnd {
				next = append(next, r)
				continue
			}
			localStart := max(bestPos-starts[i], 0)
			localEnd := min(matchEnd-starts[i], len(r.Text))
			if localStart > 0 {
				pre := docxCloneRun(r)
				pre.Text = r.Text[:localStart]
				next = append(next, pre)
			}
			if tracked {
				delRun := docxCloneRun(r)
				delRun.Text = r.Text[localStart:localEnd]
				delRun.Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
				next = append(next, delRun)
			}
			if !inserted && ends[i] >= matchEnd {
				for _, rr := range repl {
					cp := docxCloneRun(rr)
					if tracked {
						cp.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
					}
					next = append(next, cp)
				}
				inserted = true
			}
			if localEnd < len(r.Text) {
				suf := docxCloneRun(r)
				suf.Text = r.Text[localEnd:]
				next = append(next, suf)
			}
		}
		cur = next
		count++
		searchFrom = bestPos + replTextLen
	}
	return cur, count
}

// docxReplaceBlocksWithRuns 递归在块树中跨Run定位target并替换为富文本Run切片
// 入参: blocks 块列表, target 目标子串, repl 富文本替换Run切片, tracked 是否留痕, author 修订作者, date 修订日期, nextID 自增修订ID指针
// 返回: int 实际替换总次数
func docxReplaceBlocksWithRuns(blocks []WordBlock, target string, repl []WordRun, tracked bool, author, date string, nextID *int) int {
	isTextRun := func(r WordRun) bool {
		return !r.Tab && r.PosTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.FormField == nil && r.Control == nil && r.SignatureLine == nil && r.FootnoteID == 0 && r.EndnoteID == 0 && !r.IsFootnoteRef && !r.IsEndnoteRef && r.FieldInstr == "" && !r.DeletedFieldInstr && len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 && r.tocFieldRole == ""
	}
	var replacePara func(p *WordParagraph) int
	var replaceShape func(sh *WordShape) int
	replaceShape = func(sh *WordShape) int {
		if sh == nil {
			return 0
		}
		n := docxReplaceBlocksWithRuns(sh.Blocks, target, repl, tracked, author, date, nextID)
		for _, ch := range sh.Children {
			n += replaceShape(ch)
		}
		return n
	}
	replacePara = func(p *WordParagraph) int {
		if p == nil || len(p.Runs) == 0 {
			return 0
		}
		total := 0
		for i := range p.Runs {
			if p.Runs[i].SDT != nil {
				tmp := &WordParagraph{Runs: p.Runs[i].SDT.Runs}
				total += replacePara(tmp)
				p.Runs[i].SDT.Runs = tmp.Runs
			}
			if p.Runs[i].Shape != nil {
				total += replaceShape(p.Runs[i].Shape)
			}
			if p.Runs[i].VML != nil {
				for k, blks := range p.Runs[i].VML.textBoxes {
					total += docxReplaceBlocksWithRuns(blks, target, repl, tracked, author, date, nextID)
					p.Runs[i].VML.textBoxes[k] = blks
				}
			}
		}
		out := make([]WordRun, 0, len(p.Runs))
		idx := 0
		spanN := 0
		for idx < len(p.Runs) {
			if !isTextRun(p.Runs[idx]) {
				out = append(out, p.Runs[idx])
				idx++
				continue
			}
			segStart := idx
			for idx < len(p.Runs) && isTextRun(p.Runs[idx]) {
				idx++
			}
			seg, n := docxReplaceRunSpanWithRuns(p.Runs[segStart:idx], target, repl, tracked, author, date, nextID)
			out = append(out, seg...)
			spanN += n
		}
		if spanN > 0 {
			p.Runs = out
			total += spanN
		}
		return total
	}
	total := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			total += replacePara(blocks[i].Paragraph)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksWithRuns(blocks[i].Table.Rows[ri].Cells[ci].Blocks, target, repl, tracked, author, date, nextID)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksWithRuns(blocks[i].SDT.Blocks, target, repl, tracked, author, date, nextID)
		}
	}
	return total
}

// docxSplitTableInBlocks 在块树中递归查找目标表格并按指定行索引原地拆分为两个独立表格
// 入参: blocks 块列表指针, target 待拆分目标表格指针, splitRow 拆分页行0基索引
// 返回: *WordTable 拆分生成的后半表格指针, bool 是否查找到目标表格
func docxSplitTableInBlocks(blocks *[]WordBlock, target *WordTable, splitRow int) (*WordTable, bool) {
	if blocks == nil {
		return nil, false
	}
	blks := *blocks
	for i := range blks {
		if blks[i].Table == target {
			tbl2 := docxCloneTable(target)
			tbl2.Rows = nil
			topRows := target.Rows[:splitRow]
			botRows := make([]WordTableRow, 0, len(target.Rows)-splitRow)
			for ri := splitRow; ri < len(target.Rows); ri++ {
				botRows = append(botRows, *docxCloneTableRow(&target.Rows[ri]))
			}
			if len(botRows) > 0 {
				colCur := botRows[0].GridBefore
				for ci := range botRows[0].Cells {
					cell := &botRows[0].Cells[ci]
					if cell.VMergeContinue {
						cell.VMergeContinue = false
						for pr := splitRow - 1; pr >= 0; pr-- {
							pCol := topRows[pr].GridBefore
							found := false
							for pci := range topRows[pr].Cells {
								pc := &topRows[pr].Cells[pci]
								if pCol == colCur && !pc.VMergeContinue {
									if cell.Shading == nil && pc.Shading != nil {
										cell.Shading = cloneColorPtr(pc.Shading)
									}
									if cell.Borders[0] == nil && pc.Borders[0] != nil {
										cell.Borders[0] = cloneSceneStrokePtr(pc.Borders[0])
										cell.BorderStyles[0] = pc.BorderStyles[0]
									}
									found = true
									break
								}
								pCol += max(pc.ColSpan, 1)
							}
							if found {
								break
							}
						}
					}
					colCur += max(cell.ColSpan, 1)
				}
			}
			target.Rows = topRows
			tbl2.Rows = botRows
			docxComputeTableRowSpans(target)
			docxComputeTableRowSpans(tbl2)
			nextBlks := make([]WordBlock, 0, len(blks)+1)
			nextBlks = append(nextBlks, blks[:i+1]...)
			nextBlks = append(nextBlks, WordBlock{Kind: "table", Table: tbl2})
			nextBlks = append(nextBlks, blks[i+1:]...)
			*blocks = nextBlks
			return tbl2, true
		}
		if blks[i].Table != nil {
			for ri := range blks[i].Table.Rows {
				for ci := range blks[i].Table.Rows[ri].Cells {
					if t2, ok := docxSplitTableInBlocks(&blks[i].Table.Rows[ri].Cells[ci].Blocks, target, splitRow); ok {
						return t2, true
					}
				}
			}
		}
		if blks[i].SDT != nil {
			if t2, ok := docxSplitTableInBlocks(&blks[i].SDT.Blocks, target, splitRow); ok {
				return t2, true
			}
		}
	}
	return nil, false
}

// docxRemoveParaFromBlocks 从块树中递归查找并移除指定段落块指针
// 入参: blocks 块列表指针, target 待移除段落指针
// 返回: bool 是否找到并移除成功
func docxRemoveParaFromBlocks(blocks *[]WordBlock, target *WordParagraph) bool {
	if blocks == nil || target == nil {
		return false
	}
	blks := *blocks
	for i := range blks {
		if blks[i].Paragraph == target {
			*blocks = append(blks[:i], blks[i+1:]...)
			return true
		}
		if blks[i].Table != nil {
			for ri := range blks[i].Table.Rows {
				for ci := range blks[i].Table.Rows[ri].Cells {
					if docxRemoveParaFromBlocks(&blks[i].Table.Rows[ri].Cells[ci].Blocks, target) {
						return true
					}
				}
			}
		}
		if blks[i].SDT != nil {
			if docxRemoveParaFromBlocks(&blks[i].SDT.Blocks, target) {
				return true
			}
		}
	}
	return false
}

// docxContainsParaInBlocks 判断指定段落指针是否存在于块树内
// 入参: blocks 块列表, target 目标段落指针
// 返回: bool 是否存在
func docxContainsParaInBlocks(blocks []WordBlock, target *WordParagraph) bool {
	for i := range blocks {
		if blocks[i].Paragraph == target {
			return true
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					if docxContainsParaInBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, target) {
						return true
					}
				}
			}
		}
		if blocks[i].SDT != nil {
			if docxContainsParaInBlocks(blocks[i].SDT.Blocks, target) {
				return true
			}
		}
	}
	return false
}

// updateIndexAndTOAWithPages 根据预计算书签页码收集全文档XE与TA项并刷新INDEX与TOA域段落内容
// 入参: bmPages 书签名到1基页码的映射表
func (d *WordDocument) updateIndexAndTOAWithPages(bmPages map[string]int) {
	d.updateIndexAndTOAWithRanges(bmPages, nil, nil)
}

// updateIndexAndTOAWithRanges 使用排版引擎真实落页页码与书签起止范围刷新全文档INDEX与TOA域（支持多栏、粗斜体、跨页范围、passim、类别分组与拼音排序）
// 入参: bmPages 书签名到1基起始页码映射, bmEndPages 书签名到1基结束页码映射, paraPages 段落指针到真实1基落页页码映射
func (d *WordDocument) updateIndexAndTOAWithRanges(bmPages, bmEndPages map[string]int, paraPages map[*WordParagraph]int) {
	if d == nil {
		return
	}
	type pageRef struct {
		start  int
		end    int
		bold   bool
		italic bool
	}
	type xeItem struct {
		main      string
		sub       string
		ref       pageRef
		crossRef  string
		entryType string
	}
	type taItem struct {
		longCit  string
		shortCit string
		category int
		page     int
	}
	var xeItems []xeItem
	var taItems []taItem
	curPage := 1
	var collectBlocks func(blks []WordBlock)
	collectBlocks = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph == nil {
					continue
				}
				p := blk.Paragraph
				pg := curPage
				hasExactParaPage := false
				if paraPages != nil {
					if rp, ok := paraPages[p]; ok && rp >= 1 {
						pg = rp
						curPage = rp
						hasExactParaPage = true
					}
				}
				if !hasExactParaPage {
					for _, bm := range p.Bookmarks {
						if v, ok := bmPages[bm]; ok && v >= 1 {
							pg = v
							curPage = v
							break
						}
					}
				}
				for _, r := range p.Runs {
					if !hasExactParaPage {
						for _, bm := range r.BookmarkNames {
							if v, ok := bmPages[bm]; ok && v >= 1 {
								pg = v
								curPage = v
								break
							}
						}
					}
					if mainE, subE, bld, itl, xref, bmR, etyp, ok := docxParseXEField(r.FieldInstr); ok {
						spg := pg
						epg := pg
						if bmR != "" {
							if v, okb := bmPages[bmR]; okb && v >= 1 {
								spg = v
								epg = v
							}
							if bmEndPages != nil {
								if ev, oke := bmEndPages[bmR]; oke && ev >= spg {
									epg = ev
								}
							}
						}
						xeItems = append(xeItems, xeItem{
							main:      mainE,
							sub:       subE,
							ref:       pageRef{start: spg, end: epg, bold: bld, italic: itl},
							crossRef:  xref,
							entryType: etyp,
						})
					} else if lcit, scit, cat, ok := docxParseTAField(r.FieldInstr); ok {
						taItems = append(taItems, taItem{longCit: lcit, shortCit: scit, category: cat, page: pg})
					}
					if r.PageBreak {
						curPage++
					}
				}
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							collectBlocks(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil && !blk.SDT.isTOC {
					collectBlocks(blk.SDT.Blocks)
				}
			}
		}
	}
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if si > 0 && !strings.EqualFold(sec.SectionType, "continuous") && !strings.EqualFold(sec.SectionType, "nextColumn") {
			curPage++
		}
		collectBlocks(sec.Blocks)
	}
	formatPageRefRuns := func(refs []pageRef, pageSep, rangeSep string) []WordRun {
		if len(refs) == 0 {
			return nil
		}
		cp := append([]pageRef(nil), refs...)
		sort.Slice(cp, func(i, j int) bool {
			if cp[i].start != cp[j].start {
				return cp[i].start < cp[j].start
			}
			return cp[i].end < cp[j].end
		})
		var merged []pageRef
		for _, rf := range cp {
			if rf.start <= 0 {
				continue
			}
			if rf.end < rf.start {
				rf.end = rf.start
			}
			if len(merged) > 0 {
				last := &merged[len(merged)-1]
				if rf.start == last.start && rf.end == last.end {
					last.bold = last.bold || rf.bold
					last.italic = last.italic || rf.italic
					continue
				}
				if rf.bold == last.bold && rf.italic == last.italic && rf.start <= last.end+1 && (rf.end > rf.start || last.end > last.start) {
					if rf.end > last.end {
						last.end = rf.end
					}
					continue
				}
			}
			merged = append(merged, rf)
		}
		var out []WordRun
		for i := 0; i < len(merged); {
			if i > 0 {
				out = append(out, WordRun{Text: pageSep, FontSize: 10.0, Color: gfxgo.Black})
			}
			rf := merged[i]
			j := i
			if rf.start == rf.end {
				for j+1 < len(merged) && merged[j+1].start == merged[j+1].end && merged[j+1].start == merged[j].start+1 && merged[j+1].bold == rf.bold && merged[j+1].italic == rf.italic {
					j++
				}
			}
			var txt string
			if j-i >= 2 {
				txt = strconv.Itoa(rf.start) + rangeSep + strconv.Itoa(merged[j].end)
			} else if rf.end > rf.start {
				txt = strconv.Itoa(rf.start) + rangeSep + strconv.Itoa(rf.end)
			} else {
				txt = strconv.Itoa(rf.start)
				j = i
			}
			out = append(out, WordRun{
				Text:     txt,
				Bold:     rf.bold,
				Italic:   rf.italic,
				FontSize: 10.0,
				Color:    gfxgo.Black,
			})
			i = j + 1
		}
		return out
	}
	buildIndexBlocks := func(instr string) ([]WordBlock, int) {
		spec := docxParseIndexSwitches(instr)
		type subGroup struct {
			name     string
			refs     []pageRef
			crossRef string
		}
		type mainGroup struct {
			name     string
			refs     []pageRef
			crossRef string
			subs     map[string]*subGroup
			subOrder []string
		}
		groups := make(map[string]*mainGroup)
		var mainOrder []string
		for _, it := range xeItems {
			if spec.entryType != "" && !strings.EqualFold(spec.entryType, it.entryType) {
				continue
			}
			mk := strings.ToLower(it.main)
			mg, ok := groups[mk]
			if !ok {
				mg = &mainGroup{name: it.main, subs: make(map[string]*subGroup)}
				groups[mk] = mg
				mainOrder = append(mainOrder, mk)
			}
			if it.sub == "" {
				if it.crossRef != "" {
					mg.crossRef = it.crossRef
				} else {
					mg.refs = append(mg.refs, it.ref)
				}
			} else {
				sk := strings.ToLower(it.sub)
				sg, sok := mg.subs[sk]
				if !sok {
					sg = &subGroup{name: it.sub}
					mg.subs[sk] = sg
					mg.subOrder = append(mg.subOrder, sk)
				}
				if it.crossRef != "" {
					sg.crossRef = it.crossRef
				} else {
					sg.refs = append(sg.refs, it.ref)
				}
			}
		}
		idxLocale := d.ThemeFontLangEastAsia
		if idxLocale == "" {
			idxLocale = d.Properties.Language
		}
		idxSortMode := docxResolveCollationMode("", idxLocale)
		if spec.lcid != "" {
			if loc, mode, ok := docxIndexLocaleFromLCID(spec.lcid); ok {
				if loc != "" {
					idxLocale = loc
				}
				idxSortMode = mode
			}
		} else if idxLocale == "" && idxSortMode == "unicode" {
			for _, mk := range mainOrder {
				hasCJK := false
				for _, r := range groups[mk].name {
					if isCJKRune(r) {
						hasCJK = true
						break
					}
				}
				if hasCJK {
					idxLocale = "zh-CN"
					idxSortMode = "pinyin"
					break
				}
			}
		}
		if spec.hasYomi && (spec.lcid == "" || strings.HasPrefix(strings.ToLower(idxLocale), "zh")) {
			idxSortMode = "pinyin"
		}
		sort.Slice(mainOrder, func(i, j int) bool {
			return docxCollationSortKey(groups[mainOrder[i]].name, idxSortMode, idxLocale) < docxCollationSortKey(groups[mainOrder[j]].name, idxSortMode, idxLocale)
		})
		var blks []WordBlock
		lastHeading := ""
		for _, mk := range mainOrder {
			mg := groups[mk]
			if spec.headingFmt != "" && len(mg.name) > 0 {
				firstR := []rune(mg.name)[0]
				var hd string
				switch idxSortMode {
				case "stroke":
					hd = docxStrokeHeading(firstR)
				case "pinyin":
					hd = docxPinyinInitial(firstR)
				default:
					hd = docxIndexUnicodeHeading(firstR)
				}
				if hd != lastHeading {
					lastHeading = hd
					blks = append(blks, WordBlock{
						Kind: "paragraph",
						Paragraph: &WordParagraph{
							StyleID:     "IndexHeading",
							SpaceBefore: 6.0,
							SpaceAfter:  2.0,
							KeepNext:    true,
							Runs:        []WordRun{{Text: hd, Bold: true, FontSize: 11.0, Color: gfxgo.Black}},
						},
					})
				}
			}
			sort.Slice(mg.subOrder, func(i, j int) bool {
				return docxCollationSortKey(mg.subs[mg.subOrder[i]].name, idxSortMode, idxLocale) < docxCollationSortKey(mg.subs[mg.subOrder[j]].name, idxSortMode, idxLocale)
			})
			runs := []WordRun{{Text: mg.name, FontSize: 10.0, Color: gfxgo.Black}}
			if mg.crossRef != "" {
				runs = append(runs, WordRun{Text: spec.entrySep + mg.crossRef, FontSize: 10.0, Color: gfxgo.Black})
			} else if len(mg.refs) > 0 {
				runs = append(runs, WordRun{Text: spec.entrySep, FontSize: 10.0, Color: gfxgo.Black})
				runs = append(runs, formatPageRefRuns(mg.refs, spec.pageSep, spec.rangeSep)...)
			}
			if spec.runIn && len(mg.subOrder) > 0 {
				for _, sk := range mg.subOrder {
					sg := mg.subs[sk]
					runs = append(runs, WordRun{Text: "; " + sg.name, FontSize: 10.0, Color: gfxgo.Black})
					if sg.crossRef != "" {
						runs = append(runs, WordRun{Text: spec.entrySep + sg.crossRef, FontSize: 10.0, Color: gfxgo.Black})
					} else if len(sg.refs) > 0 {
						runs = append(runs, WordRun{Text: spec.entrySep, FontSize: 10.0, Color: gfxgo.Black})
						runs = append(runs, formatPageRefRuns(sg.refs, spec.pageSep, spec.rangeSep)...)
					}
				}
			}
			blks = append(blks, WordBlock{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					StyleID:    "Index1",
					SpaceAfter: 2.0,
					Runs:       runs,
				},
			})
			if !spec.runIn {
				for _, sk := range mg.subOrder {
					sg := mg.subs[sk]
					sRuns := []WordRun{{Text: sg.name, FontSize: 10.0, Color: gfxgo.Black}}
					if sg.crossRef != "" {
						sRuns = append(sRuns, WordRun{Text: spec.entrySep + sg.crossRef, FontSize: 10.0, Color: gfxgo.Black})
					} else if len(sg.refs) > 0 {
						sRuns = append(sRuns, WordRun{Text: spec.entrySep, FontSize: 10.0, Color: gfxgo.Black})
						sRuns = append(sRuns, formatPageRefRuns(sg.refs, spec.pageSep, spec.rangeSep)...)
					}
					blks = append(blks, WordBlock{
						Kind: "paragraph",
						Paragraph: &WordParagraph{
							StyleID:    "Index2",
							IndentLeft: 12.0,
							SpaceAfter: 2.0,
							Runs:       sRuns,
						},
					})
				}
			}
		}
		if len(blks) == 0 {
			blks = append(blks, WordBlock{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{StyleID: "Index1", Runs: []WordRun{{Text: "", FieldInstr: instr}}},
			})
		} else if len(blks[0].Paragraph.Runs) > 0 {
			blks[0].Paragraph.Runs[0].FieldInstr = instr
			lastP := blks[len(blks)-1].Paragraph
			if len(blks) > 1 || len(blks[0].Paragraph.Runs) > 1 {
				blks[0].Paragraph.Runs[0].tocFieldRole = "begin"
				if len(lastP.Runs) > 0 {
					lastP.Runs[len(lastP.Runs)-1].tocFieldRole = "end"
				} else {
					lastP.Runs = append(lastP.Runs, WordRun{tocFieldRole: "end"})
				}
			}
		}
		return blks, spec.columns
	}
	buildTOABlocks := func(instr string, availW float64) []WordBlock {
		fp := docxParseFieldInstruction(instr)
		wantCat := 0
		if cv, ok := fp.switches[`\c`]; ok {
			if n, err := strconv.Atoi(strings.TrimSpace(cv)); err == nil && n >= 1 {
				wantCat = n
			}
		}
		_, usePassim := fp.switches[`\p`]
		_, showHeading := fp.switches[`\h`]
		type citGroup struct {
			text     string
			category int
			pages    []int
		}
		byKey := make(map[string]*citGroup)
		var keys []string
		for _, it := range taItems {
			if wantCat > 0 && it.category != wantCat {
				continue
			}
			k := strconv.Itoa(it.category) + ":" + strings.ToLower(it.longCit)
			if it.shortCit != "" {
				k = strconv.Itoa(it.category) + ":" + strings.ToLower(it.shortCit)
			}
			g, ok := byKey[k]
			if !ok {
				g = &citGroup{text: it.longCit, category: it.category}
				byKey[k] = g
				keys = append(keys, k)
			} else if len(it.longCit) > len(g.text) {
				g.text = it.longCit
			}
			g.pages = append(g.pages, it.page)
		}
		sort.Slice(keys, func(i, j int) bool {
			gi, gj := byKey[keys[i]], byKey[keys[j]]
			if gi.category != gj.category {
				return gi.category < gj.category
			}
			return docxPinyinSortKey(gi.text) < docxPinyinSortKey(gj.text)
		})
		var blks []WordBlock
		lastCat := -1
		for _, k := range keys {
			g := byKey[k]
			if showHeading && g.category != lastCat {
				lastCat = g.category
				blks = append(blks, WordBlock{
					Kind: "paragraph",
					Paragraph: &WordParagraph{
						StyleID:     "TOAHeading",
						SpaceBefore: 6.0,
						SpaceAfter:  2.0,
						KeepNext:    true,
						Runs:        []WordRun{{Text: docxTOACategoryName(g.category), Bold: true, FontSize: 11.0, Color: gfxgo.Black}},
					},
				})
			}
			uniqPages := make(map[int]bool, len(g.pages))
			for _, pg := range g.pages {
				if pg > 0 {
					uniqPages[pg] = true
				}
			}
			pgList := docxFormatSortedPageList(g.pages, ", ", "-")
			if usePassim && len(uniqPages) >= 5 {
				pgList = "passim"
			}
			blks = append(blks, WordBlock{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					StyleID:    "TOAEntry",
					SpaceAfter: 2.0,
					TabStops:   []WordTabStop{{Pos: availW, Align: "right", Leader: "dot"}},
					Runs: []WordRun{
						{Text: g.text, FontSize: 10.0, Color: gfxgo.Black},
						{Tab: true},
						{Text: pgList, FontSize: 10.0, Color: gfxgo.Black},
					},
				},
			})
		}
		if len(blks) == 0 {
			blks = append(blks, WordBlock{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{StyleID: "TOAHeading", Runs: []WordRun{{Text: "", FieldInstr: instr}}},
			})
		} else if len(blks[0].Paragraph.Runs) > 0 {
			blks[0].Paragraph.Runs[0].FieldInstr = instr
			lastP := blks[len(blks)-1].Paragraph
			if len(blks) > 1 || len(blks[0].Paragraph.Runs) > 1 {
				blks[0].Paragraph.Runs[0].tocFieldRole = "begin"
				if len(lastP.Runs) > 0 {
					lastP.Runs[len(lastP.Runs)-1].tocFieldRole = "end"
				} else {
					lastP.Runs = append(lastP.Runs, WordRun{tocFieldRole: "end"})
				}
			}
		}
		return blks
	}
	paraHasIndexOrTOA := func(p *WordParagraph) bool {
		if p == nil {
			return false
		}
		for _, r := range p.Runs {
			cmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
			if cmd == "INDEX" || cmd == "TOA" {
				return true
			}
		}
		return false
	}
	var updatedSections []*WordSection
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		newBlocks := make([]WordBlock, 0, len(sec.Blocks))
		splitIdxCols := 0
		splitIdxStart := -1
		splitIdxEnd := -1
		for i := 0; i < len(sec.Blocks); i++ {
			blk := sec.Blocks[i]
			if docxNormalizeBlockKind(blk) == "paragraph" && blk.Paragraph != nil {
				idxInstr := ""
				toaInstr := ""
				for _, r := range blk.Paragraph.Runs {
					cmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
					if cmd == "INDEX" {
						idxInstr = strings.TrimSpace(r.FieldInstr)
						break
					}
					if cmd == "TOA" {
						toaInstr = strings.TrimSpace(r.FieldInstr)
						break
					}
				}
				if idxInstr != "" {
					endIdx := i
					for j := i + 1; j < len(sec.Blocks); j++ {
						if docxNormalizeBlockKind(sec.Blocks[j]) == "paragraph" && sec.Blocks[j].Paragraph != nil && !paraHasIndexOrTOA(sec.Blocks[j].Paragraph) && strings.HasPrefix(strings.ToUpper(sec.Blocks[j].Paragraph.StyleID), "INDEX") {
							endIdx = j
							continue
						}
						break
					}
					idxBlks, cols := buildIndexBlocks(idxInstr)
					if cols >= 2 && (sec.Columns == nil || sec.Columns.Count != cols) && splitIdxStart < 0 {
						splitIdxCols = cols
						splitIdxStart = len(newBlocks)
						splitIdxEnd = len(newBlocks) + len(idxBlks)
					}
					newBlocks = append(newBlocks, idxBlks...)
					i = endIdx
					continue
				}
				if toaInstr != "" {
					endIdx := i
					for j := i + 1; j < len(sec.Blocks); j++ {
						if docxNormalizeBlockKind(sec.Blocks[j]) == "paragraph" && sec.Blocks[j].Paragraph != nil && !paraHasIndexOrTOA(sec.Blocks[j].Paragraph) && strings.HasPrefix(strings.ToUpper(sec.Blocks[j].Paragraph.StyleID), "TOA") {
							endIdx = j
							continue
						}
						break
					}
					newBlocks = append(newBlocks, buildTOABlocks(toaInstr, availW)...)
					i = endIdx
					continue
				}
			}
			newBlocks = append(newBlocks, blk)
		}
		if splitIdxCols >= 2 && splitIdxStart >= 0 && splitIdxEnd > splitIdxStart {
			if splitIdxStart == 0 && splitIdxEnd == len(newBlocks) {
				sec.Blocks = newBlocks
				sec.Columns = &WordColumns{Count: splitIdxCols, Space: 18.0, EqualWidth: true}
				updatedSections = append(updatedSections, sec)
			} else {
				if splitIdxStart > 0 {
					sec.Blocks = newBlocks[:splitIdxStart]
					updatedSections = append(updatedSections, sec)
				}
				idxSec := docxCloneSection(sec)
				if splitIdxStart > 0 {
					idxSec.SectionType = "continuous"
					idxSec.HasPageNumStart = false
					idxSec.PageNumStart = 0
				}
				idxSec.Columns = &WordColumns{Count: splitIdxCols, Space: 18.0, EqualWidth: true}
				idxSec.Blocks = newBlocks[splitIdxStart:splitIdxEnd]
				updatedSections = append(updatedSections, idxSec)
				if splitIdxEnd < len(newBlocks) {
					tailSec := docxCloneSection(sec)
					tailSec.SectionType = "continuous"
					tailSec.HasPageNumStart = false
					tailSec.PageNumStart = 0
					tailSec.Blocks = newBlocks[splitIdxEnd:]
					updatedSections = append(updatedSections, tailSec)
				}
			}
		} else {
			sec.Blocks = newBlocks
			updatedSections = append(updatedSections, sec)
		}
	}
	d.Sections = updatedSections
}

// SetHeader 设置当前节富块页眉，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理；传入nil将显式断开与前一节的页眉链接
// 入参: kind 页眉类型标识, hf 页眉内容指针
func (s *WordSection) SetHeader(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstHeader = hf
		s.firstHeaderUnlinked = hf == nil
		if hf != nil {
			s.DifferentFirst = true
			s.ExplicitDifferentFirst = true
		}
	case "even":
		s.EvenHeader = hf
		s.evenHeaderUnlinked = hf == nil
		if hf != nil {
			s.DifferentOddEven = true
			s.ExplicitDifferentOddEven = true
		}
	default:
		s.Header = hf
		s.headerUnlinked = hf == nil
	}
}

// SetFooter 设置当前节富块页脚，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理；传入nil将显式断开与前一节的页脚链接
// 入参: kind 页脚类型标识, hf 页脚内容指针
func (s *WordSection) SetFooter(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstFooter = hf
		s.firstFooterUnlinked = hf == nil
		if hf != nil {
			s.DifferentFirst = true
			s.ExplicitDifferentFirst = true
		}
	case "even":
		s.EvenFooter = hf
		s.evenFooterUnlinked = hf == nil
		if hf != nil {
			s.DifferentOddEven = true
			s.ExplicitDifferentOddEven = true
		}
	default:
		s.Footer = hf
		s.footerUnlinked = hf == nil
	}
}

// docxEnsureLastSection 确保文档至少拥有一个非nil节并返回最后一节指针
// 返回: *WordSection 最后一节指针
func (d *WordDocument) docxEnsureLastSection() *WordSection {
	if len(d.Sections) == 0 || d.Sections[len(d.Sections)-1] == nil {
		sec := docxDefaultSection()
		if len(d.Sections) == 0 {
			d.Sections = append(d.Sections, &sec)
		} else {
			d.Sections[len(d.Sections)-1] = &sec
		}
	}
	return d.Sections[len(d.Sections)-1]
}

// AddSection 向文档追加新节并返回稳定堆指针（首节补全默认A4几何与页边距，后续节未设尺寸或边距时继承上一节几何属性，空SectionType默认"nextPage"）
// 入参: sec 新节配置
// 返回: *WordSection 追加后的节指针
func (d *WordDocument) AddSection(sec WordSection) *WordSection {
	if d == nil {
		return nil
	}
	if len(d.Sections) > 0 && d.Sections[len(d.Sections)-1] != nil {
		prev := d.Sections[len(d.Sections)-1]
		if sec.SectionType == "" {
			sec.SectionType = "nextPage"
		}
		if sec.PageWidth <= 0 {
			sec.PageWidth = prev.PageWidth
		}
		if sec.PageHeight <= 0 {
			sec.PageHeight = prev.PageHeight
		}
		if sec.MarginTop <= 0 {
			sec.MarginTop = prev.MarginTop
		}
		if sec.MarginBottom <= 0 {
			sec.MarginBottom = prev.MarginBottom
		}
		if sec.MarginLeft <= 0 {
			sec.MarginLeft = prev.MarginLeft
		}
		if sec.MarginRight <= 0 {
			sec.MarginRight = prev.MarginRight
		}
		if sec.HeaderDist <= 0 {
			sec.HeaderDist = prev.HeaderDist
		}
		if sec.FooterDist <= 0 {
			sec.FooterDist = prev.FooterDist
		}
	}
	norm := docxNormalizeSection(sec)
	d.Sections = append(d.Sections, &norm)
	return &norm
}

// InsertSection 在指定索引处插入新节并返回其稳定堆指针（越界返回ErrOutOfRange）
// 入参: idx 目标插入0基索引, sec 新节配置
// 返回: *WordSection 插入后的节指针, error 参数或越界错误
func (d *WordDocument) InsertSection(idx int, sec WordSection) (*WordSection, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx > len(d.Sections) {
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d]", ErrOutOfRange, idx, len(d.Sections))
	}
	norm := docxNormalizeSection(sec)
	d.Sections = append(d.Sections, nil)
	copy(d.Sections[idx+1:], d.Sections[idx:])
	d.Sections[idx] = &norm
	return &norm, nil
}

// DeleteSection 删除指定索引处的节（越界返回ErrOutOfRange）
// 入参: idx 待删除节的0基索引
// 返回: error 参数或越界错误
func (d *WordDocument) DeleteSection(idx int) error {
	if d == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(d.Sections) {
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, idx, len(d.Sections))
	}
	d.Sections = append(d.Sections[:idx], d.Sections[idx+1:]...)
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// Section 按索引获取指定节指针（越界返回ErrOutOfRange）
// 入参: idx 目标节的0基索引
// 返回: *WordSection 目标节指针, error 参数或越界错误
func (d *WordDocument) Section(idx int) (*WordSection, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(d.Sections) {
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, idx, len(d.Sections))
	}
	if d.Sections[idx] == nil {
		sec := docxDefaultSection()
		d.Sections[idx] = &sec
	}
	return d.Sections[idx], nil
}

// SetSectionHeader 为指定节设置富块页眉，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: secIdx 目标节0基索引, kind 页眉类型标识, hf 页眉内容指针
// 返回: error 节索引越界或空文档错误
func (d *WordDocument) SetSectionHeader(secIdx int, kind string, hf *WordHeaderFooter) error {
	sec, err := d.Section(secIdx)
	if err != nil {
		return err
	}
	sec.SetHeader(kind, hf)
	return nil
}

// SetSectionFooter 为指定节设置富块页脚，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: secIdx 目标节0基索引, kind 页脚类型标识, hf 页脚内容指针
// 返回: error 节索引越界或空文档错误
func (d *WordDocument) SetSectionFooter(secIdx int, kind string, hf *WordHeaderFooter) error {
	sec, err := d.Section(secIdx)
	if err != nil {
		return err
	}
	sec.SetFooter(kind, hf)
	return nil
}

// AddParagraph 向文档最后一节追加段落并返回其指针（开启TrackRevisions时自动生成w:ins修订）
// 入参: p 段落定义
// 返回: *WordParagraph 追加后的段落指针
func (d *WordDocument) AddParagraph(p WordParagraph) *WordParagraph {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := *docxCloneParagraph(&p)
	blk := WordBlock{Kind: "paragraph", Paragraph: &cp}
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		docxMarkBlockInsertedIfUntracked(&blk, author, date, &nextID)
	}
	sec.Blocks = append(sec.Blocks, blk)
	return sec.Blocks[len(sec.Blocks)-1].Paragraph
}

// AddHeading 向文档最后一节追加1至6级标准大纲标题段落并返回其指针（优先遵循文档已有Heading1..6样式定义）
// 入参: level 标题级别，超出范围自动钳制在1至6, text 标题文本
// 返回: *WordParagraph 追加后的标题段落指针
func (d *WordDocument) AddHeading(level int, text string) *WordParagraph {
	if d == nil {
		return nil
	}
	if level < 1 {
		level = 1
	}
	if level > 6 {
		level = 6
	}
	styleID := "Heading" + strconv.Itoa(level)
	if st := d.FindStyle(styleID); st != nil {
		p := WordParagraph{
			StyleID:              st.ID,
			OutlineLevel:         level,
			ExplicitOutlineLevel: true,
			Runs:                 []WordRun{{Text: text}},
		}
		if st.Paragraph == nil {
			spec := docxWriteHeadingSizes[level]
			p.SpaceBefore = spec[1]
			p.SpaceAfter = spec[2]
			p.KeepNext = true
			p.KeepLines = true
		}
		return d.AddParagraph(p)
	}
	spec := docxWriteHeadingSizes[level]
	clr := rgb8Color(0x2F, 0x54, 0x96)
	if level >= 3 {
		clr = rgb8Color(0x1F, 0x37, 0x63)
	}
	return d.AddParagraph(WordParagraph{
		StyleID:      styleID,
		OutlineLevel: level,
		Align:        "left",
		SpaceBefore:  spec[1],
		SpaceAfter:   spec[2],
		KeepNext:     true,
		KeepLines:    true,
		Runs: []WordRun{
			{
				Text:       text,
				FontFamily: "Calibri Light",
				FontSize:   spec[0],
				Bold:       true,
				Color:      clr,
			},
		},
	})
}

// AddTable 向文档最后一节追加表格并返回其指针
// 入参: tbl 表格定义
// 返回: *WordTable 追加后的表格指针
func (d *WordDocument) AddTable(tbl WordTable) *WordTable {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := tbl
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "table", Table: &cp})
	return sec.Blocks[len(sec.Blocks)-1].Table
}

// AddImage 向文档最后一节追加内嵌或浮动图像段落（未指定尺寸时自动按图像像素与版心换算）并返回段落指针
// 入参: img 图像对象定义
// 返回: *WordParagraph 包含该图像的段落指针
func (d *WordDocument) AddImage(img WordImage) *WordParagraph {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := img
	if cp.Format == "" && len(cp.Data) > 0 {
		cp.Format = baseimg.Detect(cp.Data)
	}
	if (cp.Width <= 0 || cp.Height <= 0) && len(cp.Data) > 0 {
		if info, err := baseimg.Probe(cp.Data); err == nil && info.Width > 0 && info.Height > 0 {
			dpiX, dpiY := info.DPIX, info.DPIY
			if dpiX <= 0 {
				dpiX = 96.0
			}
			if dpiY <= 0 {
				dpiY = 96.0
			}
			natW := float64(info.Width) * 72.0 / dpiX
			natH := float64(info.Height) * 72.0 / dpiY
			maxW := sec.PageWidth - sec.MarginLeft - sec.MarginRight
			if maxW <= 0 {
				maxW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
			}
			if cp.Width <= 0 && cp.Height <= 0 {
				cp.Width, cp.Height = natW, natH
				if cp.Width > maxW {
					scale := maxW / cp.Width
					cp.Width *= scale
					cp.Height *= scale
				}
			} else if cp.Width <= 0 {
				cp.Width = cp.Height * (natW / natH)
			} else {
				cp.Height = cp.Width * (natH / natW)
			}
		}
	}
	if cp.Width <= 0 {
		cp.Width = 72.0
	}
	if cp.Height <= 0 {
		cp.Height = 72.0
	}
	if !cp.Inline && cp.Wrap == "" {
		cp.Inline = true
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{Image: &cp},
		},
	})
}

// AddChart 向文档最后一节追加原生可编辑DrawingML图表段落并返回段落指针
// 入参: chart 图表对象, widthPt 图表宽度，单位pt，非正数默认360, heightPt 图表高度，单位pt，非正数默认220
// 返回: *WordParagraph 包含该图表的段落指针
func (d *WordDocument) AddChart(chart *Chart, widthPt, heightPt float64) *WordParagraph {
	if chart == nil {
		return d.AddParagraph(WordParagraph{})
	}
	if widthPt <= 0 {
		widthPt = 360.0
	}
	if heightPt <= 0 {
		heightPt = 220.0
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Chart: &WordChart{
					Chart:  chart,
					Width:  widthPt,
					Height: heightPt,
					Inline: true,
					Alt:    chart.Title,
				},
			},
		},
	})
}

// AddStyle 注册或覆盖自定义Word样式定义以在word/styles.xml中完整写出
// 入参: def 样式定义
func (d *WordDocument) AddStyle(def WordStyleDef) {
	if d == nil || strings.TrimSpace(def.ID) == "" {
		return
	}
	want := strings.TrimSpace(def.ID)
	if d.modifiedStyles == nil {
		d.modifiedStyles = make(map[string]bool)
	}
	for k := range d.modifiedStyles {
		if strings.EqualFold(strings.TrimSpace(k), want) && k != def.ID {
			delete(d.modifiedStyles, k)
		}
	}
	d.modifiedStyles[def.ID] = true
	if d.deletedStyles != nil {
		for k := range d.deletedStyles {
			if strings.EqualFold(strings.TrimSpace(k), want) {
				delete(d.deletedStyles, k)
			}
		}
	}
	for i := range d.Styles {
		if strings.EqualFold(strings.TrimSpace(d.Styles[i].ID), want) {
			d.Styles[i] = def
			return
		}
	}
	d.Styles = append(d.Styles, def)
}

// AddComment 追加批注条目并与目标段落绑定批注范围，返回新分配的批注ID
// 入参: author 批注作者, text 批注正文文本, targetPara 绑定批注范围的目标段落，可为nil
// 返回: int 新分配的批注ID
func (d *WordDocument) AddComment(author, text string, targetPara *WordParagraph) int {
	if d == nil {
		return 0
	}
	nextID := 1
	for _, c := range d.Comments {
		if c.ID >= nextID {
			nextID = c.ID + 1
		}
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	paraID := docxAllocUniqueCommentParaID(d.Comments)
	blocks := []WordBlock{
		{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				Runs: []WordRun{{Text: text}},
			},
		},
	}
	d.Comments = append(d.Comments, WordComment{
		ID:       nextID,
		Author:   author,
		Initials: initials,
		ParaID:   paraID,
		Mentions: docxExtractCommentMentions(blocks, nil),
		Blocks:   blocks,
	})
	if targetPara != nil {
		targetPara.CommentIDs = docxAppendUniqueInt(targetPara.CommentIDs, nextID)
	}
	return nextID
}

// ReplyComment 在指定父批注下追加Office 365现代线程回复批注并返回新批注ID
// 入参: parentID 父批注ID, author 回复作者, text 回复正文文本
// 返回: int 新分配的回复批注ID, error 参数为空或父批注不存在错误
func (d *WordDocument) ReplyComment(parentID int, author, text string) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	parentIdx := -1
	nextID := 1
	for i := range d.Comments {
		if d.Comments[i].ID == parentID {
			parentIdx = i
		}
		if d.Comments[i].ID >= nextID {
			nextID = d.Comments[i].ID + 1
		}
	}
	if parentIdx < 0 {
		return 0, fmt.Errorf("%w: parent comment %d", ErrNotFound, parentID)
	}
	if d.Comments[parentIdx].ParaID == "" {
		d.Comments[parentIdx].ParaID = docxAllocUniqueCommentParaID(d.Comments)
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	replyBlocks := []WordBlock{
		{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				Runs: []WordRun{{Text: text}},
			},
		},
	}
	reply := WordComment{
		ID:           nextID,
		Author:       author,
		Initials:     initials,
		ParaID:       docxAllocUniqueCommentParaID(d.Comments),
		ParentParaID: d.Comments[parentIdx].ParaID,
		Mentions:     docxExtractCommentMentions(replyBlocks, nil),
		Blocks:       replyBlocks,
	}
	d.Comments = append(d.Comments, reply)
	return nextID, nil
}

// ResolveComment 更新指定ID批注的现代线程解决状态（未找到返回ErrNotFound）
// 入参: id 批注ID, resolved 是否标记为已解决
// 返回: error 参数为空或批注不存在错误
func (d *WordDocument) ResolveComment(id int, resolved bool) error {
	if d == nil {
		return ErrNilArgument
	}
	for i := range d.Comments {
		if d.Comments[i].ID == id {
			if _, ok := docxIsValidHexParaID(d.Comments[i].ParaID); !ok {
				d.Comments[i].ParaID = docxAllocUniqueCommentParaID(d.Comments)
			}
			d.Comments[i].Done = resolved
			return nil
		}
	}
	return fmt.Errorf("%w: comment %d", ErrNotFound, id)
}

// DeleteComment 按ID删除批注并级联清理线程后代子回复及全文档段落与Run上的批注范围引用
// 入参: id 待删除批注ID
// 返回: error 空文档或批注不存在错误
func (d *WordDocument) DeleteComment(id int) error {
	if d == nil {
		return ErrNilArgument
	}
	rootIdx := -1
	for i := range d.Comments {
		if d.Comments[i].ID == id {
			rootIdx = i
			break
		}
	}
	if rootIdx < 0 {
		return fmt.Errorf("%w: comment %d", ErrNotFound, id)
	}
	removeIDs := map[int]bool{id: true}
	var queue []string
	if pid := strings.TrimSpace(d.Comments[rootIdx].ParaID); pid != "" {
		queue = append(queue, pid)
	}
	for head := 0; head < len(queue); head++ {
		curPID := queue[head]
		for _, c := range d.Comments {
			if !removeIDs[c.ID] && strings.EqualFold(strings.TrimSpace(c.ParentParaID), curPID) {
				removeIDs[c.ID] = true
				if cpid := strings.TrimSpace(c.ParaID); cpid != "" {
					queue = append(queue, cpid)
				}
			}
		}
	}
	kept := d.Comments[:0]
	for _, c := range d.Comments {
		if !removeIDs[c.ID] {
			kept = append(kept, c)
		}
	}
	d.Comments = kept
	for rid := range removeIDs {
		for _, sec := range d.Sections {
			if sec == nil {
				continue
			}
			docxStripCommentIDsFromBlocks(sec.Blocks, rid)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil {
					docxStripCommentIDsFromBlocks(hf.Blocks, rid)
				}
			}
		}
		for i := range d.Footnotes {
			docxStripCommentIDsFromBlocks(d.Footnotes[i].Blocks, rid)
		}
		for i := range d.Endnotes {
			docxStripCommentIDsFromBlocks(d.Endnotes[i].Blocks, rid)
		}
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// AddBookmark 向目标段落（为空时使用最后一节末段）绑定具名书签并登记至文档书签表
// 入参: name 书签名称, targetPara 可选目标段落指针
// 返回: error 空文档或空书签名错误
func (d *WordDocument) AddBookmark(name string, targetPara *WordParagraph) error {
	if d == nil {
		return ErrNilArgument
	}
	name = strings.TrimSpace(name)
	if name == "" {
		return fmt.Errorf("%w: empty bookmark name", ErrInvalidArgument)
	}
	if targetPara == nil {
		sec := d.docxEnsureLastSection()
		for i := len(sec.Blocks) - 1; i >= 0; i-- {
			if docxNormalizeBlockKind(sec.Blocks[i]) == "paragraph" && sec.Blocks[i].Paragraph != nil {
				targetPara = sec.Blocks[i].Paragraph
				break
			}
		}
		if targetPara == nil {
			targetPara = d.AddParagraph(WordParagraph{})
		}
	}
	hasOnPara := false
	for _, bm := range targetPara.Bookmarks {
		if bm == name {
			hasOnPara = true
			break
		}
	}
	if !hasOnPara {
		targetPara.Bookmarks = append(targetPara.Bookmarks, name)
	}
	maxID := 0
	hasDocBM := false
	for _, bm := range d.Bookmarks {
		if v, err := strconv.Atoi(strings.TrimSpace(bm.ID)); err == nil && v > maxID {
			maxID = v
		}
		if bm.Name == name {
			hasDocBM = true
		}
	}
	if !hasDocBM {
		d.Bookmarks = append(d.Bookmarks, WordBookmark{ID: strconv.Itoa(maxID + 1), Name: name})
	}
	return nil
}

// AddCaption 生成带SEQ自动编号域与Caption样式的题注段落并插于目标段落之后（目标为空则追加至末尾）
// 入参: label 题注标签（如"图"/"表"/"Figure"）, text 题注说明文本, targetPara 可选目标段落指针
// 返回: *WordParagraph 新创建的题注段落指针
func (d *WordDocument) AddCaption(label, text string, targetPara *WordParagraph) *WordParagraph {
	if d == nil {
		return nil
	}
	label = strings.TrimSpace(label)
	if label == "" {
		label = "Figure"
	}
	seqCount := 0
	var countSEQ func(blks []WordBlock)
	countSEQ = func(blks []WordBlock) {
		for _, blk := range blks {
			switch docxNormalizeBlockKind(blk) {
			case "paragraph":
				if blk.Paragraph != nil {
					for _, r := range blk.Paragraph.Runs {
						fp := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr))
						if fp.cmd == "SEQ" && len(fp.args) > 0 && strings.EqualFold(strings.TrimSpace(fp.args[0]), label) {
							seqCount++
						}
					}
				}
			case "table":
				if blk.Table != nil {
					for _, row := range blk.Table.Rows {
						for _, cell := range row.Cells {
							countSEQ(cell.Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					countSEQ(blk.SDT.Blocks)
				}
			}
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			countSEQ(sec.Blocks)
		}
	}
	nextNum := strconv.Itoa(seqCount + 1)
	runs := []WordRun{
		{Text: label + " ", FontSize: 9.0, Italic: true},
		{Text: nextNum, FieldInstr: "SEQ " + label + ` \* ARABIC`, FieldFormat: "ARABIC", FontSize: 9.0, Italic: true},
	}
	if text != "" {
		runs = append(runs, WordRun{Text: " " + text, FontSize: 9.0, Italic: true})
	}
	p := WordParagraph{
		StyleID:    "Caption",
		SpaceAfter: 6.0,
		Runs:       runs,
	}
	if targetPara != nil {
		if ins, err := d.InsertParagraphAfter(targetPara, p); err == nil {
			return ins
		}
	}
	return d.AddParagraph(p)
}

// AddCrossReference 向目标段落（为空时新建段落）插入指向指定书签的REF/PAGEREF/NOTEREF交叉引用超链接域
// 入参: bookmark 目标书签名, refType 引用类型("ref"/"pageref"/"noteref"，空串默认"ref"), targetPara 可选目标段落指针
// 返回: error 参数错误
func (d *WordDocument) AddCrossReference(bookmark, refType string, targetPara *WordParagraph) error {
	if d == nil {
		return ErrNilArgument
	}
	bookmark = strings.TrimSpace(bookmark)
	if bookmark == "" {
		return fmt.Errorf("%w: empty bookmark name", ErrInvalidArgument)
	}
	cmd := "REF"
	tok := docxFieldRefPrefix + bookmark + docxFieldTokenSuffix
	switch strings.ToLower(strings.TrimSpace(refType)) {
	case "", "ref":
		cmd = "REF"
		tok = docxFieldRefPrefix + bookmark + docxFieldTokenSuffix
	case "pageref":
		cmd = "PAGEREF"
		tok = docxFieldPageRefPrefix + bookmark + docxFieldTokenSuffix
	case "noteref":
		cmd = "NOTEREF"
		tok = docxFieldNoteRefPrefix + bookmark + docxFieldTokenSuffix
	default:
		return fmt.Errorf("%w: unsupported cross-reference type %q", ErrInvalidArgument, refType)
	}
	if targetPara == nil {
		targetPara = d.AddParagraph(WordParagraph{})
	}
	targetPara.Runs = append(targetPara.Runs, WordRun{
		Text:       tok,
		FieldInstr: cmd + " " + bookmark + ` \h`,
		LinkURI:    "#" + bookmark,
	})
	return nil
}

// AddList 注册或更新WordListDef编号列表定义并返回最终分配的numId
// 入参: def 列表编号定义
// 返回: int 分配的列表ID
func (d *WordDocument) AddList(def WordListDef) int {
	if d == nil {
		return 0
	}
	maxID := 0
	maxAbs := -1
	for _, ld := range d.Lists {
		if ld.ID > maxID {
			maxID = ld.ID
		}
		if ld.HasAbstractID && ld.AbstractID > maxAbs {
			maxAbs = ld.AbstractID
		}
	}
	if def.ID <= 0 {
		def.ID = maxID + 1
	}
	if !def.HasAbstractID {
		def.AbstractID = maxAbs + 1
		def.HasAbstractID = true
	}
	cp := docxCloneListDef(def)
	for i := range d.Lists {
		if d.Lists[i].ID == cp.ID {
			d.Lists[i] = cp
			return cp.ID
		}
	}
	d.Lists = append(d.Lists, cp)
	return cp.ID
}

// RestartList 基于已有列表定义创建共享同一AbstractID且带指定层级StartOverride的新列表实例以重启编号
// 入参: listID 原列表numId, level 需重启的0基层级（0~8）, start 重启起始编号值
// 返回: int 新分配的列表numId, error 空文档、层级越界或原列表不存在错误
func (d *WordDocument) RestartList(listID, level, start int) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	if level < 0 || level >= 9 {
		return 0, fmt.Errorf("%w: list level %d out of range [0,8]", ErrOutOfRange, level)
	}
	srcIdx := -1
	for i := range d.Lists {
		if d.Lists[i].ID == listID {
			srcIdx = i
			break
		}
	}
	if srcIdx < 0 {
		return 0, fmt.Errorf("%w: list %d", ErrNotFound, listID)
	}
	if !d.Lists[srcIdx].HasAbstractID {
		maxAbs := -1
		for _, ld := range d.Lists {
			if ld.HasAbstractID && ld.AbstractID > maxAbs {
				maxAbs = ld.AbstractID
			}
		}
		d.Lists[srcIdx].AbstractID = maxAbs + 1
		d.Lists[srcIdx].HasAbstractID = true
	}
	stVal := start
	clone := docxCloneListDef(d.Lists[srcIdx])
	clone.ID = 0
	clone.Overrides = []WordListLevelOverride{{Level: level, StartOverride: &stVal}}
	return d.AddList(clone), nil
}

// FindStyle 按样式ID（其次按样式Name，大小写不敏感）查找文档样式定义指针
// 入参: id 目标样式ID或名称
// 返回: *WordStyleDef 匹配的样式定义指针，未找到返回nil
func (d *WordDocument) FindStyle(id string) *WordStyleDef {
	if d == nil || strings.TrimSpace(id) == "" {
		return nil
	}
	want := strings.TrimSpace(id)
	for i := range d.Styles {
		if strings.EqualFold(strings.TrimSpace(d.Styles[i].ID), want) {
			return &d.Styles[i]
		}
	}
	for i := range d.Styles {
		if strings.EqualFold(strings.TrimSpace(d.Styles[i].Name), want) {
			return &d.Styles[i]
		}
	}
	return nil
}

// DeleteStyle 按样式ID删除文档样式定义（未找到返回ErrNotFound）
// 入参: id 待删除样式ID
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteStyle(id string) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(id)
	idx := -1
	for i := range d.Styles {
		if strings.EqualFold(strings.TrimSpace(d.Styles[i].ID), want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: style %q", ErrNotFound, id)
	}
	removedID := d.Styles[idx].ID
	d.Styles = append(d.Styles[:idx], d.Styles[idx+1:]...)
	if d.modifiedStyles != nil {
		for k := range d.modifiedStyles {
			if strings.EqualFold(strings.TrimSpace(k), want) {
				delete(d.modifiedStyles, k)
			}
		}
	}
	if d.deletedStyles == nil {
		d.deletedStyles = make(map[string]bool)
	}
	d.deletedStyles[removedID] = true
	return nil
}

// DefaultStyle 返回指定类型（"paragraph"/"character"/"table"/"numbering"）的文档默认样式定义指针
// 入参: styleType 样式类型名（空串默认"paragraph"）
// 返回: *WordStyleDef 默认样式指针，未定义返回nil
func (d *WordDocument) DefaultStyle(styleType string) *WordStyleDef {
	if d == nil {
		return nil
	}
	typ := strings.ToLower(strings.TrimSpace(styleType))
	if typ == "" {
		typ = "paragraph"
	}
	for i := range d.Styles {
		stTyp := strings.ToLower(strings.TrimSpace(d.Styles[i].Type))
		if stTyp == "" {
			stTyp = "paragraph"
		}
		if d.Styles[i].IsDefault && stTyp == typ {
			return &d.Styles[i]
		}
	}
	fallbackID := ""
	switch typ {
	case "paragraph":
		fallbackID = "Normal"
	case "character":
		fallbackID = "DefaultParagraphFont"
	case "table":
		fallbackID = "TableNormal"
	case "numbering":
		fallbackID = "NoList"
	}
	if fallbackID != "" {
		return d.FindStyle(fallbackID)
	}
	return nil
}

// AddSDT 向文档最后一节追加块级内容控件WordSDT并登记至文档SDT索引
// 入参: sdt 内容控件定义
// 返回: *WordSDT 追加后的内容控件指针
func (d *WordDocument) AddSDT(sdt WordSDT) *WordSDT {
	if d == nil {
		return nil
	}
	cp := docxCloneSDT(&sdt)
	if cp.ID == "" {
		cp.ID = docxNextSDTID(d)
	}
	sec := d.docxEnsureLastSection()
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "sdt", SDT: cp})
	d.SDTs = docxCollectAllSDTs(d)
	return cp
}

// FindSDTsByTag 查找文档中全部匹配指定Tag（大小写不敏感）的块级与行内内容控件指针切片
// 入参: tag 目标SDT标签名
// 返回: []*WordSDT 匹配的内容控件切片
func (d *WordDocument) FindSDTsByTag(tag string) []*WordSDT {
	if d == nil || strings.TrimSpace(tag) == "" {
		return nil
	}
	var out []*WordSDT
	seen := make(map[*WordSDT]bool)
	for _, sdt := range docxCollectAllSDTs(d) {
		if sdt != nil && !seen[sdt] && strings.EqualFold(strings.TrimSpace(sdt.Tag), strings.TrimSpace(tag)) {
			seen[sdt] = true
			out = append(out, sdt)
		}
	}
	return out
}

// SetSDTDateByTag 按Tag定位日期内容控件并更新其ISO完整日期与格式化显示文本
// 入参: tag 目标日期SDT标签名, fullDate ISO日期时间字符串
// 返回: error 空文档或未找到错误
func (d *WordDocument) SetSDTDateByTag(tag, fullDate string) error {
	if d == nil {
		return ErrNilArgument
	}
	sdt := d.FindSDTByTag(tag)
	if sdt == nil {
		return fmt.Errorf("%w: sdt tag %q", ErrNotFound, tag)
	}
	sdt.FullDate = strings.TrimSpace(fullDate)
	fmtStr := sdt.DateFormat
	if fmtStr == "" {
		fmtStr = "yyyy-MM-dd"
	}
	disp := docxFormatDateField(sdt.FullDate, fmtStr, false)
	docxSetSDTText(sdt, disp)
	sdt.ShowingPlaceholder = false
	return nil
}

// SetSDTDropdownByTag 按Tag定位下拉列表或组合框内容控件并按值或显示名更新选中文本
// 入参: tag 目标下拉SDT标签名, value 待选中项值或显示文本
// 返回: error 空文档或未找到错误
func (d *WordDocument) SetSDTDropdownByTag(tag, value string) error {
	if d == nil {
		return ErrNilArgument
	}
	sdt := d.FindSDTByTag(tag)
	if sdt == nil {
		return fmt.Errorf("%w: sdt tag %q", ErrNotFound, tag)
	}
	disp := value
	for _, item := range sdt.ListItems {
		if strings.EqualFold(item.Value, value) || strings.EqualFold(item.DisplayText, value) {
			if item.DisplayText != "" {
				disp = item.DisplayText
			} else {
				disp = item.Value
			}
			break
		}
	}
	docxSetSDTText(sdt, disp)
	sdt.ShowingPlaceholder = false
	return nil
}

// SetSDTImageByTag 按Tag定位图片内容控件并将其内容替换为指定图像副本
// 入参: tag 目标图片SDT标签名, img 目标图像对象
// 返回: error 空文档或未找到错误
func (d *WordDocument) SetSDTImageByTag(tag string, img WordImage) error {
	if d == nil {
		return ErrNilArgument
	}
	sdt := d.FindSDTByTag(tag)
	if sdt == nil {
		return fmt.Errorf("%w: sdt tag %q", ErrNotFound, tag)
	}
	icp := docxCloneImage(&img)
	if len(sdt.Blocks) > 0 || len(sdt.Runs) == 0 {
		sdt.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Image: icp}}}}}
		sdt.Runs = nil
	} else {
		sdt.Runs = []WordRun{{Image: icp}}
	}
	sdt.ShowingPlaceholder = false
	return nil
}

// AddRepeatingSectionItem 向匹配Tag的重复节内容控件追加一条新的repeatingSectionItem子条目
// 入参: tag 目标重复节SDT标签名, blocks 新条目的块级内容切片
// 返回: error 空文档或未找到错误
func (d *WordDocument) AddRepeatingSectionItem(tag string, blocks []WordBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	sdt := d.FindSDTByTag(tag)
	if sdt == nil {
		return fmt.Errorf("%w: repeating section sdt tag %q", ErrNotFound, tag)
	}
	item := &WordSDT{
		Type:   "repeatingSectionItem",
		Blocks: docxCloneBlocks(blocks),
	}
	sdt.Blocks = append(sdt.Blocks, WordBlock{Kind: "sdt", SDT: item})
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// SyncSDTsFromCustomXML 将文档中全部带DataBinding的SDT按StoreItemID与增强XPath从CustomXML部件同步值并返回更新数量（支持传true强制覆盖非空已有内容）
// 入参: force 可选布尔参数，传入true时强制用CustomXML覆盖非空现有内容
// 返回: int 实际发生同步更新的SDT数量
func (d *WordDocument) SyncSDTsFromCustomXML(force ...bool) int {
	if d == nil || len(d.CustomXML) == 0 {
		return 0
	}
	forceOverwrite := len(force) > 0 && force[0]
	return docxSyncDocSDTsFromCustomXMLOpts(d, forceOverwrite)
}

// SyncCustomXMLFromSDTs 将文档中全部带DataBinding的非占位符SDT值（含@attr/picture/checkbox/date/repeatingSection）同步写回CustomXML部件并返回更新数量
// 返回: int 实际发生写回更新的CustomXML部件数量
func (d *WordDocument) SyncCustomXMLFromSDTs() int {
	if d == nil || len(d.CustomXML) == 0 {
		return 0
	}
	orig := make([][]byte, len(d.CustomXML))
	for i := range d.CustomXML {
		orig[i] = bytes.Clone(d.CustomXML[i].Data)
	}
	docxSyncCustomXMLFromDoc(d, d.CustomXML)
	updated := 0
	for i := range d.CustomXML {
		if !bytes.Equal(orig[i], d.CustomXML[i].Data) {
			updated++
		}
	}
	return updated
}

// docxWalkFormFieldRuns 遍历文档全部块流、页眉页脚、SDT与形状并回调每个携带FormField的Run指针
// 入参: fn 针对每个含FormField的Run执行的回调，返回false时提前终止遍历
func (d *WordDocument) docxWalkFormFieldRuns(fn func(r *WordRun) bool) {
	if d == nil {
		return
	}
	stopped := false
	var walkBlocks func(blks []WordBlock)
	var walkRuns func(runs []WordRun)
	var walkShape func(sh *WordShape)
	walkRuns = func(runs []WordRun) {
		for i := range runs {
			if stopped {
				return
			}
			if runs[i].FormField != nil {
				if !fn(&runs[i]) {
					stopped = true
					return
				}
			}
			if runs[i].SDT != nil {
				walkRuns(runs[i].SDT.Runs)
				walkBlocks(runs[i].SDT.Blocks)
			}
			if runs[i].Shape != nil {
				walkShape(runs[i].Shape)
			}
		}
	}
	walkShape = func(sh *WordShape) {
		if sh == nil || stopped {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			if stopped {
				return
			}
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph != nil {
					walkRuns(blk.Paragraph.Runs)
				}
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walkBlocks(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					walkBlocks(blk.SDT.Blocks)
					walkRuns(blk.SDT.Runs)
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil || stopped {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
}

// FormFields 返回文档中全部传统表单域WordFormField指针切片
// 返回: []*WordFormField 表单域切片
func (d *WordDocument) FormFields() []*WordFormField {
	if d == nil {
		return nil
	}
	var out []*WordFormField
	d.docxWalkFormFieldRuns(func(r *WordRun) bool {
		out = append(out, r.FormField)
		return true
	})
	return out
}

// FindFormField 按表单域名（大小写不敏感）查找传统表单域指针
// 入参: name 目标表单域名称
// 返回: *WordFormField 匹配的表单域指针，未找到返回nil
func (d *WordDocument) FindFormField(name string) *WordFormField {
	if d == nil || strings.TrimSpace(name) == "" {
		return nil
	}
	var found *WordFormField
	want := strings.TrimSpace(name)
	d.docxWalkFormFieldRuns(func(r *WordRun) bool {
		if strings.EqualFold(strings.TrimSpace(r.FormField.Name), want) {
			found = r.FormField
			return false
		}
		return true
	})
	return found
}

// SetFormFieldText 按表单域名更新FORMTEXT文本值并同步Run显示文本
// 入参: name 目标表单域名, val 新文本值
// 返回: error 空文档或表单域不存在错误
func (d *WordDocument) SetFormFieldText(name, val string) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(name)
	found := false
	d.docxWalkFormFieldRuns(func(r *WordRun) bool {
		if strings.EqualFold(strings.TrimSpace(r.FormField.Name), want) {
			r.FormField.TextValue = val
			r.Text = val
			found = true
			return false
		}
		return true
	})
	if !found {
		return fmt.Errorf("%w: form field %q", ErrNotFound, name)
	}
	return nil
}

// SetFormFieldChecked 按表单域名更新FORMCHECKBOX勾选状态并同步Run显示符号
// 入参: name 目标表单域名, checked 是否勾选
// 返回: error 空文档或表单域不存在错误
func (d *WordDocument) SetFormFieldChecked(name string, checked bool) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(name)
	found := false
	d.docxWalkFormFieldRuns(func(r *WordRun) bool {
		if strings.EqualFold(strings.TrimSpace(r.FormField.Name), want) {
			r.FormField.Checked = checked
			r.Text = docxFormFieldDisplayText(r.FormField)
			found = true
			return false
		}
		return true
	})
	if !found {
		return fmt.Errorf("%w: form field %q", ErrNotFound, name)
	}
	return nil
}

// SetFormFieldDropdown 按表单域名更新FORMDROPDOWN选中项索引并同步Run显示文本
// 入参: name 目标表单域名, idx 目标选中项0基索引
// 返回: error 空文档、表单域不存在或索引越界错误
func (d *WordDocument) SetFormFieldDropdown(name string, idx int) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(name)
	var hitRun *WordRun
	d.docxWalkFormFieldRuns(func(r *WordRun) bool {
		if strings.EqualFold(strings.TrimSpace(r.FormField.Name), want) {
			hitRun = r
			return false
		}
		return true
	})
	if hitRun == nil {
		return fmt.Errorf("%w: form field %q", ErrNotFound, name)
	}
	if idx < 0 || idx >= len(hitRun.FormField.ListEntries) {
		return fmt.Errorf("%w: dropdown index %d out of range [0,%d)", ErrOutOfRange, idx, len(hitRun.FormField.ListEntries))
	}
	hitRun.FormField.SelectedIndex = idx
	hitRun.Text = hitRun.FormField.ListEntries[idx]
	return nil
}

// AddFootnoteBlocks 追加富文本块切片作为脚注并在可选目标段落末尾插入脚注引用，返回新分配的脚注ID
// 入参: blocks 脚注内容块切片, targetPara 可选目标段落指针
// 返回: int 新分配的脚注ID, error 空文档错误
func (d *WordDocument) AddFootnoteBlocks(blocks []WordBlock, targetPara *WordParagraph) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	nextID := 1
	for _, n := range d.Footnotes {
		if n.ID >= nextID {
			nextID = n.ID + 1
		}
	}
	d.Footnotes = append(d.Footnotes, WordNote{
		ID:     nextID,
		Blocks: docxCloneBlocks(blocks),
	})
	if targetPara != nil {
		targetPara.Runs = append(targetPara.Runs, WordRun{FootnoteID: nextID})
	}
	return nextID, nil
}

// AddEndnoteBlocks 追加富文本块切片作为尾注并在可选目标段落末尾插入尾注引用，返回新分配的尾注ID
// 入参: blocks 尾注内容块切片, targetPara 可选目标段落指针
// 返回: int 新分配的尾注ID, error 空文档错误
func (d *WordDocument) AddEndnoteBlocks(blocks []WordBlock, targetPara *WordParagraph) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	nextID := 1
	for _, n := range d.Endnotes {
		if n.ID >= nextID {
			nextID = n.ID + 1
		}
	}
	d.Endnotes = append(d.Endnotes, WordNote{
		ID:     nextID,
		Blocks: docxCloneBlocks(blocks),
	})
	if targetPara != nil {
		targetPara.Runs = append(targetPara.Runs, WordRun{EndnoteID: nextID})
	}
	return nextID, nil
}

// AddCommentBlocks 追加富文本块切片作为批注并与可选目标段落绑定批注范围，返回新分配的批注ID
// 入参: author 批注作者, blocks 批注内容块切片, targetPara 可选目标段落指针
// 返回: int 新分配的批注ID, error 空文档错误
func (d *WordDocument) AddCommentBlocks(author string, blocks []WordBlock, targetPara *WordParagraph) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	nextID := 1
	for _, c := range d.Comments {
		if c.ID >= nextID {
			nextID = c.ID + 1
		}
	}
	initials := ""
	if author != "" {
		initials = string([]rune(author)[0])
	}
	clonedBlocks := docxCloneBlocks(blocks)
	d.Comments = append(d.Comments, WordComment{
		ID:       nextID,
		Author:   author,
		Initials: initials,
		ParaID:   docxAllocUniqueCommentParaID(d.Comments),
		Mentions: docxExtractCommentMentions(clonedBlocks, nil),
		Blocks:   clonedBlocks,
	})
	if targetPara != nil {
		targetPara.CommentIDs = docxAppendUniqueInt(targetPara.CommentIDs, nextID)
	}
	return nextID, nil
}

// PlainText 提取整份文档各节正文的纯文本表示
// 返回: string 文档纯文本
func (d *WordDocument) PlainText() string {
	if d == nil {
		return ""
	}
	var parts []string
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if txt := docxBlocksPlainText(sec.Blocks); txt != "" {
			parts = append(parts, txt)
		}
	}
	return strings.Join(parts, "\n")
}

// AddShape 向文档最后一节追加包含指定矢量形状的段落并返回段落指针
// 入参: sh 待插入矢量形状定义
// 返回: *WordParagraph 新建段落指针
func (d *WordDocument) AddShape(sh WordShape) *WordParagraph {
	if d == nil {
		return nil
	}
	cp := docxCloneShape(&sh)
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{{Shape: cp}},
	})
}

// AddMath 将线性或LaTeX风格公式表达式编译为结构化OMML公式并追加至文档最后一节
// 入参: expr 数学表达式字符串, display true为独立显示公式oMathPara，false为行内公式oMath
// 返回: *WordParagraph 新建段落指针
func (d *WordDocument) AddMath(expr string, display bool) *WordParagraph {
	if d == nil {
		return nil
	}
	mf := NewMathFormulaFromText(expr)
	var raw []byte
	var nd *ommlNode
	if mf != nil {
		nd = mf.resolvedNode()
		if bs, err := mf.MarshalXMLBytes(); err == nil {
			raw = bs
		}
	}
	wm := &MathFormula{
		RawXML:     raw,
		Display:    display,
		node:       nd,
		parsedRaw:  bytes.Clone(raw),
		origRawXML: bytes.Clone(raw),
	}
	if display {
		return d.AddParagraph(WordParagraph{MathPara: wm})
	}
	return d.AddParagraph(WordParagraph{Runs: []WordRun{{Math: wm}}})
}

// InsertParagraphBefore 在指定目标段落之前插入新段落并返回新段落指针（开启TrackRevisions时自动生成w:ins修订）
// 入参: target 目标锚点段落指针, p 待插入段落定义
// 返回: *WordParagraph 新段落指针, error 参数为空或目标段落未找到错误
func (d *WordDocument) InsertParagraphBefore(target *WordParagraph, p WordParagraph) (*WordParagraph, error) {
	if d == nil || target == nil {
		return nil, ErrNilArgument
	}
	cp := docxCloneParagraph(&p)
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		blk := WordBlock{Kind: "paragraph", Paragraph: cp}
		docxMarkBlockInsertedIfUntracked(&blk, author, date, &nextID)
	}
	for _, sec := range d.Sections {
		if sec != nil && docxInsertParaRelative(&sec.Blocks, target, cp, false) {
			return cp, nil
		}
	}
	return nil, fmt.Errorf("%w: target paragraph", ErrNotFound)
}

// InsertParagraphAfter 在指定目标段落之后插入新段落并返回新段落指针（开启TrackRevisions时自动生成w:ins修订）
// 入参: target 目标锚点段落指针, p 待插入段落定义
// 返回: *WordParagraph 新段落指针, error 参数为空或目标段落未找到错误
func (d *WordDocument) InsertParagraphAfter(target *WordParagraph, p WordParagraph) (*WordParagraph, error) {
	if d == nil || target == nil {
		return nil, ErrNilArgument
	}
	cp := docxCloneParagraph(&p)
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		blk := WordBlock{Kind: "paragraph", Paragraph: cp}
		docxMarkBlockInsertedIfUntracked(&blk, author, date, &nextID)
	}
	for _, sec := range d.Sections {
		if sec != nil && docxInsertParaRelative(&sec.Blocks, target, cp, true) {
			return cp, nil
		}
	}
	return nil, fmt.Errorf("%w: target paragraph", ErrNotFound)
}

// SplitParagraph 在指定rune偏移位置将目标段落拆分为前后两段并保留各自Run与段落样式，开启TrackRevisions时生成标准留痕拆分，返回后半段指针
// 入参: target 待拆分目标段落指针, runeOffset 0基rune拆分偏移（范围[0, totalRunes]）
// 返回: *WordParagraph 拆分生成的后半段指针, error 参数为空、越界或目标未找到错误
func (d *WordDocument) SplitParagraph(target *WordParagraph, runeOffset int) (*WordParagraph, error) {
	if d == nil || target == nil {
		return nil, ErrNilArgument
	}
	totalRunes := 0
	for _, r := range target.Runs {
		totalRunes += len([]rune(r.Text))
	}
	if runeOffset < 0 || runeOffset > totalRunes {
		return nil, fmt.Errorf("%w: rune offset %d out of range [0,%d]", ErrOutOfRange, runeOffset, totalRunes)
	}
	var leftRuns, rightRuns []WordRun
	consumed := 0
	splitDone := false
	for _, r := range target.Runs {
		if splitDone {
			rightRuns = append(rightRuns, docxCloneRun(r))
			continue
		}
		rs := []rune(r.Text)
		if consumed+len(rs) < runeOffset {
			leftRuns = append(leftRuns, docxCloneRun(r))
			consumed += len(rs)
			continue
		}
		if consumed+len(rs) == runeOffset {
			leftRuns = append(leftRuns, docxCloneRun(r))
			consumed += len(rs)
			splitDone = true
			continue
		}
		cut := runeOffset - consumed
		if cut > 0 {
			lr := docxCloneRun(r)
			lr.Text = string(rs[:cut])
			leftRuns = append(leftRuns, lr)
		}
		rr := docxCloneRun(r)
		rr.Text = string(rs[cut:])
		rightRuns = append(rightRuns, rr)
		consumed = runeOffset
		splitDone = true
	}
	rightPara := docxCloneParagraph(target)
	rightPara.Bookmarks = nil
	rightPara.Runs = rightRuns
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		delID := nextID
		nextID++
		insID := nextID
		nextID++
		markID := nextID
		nextID++
		trackedLeft := append([]WordRun(nil), leftRuns...)
		for _, rr := range rightRuns {
			dr := docxCloneRun(rr)
			dr.Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
			trackedLeft = append(trackedLeft, dr)
		}
		for i := range rightPara.Runs {
			rightPara.Runs[i].Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
		}
		inserted := docxCloneParagraph(rightPara)
		placed := false
		for _, sec := range d.Sections {
			if sec != nil && docxInsertParaRelative(&sec.Blocks, target, inserted, true) {
				placed = true
				break
			}
		}
		if !placed {
			return nil, fmt.Errorf("%w: target paragraph", ErrNotFound)
		}
		target.Runs = trackedLeft
		if target.MarkRun == nil {
			target.MarkRun = &WordRun{}
		}
		target.MarkRun.Revision = &WordRevision{Type: "ins", ID: markID, Author: author, Date: date}
		return inserted, nil
	}
	inserted, err := d.InsertParagraphAfter(target, *rightPara)
	if err != nil {
		return nil, err
	}
	target.Runs = leftRuns
	return inserted, nil
}

// collectTOCHeadingsWithSpec 按TOC开关规格收集目录条目、自动绑定唯一书签并调用真实排版引擎计算精确页码
// 入参: spec TOC开关规格（支持\o、\t、\f、\n与\c）
// 返回: []docxTOCHeadingEntry 目录条目切片
func (d *WordDocument) collectTOCHeadingsWithSpec(spec docxTOCSwitchSpec) []docxTOCHeadingEntry {
	return d.collectTOCHeadingsWithPages(spec, nil, true)
}

// collectTOCHeadingsWithPages 按TOC开关规格收集目录条目并使用外部预计算页码映射或内部Layout填充精确页码
// 入参: spec TOC开关规格, precomputedPages 可选预计算书签1基页码表, runLayout 无预计算页码时是否调用Layout算页, opts 可选布局ReaderOption
// 返回: []docxTOCHeadingEntry 目录条目切片
func (d *WordDocument) collectTOCHeadingsWithPages(spec docxTOCSwitchSpec, precomputedPages map[string]int, runLayout bool, opts ...ReaderOption) []docxTOCHeadingEntry {
	if d == nil {
		return nil
	}
	styleNameByID := make(map[string]string, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" && st.Name != "" {
			styleNameByID[strings.ToLower(st.ID)] = strings.ToLower(st.Name)
		}
	}
	usedBM := make(map[string]bool, len(d.Bookmarks))
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			usedBM[bm.Name] = true
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			docxCollectBookmarksInBlocks(sec.Blocks, usedBM)
		}
	}
	tocSeq := 10001
	allocBM := func() string {
		for {
			name := "_Toc" + strconv.Itoa(tocSeq)
			tocSeq++
			if !usedBM[name] {
				usedBM[name] = true
				return name
			}
		}
	}
	ensureParaBM := func(p *WordParagraph, fallbackPage int) string {
		for _, existing := range p.Bookmarks {
			if strings.HasPrefix(existing, "_Toc") {
				return existing
			}
		}
		if len(p.Bookmarks) > 0 && p.Bookmarks[0] != "" {
			return p.Bookmarks[0]
		}
		bmName := allocBM()
		p.Bookmarks = append(p.Bookmarks, bmName)
		d.Bookmarks = append(d.Bookmarks, WordBookmark{Name: bmName, Page: max(fallbackPage-1, 0)})
		return bmName
	}
	var entries []docxTOCHeadingEntry
	curPage := 1
	curY := 0.0
	curSeqPrefix := ""
	seqPrefixCount := 0
	scopeWant := strings.ToLower(strings.TrimSpace(spec.bookmarkScope))
	inScope := scopeWant == ""
	paraHasScopeBM := func(p *WordParagraph) bool {
		if scopeWant == "" {
			return true
		}
		for _, bm := range p.Bookmarks {
			if strings.EqualFold(strings.TrimSpace(bm), scopeWant) {
				return true
			}
		}
		for _, r := range p.Runs {
			for _, bm := range r.BookmarkNames {
				if strings.EqualFold(strings.TrimSpace(bm), scopeWant) {
					return true
				}
			}
		}
		return false
	}
	stripCaptionLabel := func(txt, label string) string {
		s := strings.TrimSpace(txt)
		low := strings.ToLower(s)
		llow := strings.ToLower(strings.TrimSpace(label))
		if strings.HasPrefix(low, llow) {
			s = strings.TrimSpace(s[len(label):])
			s = strings.TrimSpace(strings.TrimLeft(s, "0123456789.-:： "))
		}
		return s
	}
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		norm := docxNormalizeSection(*sec)
		pageH := math.Max(144.0, norm.PageHeight-norm.MarginTop-norm.MarginBottom)
		if si > 0 && !strings.EqualFold(sec.SectionType, "continuous") {
			curPage++
			curY = 0
		}
		var walk func(blks []WordBlock)
		walk = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				bk := docxNormalizeBlockKind(*blk)
				if bk == "sdt" && blk.SDT != nil {
					if blk.SDT.isTOC {
						curY += float64(max(len(blk.SDT.Blocks), 1)) * 18.0
						continue
					}
					walk(blk.SDT.Blocks)
					continue
				}
				if bk == "table" && blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walk(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
					estH := float64(max(len(blk.Table.Rows), 1)) * 22.0
					if curY > 0 && curY+estH > pageH {
						curPage++
						curY = 0
					}
					curY += estH
					continue
				}
				if bk == "paragraph" && blk.Paragraph != nil {
					p := blk.Paragraph
					if p.PageBreakBefore && curY > 0 {
						curPage++
						curY = 0
					}
					if spec.seqPrefix != "" {
						for _, r := range p.Runs {
							fp := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr))
							if fp.cmd == "SEQ" && len(fp.args) > 0 && strings.EqualFold(strings.TrimSpace(fp.args[0]), spec.seqPrefix) {
								if _, isC := fp.switches[`\c`]; !isC {
									if rv, hasR := fp.switches[`\r`]; hasR {
										if n, err := strconv.Atoi(strings.TrimSpace(rv)); err == nil {
											seqPrefixCount = n
										}
									} else {
										seqPrefixCount++
									}
								}
								if seqPrefixCount > 0 {
									curSeqPrefix = strconv.Itoa(seqPrefixCount)
								}
							}
						}
					}
					isBareTOC := false
					for _, r := range p.Runs {
						if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
							isBareTOC = true
							break
						}
					}
					matchedScope := inScope || paraHasScopeBM(p)
					if !isBareTOC && matchedScope {
						if spec.seqLabel != "" && docxParagraphHasSEQLabel(p, spec.seqLabel) {
							txt := strings.TrimSpace(docxParagraphPlainText(p))
							if txt != "" {
								bmName := ensureParaBM(p, curPage)
								omit := spec.omitAllPages || (spec.omitPageMin > 0 && 1 >= spec.omitPageMin && 1 <= spec.omitPageMax)
								entries = append(entries, docxTOCHeadingEntry{title: txt, level: 1, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
							}
						}
						if spec.captionNoLabel != "" && docxParagraphHasSEQLabel(p, spec.captionNoLabel) {
							txt := stripCaptionLabel(docxParagraphPlainText(p), spec.captionNoLabel)
							if txt != "" {
								bmName := ensureParaBM(p, curPage)
								omit := spec.omitAllPages || (spec.omitPageMin > 0 && 1 >= spec.omitPageMin && 1 <= spec.omitPageMax)
								entries = append(entries, docxTOCHeadingEntry{title: txt, level: 1, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
							}
						}
						if spec.useTC {
							for _, r := range p.Runs {
								if tcTitle, tcType, tcLvl, tcOmit, ok := docxParseTCField(r.FieldInstr); ok {
									if (spec.tcType == "" || strings.EqualFold(spec.tcType, tcType)) && (spec.tcMaxLevel == 0 || (tcLvl >= max(spec.tcMinLevel, 1) && tcLvl <= spec.tcMaxLevel)) {
										bmName := ensureParaBM(p, curPage)
										omit := tcOmit || spec.omitAllPages || (spec.omitPageMin > 0 && tcLvl >= spec.omitPageMin && tcLvl <= spec.omitPageMax)
										entries = append(entries, docxTOCHeadingEntry{title: tcTitle, level: tcLvl, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
									}
								}
							}
						}
						lvl := 0
						if spec.maxLevel > 0 {
							hl := docxParagraphHeadingLevel(p)
							if hl >= max(spec.minLevel, 1) && hl <= spec.maxLevel {
								lvl = hl
							}
						}
						if lvl == 0 && len(spec.customStyles) > 0 && p.StyleID != "" {
							sidLow := strings.ToLower(strings.TrimSpace(p.StyleID))
							if cl, ok := spec.customStyles[sidLow]; ok {
								lvl = cl
							} else if sName, ok := styleNameByID[sidLow]; ok {
								if cl, ok2 := spec.customStyles[sName]; ok2 {
									lvl = cl
								}
							}
						}
						if lvl >= 1 && lvl <= 9 {
							txt := strings.TrimSpace(docxParagraphPlainText(p))
							if txt != "" {
								bmName := ensureParaBM(p, curPage)
								omit := spec.omitAllPages || (spec.omitPageMin > 0 && lvl >= spec.omitPageMin && lvl <= spec.omitPageMax)
								entries = append(entries, docxTOCHeadingEntry{
									title:     txt,
									level:     lvl,
									bookmark:  bmName,
									page:      curPage,
									seqPrefix: curSeqPrefix,
									omitPage:  omit,
								})
							}
						}
					}
					estH := math.Max(16.0, p.SpaceBefore+p.SpaceAfter+15.0)
					if curY+estH > pageH {
						curPage++
						curY = estH
					} else {
						curY += estH
					}
					for _, r := range p.Runs {
						if r.PageBreak {
							curPage++
							curY = 0
						}
					}
				}
			}
		}
		walk(sec.Blocks)
	}
	if len(entries) > 0 {
		bmPage := precomputedPages
		if bmPage == nil && runLayout {
			layoutDoc := docxCloneDocument(d)
			if _, bms, err := layoutDoc.layoutScenesAndBookmarks(context.Background(), opts...); err == nil {
				bmPage = make(map[string]int, len(bms))
				for _, bm := range bms {
					if bm.Name != "" {
						bmPage[bm.Name] = bm.Page + 1
					}
				}
			}
		}
		if len(bmPage) > 0 {
			for i := range entries {
				if pg, ok := bmPage[entries[i].bookmark]; ok && pg >= 1 {
					entries[i].page = pg
				}
			}
			for i := range d.Bookmarks {
				if pg, ok := bmPage[d.Bookmarks[i].Name]; ok && pg >= 1 {
					d.Bookmarks[i].Page = pg - 1
				}
			}
		}
	}
	return entries
}

// AddTOC 向文档最后一节追加带真实缓存条目的TOC目录SDT块并开启打开时域更新
// 入参: title 目录标题文本, maxLevel 最大收录标题级别，非正数默认3
// 返回: *WordParagraph 目录块末段落指针
func (d *WordDocument) AddTOC(title string, maxLevel int) *WordParagraph {
	if d == nil {
		return nil
	}
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	d.UpdateFieldsOnOpen = true
	sec := d.docxEnsureLastSection()
	availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
	instr := `TOC \o "1-` + strconv.Itoa(maxLevel) + `" \h \z \u`
	spec := docxParseTOCSwitches(instr, maxLevel)
	entries := d.collectTOCHeadingsWithSpec(spec)
	tocBlocks := docxBuildTOCCacheBlocksWithStyles(entries, title, spec, availW, d.Styles)
	sdt := &WordSDT{
		Tag:              "TOC",
		Alias:            "Table of Contents",
		Type:             "docPartObj",
		Blocks:           tocBlocks,
		TOCInstr:         instr,
		isTOC:            true,
		tocAutoGenerated: true,
		tocTitle:         title,
		tocMaxLvl:        maxLevel,
	}
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "sdt", SDT: sdt})
	d.SDTs = append(d.SDTs, sdt)
	if len(sdt.Blocks) > 0 && sdt.Blocks[len(sdt.Blocks)-1].Paragraph != nil {
		return sdt.Blocks[len(sdt.Blocks)-1].Paragraph
	}
	return nil
}

// UpdateTOC 刷新文档中全部TOC目录内容控件与裸TOC域的标题、书签超链接与真实排版页码缓存
// 入参: maxLevel 最大收录标题级别，非正数沿用各TOC自身配置与域开关
func (d *WordDocument) UpdateTOC(maxLevel int) {
	d.updateTOCWithPages(maxLevel, nil, true)
}

// updateTOCWithPages 使用预计算页码或实时排版刷新文档中全部TOC内容控件与裸TOC域并返回目录页码签名
// 入参: maxLevel 最大收录标题级别, precomputedPages 可选预计算书签页码表, runLayout 无预计算页码时是否调用Layout, opts 可选布局ReaderOption
// 返回: string 目录页码签名摘要
func (d *WordDocument) updateTOCWithPages(maxLevel int, precomputedPages map[string]int, runLayout bool, opts ...ReaderOption) string {
	return d.updateTOCInternal(maxLevel, precomputedPages, runLayout, false, false, opts...)
}

// updateTOCInternal 执行TOC内容控件与独立TOC域的刷新并按需保留已有缓存条目
// 入参: maxLevel 最大收录标题级别, precomputedPages 可选预计算书签页码表, runLayout 是否触发Layout, preserveCacheOnEmpty 无匹配标题时是否保留已有缓存条目, keepUserCache 是否原样保留非库内生成且已有缓存条目的目录内容控件, opts 可选布局ReaderOption
// 返回: string 目录页码签名摘要
func (d *WordDocument) updateTOCInternal(maxLevel int, precomputedPages map[string]int, runLayout, preserveCacheOnEmpty, keepUserCache bool, opts ...ReaderOption) string {
	if d == nil {
		return ""
	}
	var sig strings.Builder
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		newBlocks := make([]WordBlock, 0, len(sec.Blocks))
		for i := 0; i < len(sec.Blocks); i++ {
			blk := sec.Blocks[i]
			bk := docxNormalizeBlockKind(blk)
			if bk == "sdt" && docxIsTOCSDT(blk.SDT) {
				if keepUserCache && maxLevel <= 0 && !blk.SDT.tocAutoGenerated && docxTOCBlocksHaveCachedContent(blk.SDT.Blocks, blk.SDT.tocTitle) {
					newBlocks = append(newBlocks, blk)
					continue
				}
				lvl := maxLevel
				if lvl <= 0 {
					lvl = blk.SDT.tocMaxLvl
				}
				if lvl <= 0 {
					lvl = 3
				}
				if lvl > 9 {
					lvl = 9
				}
				instr := strings.TrimSpace(blk.SDT.TOCInstr)
				if maxLevel > 0 {
					instr = docxUpdateTOCInstrMaxLevel(instr, lvl)
					blk.SDT.TOCInstr = instr
					blk.SDT.tocMaxLvl = lvl
				} else if instr == "" {
					instr = `TOC \o "1-` + strconv.Itoa(lvl) + `" \h \z \u`
				}
				spec := docxParseTOCSwitches(instr, lvl)
				entries := d.collectTOCHeadingsWithPages(spec, precomputedPages, runLayout, opts...)
				if len(entries) == 0 && preserveCacheOnEmpty && docxTOCBlocksHaveCachedContent(blk.SDT.Blocks, blk.SDT.tocTitle) {
					newBlocks = append(newBlocks, blk)
					continue
				}
				for _, ent := range entries {
					sig.WriteString(ent.bookmark)
					sig.WriteByte('=')
					sig.WriteString(strconv.Itoa(ent.page))
					sig.WriteByte(';')
				}
				blk.SDT.Blocks = docxBuildTOCCacheBlocksWithStyles(entries, blk.SDT.tocTitle, spec, availW, d.Styles)
				newBlocks = append(newBlocks, blk)
				continue
			}
			if bk == "paragraph" && blk.Paragraph != nil {
				bareInstr := ""
				for _, r := range blk.Paragraph.Runs {
					if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
						bareInstr = strings.TrimSpace(r.FieldInstr)
						break
					}
				}
				if bareInstr != "" {
					endIdx := i
					for j := i + 1; j < len(sec.Blocks); j++ {
						if docxNormalizeBlockKind(sec.Blocks[j]) != "paragraph" || sec.Blocks[j].Paragraph == nil {
							break
						}
						sid := strings.ToUpper(sec.Blocks[j].Paragraph.StyleID)
						hasEnd := false
						for _, r := range sec.Blocks[j].Paragraph.Runs {
							if r.tocFieldRole == "end" {
								hasEnd = true
								break
							}
						}
						if strings.HasPrefix(sid, "TOC") || hasEnd {
							endIdx = j
							if hasEnd {
								break
							}
							continue
						}
						break
					}
					if keepUserCache && maxLevel <= 0 && docxTOCBlocksHaveCachedContent(sec.Blocks[i:endIdx+1], "") {
						newBlocks = append(newBlocks, sec.Blocks[i:endIdx+1]...)
						i = endIdx
						continue
					}
					if maxLevel > 0 {
						bareInstr = docxUpdateTOCInstrMaxLevel(bareInstr, maxLevel)
					}
					spec := docxParseTOCSwitches(bareInstr, maxLevel)
					entries := d.collectTOCHeadingsWithPages(spec, precomputedPages, runLayout, opts...)
					if len(entries) == 0 && preserveCacheOnEmpty && docxTOCBlocksHaveCachedContent(sec.Blocks[i:endIdx+1], "") {
						newBlocks = append(newBlocks, sec.Blocks[i:endIdx+1]...)
						i = endIdx
						continue
					}
					for _, ent := range entries {
						sig.WriteString(ent.bookmark)
						sig.WriteByte('=')
						sig.WriteString(strconv.Itoa(ent.page))
						sig.WriteByte(';')
					}
					tocBlks := docxBuildTOCCacheBlocksWithStyles(entries, "", spec, availW, d.Styles)
					newBlocks = append(newBlocks, tocBlks...)
					i = endIdx
					continue
				}
			}
			newBlocks = append(newBlocks, blk)
		}
		sec.Blocks = newBlocks
	}
	return sig.String()
}

// AddField 向文档最后一节追加带标准复杂域指令与缓存显示文本的段落并返回指针
// 入参: instr 域指令文本, display 缓存显示文本
// 返回: *WordParagraph 追加后的段落指针
func (d *WordDocument) AddField(instr, display string) *WordParagraph {
	if d == nil {
		return nil
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Text:       display,
				FieldInstr: strings.TrimSpace(instr),
			},
		},
	})
}

// SetHeaderText 设置当前节常规页眉纯文本内容（设置"default"/"first"/"even"富块页眉请使用SetSectionHeader或WordSection.SetHeader）
// 入参: text 页眉纯文本
func (d *WordDocument) SetHeaderText(text string) {
	if d == nil {
		return
	}
	sec := d.docxEnsureLastSection()
	sec.Header = &WordHeaderFooter{
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Align: "center",
					Runs:  []WordRun{{Text: text, FontSize: 9.0}},
				},
			},
		},
	}
}

// SetFooterText 设置当前节常规页脚纯文本内容（设置"default"/"first"/"even"富块页脚请使用SetSectionFooter或WordSection.SetFooter）
// 入参: text 页脚纯文本
func (d *WordDocument) SetFooterText(text string) {
	if d == nil {
		return
	}
	sec := d.docxEnsureLastSection()
	sec.Footer = &WordHeaderFooter{
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Align: "center",
					Runs:  []WordRun{{Text: text, FontSize: 9.0}},
				},
			},
		},
	}
}

// SetWatermark 在文档所有节页眉背景层设置文字水印（支持斜向、水平与平铺多行列）或图片水印（支持冲蚀与缩放）
// 入参: opts 水印配置项
func (d *WordDocument) SetWatermark(opts WordWatermarkOptions) {
	if d == nil {
		return
	}
	if opts.Image == nil && opts.Text == "" {
		return
	}
	if len(d.Sections) == 0 {
		d.docxEnsureLastSection()
	}
	d.ClearWatermark()
	seen := make(map[*WordHeaderFooter]bool)
	attach := func(sec *WordSection, slot **WordHeaderFooter) {
		wmBlk := docxBuildWatermarkBlock(sec, opts)
		if *slot == nil {
			*slot = &WordHeaderFooter{Blocks: []WordBlock{wmBlk}}
			seen[*slot] = true
			return
		}
		if seen[*slot] {
			return
		}
		seen[*slot] = true
		(*slot).Blocks = append([]WordBlock{wmBlk}, (*slot).Blocks...)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		attach(sec, &sec.Header)
		if sec.DifferentFirst || sec.FirstHeader != nil {
			attach(sec, &sec.FirstHeader)
		}
		if sec.DifferentOddEven || sec.EvenHeader != nil {
			attach(sec, &sec.EvenHeader)
		}
	}
}

// ClearWatermark 清除文档全部节及首页/偶数页页眉中的文字水印与图片水印对象
func (d *WordDocument) ClearWatermark() {
	if d == nil {
		return
	}
	seen := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.FirstHeader, sec.EvenHeader} {
			if hf != nil && !seen[hf] {
				seen[hf] = true
				hf.Blocks = docxStripWatermarkBlocks(hf.Blocks)
			}
		}
	}
}

// ExecuteMailMerge 按记录切片执行标准邮件合并，将全部MERGEFIELD/ADDRESSBLOCK/GREETINGLINE域替换为对应记录值并在记录间插入分节符生成新文档，支持可选WordMailMergeOptions
// 入参: records 待合并的数据记录切片，每条记录为字段名至字段值的映射, opts 可选清理策略与单字段回调配置
// 返回: *WordDocument 合并生成的新文档实例, error 空文档错误
func (d *WordDocument) ExecuteMailMerge(records []map[string]string, opts ...WordMailMergeOptions) (*WordDocument, error) {
	return d.ExecuteMailMergeContext(context.Background(), records, opts...)
}

// ExecuteMailMergeContext 携带上下文按记录切片执行标准邮件合并并在记录间插入分节符生成新文档，支持统一WordMailMergeOptions
// 入参: ctx 取消上下文，nil采用Background, records 待合并的数据记录切片, opts 可选清理策略与单字段回调配置
// 返回: *WordDocument 合并生成的新文档实例, error 空文档或取消错误
func (d *WordDocument) ExecuteMailMergeContext(ctx context.Context, records []map[string]string, opts ...WordMailMergeOptions) (*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(records) == 0 {
		return docxCloneDocument(d), nil
	}
	useUnified := len(opts) > 0 || docxDocHasSpecialMailMergeFields(d)
	out := docxCloneDocument(d)
	out.Sections = nil
	out.SDTs = nil
	out.Comments = nil
	out.Footnotes = nil
	out.Endnotes = nil
	out.Bookmarks = nil
	for ri, rec := range records {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		var partDoc *WordDocument
		if useUnified {
			data := make(map[string]any, len(rec))
			for k, v := range rec {
				data[k] = v
			}
			var err error
			partDoc, err = d.executeMailMergeWithRegionsContext(ctx, data, ri+1, ri+1, opts...)
			if err != nil {
				return nil, err
			}
		} else {
			partDoc = docxCloneDocument(d)
			seenHF := make(map[*WordHeaderFooter]bool)
			for _, sec := range partDoc.Sections {
				if sec == nil {
					continue
				}
				docxMergeFieldsInBlocks(sec.Blocks, rec)
				for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
					if hf != nil && !seenHF[hf] {
						seenHF[hf] = true
						docxMergeFieldsInBlocks(hf.Blocks, rec)
					}
				}
			}
			for i := range partDoc.Comments {
				docxMergeFieldsInBlocks(partDoc.Comments[i].Blocks, rec)
			}
			for i := range partDoc.Footnotes {
				docxMergeFieldsInBlocks(partDoc.Footnotes[i].Blocks, rec)
			}
			for i := range partDoc.Endnotes {
				docxMergeFieldsInBlocks(partDoc.Endnotes[i].Blocks, rec)
			}
		}
		if ri == 0 {
			for _, sec := range partDoc.Sections {
				if sec != nil {
					out.Sections = append(out.Sections, sec)
				}
			}
			out.Footnotes = append(out.Footnotes, partDoc.Footnotes...)
			out.Endnotes = append(out.Endnotes, partDoc.Endnotes...)
			out.Comments = append(out.Comments, partDoc.Comments...)
			out.Bookmarks = append(out.Bookmarks, partDoc.Bookmarks...)
		} else {
			docxMergeDocContent(out, partDoc, nil, true)
		}
	}
	out.SDTs = docxCollectAllSDTs(out)
	return out, nil
}

// ExecuteMailMergeWithRegions 按结构化层次数据执行支持嵌套TableStart/TableEnd区域循环、Image图片合并、NEXT/NEXTIF/SKIPIF/MERGEREC/MERGESEQ、嵌套IF与格式开关的高级邮件合并
// 入参: data 顶层字段及嵌套区域记录切片映射, opts 可选清理策略与单字段回调配置
// 返回: *WordDocument 合并生成的新文档实例, error 空文档错误
func (d *WordDocument) ExecuteMailMergeWithRegions(data map[string]any, opts ...WordMailMergeOptions) (*WordDocument, error) {
	return d.ExecuteMailMergeWithRegionsContext(context.Background(), data, opts...)
}

// ExecuteMailMergeWithRegionsContext 携带上下文按结构化层次数据执行支持区域循环、嵌套组合形状、VML文本框与内嵌图表替换的高级邮件合并
// 入参: ctx 取消上下文，nil采用Background, data 顶层字段及嵌套区域记录切片映射, opts 可选清理策略与单字段回调配置
// 返回: *WordDocument 合并生成的新文档实例, error 空文档或取消错误
func (d *WordDocument) ExecuteMailMergeWithRegionsContext(ctx context.Context, data map[string]any, opts ...WordMailMergeOptions) (*WordDocument, error) {
	return d.executeMailMergeWithRegionsContext(ctx, data, 1, 1, opts...)
}

// executeMailMergeWithRegionsContext 携带上下文与显式1基记录序号执行区域邮件合并
// 入参: ctx 取消上下文，nil采用Background, data 顶层字段及嵌套区域记录切片映射, recIdx 1基MERGEREC记录序号, seqIdx 1基MERGESEQ记录序号, opts 可选清理策略与单字段回调配置
// 返回: *WordDocument 合并生成的新文档实例, error 空文档或取消错误
func (d *WordDocument) executeMailMergeWithRegionsContext(ctx context.Context, data map[string]any, recIdx, seqIdx int, opts ...WordMailMergeOptions) (*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if recIdx <= 0 {
		recIdx = 1
	}
	if seqIdx <= 0 {
		seqIdx = 1
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var opt WordMailMergeOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	out := docxCloneDocument(d)
	if data == nil {
		data = map[string]any{}
	}
	lookupAny := func(scope map[string]any, name string) (any, bool) {
		if v, ok := scope[name]; ok {
			return v, true
		}
		for k, v := range scope {
			if strings.EqualFold(k, name) {
				return v, true
			}
		}
		return nil, false
	}
	toRegionRecords := func(v any) ([]map[string]any, bool) {
		if v == nil {
			return nil, false
		}
		switch s := v.(type) {
		case []map[string]any:
			return s, true
		case []map[string]string:
			res := make([]map[string]any, len(s))
			for i, m := range s {
				nm := make(map[string]any, len(m))
				for k, val := range m {
					nm[k] = val
				}
				res[i] = nm
			}
			return res, true
		case []any:
			res := make([]map[string]any, 0, len(s))
			for _, elem := range s {
				if m, ok := elem.(map[string]any); ok {
					res = append(res, m)
				} else if ms, ok := elem.(map[string]string); ok {
					nm := make(map[string]any, len(ms))
					for k, val := range ms {
						nm[k] = val
					}
					res = append(res, nm)
				}
			}
			return res, true
		}
		return nil, false
	}
	mergeScope := func(parent, child map[string]any) map[string]any {
		m := make(map[string]any, len(parent)+len(child))
		for k, v := range parent {
			m[k] = v
		}
		for k, v := range child {
			m[k] = v
		}
		return m
	}
	formatAnyValue := func(v any, fp docxFieldParsed) string {
		if v == nil {
			return ""
		}
		var s string
		formattedNum := false
		if numFmt, ok := fp.switches[`\#`]; ok && numFmt != "" {
			switch n := v.(type) {
			case int:
				s = docxFormatFormulaNumber(float64(n), numFmt)
				formattedNum = true
			case int64:
				s = docxFormatFormulaNumber(float64(n), numFmt)
				formattedNum = true
			case float64:
				s = docxFormatFormulaNumber(n, numFmt)
				formattedNum = true
			case float32:
				s = docxFormatFormulaNumber(float64(n), numFmt)
				formattedNum = true
			case string:
				if f, ok2 := docxExtractCellNumeric(n); ok2 {
					s = docxFormatFormulaNumber(f, numFmt)
					formattedNum = true
				}
			}
		}
		if !formattedNum {
			s = fmt.Sprint(v)
			if dtFmt, ok := fp.switches[`\@`]; ok && dtFmt != "" {
				s = docxFormatDateField(s, dtFmt, false)
			}
		}
		if txtFmt, ok := fp.switches[`\*`]; ok && txtFmt != "" {
			s = docxApplyFieldFormat(s, txtFmt)
		}
		if s != "" {
			if pfx, ok := fp.switches[`\b`]; ok {
				s = pfx + s
			}
			if sfx, ok := fp.switches[`\f`]; ok {
				s = s + sfx
			}
		}
		return s
	}
	imageFromAny := func(v any) *WordImage {
		switch iv := v.(type) {
		case *WordImage:
			return docxCloneImage(iv)
		case WordImage:
			return docxCloneImage(&iv)
		case []byte:
			if len(iv) == 0 {
				return nil
			}
			img := &WordImage{Data: bytes.Clone(iv), Format: baseimg.Detect(iv)}
			if info, err := baseimg.Probe(iv); err == nil && info.Width > 0 && info.Height > 0 {
				img.Width = float64(info.Width) * 72.0 / 96.0
				img.Height = float64(info.Height) * 72.0 / 96.0
			} else {
				img.Width = 120
				img.Height = 90
			}
			return img
		}
		return nil
	}
	regionMarkerInInstr := func(instr string) (kind, name string) {
		fp := docxParseFieldInstruction(strings.TrimSpace(instr))
		if fp.cmd != "MERGEFIELD" || len(fp.args) == 0 {
			return "", ""
		}
		arg := strings.TrimSpace(fp.args[0])
		low := strings.ToLower(arg)
		if strings.HasPrefix(low, "tablestart:") {
			return "start", strings.TrimSpace(arg[len("TableStart:"):])
		}
		if strings.HasPrefix(low, "tableend:") {
			return "end", strings.TrimSpace(arg[len("TableEnd:"):])
		}
		return "", ""
	}
	type regionMarker struct {
		kind string
		name string
	}
	var collectMarkersInRuns func(runs []WordRun, out *[]regionMarker)
	var collectMarkersInBlocks func(blks []WordBlock, out *[]regionMarker)
	collectMarkersInRuns = func(runs []WordRun, out *[]regionMarker) {
		for _, r := range runs {
			if k, nm := regionMarkerInInstr(r.FieldInstr); k != "" && nm != "" {
				*out = append(*out, regionMarker{kind: k, name: nm})
			}
			if r.SDT != nil {
				collectMarkersInRuns(r.SDT.Runs, out)
				collectMarkersInBlocks(r.SDT.Blocks, out)
			}
		}
	}
	collectMarkersInBlocks = func(blks []WordBlock, out *[]regionMarker) {
		for _, blk := range blks {
			bk := docxNormalizeBlockKind(blk)
			if bk == "paragraph" && blk.Paragraph != nil {
				collectMarkersInRuns(blk.Paragraph.Runs, out)
			} else if bk == "sdt" && blk.SDT != nil {
				collectMarkersInRuns(blk.SDT.Runs, out)
				collectMarkersInBlocks(blk.SDT.Blocks, out)
			}
		}
	}
	findRegionMarkerInBlocks := func(blks []WordBlock, wantKind string, skipped map[string]bool) (string, bool) {
		var markers []regionMarker
		collectMarkersInBlocks(blks, &markers)
		for _, m := range markers {
			if m.kind == wantKind && m.name != "" {
				if wantKind == "start" && skipped != nil && skipped[strings.ToLower(strings.TrimSpace(m.name))] {
					continue
				}
				return m.name, true
			}
		}
		return "", false
	}
	findMatchingRegionEndInBlocks := func(blks []WordBlock, startIdx int, regName string) int {
		depth := 0
		for j := startIdx; j < len(blks); j++ {
			var markers []regionMarker
			collectMarkersInBlocks([]WordBlock{blks[j]}, &markers)
			for _, m := range markers {
				if !strings.EqualFold(m.name, regName) {
					continue
				}
				if m.kind == "start" {
					depth++
				} else if m.kind == "end" {
					if depth > 0 {
						depth--
					}
					if depth == 0 {
						return j
					}
				}
			}
		}
		return -1
	}
	rowFirstStartMarker := func(row *WordTableRow, skipped map[string]bool) (string, bool) {
		for ci := range row.Cells {
			if nm, ok := findRegionMarkerInBlocks(row.Cells[ci].Blocks, "start", skipped); ok {
				return nm, true
			}
		}
		return "", false
	}
	findMatchingRegionEndInRows := func(rows []WordTableRow, startRow int, regName string) int {
		depth := 0
		for j := startRow; j < len(rows); j++ {
			for ci := range rows[j].Cells {
				var markers []regionMarker
				collectMarkersInBlocks(rows[j].Cells[ci].Blocks, &markers)
				for _, m := range markers {
					if !strings.EqualFold(m.name, regName) {
						continue
					}
					if m.kind == "start" {
						depth++
					} else if m.kind == "end" {
						if depth > 0 {
							depth--
						}
						if depth == 0 {
							return j
						}
					}
				}
			}
		}
		return -1
	}
	var stripOneMarkerInRuns func(runs []WordRun, wantKind, regionName string, fromEnd bool) ([]WordRun, bool)
	var stripOneMarkerInBlocks func(blks []WordBlock, wantKind, regionName string, fromEnd bool) bool
	stripOneMarkerInRuns = func(runs []WordRun, wantKind, regionName string, fromEnd bool) ([]WordRun, bool) {
		if fromEnd {
			for i := len(runs) - 1; i >= 0; i-- {
				if runs[i].SDT != nil {
					if stripOneMarkerInBlocks(runs[i].SDT.Blocks, wantKind, regionName, true) {
						return runs, true
					}
					var stripped bool
					runs[i].SDT.Runs, stripped = stripOneMarkerInRuns(runs[i].SDT.Runs, wantKind, regionName, true)
					if stripped {
						return runs, true
					}
				}
				if k, nm := regionMarkerInInstr(runs[i].FieldInstr); k == wantKind && strings.EqualFold(nm, regionName) {
					return append(runs[:i], runs[i+1:]...), true
				}
			}
			return runs, false
		}
		for i := 0; i < len(runs); i++ {
			if k, nm := regionMarkerInInstr(runs[i].FieldInstr); k == wantKind && strings.EqualFold(nm, regionName) {
				return append(runs[:i], runs[i+1:]...), true
			}
			if runs[i].SDT != nil {
				var stripped bool
				runs[i].SDT.Runs, stripped = stripOneMarkerInRuns(runs[i].SDT.Runs, wantKind, regionName, false)
				if stripped {
					return runs, true
				}
				if stripOneMarkerInBlocks(runs[i].SDT.Blocks, wantKind, regionName, false) {
					return runs, true
				}
			}
		}
		return runs, false
	}
	stripOneMarkerInBlocks = func(blks []WordBlock, wantKind, regionName string, fromEnd bool) bool {
		if fromEnd {
			for bi := len(blks) - 1; bi >= 0; bi-- {
				bk := docxNormalizeBlockKind(blks[bi])
				if bk == "paragraph" && blks[bi].Paragraph != nil {
					var stripped bool
					blks[bi].Paragraph.Runs, stripped = stripOneMarkerInRuns(blks[bi].Paragraph.Runs, wantKind, regionName, true)
					if stripped {
						return true
					}
				} else if bk == "sdt" && blks[bi].SDT != nil {
					if stripOneMarkerInBlocks(blks[bi].SDT.Blocks, wantKind, regionName, true) {
						return true
					}
					var stripped bool
					blks[bi].SDT.Runs, stripped = stripOneMarkerInRuns(blks[bi].SDT.Runs, wantKind, regionName, true)
					if stripped {
						return true
					}
				}
			}
			return false
		}
		for bi := 0; bi < len(blks); bi++ {
			bk := docxNormalizeBlockKind(blks[bi])
			if bk == "paragraph" && blks[bi].Paragraph != nil {
				var stripped bool
				blks[bi].Paragraph.Runs, stripped = stripOneMarkerInRuns(blks[bi].Paragraph.Runs, wantKind, regionName, false)
				if stripped {
					return true
				}
			} else if bk == "sdt" && blks[bi].SDT != nil {
				var stripped bool
				blks[bi].SDT.Runs, stripped = stripOneMarkerInRuns(blks[bi].SDT.Runs, wantKind, regionName, false)
				if stripped {
					return true
				}
				if stripOneMarkerInBlocks(blks[bi].SDT.Blocks, wantKind, regionName, false) {
					return true
				}
			}
		}
		return false
	}
	stripOuterRegionMarkersInRows := func(rows []WordTableRow, regionName string) {
		if len(rows) == 0 {
			return
		}
		for ci := range rows[0].Cells {
			if stripOneMarkerInBlocks(rows[0].Cells[ci].Blocks, "start", regionName, false) {
				break
			}
		}
		last := len(rows) - 1
		for ci := len(rows[last].Cells) - 1; ci >= 0; ci-- {
			if stripOneMarkerInBlocks(rows[last].Cells[ci].Blocks, "end", regionName, true) {
				break
			}
		}
	}
	stripOuterRegionMarkersInBlocks := func(blks []WordBlock, regionName string) {
		stripOneMarkerInBlocks(blks, "start", regionName, false)
		stripOneMarkerInBlocks(blks, "end", regionName, true)
	}
	var resolveInlineExprDepth func(expr string, scope map[string]any, recIdx, seqIdx int, escapeQuoted bool) string
	resolveInlineExprDepth = func(expr string, scope map[string]any, recIdx, seqIdx int, escapeQuoted bool) string {
		if !strings.ContainsRune(expr, '{') {
			return expr
		}
		var out strings.Builder
		pos := 0
		inQuote := false
		advanceQuote := func(seg string) {
			for i := 0; i < len(seg); i++ {
				if seg[i] == '\\' && i+1 < len(seg) && (seg[i+1] == '"' || seg[i+1] == '\\') {
					i++
					continue
				}
				if seg[i] == '"' {
					inQuote = !inQuote
				}
			}
		}
		for pos < len(expr) {
			rel := strings.IndexByte(expr[pos:], '{')
			if rel < 0 {
				out.WriteString(expr[pos:])
				break
			}
			idx := pos + rel
			end := docxFindMatchingBrace(expr, idx)
			if end < 0 {
				out.WriteString(expr[pos:])
				break
			}
			seg := expr[pos:idx]
			advanceQuote(seg)
			out.WriteString(seg)
			inner := strings.TrimSpace(expr[idx+1 : end])
			inner = resolveInlineExprDepth(inner, scope, recIdx, seqIdx, true)
			fp := docxParseFieldInstruction(inner)
			rep := ""
			switch fp.cmd {
			case "MERGEFIELD":
				if len(fp.args) > 0 {
					if v, ok := lookupAny(scope, fp.args[0]); ok {
						rep = formatAnyValue(v, fp)
					}
				}
			case "MERGEREC":
				rep = strconv.Itoa(recIdx)
			case "MERGESEQ":
				rep = strconv.Itoa(seqIdx)
			case "IF":
				if res, ok := docxEvalIfField(fp.args); ok {
					rep = res
				}
			}
			if escapeQuoted && inQuote {
				rep = strings.ReplaceAll(strings.ReplaceAll(rep, `\`, `\\`), `"`, `\"`)
			}
			out.WriteString(rep)
			pos = end + 1
		}
		return out.String()
	}
	resolveInlineExpr := func(expr string, scope map[string]any, recIdx, seqIdx int) string {
		return resolveInlineExprDepth(expr, scope, recIdx, seqIdx, false)
	}
	evalCondArgs := func(args []string, scope map[string]any, recIdx, seqIdx int) (bool, bool) {
		if len(args) < 3 {
			return false, false
		}
		lhs := resolveInlineExpr(args[0], scope, recIdx, seqIdx)
		rhs := resolveInlineExpr(args[2], scope, recIdx, seqIdx)
		if v, ok := lookupAny(scope, lhs); ok {
			lhs = fmt.Sprint(v)
		}
		if v, ok := lookupAny(scope, rhs); ok {
			rhs = fmt.Sprint(v)
		}
		return docxEvalIfCond(lhs, args[1], rhs)
	}
	cloneSkippedWith := func(skipped map[string]bool, name string) map[string]bool {
		next := make(map[string]bool, len(skipped)+1)
		for k, v := range skipped {
			next[k] = v
		}
		next[strings.ToLower(strings.TrimSpace(name))] = true
		return next
	}
	var processBlocks func(blks []WordBlock, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool) []WordBlock
	var processTable func(tbl *WordTable, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool)
	processTable = func(tbl *WordTable, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool) {
		if tbl == nil {
			return
		}
		var newRows []WordTableRow
		for ri := 0; ri < len(tbl.Rows); {
			regName, hasStart := rowFirstStartMarker(&tbl.Rows[ri], skipped)
			if hasStart {
				endRi := findMatchingRegionEndInRows(tbl.Rows, ri, regName)
				if endRi >= ri {
					rawVal, found := lookupAny(scope, regName)
					recs, isList := toRegionRecords(rawVal)
					if !found || !isList || len(recs) == 0 {
						if !opt.Cleanup.RemoveUnusedRegions {
							nextSkip := cloneSkippedWith(skipped, regName)
							keptTpl := make([]WordTableRow, 0, endRi-ri+1)
							for j := ri; j <= endRi; j++ {
								keptTpl = append(keptTpl, *docxCloneTableRow(&tbl.Rows[j]))
							}
							subTbl := &WordTable{Rows: keptTpl}
							processTable(subTbl, scope, recIdx, seqIdx, nextSkip)
							newRows = append(newRows, subTbl.Rows...)
						}
						ri = endRi + 1
						continue
					}
					seqNo := 0
					for rIdx := 0; rIdx < len(recs); rIdx++ {
						childScope := mergeScope(scope, recs[rIdx])
						skipCur := false
						advanceNext := false
						var tplRows []WordTableRow
						for j := ri; j <= endRi; j++ {
							tplRows = append(tplRows, *docxCloneTableRow(&tbl.Rows[j]))
						}
						stripOuterRegionMarkersInRows(tplRows, regName)
						for j := range tplRows {
							for ci := range tplRows[j].Cells {
								for _, cb := range tplRows[j].Cells[ci].Blocks {
									if docxNormalizeBlockKind(cb) == "paragraph" && cb.Paragraph != nil {
										for _, run := range cb.Paragraph.Runs {
											fp := docxParseFieldInstruction(strings.TrimSpace(run.FieldInstr))
											if fp.cmd == "SKIPIF" {
												if cond, ok := evalCondArgs(fp.args, childScope, rIdx+1, seqNo+1); ok && cond {
													skipCur = true
												}
											} else if fp.cmd == "NEXT" {
												advanceNext = true
											} else if fp.cmd == "NEXTIF" {
												if cond, ok := evalCondArgs(fp.args, childScope, rIdx+1, seqNo+1); ok && cond {
													advanceNext = true
												}
											}
										}
									}
								}
							}
						}
						if skipCur {
							continue
						}
						seqNo++
						subTbl := &WordTable{Rows: tplRows}
						processTable(subTbl, childScope, rIdx+1, seqNo, skipped)
						newRows = append(newRows, subTbl.Rows...)
						if advanceNext && rIdx+1 < len(recs) {
							rIdx++
						}
					}
					ri = endRi + 1
					continue
				}
			}
			rc := *docxCloneTableRow(&tbl.Rows[ri])
			for ci := range rc.Cells {
				rc.Cells[ci].Blocks = processBlocks(rc.Cells[ci].Blocks, scope, recIdx, seqIdx, skipped)
			}
			newRows = append(newRows, rc)
			ri++
		}
		tbl.Rows = newRows
	}
	var processRuns func(runs []WordRun, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool) ([]WordRun, bool)
	processRuns = func(runs []WordRun, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool) ([]WordRun, bool) {
		hadMergeField := false
		outRuns := make([]WordRun, 0, len(runs))
		for i := 0; i < len(runs); {
			r := runs[i]
			rawInstr := strings.TrimSpace(r.FieldInstr)
			if rawInstr != "" {
				fp := docxParseFieldInstruction(rawInstr)
				switch fp.cmd {
				case "NEXT", "NEXTIF", "SKIPIF":
					hadMergeField = true
					i++
					continue
				case "MERGEREC":
					hadMergeField = true
					r.Text = strconv.Itoa(recIdx)
					r.FieldInstr = ""
					r.FieldFormat = ""
				case "MERGESEQ":
					hadMergeField = true
					r.Text = strconv.Itoa(seqIdx)
					r.FieldInstr = ""
					r.FieldFormat = ""
				case "ADDRESSBLOCK":
					hadMergeField = true
					r.Text = docxFormatAddressBlock(fp, scope)
					r.FieldInstr = ""
					r.FieldFormat = ""
				case "GREETINGLINE":
					hadMergeField = true
					r.Text = docxFormatGreetingLine(fp, scope)
					r.FieldInstr = ""
					r.FieldFormat = ""
				case "MERGEFIELD":
					if len(fp.args) > 0 {
						docField := strings.TrimSpace(fp.args[0])
						lowDF := strings.ToLower(docField)
						if strings.HasPrefix(lowDF, "tablestart:") || strings.HasPrefix(lowDF, "tableend:") {
							if opt.Cleanup.RemoveUnusedRegions || opt.Cleanup.RemoveUnusedFields {
								hadMergeField = true
								i++
								continue
							}
							outRuns = append(outRuns, r)
							i++
							continue
						}
						hadMergeField = true
						isImgField := strings.HasPrefix(lowDF, "image:")
						fieldName := docField
						if isImgField {
							fieldName = strings.TrimSpace(docField[len("Image:"):])
						}
						val, ok := lookupAny(scope, fieldName)
						if !ok && isImgField {
							val, ok = lookupAny(scope, docField)
						}
						if opt.OnField != nil {
							args := &WordFieldMergingArgs{
								FieldName:         fieldName,
								DocumentFieldName: docField,
								FieldValue:        val,
								Run:               &r,
								RecordIndex:       recIdx - 1,
							}
							if ok && !isImgField {
								args.Text = formatAnyValue(val, fp)
							} else if ok && isImgField {
								args.Image = imageFromAny(val)
							}
							opt.OnField(args)
							if args.Handled {
								if args.Image != nil {
									r.Image = args.Image
									r.Text = ""
								} else {
									r.Text = args.Text
								}
								r.FieldInstr = ""
								r.FieldFormat = ""
								outRuns = append(outRuns, r)
								i++
								continue
							}
						}
						if ok {
							if isImgField {
								if img := imageFromAny(val); img != nil {
									r.Image = img
									r.Text = ""
									r.FieldInstr = ""
									r.FieldFormat = ""
								}
							} else {
								r.Text = formatAnyValue(val, fp)
								r.FieldInstr = ""
								r.FieldFormat = ""
							}
						} else if opt.Cleanup.RemoveUnusedFields {
							r.Text = ""
							r.FieldInstr = ""
							r.FieldFormat = ""
						}
					}
				case "IF":
					hadMergeField = true
					span := r.fieldResultLen
					if span <= 0 {
						span = 1
					}
					if i+span > len(runs) {
						span = len(runs) - i
					}
					var spanBMs []string
					var spanCmts []int
					for si := i; si < i+span; si++ {
						for _, bm := range runs[si].BookmarkNames {
							if bm != "" && !docxStringSliceContains(spanBMs, bm) {
								spanBMs = append(spanBMs, bm)
							}
						}
						for _, cid := range runs[si].CommentIDs {
							spanCmts = docxAppendUniqueInt(spanCmts, cid)
						}
					}
					resolved := resolveInlineExprDepth(rawInstr, scope, recIdx, seqIdx, true)
					rfp := docxParseFieldInstruction(resolved)
					if len(rfp.args) >= 3 {
						if lhsV, ok := lookupAny(scope, rfp.args[0]); ok {
							rfp.args[0] = fmt.Sprint(lhsV)
						}
						if rhsV, ok := lookupAny(scope, rfp.args[2]); ok {
							rfp.args[2] = fmt.Sprint(rhsV)
						}
					}
					if len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0 {
						if len(rfp.args) >= 3 {
							if cond, ok := docxEvalIfCond(rfp.args[0], rfp.args[1], rfp.args[2]); ok {
								branchSrc := r.IfFalseRuns
								if cond {
									branchSrc = r.IfTrueRuns
								}
								branchCloned := make([]WordRun, len(branchSrc))
								for bi := range branchSrc {
									branchCloned[bi] = docxCloneRun(branchSrc[bi])
								}
								branchRes, _ := processRuns(branchCloned, scope, recIdx, seqIdx, skipped)
								ifFmt := r.FieldFormat
								if ifFmt == "" {
									ifFmt = rfp.switches[`\*`]
								}
								if len(branchRes) > 0 {
									for bi := range branchRes {
										if ifFmt != "" && branchRes[bi].Text != "" {
											branchRes[bi].Text = docxApplyFieldFormat(branchRes[bi].Text, ifFmt)
										}
										if bi == 0 {
											for _, bm := range spanBMs {
												if !docxStringSliceContains(branchRes[bi].BookmarkNames, bm) {
													branchRes[bi].BookmarkNames = append(branchRes[bi].BookmarkNames, bm)
												}
											}
											for _, cid := range spanCmts {
												branchRes[bi].CommentIDs = docxAppendUniqueInt(branchRes[bi].CommentIDs, cid)
											}
											if opt.Cleanup.RemoveContainingFields {
												branchRes[bi].FieldInstr = ""
												branchRes[bi].FieldFormat = ""
												branchRes[bi].IfTrueRuns = nil
												branchRes[bi].IfFalseRuns = nil
												branchRes[bi].fieldResultLen = 0
											} else {
												branchRes[bi].FieldInstr = r.FieldInstr
												branchRes[bi].FieldFormat = r.FieldFormat
												branchRes[bi].IfTrueRuns = make([]WordRun, len(r.IfTrueRuns))
												for k := range r.IfTrueRuns {
													branchRes[bi].IfTrueRuns[k] = docxCloneRun(r.IfTrueRuns[k])
												}
												branchRes[bi].IfFalseRuns = make([]WordRun, len(r.IfFalseRuns))
												for k := range r.IfFalseRuns {
													branchRes[bi].IfFalseRuns[k] = docxCloneRun(r.IfFalseRuns[k])
												}
												branchRes[bi].fieldResultLen = len(branchRes)
											}
										}
										outRuns = append(outRuns, branchRes[bi])
									}
								} else if !opt.Cleanup.RemoveContainingFields || len(spanBMs) > 0 || len(spanCmts) > 0 {
									cp := docxCloneRun(r)
									cp.Text = ""
									cp.Image = nil
									cp.Shape = nil
									cp.BookmarkNames = spanBMs
									cp.CommentIDs = spanCmts
									if opt.Cleanup.RemoveContainingFields {
										cp.FieldInstr = ""
										cp.FieldFormat = ""
										cp.IfTrueRuns = nil
										cp.IfFalseRuns = nil
										cp.fieldResultLen = 0
									} else {
										cp.fieldResultLen = 1
									}
									outRuns = append(outRuns, cp)
								}
								i += span
								continue
							}
						}
					}
					if res, ok := docxEvalIfField(rfp.args); ok {
						r.Text = docxFormatFieldText(res, rfp.switches[`\*`])
						r.BookmarkNames = spanBMs
						r.CommentIDs = spanCmts
						r.IfTrueRuns = nil
						r.IfFalseRuns = nil
						r.fieldResultLen = 0
						if opt.Cleanup.RemoveContainingFields {
							r.FieldInstr = ""
							r.FieldFormat = ""
						}
						outRuns = append(outRuns, r)
						i += span
						continue
					}
				}
			}
			if r.SDT != nil {
				r.SDT.Runs, _ = processRuns(r.SDT.Runs, scope, recIdx, seqIdx, skipped)
				r.SDT.Blocks = processBlocks(r.SDT.Blocks, scope, recIdx, seqIdx, skipped)
			}
			if r.Shape != nil {
				var processShape func(sh *WordShape)
				processShape = func(sh *WordShape) {
					if sh == nil {
						return
					}
					if len(sh.Blocks) > 0 {
						sh.Blocks = processBlocks(sh.Blocks, scope, recIdx, seqIdx, skipped)
					}
					if len(scope) > 0 {
						strRec := make(map[string]string, len(scope))
						for k, v := range scope {
							if s, ok := v.(string); ok {
								strRec[k] = s
							} else if v != nil {
								strRec[k] = fmt.Sprint(v)
							}
						}
						for _, ch := range sh.ChildCharts {
							docxMergeChartWithRecord(ch, strRec)
						}
					}
					for _, ch := range sh.Children {
						processShape(ch)
					}
				}
				processShape(r.Shape)
			}
			if r.VML != nil {
				for k, blks := range r.VML.textBoxes {
					r.VML.textBoxes[k] = processBlocks(blks, scope, recIdx, seqIdx, skipped)
				}
			}
			if r.Chart != nil && len(scope) > 0 {
				strRec := make(map[string]string, len(scope))
				for k, v := range scope {
					if s, ok := v.(string); ok {
						strRec[k] = s
					} else if v != nil {
						strRec[k] = fmt.Sprint(v)
					}
				}
				docxMergeChartWithRecord(r.Chart, strRec)
			}
			outRuns = append(outRuns, r)
			i++
		}
		return outRuns, hadMergeField
	}
	isEmptyPara := func(p *WordParagraph) bool {
		if p == nil || p.MathPara != nil {
			return false
		}
		for _, r := range p.Runs {
			if strings.TrimSpace(r.Text) != "" || r.Image != nil || r.Shape != nil || r.Chart != nil || r.SmartArt != nil || r.Math != nil || r.Ruby != nil || r.VML != nil || r.Control != nil || r.PageBreak || r.ColumnBreak || r.FootnoteID > 0 || r.EndnoteID > 0 {
				return false
			}
		}
		return true
	}
	processBlocks = func(blks []WordBlock, scope map[string]any, recIdx, seqIdx int, skipped map[string]bool) []WordBlock {
		outBlks := make([]WordBlock, 0, len(blks))
		for i := 0; i < len(blks); {
			blk := blks[i]
			bk := docxNormalizeBlockKind(blk)
			if (bk == "paragraph" && blk.Paragraph != nil) || (bk == "sdt" && blk.SDT != nil) {
				regName, hasStart := findRegionMarkerInBlocks([]WordBlock{blk}, "start", skipped)
				if hasStart {
					endIdx := findMatchingRegionEndInBlocks(blks, i, regName)
					if endIdx >= i {
						rawVal, found := lookupAny(scope, regName)
						recs, isList := toRegionRecords(rawVal)
						if !found || !isList || len(recs) == 0 {
							if !opt.Cleanup.RemoveUnusedRegions {
								nextSkip := cloneSkippedWith(skipped, regName)
								outBlks = append(outBlks, processBlocks(docxCloneBlocks(blks[i:endIdx+1]), scope, recIdx, seqIdx, nextSkip)...)
							}
							i = endIdx + 1
							continue
						}
						seqNo := 0
						for rIdx := 0; rIdx < len(recs); rIdx++ {
							childScope := mergeScope(scope, recs[rIdx])
							tpl := docxCloneBlocks(blks[i : endIdx+1])
							stripOuterRegionMarkersInBlocks(tpl, regName)
							skipCur := false
							advanceNext := false
							for _, tb := range tpl {
								if docxNormalizeBlockKind(tb) == "paragraph" && tb.Paragraph != nil {
									for _, run := range tb.Paragraph.Runs {
										fp := docxParseFieldInstruction(strings.TrimSpace(run.FieldInstr))
										if fp.cmd == "SKIPIF" {
											if cond, ok := evalCondArgs(fp.args, childScope, rIdx+1, seqNo+1); ok && cond {
												skipCur = true
											}
										} else if fp.cmd == "NEXT" {
											advanceNext = true
										} else if fp.cmd == "NEXTIF" {
											if cond, ok := evalCondArgs(fp.args, childScope, rIdx+1, seqNo+1); ok && cond {
												advanceNext = true
											}
										}
									}
								}
							}
							if skipCur {
								continue
							}
							seqNo++
							outBlks = append(outBlks, processBlocks(tpl, childScope, rIdx+1, seqNo, skipped)...)
							if advanceNext && rIdx+1 < len(recs) {
								rIdx++
							}
						}
						i = endIdx + 1
						continue
					}
				}
			}
			if bk == "paragraph" && blk.Paragraph != nil {
				p := blk.Paragraph
				var hadMF bool
				p.Runs, hadMF = processRuns(p.Runs, scope, recIdx, seqIdx, skipped)
				if opt.Cleanup.RemoveEmptyParagraphs && hadMF && isEmptyPara(p) {
					i++
					continue
				}
				outBlks = append(outBlks, blk)
				i++
				continue
			}
			if bk == "table" && blk.Table != nil {
				processTable(blk.Table, scope, recIdx, seqIdx, skipped)
				outBlks = append(outBlks, blk)
				i++
				continue
			}
			if bk == "sdt" && blk.SDT != nil {
				blk.SDT.Blocks = processBlocks(blk.SDT.Blocks, scope, recIdx, seqIdx, skipped)
				blk.SDT.Runs, _ = processRuns(blk.SDT.Runs, scope, recIdx, seqIdx, skipped)
				outBlks = append(outBlks, blk)
				i++
				continue
			}
			outBlks = append(outBlks, blk)
			i++
		}
		return outBlks
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range out.Sections {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if sec == nil {
			continue
		}
		sec.Blocks = processBlocks(sec.Blocks, data, recIdx, seqIdx, nil)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				hf.Blocks = processBlocks(hf.Blocks, data, recIdx, seqIdx, nil)
			}
		}
	}
	for i := range out.Comments {
		out.Comments[i].Blocks = processBlocks(out.Comments[i].Blocks, data, recIdx, seqIdx, nil)
	}
	for i := range out.Footnotes {
		out.Footnotes[i].Blocks = processBlocks(out.Footnotes[i].Blocks, data, recIdx, seqIdx, nil)
	}
	for i := range out.Endnotes {
		out.Endnotes[i].Blocks = processBlocks(out.Endnotes[i].Blocks, data, recIdx, seqIdx, nil)
	}
	out.SDTs = docxCollectAllSDTs(out)
	return out, nil
}

// UpdateFields 统一重算全文档内容域、拓扑公式域、富文本IF域、SDT与裸TOC目录及页码域（支持透传布局选项并最多3轮收敛）
// 入参: opts 可选布局ReaderOption（如字体目录或嵌入字体配置）
// 返回: error 空文档或布局错误
func (d *WordDocument) UpdateFields(opts ...ReaderOption) error {
	return d.UpdateFieldsContext(context.Background(), opts...)
}

// UpdateFieldsContext 携带上下文统一重算全文档内容域、拓扑公式域、富文本IF域、SDT与裸TOC目录及页码域
// 入参: ctx 取消上下文，nil采用Background, opts 可选布局ReaderOption
// 返回: error 空文档、布局或取消错误
func (d *WordDocument) UpdateFieldsContext(ctx context.Context, opts ...ReaderOption) error {
	if d == nil {
		return ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if len(d.CustomXML) > 0 {
		docxSyncDocSDTsFromCustomXMLOpts(d, false)
	}
	now := time.Now()
	if d.FieldClock != nil {
		now = d.FieldClock()
	}
	styleNameByID := make(map[string]string, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" && st.Name != "" {
			styleNameByID[strings.ToLower(st.ID)] = strings.ToLower(st.Name)
		}
	}
	collectBMTexts := func() (map[string]string, map[string]string, map[string]int, map[string]bool) {
		bmTexts := make(map[string]string, len(d.bookmarkTexts)+len(d.Bookmarks))
		bmLabels := make(map[string]string)
		bmNoteSeq := make(map[string]int)
		bmNoteIsFoot := make(map[string]bool)
		for k, v := range d.bookmarkTexts {
			bmTexts[k] = v
		}
		collected := make(map[string]*strings.Builder)
		appendBMText := func(bm, seg string, newPara bool) {
			if bm == "" || seg == "" {
				return
			}
			sb := collected[bm]
			if sb == nil {
				sb = &strings.Builder{}
				collected[bm] = sb
			} else if newPara && sb.Len() > 0 {
				sb.WriteByte('\n')
			}
			sb.WriteString(seg)
		}
		fnSeq := 0
		enSeq := 0
		enSeen := make(map[int]int)
		var walk func(blks []WordBlock)
		var walkShape func(sh *WordShape)
		walkPara := func(p *WordParagraph) {
			if p == nil {
				return
			}
			pTxt := docxParagraphPlainText(p)
			lbl := strings.TrimSpace(p.ListLabel)
			paraBMSet := make(map[string]bool, len(p.Bookmarks))
			for _, bm := range p.Bookmarks {
				if bm != "" && !paraBMSet[bm] {
					paraBMSet[bm] = true
					appendBMText(bm, pTxt, true)
					if lbl != "" {
						bmLabels[bm] = lbl
					}
				}
			}
			seenRunBMInPara := make(map[string]bool)
			var walkRun func(r *WordRun)
			walkRun = func(r *WordRun) {
				if r.FootnoteID > 0 {
					fnSeq++
					for _, bm := range r.BookmarkNames {
						if bm != "" {
							bmNoteSeq[bm] = fnSeq
							bmNoteIsFoot[bm] = true
						}
					}
					for _, bm := range p.Bookmarks {
						if bm != "" && bmNoteSeq[bm] == 0 {
							bmNoteSeq[bm] = fnSeq
							bmNoteIsFoot[bm] = true
						}
					}
				}
				if r.EndnoteID > 0 {
					seq, ok := enSeen[r.EndnoteID]
					if !ok {
						enSeq++
						seq = enSeq
						enSeen[r.EndnoteID] = seq
					}
					for _, bm := range r.BookmarkNames {
						if bm != "" {
							bmNoteSeq[bm] = seq
							bmNoteIsFoot[bm] = false
						}
					}
					for _, bm := range p.Bookmarks {
						if bm != "" && bmNoteSeq[bm] == 0 {
							bmNoteSeq[bm] = seq
							bmNoteIsFoot[bm] = false
						}
					}
				}
				for _, bm := range r.BookmarkNames {
					if bm != "" {
						if !paraBMSet[bm] && r.Text != "" {
							isFirstInPara := !seenRunBMInPara[bm]
							seenRunBMInPara[bm] = true
							appendBMText(bm, r.Text, isFirstInPara)
						}
						if lbl != "" {
							bmLabels[bm] = lbl
						}
					}
				}
				if r.SDT != nil {
					for sri := range r.SDT.Runs {
						walkRun(&r.SDT.Runs[sri])
					}
				}
				if r.Shape != nil {
					walkShape(r.Shape)
				}
				if r.VML != nil && len(r.VML.textBoxes) > 0 {
					keys := make([]string, 0, len(r.VML.textBoxes))
					for k := range r.VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
					for _, k := range keys {
						walk(r.VML.textBoxes[k])
					}
				}
			}
			for ri := range p.Runs {
				walkRun(&p.Runs[ri])
			}
		}
		walkShape = func(sh *WordShape) {
			if sh == nil {
				return
			}
			if len(sh.Blocks) > 0 {
				walk(sh.Blocks)
			}
			for ci := range sh.Children {
				walkShape(sh.Children[ci])
			}
		}
		walk = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				switch docxNormalizeBlockKind(*blk) {
				case "paragraph":
					walkPara(blk.Paragraph)
				case "table":
					if blk.Table != nil {
						for ri := range blk.Table.Rows {
							for ci := range blk.Table.Rows[ri].Cells {
								walk(blk.Table.Rows[ri].Cells[ci].Blocks)
							}
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						walk(blk.SDT.Blocks)
					}
				}
			}
		}
		for _, sec := range d.Sections {
			if sec != nil {
				walk(sec.Blocks)
			}
		}
		for i := range d.Footnotes {
			walk(d.Footnotes[i].Blocks)
		}
		for i := range d.Endnotes {
			walk(d.Endnotes[i].Blocks)
		}
		for i := range d.Comments {
			walk(d.Comments[i].Blocks)
		}
		for k, sb := range collected {
			if sb.Len() > 0 {
				bmTexts[k] = sb.String()
			}
		}
		return bmTexts, bmLabels, bmNoteSeq, bmNoteIsFoot
	}
	resolveIfToken := func(tok string, bmTexts map[string]string, bmPages map[string]int, curPage, totalPages, secPages, curSecIdx int) string {
		s := strings.TrimSpace(tok)
		if s == "" {
			return s
		}
		if strings.EqualFold(s, docxFieldPageToken) && curPage > 0 {
			return strconv.Itoa(curPage)
		}
		if strings.EqualFold(s, docxFieldNumPagesToken) && totalPages > 0 {
			return strconv.Itoa(totalPages)
		}
		if strings.EqualFold(s, docxFieldSectionPagesToken) && secPages > 0 {
			return strconv.Itoa(secPages)
		}
		if strings.EqualFold(s, docxFieldSectionToken) && curSecIdx >= 0 {
			return strconv.Itoa(curSecIdx + 1)
		}
		if strings.HasPrefix(s, docxFieldPageRefPrefix) && strings.HasSuffix(s, docxFieldTokenSuffix) {
			bm := strings.TrimSpace(s[len(docxFieldPageRefPrefix) : len(s)-1])
			if pg, ok := bmPages[bm]; ok && pg >= 1 {
				return strconv.Itoa(pg)
			}
		}
		if strings.HasPrefix(s, docxFieldRefPrefix) && strings.HasSuffix(s, docxFieldTokenSuffix) {
			bm := strings.TrimSpace(s[len(docxFieldRefPrefix) : len(s)-1])
			if v, ok := bmTexts[bm]; ok {
				return v
			}
		}
		if v, ok := bmTexts[s]; ok {
			return v
		}
		if d.DocVars != nil {
			if v, ok := d.DocVars[s]; ok {
				return v
			}
		}
		return tok
	}
	evalRichIfRuns := func(runs []WordRun, bmTexts map[string]string, bmPages map[string]int, curPage, totalPages, secPages, curSecIdx int) ([]WordRun, bool) {
		hasRich := false
		for i := range runs {
			if (len(runs[i].IfTrueRuns) > 0 || len(runs[i].IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(runs[i].FieldInstr)), "IF") {
				hasRich = true
				break
			}
		}
		if !hasRich {
			return runs, false
		}
		changed := false
		out := make([]WordRun, 0, len(runs))
		for i := 0; i < len(runs); {
			r := runs[i]
			if (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF") {
				toks := docxTokenizeFieldInstr(strings.TrimSpace(r.FieldInstr))
				span := r.fieldResultLen
				if span <= 0 {
					span = 1
				}
				if i+span > len(runs) {
					span = len(runs) - i
				}
				if len(toks) >= 4 {
					lhs := resolveIfToken(toks[1], bmTexts, bmPages, curPage, totalPages, secPages, curSecIdx)
					rhs := resolveIfToken(toks[3], bmTexts, bmPages, curPage, totalPages, secPages, curSecIdx)
					if cond, ok := docxEvalIfCond(lhs, toks[2], rhs); ok {
						branch := r.IfFalseRuns
						if cond {
							branch = r.IfTrueRuns
						}
						if len(branch) != span {
							changed = true
						}
						var spanBMs []string
						var spanCmts []int
						for si := i; si < i+span; si++ {
							for _, bm := range runs[si].BookmarkNames {
								if bm != "" && !docxStringSliceContains(spanBMs, bm) {
									spanBMs = append(spanBMs, bm)
								}
							}
							for _, cid := range runs[si].CommentIDs {
								spanCmts = docxAppendUniqueInt(spanCmts, cid)
							}
						}
						ifFmtSw := r.FieldFormat
						if ifFmtSw == "" {
							ifFmtSw = docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).switches[`\*`]
						}
						if len(branch) > 0 {
							for bi := range branch {
								cp := docxCloneRun(branch[bi])
								if ifFmtSw != "" && cp.Text != "" {
									cp.Text = docxApplyFieldFormat(cp.Text, ifFmtSw)
								}
								if bi < span && runs[i+bi].Text != cp.Text {
									changed = true
								}
								if bi == 0 {
									for _, bm := range spanBMs {
										if !docxStringSliceContains(cp.BookmarkNames, bm) {
											cp.BookmarkNames = append(cp.BookmarkNames, bm)
										}
									}
									for _, cid := range spanCmts {
										cp.CommentIDs = docxAppendUniqueInt(cp.CommentIDs, cid)
									}
									cp.FieldInstr = r.FieldInstr
									cp.FieldFormat = r.FieldFormat
									cp.IfTrueRuns = make([]WordRun, len(r.IfTrueRuns))
									for k := range r.IfTrueRuns {
										cp.IfTrueRuns[k] = docxCloneRun(r.IfTrueRuns[k])
									}
									cp.IfFalseRuns = make([]WordRun, len(r.IfFalseRuns))
									for k := range r.IfFalseRuns {
										cp.IfFalseRuns[k] = docxCloneRun(r.IfFalseRuns[k])
									}
									cp.fieldResultLen = len(branch)
								}
								out = append(out, cp)
							}
						} else {
							if r.Text != "" || r.Image != nil {
								changed = true
							}
							cp := docxCloneRun(r)
							cp.Text = ""
							cp.Image = nil
							cp.Shape = nil
							cp.BookmarkNames = spanBMs
							cp.CommentIDs = spanCmts
							cp.fieldResultLen = 1
							out = append(out, cp)
						}
						i += span
						continue
					}
				}
			}
			out = append(out, r)
			i++
		}
		return out, changed
	}
	formatNoteSeq := func(sec *WordSection, seq int, isFootnote bool) string {
		fmtName := "decimal"
		if isFootnote {
			if sec != nil && sec.FootnoteProperties != nil && sec.FootnoteProperties.NumberFormat != "" {
				fmtName = sec.FootnoteProperties.NumberFormat
			} else if d.FootnoteProperties != nil && d.FootnoteProperties.NumberFormat != "" {
				fmtName = d.FootnoteProperties.NumberFormat
			}
		} else {
			fmtName = "lowerRoman"
			if sec != nil && sec.EndnoteProperties != nil && sec.EndnoteProperties.NumberFormat != "" {
				fmtName = sec.EndnoteProperties.NumberFormat
			} else if d.EndnoteProperties != nil && d.EndnoteProperties.NumberFormat != "" {
				fmtName = d.EndnoteProperties.NumberFormat
			}
		}
		return docxFormatNumberExt(fmtName, seq)
	}
	evalContentPass := func(words, chars int, bmTexts, bmLabels map[string]string, bmNoteSeq map[string]int, bmNoteIsFoot map[string]bool, bmPages map[string]int, totalPages int) {
		seqCounters := make(map[string]int)
		seqResetHeading := make(map[string]int)
		seqHeadingSnap := make(map[string][9]int)
		seqBookmarkVal := make(map[string]map[string]int)
		headingCounters := [9]int{}
		type seqCrossRefItem struct {
			run    *WordRun
			seqID  string
			bmKey  string
			hide   bool
			numPic string
			fmtSw  string
		}
		var seqCrossRefs []seqCrossRefItem
		autoNumCounters := [9]int{}
		listNumCounters := make(map[string][9]int)
		styleLastText := make(map[string]string)
		styleLastLabel := make(map[string]string)
		styleFirstText := make(map[string]string)
		styleFirstLabel := make(map[string]string)
		var secStyleFirstText map[string]string
		var secStyleFirstLabel map[string]string
		var secStyleLastText map[string]string
		var secStyleLastLabel map[string]string
		normStyleKey := func(s string) string {
			return strings.ToLower(strings.ReplaceAll(strings.TrimSpace(s), " ", ""))
		}
		recordStyleMap := func(dst map[string]string, onlyFirst bool, rawKey, val string) {
			if dst == nil || rawKey == "" || val == "" {
				return
			}
			put := func(k string) {
				if k == "" {
					return
				}
				if onlyFirst {
					if _, exists := dst[k]; exists {
						return
					}
				}
				dst[k] = val
			}
			low := strings.ToLower(strings.TrimSpace(rawKey))
			nk := normStyleKey(rawKey)
			put(low)
			put(nk)
			if sn, ok := styleNameByID[low]; ok {
				put(sn)
				put(normStyleKey(sn))
			}
		}
		var prescanStyles func(blks []WordBlock)
		prescanStyles = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				bk := docxNormalizeBlockKind(*blk)
				if bk == "paragraph" && blk.Paragraph != nil {
					p := blk.Paragraph
					if p.StyleID != "" {
						pTxt := strings.TrimSpace(docxParagraphPlainText(p))
						if pTxt != "" {
							recordStyleMap(styleFirstText, true, p.StyleID, pTxt)
						}
						if p.ListLabel != "" {
							recordStyleMap(styleFirstLabel, true, p.StyleID, strings.TrimSpace(p.ListLabel))
						}
					}
					for _, r := range p.Runs {
						if r.StyleID != "" && strings.TrimSpace(r.Text) != "" {
							recordStyleMap(styleFirstText, true, r.StyleID, strings.TrimSpace(r.Text))
						}
					}
				} else if bk == "table" && blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							prescanStyles(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				} else if bk == "sdt" && blk.SDT != nil && !blk.SDT.isTOC {
					prescanStyles(blk.SDT.Blocks)
				}
			}
		}
		for _, sec := range d.Sections {
			if sec != nil {
				prescanStyles(sec.Blocks)
			}
		}
		evalRunContent := func(r *WordRun, sec *WordSection, para *WordParagraph, inHF bool) {
			raw := strings.TrimSpace(r.FieldInstr)
			if raw == "" || strings.HasPrefix(raw, "=") {
				return
			}
			fp := docxParseFieldInstruction(raw)
			if fp.cmd == "" {
				return
			}
			fmtSw := r.FieldFormat
			if fmtSw == "" {
				fmtSw = fp.switches[`\*`]
			}
			switch fp.cmd {
			case "TOC", "PAGE", "NUMPAGES", "PAGEREF", "SECTIONPAGES", "SECTION", "INDEX", "TOA", "XE", "TA", "ADVANCE":
				return
			case "NUMWORDS":
				r.Text = docxFormatFieldText(docxFormatFieldNumber(words, fmtSw, ""), fmtSw)
			case "NUMCHARS":
				r.Text = docxFormatFieldText(docxFormatFieldNumber(chars, fmtSw, ""), fmtSw)
			case "AUTHOR":
				if d.Properties.Creator != "" {
					r.Text = docxFormatFieldText(d.Properties.Creator, fmtSw)
				}
			case "TITLE":
				if d.Properties.Title != "" {
					r.Text = docxFormatFieldText(d.Properties.Title, fmtSw)
				}
			case "SUBJECT":
				if d.Properties.Subject != "" {
					r.Text = docxFormatFieldText(d.Properties.Subject, fmtSw)
				}
			case "KEYWORDS":
				if d.Properties.Keywords != "" {
					r.Text = docxFormatFieldText(d.Properties.Keywords, fmtSw)
				}
			case "COMMENTS":
				if d.Properties.Description != "" {
					r.Text = docxFormatFieldText(d.Properties.Description, fmtSw)
				}
			case "LASTSAVEDBY":
				if d.Properties.LastModifiedBy != "" {
					r.Text = docxFormatFieldText(d.Properties.LastModifiedBy, fmtSw)
				}
			case "REVNUM":
				rev := strings.TrimSpace(d.Properties.Revision)
				if rev == "" {
					rev = "1"
				}
				if n, err := strconv.Atoi(rev); err == nil {
					r.Text = docxFormatFieldText(docxFormatFieldNumber(n, fmtSw, ""), fmtSw)
				} else {
					r.Text = docxFormatFieldText(rev, fmtSw)
				}
			case "EDITTIME":
				mins := d.EditTime
				if mins == 0 {
					if v, ok := docxEvalDocProperty(d.Properties, "TotalTime"); ok {
						if n, err := strconv.Atoi(strings.TrimSpace(v)); err == nil {
							mins = n
						}
					}
				}
				r.Text = docxFormatFieldText(docxFormatFieldNumber(mins, fmtSw, ""), fmtSw)
			case "DATE", "TIME":
				r.Text = docxFormatFieldText(docxFormatDateFieldAt(now, "", fp.switches[`\@`], fp.cmd == "TIME"), fmtSw)
			case "CREATEDATE":
				if d.Properties.Created != "" {
					r.Text = docxFormatFieldText(docxFormatDateField(d.Properties.Created, fp.switches[`\@`], false), fmtSw)
				}
			case "SAVEDATE":
				if d.Properties.Modified != "" {
					r.Text = docxFormatFieldText(docxFormatDateField(d.Properties.Modified, fp.switches[`\@`], false), fmtSw)
				}
			case "PRINTDATE":
				lp := d.LastPrinted
				if lp == "" {
					if v, ok := docxEvalDocProperty(d.Properties, "LastPrinted"); ok {
						lp = v
					}
				}
				if lp != "" {
					r.Text = docxFormatFieldText(docxFormatDateField(lp, fp.switches[`\@`], false), fmtSw)
				}
			case "FILENAME":
				name := d.Properties.Title
				if name == "" {
					name = "document.docx"
				}
				if _, withPath := fp.switches[`\p`]; withPath && d.srcMainPart != "" && !strings.ContainsAny(name, `/\`) {
					name = d.srcMainPart + "/" + name
				}
				r.Text = docxFormatFieldText(name, fmtSw)
			case "SYMBOL":
				if len(fp.args) > 0 {
					codeStr := strings.TrimSpace(fp.args[0])
					var code uint64
					var err error
					if strings.HasPrefix(strings.ToLower(codeStr), "0x") {
						code, err = strconv.ParseUint(codeStr[2:], 16, 32)
					} else {
						code, err = strconv.ParseUint(codeStr, 10, 32)
					}
					if err == nil && code > 0 {
						ch := rune(code)
						if fontName, ok := fp.switches[`\f`]; ok && fontName != "" {
							if isSymbolFontFamily(fontName) {
								ch = mapSymbolFontRune(fontName, ch)
							} else {
								r.FontFamily = fontName
							}
						}
						r.Text = string(ch)
					}
				}
			case "QUOTE":
				normQ := docxNormalizeDynamicFieldExpr(raw)
				if !docxInstrHasDynamicPlaceholder(normQ) {
					qFP := fp
					if normQ != raw {
						qFP = docxParseFieldInstruction(normQ)
					}
					r.Text = docxEvalQuoteField(qFP)
				}
			case "AUTONUM", "AUTONUMLGL", "AUTONUMOUT":
				sep := "."
				if sv, ok := fp.switches[`\s`]; ok && sv != "" {
					sep = sv
				}
				autoNumCounters[0]++
				n := autoNumCounters[0]
				out := strconv.Itoa(n) + sep
				if fp.cmd == "AUTONUMOUT" {
					out = docxFormatRoman(n) + sep
				}
				r.Text = docxFormatFieldText(out, fmtSw)
			case "LISTNUM":
				listName := "NumberDefault"
				if len(fp.args) > 0 && strings.TrimSpace(fp.args[0]) != "" {
					listName = strings.TrimSpace(fp.args[0])
				}
				lvl := 1
				if lv, ok := fp.switches[`\l`]; ok {
					if n, err := strconv.Atoi(strings.TrimSpace(lv)); err == nil && n >= 1 && n <= 9 {
						lvl = n
					}
				}
				key := strings.ToLower(listName)
				cnts := listNumCounters[key]
				if sv, ok := fp.switches[`\s`]; ok {
					if n, err := strconv.Atoi(strings.TrimSpace(sv)); err == nil {
						cnts[lvl-1] = n
					}
				} else {
					cnts[lvl-1]++
				}
				for k := lvl; k < 9; k++ {
					cnts[k] = 0
				}
				listNumCounters[key] = cnts
				r.Text = docxFormatFieldText(docxFormatListNum(listName, lvl, cnts), fmtSw)
			case "DOCPROPERTY":
				if len(fp.args) >= 1 {
					if v, ok := docxEvalDocProperty(d.Properties, strings.Join(fp.args, " ")); ok {
						r.Text = docxFormatFieldText(v, fmtSw)
					}
				}
			case "DOCVARIABLE":
				if len(fp.args) >= 1 && d.DocVars != nil {
					vname := strings.TrimSpace(strings.Join(fp.args, " "))
					if v, ok := d.DocVars[vname]; ok {
						r.Text = docxFormatFieldText(v, fmtSw)
					} else {
						for k, v2 := range d.DocVars {
							if strings.EqualFold(k, vname) {
								r.Text = docxFormatFieldText(v2, fmtSw)
								break
							}
						}
					}
				}
			case "SET":
				if len(fp.args) >= 2 {
					bmTexts[fp.args[0]] = strings.Join(fp.args[1:], " ")
					r.Text = ""
				}
			case "REF":
				if len(fp.args) >= 1 {
					bm := fp.args[0]
					_, wantN := fp.switches[`\n`]
					_, wantR := fp.switches[`\r`]
					_, wantW := fp.switches[`\w`]
					_, wantT := fp.switches[`\t`]
					_, wantF := fp.switches[`\f`]
					val := ""
					if wantF {
						if seq, ok := bmNoteSeq[bm]; ok && seq > 0 {
							val = formatNoteSeq(sec, seq, bmNoteIsFoot[bm])
						}
					} else if wantN || wantR || wantW {
						if lbl, ok := bmLabels[bm]; ok {
							if wantR {
								lbl = docxRelativeListLabel(lbl)
							}
							if wantT {
								lbl = docxStripStyleRefNonDelim(lbl)
							}
							val = lbl
						}
					}
					if val == "" {
						if v, ok := bmTexts[bm]; ok {
							val = v
						}
					}
					if val != "" {
						r.Text = docxFormatFieldText(val, fmtSw)
					}
				}
			case "NOTEREF":
				if len(fp.args) >= 1 {
					bm := fp.args[0]
					if seq, ok := bmNoteSeq[bm]; ok && seq > 0 {
						r.Text = docxFormatFieldText(formatNoteSeq(sec, seq, bmNoteIsFoot[bm]), fmtSw)
					}
				}
			case "IF":
				if len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 {
					bmNums := make(map[string]float64, len(bmTexts)+len(d.DocVars))
					for k, v := range d.DocVars {
						if fv, okf := docxExtractCellNumeric(v); okf {
							bmNums[strings.ToLower(strings.TrimSpace(k))] = fv
						}
					}
					for k, v := range bmTexts {
						if fv, okf := docxExtractCellNumeric(v); okf {
							bmNums[strings.ToLower(k)] = fv
						}
					}
					resolveSub := func(subInstr string) (string, bool) {
						ss := strings.TrimSpace(subInstr)
						if ss == "" {
							return "", false
						}
						if strings.HasPrefix(ss, "=") {
							sfp := docxParseFieldInstruction(ss)
							expr := ss
							if len(sfp.args) > 0 && strings.TrimSpace(sfp.args[0]) != "" {
								expr = sfp.args[0]
							}
							if val, ok := docxEvalTableFormulaExprWithVars(expr, nil, 0, 0, bmNums); ok {
								return docxFormatFormulaResult(val, sfp.switches[`\#`], sfp.switches[`\*`]), true
							}
							return "", false
						}
						sfp := docxParseFieldInstruction(ss)
						subFmt := sfp.switches[`\*`]
						switch sfp.cmd {
						case "REF":
							if len(sfp.args) >= 1 {
								if v, ok := bmTexts[sfp.args[0]]; ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
							}
						case "DOCPROPERTY":
							if len(sfp.args) >= 1 {
								if v, ok := docxEvalDocProperty(d.Properties, strings.Join(sfp.args, " ")); ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
							}
						case "DOCVARIABLE":
							if len(sfp.args) >= 1 && d.DocVars != nil {
								vn := strings.TrimSpace(strings.Join(sfp.args, " "))
								if v, ok := d.DocVars[vn]; ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
								for k, v := range d.DocVars {
									if strings.EqualFold(strings.TrimSpace(k), vn) {
										return docxApplyFieldFormat(v, subFmt), true
									}
								}
							}
						case "DATE", "TIME":
							return docxApplyFieldFormat(docxFormatDateFieldAt(now, "", sfp.switches[`\@`], sfp.cmd == "TIME"), subFmt), true
						case "NUMPAGES":
							if totalPages > 0 {
								return docxApplyFieldFormat(strconv.Itoa(totalPages), subFmt), true
							}
						case "NUMWORDS":
							return docxApplyFieldFormat(strconv.Itoa(words), subFmt), true
						case "NUMCHARS":
							return docxApplyFieldFormat(strconv.Itoa(chars), subFmt), true
						default:
							v := resolveIfToken(ss, bmTexts, bmPages, 0, totalPages, 0, -1)
							if v != ss {
								return docxApplyFieldFormat(v, subFmt), true
							}
						}
						return "", false
					}
					if res, ok := docxEvalIfFieldRecursiveContext(ctx, raw, resolveSub, 0); ok {
						if fmtSw != "" && fp.switches[`\*`] == "" {
							r.Text = docxApplyFieldFormat(res, fmtSw)
						} else {
							r.Text = res
						}
					}
				}
			case "SEQ":
				if len(fp.args) >= 1 {
					id := strings.ToLower(strings.TrimSpace(fp.args[0]))
					_, repeatCur := fp.switches[`\c`]
					_, hide := fp.switches[`\h`]
					numPic := fp.switches[`\#`]
					if len(fp.args) >= 2 && strings.TrimSpace(fp.args[1]) != "" {
						seqCrossRefs = append(seqCrossRefs, seqCrossRefItem{
							run:    r,
							seqID:  id,
							bmKey:  strings.ToLower(strings.TrimSpace(fp.args[1])),
							hide:   hide,
							numPic: numPic,
							fmtSw:  fmtSw,
						})
						break
					}
					hasReset := false
					resetVal := 0
					if rv, ok := fp.switches[`\r`]; ok {
						if n, err := strconv.Atoi(strings.TrimSpace(rv)); err == nil {
							hasReset = true
							resetVal = n
						}
					}
					if sv, ok := fp.switches[`\s`]; ok {
						if n, err := strconv.Atoi(strings.TrimSpace(sv)); err == nil && n >= 1 && n <= 9 {
							seqResetHeading[id] = n
							prevSnap := seqHeadingSnap[id]
							changed := false
							for hk := 0; hk < n; hk++ {
								if prevSnap[hk] != headingCounters[hk] {
									changed = true
									break
								}
							}
							if changed {
								seqCounters[id] = 0
								seqHeadingSnap[id] = headingCounters
							}
						}
					}
					if hasReset {
						seqCounters[id] = resetVal
					} else if !repeatCur {
						seqCounters[id]++
					}
					curVal := seqCounters[id]
					recordBM := func(bm string) {
						bk := strings.ToLower(strings.TrimSpace(bm))
						if bk == "" {
							return
						}
						if seqBookmarkVal[id] == nil {
							seqBookmarkVal[id] = make(map[string]int)
						}
						seqBookmarkVal[id][bk] = curVal
					}
					if para != nil {
						for _, bm := range para.Bookmarks {
							recordBM(bm)
						}
					}
					for _, bm := range r.BookmarkNames {
						recordBM(bm)
					}
					if hide {
						r.Text = ""
					} else {
						r.Text = docxFormatFieldNumberWithPic(curVal, numPic, fmtSw, "")
					}
				}
			case "STYLEREF":
				if len(fp.args) >= 1 {
					target := normStyleKey(strings.Join(fp.args, " "))
					if lvl, err := strconv.Atoi(target); err == nil && lvl >= 1 && lvl <= 9 {
						target = "heading" + strconv.Itoa(lvl)
					}
					_, wantLast := fp.switches[`\l`]
					_, wantN := fp.switches[`\n`]
					_, wantR := fp.switches[`\r`]
					_, wantW := fp.switches[`\w`]
					_, stripNonNum := fp.switches[`\t`]
					wantNum := wantN || wantR || wantW
					lookupMap := func(m map[string]string) string {
						if m == nil {
							return ""
						}
						if v := m[target]; v != "" {
							return v
						}
						if strings.HasPrefix(target, "heading") && len(target) == 8 && target[7] >= '1' && target[7] <= '9' {
							if v := m["标题"+target[7:8]]; v != "" {
								return v
							}
						} else if strings.HasPrefix(target, "标题") {
							if num := strings.TrimPrefix(target, "标题"); len(num) == 1 && num[0] >= '1' && num[0] <= '9' {
								if v := m["heading"+num]; v != "" {
									return v
								}
							}
						}
						return ""
					}
					val := ""
					if wantNum {
						if inHF {
							if wantLast {
								val = lookupMap(secStyleLastLabel)
							} else {
								val = lookupMap(secStyleFirstLabel)
							}
							if val == "" {
								val = lookupMap(styleLastLabel)
							}
							if val == "" {
								val = lookupMap(styleFirstLabel)
							}
						} else {
							val = lookupMap(styleLastLabel)
							if val == "" {
								val = lookupMap(styleFirstLabel)
							}
						}
						if wantR && val != "" {
							val = docxRelativeListLabel(val)
						}
					} else {
						if inHF {
							if wantLast {
								val = lookupMap(secStyleLastText)
							} else {
								val = lookupMap(secStyleFirstText)
							}
							if val == "" {
								val = lookupMap(styleLastText)
							}
							if val == "" {
								val = lookupMap(styleFirstText)
							}
						} else {
							val = lookupMap(styleLastText)
							if val == "" {
								val = lookupMap(styleFirstText)
							}
						}
					}
					if stripNonNum && val != "" {
						val = docxStripStyleRefNonDelim(val)
					}
					if val != "" {
						r.Text = docxFormatFieldText(val, fmtSw)
					}
				}
			}
		}
		var walkBlocks func(blks []WordBlock, sec *WordSection, inHF bool)
		var walkShape func(sh *WordShape, sec *WordSection, inHF bool)
		walkPara := func(p *WordParagraph, sec *WordSection, inHF bool) {
			if p == nil {
				return
			}
			if !inHF {
				hl := docxParagraphHeadingLevel(p)
				if hl >= 1 && hl <= 9 {
					headingCounters[hl-1]++
					for hk := hl; hk < 9; hk++ {
						headingCounters[hk] = 0
					}
					for seqID, resetLvl := range seqResetHeading {
						if hl <= resetLvl {
							seqCounters[seqID] = 0
							seqHeadingSnap[seqID] = headingCounters
						}
					}
				}
			}
			p.Runs, _ = evalRichIfRuns(p.Runs, bmTexts, bmPages, 0, totalPages, 0, -1)
			for ri := range p.Runs {
				evalRunContent(&p.Runs[ri], sec, p, inHF)
				if p.Runs[ri].Shape != nil {
					walkShape(p.Runs[ri].Shape, sec, inHF)
				}
				if p.Runs[ri].VML != nil && len(p.Runs[ri].VML.textBoxes) > 0 {
					keys := make([]string, 0, len(p.Runs[ri].VML.textBoxes))
					for k := range p.Runs[ri].VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
					for _, k := range keys {
						walkBlocks(p.Runs[ri].VML.textBoxes[k], sec, inHF)
					}
				}
				if p.Runs[ri].SDT != nil {
					p.Runs[ri].SDT.Runs, _ = evalRichIfRuns(p.Runs[ri].SDT.Runs, bmTexts, bmPages, 0, totalPages, 0, -1)
					for sri := range p.Runs[ri].SDT.Runs {
						evalRunContent(&p.Runs[ri].SDT.Runs[sri], sec, p, inHF)
					}
				}
				if !inHF && p.Runs[ri].StyleID != "" && strings.TrimSpace(p.Runs[ri].Text) != "" {
					rt := strings.TrimSpace(p.Runs[ri].Text)
					recordStyleMap(styleLastText, false, p.Runs[ri].StyleID, rt)
					recordStyleMap(secStyleFirstText, true, p.Runs[ri].StyleID, rt)
					recordStyleMap(secStyleLastText, false, p.Runs[ri].StyleID, rt)
				}
			}
			if !inHF && p.StyleID != "" {
				pTxt := strings.TrimSpace(docxParagraphPlainText(p))
				if pTxt != "" {
					recordStyleMap(styleLastText, false, p.StyleID, pTxt)
					recordStyleMap(secStyleFirstText, true, p.StyleID, pTxt)
					recordStyleMap(secStyleLastText, false, p.StyleID, pTxt)
				}
				if p.ListLabel != "" {
					lbl := strings.TrimSpace(p.ListLabel)
					recordStyleMap(styleLastLabel, false, p.StyleID, lbl)
					recordStyleMap(secStyleFirstLabel, true, p.StyleID, lbl)
					recordStyleMap(secStyleLastLabel, false, p.StyleID, lbl)
				}
			}
		}
		walkShape = func(sh *WordShape, sec *WordSection, inHF bool) {
			if sh == nil {
				return
			}
			if len(sh.Blocks) > 0 {
				walkBlocks(sh.Blocks, sec, inHF)
			}
			for ci := range sh.Children {
				walkShape(sh.Children[ci], sec, inHF)
			}
		}
		walkBlocks = func(blks []WordBlock, sec *WordSection, inHF bool) {
			for i := range blks {
				blk := &blks[i]
				switch docxNormalizeBlockKind(*blk) {
				case "paragraph":
					walkPara(blk.Paragraph, sec, inHF)
				case "table":
					if blk.Table == nil {
						continue
					}
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walkBlocks(blk.Table.Rows[ri].Cells[ci].Blocks, sec, inHF)
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						walkBlocks(blk.SDT.Blocks, sec, inHF)
					}
				}
			}
		}
		seenHF := make(map[*WordHeaderFooter]bool)
		var firstSec *WordSection
		for _, sec := range d.Sections {
			if sec == nil {
				continue
			}
			if firstSec == nil {
				firstSec = sec
			}
			secStyleFirstText = make(map[string]string)
			secStyleFirstLabel = make(map[string]string)
			secStyleLastText = make(map[string]string)
			secStyleLastLabel = make(map[string]string)
			walkBlocks(sec.Blocks, sec, false)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil && !seenHF[hf] {
					seenHF[hf] = true
					walkBlocks(hf.Blocks, sec, true)
				}
			}
		}
		for i := range d.Footnotes {
			walkBlocks(d.Footnotes[i].Blocks, firstSec, false)
		}
		for i := range d.Endnotes {
			walkBlocks(d.Endnotes[i].Blocks, firstSec, false)
		}
		for i := range d.Comments {
			walkBlocks(d.Comments[i].Blocks, firstSec, false)
		}
		for _, xref := range seqCrossRefs {
			if xref.hide {
				xref.run.Text = ""
				continue
			}
			if bmMap := seqBookmarkVal[xref.seqID]; bmMap != nil {
				if v, ok := bmMap[xref.bmKey]; ok {
					xref.run.Text = docxFormatFieldNumberWithPic(v, xref.numPic, xref.fmtSw, "")
				}
			}
		}
	}
	totalPages := 1
	bmPages := make(map[string]int, len(d.Bookmarks))
	prevSig := ""
	hasTOC := docxHasTOCSDT(d)
	hasIdxTOA := docxHasIndexOrTOAField(d)
	for round := 0; round < 3; round++ {
		words, chars := docxCountDocWordsAndChars(d)
		d.Properties.Words = words
		d.Properties.Characters = chars
		bmTexts, bmLabels, bmNoteSeq, bmNoteIsFoot := collectBMTexts()
		evalContentPass(words, chars, bmTexts, bmLabels, bmNoteSeq, bmNoteIsFoot, bmPages, totalPages)
		docxEvalDocumentFormulasContext(ctx, d, bmTexts)
		evalContentPass(words, chars, bmTexts, bmLabels, bmNoteSeq, bmNoteIsFoot, bmPages, totalPages)
		if round == 0 && hasTOC {
			d.updateTOCWithPages(0, nil, false, opts...)
		}
		layoutDoc := docxCloneDocument(d)
		layoutDoc.tocAutoResolved = true
		knownLayoutBM := make(map[string]bool, len(layoutDoc.Bookmarks))
		for _, bm := range layoutDoc.Bookmarks {
			if bm.Name != "" {
				knownLayoutBM[bm.Name] = true
			}
		}
		allBodyBM := make(map[string]bool)
		for _, sec := range layoutDoc.Sections {
			if sec != nil {
				docxCollectBookmarksInBlocks(sec.Blocks, allBodyBM)
			}
		}
		for name := range allBodyBM {
			if name != "" && !knownLayoutBM[name] {
				knownLayoutBM[name] = true
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: name})
			}
		}
		type paraTrack struct {
			secIdx int
			bmName string
		}
		paraTrackMap := make(map[*WordParagraph]paraTrack)
		trackSeq := 0
		var tagBodyParas func(secIdx int, origBlks, cloneBlks []WordBlock)
		var tagShapeParas func(secIdx int, origSh, cloneSh *WordShape)
		tagOnePara := func(secIdx int, op, cp *WordParagraph) {
			if op == nil || cp == nil {
				return
			}
			needTrack := false
			for _, r := range op.Runs {
				cmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
				if cmd == "PAGE" || cmd == "SECTIONPAGES" || cmd == "SECTION" || cmd == "NUMPAGES" || cmd == "PAGEREF" || cmd == "REF" || cmd == "NOTEREF" || cmd == "IF" || cmd == "XE" || cmd == "TA" {
					needTrack = true
					break
				}
			}
			if needTrack {
				trackSeq++
				bmName := "__ooxgo_ufp_" + strconv.Itoa(trackSeq)
				cp.Bookmarks = append(cp.Bookmarks, bmName)
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: bmName})
				paraTrackMap[op] = paraTrack{secIdx: secIdx, bmName: bmName}
			}
			for ri := 0; ri < len(op.Runs) && ri < len(cp.Runs); ri++ {
				if op.Runs[ri].Shape != nil && cp.Runs[ri].Shape != nil {
					tagShapeParas(secIdx, op.Runs[ri].Shape, cp.Runs[ri].Shape)
				}
				if op.Runs[ri].VML != nil && cp.Runs[ri].VML != nil && len(op.Runs[ri].VML.textBoxes) > 0 {
					keys := make([]string, 0, len(op.Runs[ri].VML.textBoxes))
					for k := range op.Runs[ri].VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
					for _, k := range keys {
						if cblks, ok := cp.Runs[ri].VML.textBoxes[k]; ok {
							tagBodyParas(secIdx, op.Runs[ri].VML.textBoxes[k], cblks)
						}
					}
				}
			}
		}
		tagShapeParas = func(secIdx int, origSh, cloneSh *WordShape) {
			if origSh == nil || cloneSh == nil {
				return
			}
			if len(origSh.Blocks) > 0 {
				tagBodyParas(secIdx, origSh.Blocks, cloneSh.Blocks)
			}
			for ci := 0; ci < len(origSh.Children) && ci < len(cloneSh.Children); ci++ {
				tagShapeParas(secIdx, origSh.Children[ci], cloneSh.Children[ci])
			}
		}
		tagBodyParas = func(secIdx int, origBlks, cloneBlks []WordBlock) {
			for i := 0; i < len(origBlks) && i < len(cloneBlks); i++ {
				ob, cb := &origBlks[i], &cloneBlks[i]
				ok := docxNormalizeBlockKind(*ob)
				if ok == "paragraph" && ob.Paragraph != nil && cb.Paragraph != nil {
					tagOnePara(secIdx, ob.Paragraph, cb.Paragraph)
				} else if ok == "table" && ob.Table != nil && cb.Table != nil {
					for ri := 0; ri < len(ob.Table.Rows) && ri < len(cb.Table.Rows); ri++ {
						for ci := 0; ci < len(ob.Table.Rows[ri].Cells) && ci < len(cb.Table.Rows[ri].Cells); ci++ {
							tagBodyParas(secIdx, ob.Table.Rows[ri].Cells[ci].Blocks, cb.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				} else if ok == "sdt" && ob.SDT != nil && cb.SDT != nil && !ob.SDT.isTOC {
					tagBodyParas(secIdx, ob.SDT.Blocks, cb.SDT.Blocks)
				}
			}
		}
		var firstParaOf func(blks []WordBlock) *WordParagraph
		firstParaOf = func(blks []WordBlock) *WordParagraph {
			for i := range blks {
				bk := docxNormalizeBlockKind(blks[i])
				if bk == "paragraph" && blks[i].Paragraph != nil {
					return blks[i].Paragraph
				}
				if bk == "table" && blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							if p := firstParaOf(blks[i].Table.Rows[ri].Cells[ci].Blocks); p != nil {
								return p
							}
						}
					}
				}
				if bk == "sdt" && blks[i].SDT != nil {
					if p := firstParaOf(blks[i].SDT.Blocks); p != nil {
						return p
					}
				}
			}
			return nil
		}
		var lastParaOf func(blks []WordBlock) *WordParagraph
		lastParaOf = func(blks []WordBlock) *WordParagraph {
			for i := len(blks) - 1; i >= 0; i-- {
				bk := docxNormalizeBlockKind(blks[i])
				if bk == "paragraph" && blks[i].Paragraph != nil {
					return blks[i].Paragraph
				}
				if bk == "table" && blks[i].Table != nil {
					for ri := len(blks[i].Table.Rows) - 1; ri >= 0; ri-- {
						for ci := len(blks[i].Table.Rows[ri].Cells) - 1; ci >= 0; ci-- {
							if p := lastParaOf(blks[i].Table.Rows[ri].Cells[ci].Blocks); p != nil {
								return p
							}
						}
					}
				}
				if bk == "sdt" && blks[i].SDT != nil {
					if p := lastParaOf(blks[i].SDT.Blocks); p != nil {
						return p
					}
				}
			}
			return nil
		}
		for si := 0; si < len(d.Sections) && si < len(layoutDoc.Sections); si++ {
			if d.Sections[si] == nil || layoutDoc.Sections[si] == nil {
				continue
			}
			tagBodyParas(si, d.Sections[si].Blocks, layoutDoc.Sections[si].Blocks)
			if fp := firstParaOf(layoutDoc.Sections[si].Blocks); fp != nil {
				sbm := "__ooxgo_ufs_s_" + strconv.Itoa(si)
				fp.Bookmarks = append(fp.Bookmarks, sbm)
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: sbm})
			}
			if lp := lastParaOf(layoutDoc.Sections[si].Blocks); lp != nil {
				ebm := "__ooxgo_ufs_e_" + strconv.Itoa(si)
				lp.Bookmarks = append(lp.Bookmarks, ebm)
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: ebm})
			}
		}
		bmLastPara := make(map[string]*WordParagraph)
		var scanLastBM func(blks []WordBlock)
		scanLastBM = func(blks []WordBlock) {
			for i := range blks {
				if blks[i].Paragraph != nil {
					p := blks[i].Paragraph
					for _, bm := range p.Bookmarks {
						if bm != "" && !strings.HasPrefix(bm, "__ooxgo_uf") {
							bmLastPara[bm] = p
						}
					}
					for _, r := range p.Runs {
						for _, bm := range r.BookmarkNames {
							if bm != "" && !strings.HasPrefix(bm, "__ooxgo_uf") {
								bmLastPara[bm] = p
							}
						}
					}
				} else if blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							scanLastBM(blks[i].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				} else if blks[i].SDT != nil {
					scanLastBM(blks[i].SDT.Blocks)
				}
			}
		}
		for _, sec := range layoutDoc.Sections {
			if sec != nil {
				scanLastBM(sec.Blocks)
			}
		}
		for name, lp := range bmLastPara {
			ebm := "__ooxgo_ufbe_" + name
			lp.Bookmarks = append(lp.Bookmarks, ebm)
			layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: ebm})
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		pages, layoutBMs, err := layoutDoc.layoutScenesAndBookmarks(ctx, opts...)
		if err != nil {
			return err
		}
		totalPages = max(len(pages), 1)
		bmPages = make(map[string]int, len(layoutBMs))
		bmTops := make(map[string]float64, len(layoutBMs))
		for _, bm := range layoutBMs {
			if bm.Name != "" {
				bmPages[bm.Name] = bm.Page + 1
				bmTops[bm.Name] = bm.Top
			}
		}
		secStartPage := make(map[int]int, len(d.Sections))
		secPageCounts := make(map[int]int, len(d.Sections))
		secDispBase := make(map[int]int, len(d.Sections))
		curDisp := 1
		prevEndPage := 0
		for si, sec := range d.Sections {
			sp := bmPages["__ooxgo_ufs_s_"+strconv.Itoa(si)]
			ep := bmPages["__ooxgo_ufs_e_"+strconv.Itoa(si)]
			if sp <= 0 {
				sp = max(prevEndPage, 1)
			}
			if ep < sp {
				ep = sp
			}
			secStartPage[si] = sp
			cnt := ep - sp + 1
			secPageCounts[si] = cnt
			if sec != nil && sec.HasPageNumStart {
				curDisp = sec.PageNumStart
				secDispBase[si] = curDisp
				curDisp += cnt
			} else if si > 0 && sp <= prevEndPage {
				sharedDisp := secDispBase[si-1] + (sp - secStartPage[si-1])
				secDispBase[si] = sharedDisp
				if ep > prevEndPage {
					curDisp = sharedDisp + (ep - sp) + 1
				}
			} else {
				secDispBase[si] = curDisp
				curDisp += cnt
			}
			if ep > prevEndPage {
				prevEndPage = ep
			}
		}
		logicalPageOf := func(absPage int) (int, string) {
			for si := len(d.Sections) - 1; si >= 0; si-- {
				sp := secStartPage[si]
				if absPage >= sp {
					secFmt := ""
					if d.Sections[si] != nil {
						secFmt = d.Sections[si].PageNumFormat
					}
					return secDispBase[si] + (absPage - sp), secFmt
				}
			}
			return absPage, ""
		}
		logicalBMPages := make(map[string]int, len(bmPages))
		for name, absPg := range bmPages {
			lp, _ := logicalPageOf(absPg)
			logicalBMPages[name] = lp
		}
		d.Properties.Pages = totalPages
		for i := range d.Bookmarks {
			if pg, ok := bmPages[d.Bookmarks[i].Name]; ok {
				d.Bookmarks[i].Page = pg - 1
				d.Bookmarks[i].Top = bmTops[d.Bookmarks[i].Name]
			}
		}
		changedAny := false
		var pageFieldSig strings.Builder
		pageFieldSig.WriteString("P=")
		pageFieldSig.WriteString(strconv.Itoa(totalPages))
		pageFieldSig.WriteByte(';')
		relPosText := func(targetPg int, targetTop float64, curPg int, curTop float64) string {
			isAbove := targetPg < curPg || (targetPg == curPg && targetTop <= curTop)
			isZH := strings.HasPrefix(strings.ToLower(strings.TrimSpace(d.Properties.Language)), "zh")
			if isAbove {
				if isZH {
					return "上文"
				}
				return "above"
			}
			if isZH {
				return "下文"
			}
			return "below"
		}
		applyPageFieldsInRun := func(r *WordRun, secIdx, curPage, secPages int, curTop float64, isHF bool) {
			raw := strings.TrimSpace(r.FieldInstr)
			if raw == "" {
				return
			}
			fp := docxParseFieldInstruction(raw)
			if fp.cmd == "" {
				return
			}
			oldText := r.Text
			fmtSw := r.FieldFormat
			if fmtSw == "" {
				fmtSw = fp.switches[`\*`]
			}
			secFmt := ""
			var curSec *WordSection
			if secIdx >= 0 && secIdx < len(d.Sections) && d.Sections[secIdx] != nil {
				curSec = d.Sections[secIdx]
				secFmt = curSec.PageNumFormat
			}
			switch fp.cmd {
			case "PAGE":
				if !isHF && curPage > 0 {
					disp := secDispBase[secIdx] + (curPage - secStartPage[secIdx])
					r.Text = docxFormatFieldText(docxFormatFieldNumber(disp, fmtSw, secFmt), fmtSw)
				}
			case "NUMPAGES":
				r.Text = docxFormatFieldText(docxFormatFieldNumber(totalPages, fmtSw, ""), fmtSw)
			case "SECTIONPAGES":
				if secPages > 0 {
					r.Text = docxFormatFieldText(docxFormatFieldNumber(secPages, fmtSw, ""), fmtSw)
				}
			case "SECTION":
				if secIdx >= 0 {
					r.Text = docxFormatFieldText(docxFormatFieldNumber(secIdx+1, fmtSw, ""), fmtSw)
				}
			case "PAGEREF":
				if len(fp.args) >= 1 {
					bm := fp.args[0]
					if pg, ok := bmPages[bm]; ok && pg >= 1 {
						if _, wantP := fp.switches[`\p`]; wantP && curPage > 0 {
							r.Text = docxFormatFieldText(relPosText(pg, bmTops[bm], curPage, curTop), fmtSw)
						} else {
							lp, tfmt := logicalPageOf(pg)
							r.Text = docxFormatFieldText(docxFormatFieldNumber(lp, fmtSw, tfmt), fmtSw)
						}
					}
				}
			case "REF":
				if len(fp.args) >= 1 {
					if _, wantP := fp.switches[`\p`]; wantP && curPage > 0 {
						bm := fp.args[0]
						if pg, ok := bmPages[bm]; ok && pg >= 1 {
							posTxt := relPosText(pg, bmTops[bm], curPage, curTop)
							if !strings.HasSuffix(r.Text, posTxt) {
								if r.Text != "" {
									r.Text = r.Text + " " + posTxt
								} else {
									r.Text = posTxt
								}
							}
						}
					}
				}
			case "NOTEREF":
				if len(fp.args) >= 1 {
					bm := fp.args[0]
					if seq, ok := bmNoteSeq[bm]; ok && seq > 0 {
						val := formatNoteSeq(curSec, seq, bmNoteIsFoot[bm])
						if _, wantP := fp.switches[`\p`]; wantP && curPage > 0 {
							if pg, okp := bmPages[bm]; okp && pg >= 1 {
								val = val + " " + relPosText(pg, bmTops[bm], curPage, curTop)
							}
						}
						r.Text = docxFormatFieldText(val, fmtSw)
					}
				}
			case "IF":
				if len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 {
					dispCur := curPage
					if curPage > 0 {
						dispCur = secDispBase[secIdx] + (curPage - secStartPage[secIdx])
					}
					bmNums := make(map[string]float64, len(bmTexts)+len(d.DocVars))
					for k, v := range d.DocVars {
						if fv, okf := docxExtractCellNumeric(v); okf {
							bmNums[strings.ToLower(strings.TrimSpace(k))] = fv
						}
					}
					for k, v := range bmTexts {
						if fv, okf := docxExtractCellNumeric(v); okf {
							bmNums[strings.ToLower(k)] = fv
						}
					}
					resolveSub := func(subInstr string) (string, bool) {
						ss := strings.TrimSpace(subInstr)
						if ss == "" {
							return "", false
						}
						if strings.HasPrefix(ss, "=") {
							sfp := docxParseFieldInstruction(ss)
							expr := ss
							if len(sfp.args) > 0 && strings.TrimSpace(sfp.args[0]) != "" {
								expr = sfp.args[0]
							}
							if val, ok := docxEvalTableFormulaExprWithVars(expr, nil, 0, 0, bmNums); ok {
								return docxFormatFormulaResult(val, sfp.switches[`\#`], sfp.switches[`\*`]), true
							}
							return "", false
						}
						sfp := docxParseFieldInstruction(ss)
						subFmt := sfp.switches[`\*`]
						switch sfp.cmd {
						case "PAGE":
							if dispCur > 0 {
								return docxApplyFieldFormat(strconv.Itoa(dispCur), subFmt), true
							}
						case "NUMPAGES":
							if totalPages > 0 {
								return docxApplyFieldFormat(strconv.Itoa(totalPages), subFmt), true
							}
						case "NUMWORDS":
							return docxApplyFieldFormat(strconv.Itoa(words), subFmt), true
						case "NUMCHARS":
							return docxApplyFieldFormat(strconv.Itoa(chars), subFmt), true
						case "SECTIONPAGES":
							if secPages > 0 {
								return docxApplyFieldFormat(strconv.Itoa(secPages), subFmt), true
							}
						case "SECTION":
							if secIdx >= 0 {
								return docxApplyFieldFormat(strconv.Itoa(secIdx+1), subFmt), true
							}
						case "PAGEREF":
							if len(sfp.args) >= 1 {
								if pg, ok := logicalBMPages[sfp.args[0]]; ok && pg >= 1 {
									return docxApplyFieldFormat(strconv.Itoa(pg), subFmt), true
								}
							}
						case "REF":
							if len(sfp.args) >= 1 {
								if v, ok := bmTexts[sfp.args[0]]; ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
							}
						case "DOCPROPERTY":
							if len(sfp.args) >= 1 {
								if v, ok := docxEvalDocProperty(d.Properties, strings.Join(sfp.args, " ")); ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
							}
						case "DOCVARIABLE":
							if len(sfp.args) >= 1 && d.DocVars != nil {
								vn := strings.TrimSpace(strings.Join(sfp.args, " "))
								if v, ok := d.DocVars[vn]; ok {
									return docxApplyFieldFormat(v, subFmt), true
								}
								for k, v := range d.DocVars {
									if strings.EqualFold(strings.TrimSpace(k), vn) {
										return docxApplyFieldFormat(v, subFmt), true
									}
								}
							}
						case "DATE", "TIME":
							return docxApplyFieldFormat(docxFormatDateFieldAt(now, "", sfp.switches[`\@`], sfp.cmd == "TIME"), subFmt), true
						default:
							v := resolveIfToken(ss, bmTexts, logicalBMPages, dispCur, totalPages, secPages, secIdx)
							if v != ss {
								return docxApplyFieldFormat(v, subFmt), true
							}
						}
						return "", false
					}
					if res, ok := docxEvalIfFieldRecursiveContext(ctx, raw, resolveSub, 0); ok {
						if fmtSw != "" && fp.switches[`\*`] == "" {
							r.Text = docxApplyFieldFormat(res, fmtSw)
						} else {
							r.Text = res
						}
					}
				}
			}
			if r.Text != oldText {
				changedAny = true
			}
			if fp.cmd == "PAGE" || fp.cmd == "NUMPAGES" || fp.cmd == "SECTIONPAGES" || fp.cmd == "PAGEREF" || fp.cmd == "NOTEREF" {
				pageFieldSig.WriteString(fp.cmd)
				pageFieldSig.WriteByte(':')
				pageFieldSig.WriteString(r.Text)
				pageFieldSig.WriteByte(';')
			}
		}
		var applyPageFieldsInBlocks func(secIdx int, blks []WordBlock, isHF bool)
		var applyPageFieldsInShape func(secIdx int, sh *WordShape, isHF bool)
		applyPageFieldsInPara := func(secIdx int, p *WordParagraph, isHF bool) {
			if p == nil {
				return
			}
			curPg := 0
			curTop := 0.0
			if tr, ok := paraTrackMap[p]; ok {
				curPg = bmPages[tr.bmName]
				curTop = bmTops[tr.bmName]
			}
			secPgs := secPageCounts[secIdx]
			var richChg bool
			p.Runs, richChg = evalRichIfRuns(p.Runs, bmTexts, logicalBMPages, curPg, totalPages, secPgs, secIdx)
			if richChg {
				changedAny = true
			}
			for ri := range p.Runs {
				applyPageFieldsInRun(&p.Runs[ri], secIdx, curPg, secPgs, curTop, isHF)
				if p.Runs[ri].Shape != nil {
					applyPageFieldsInShape(secIdx, p.Runs[ri].Shape, isHF)
				}
				if p.Runs[ri].VML != nil && len(p.Runs[ri].VML.textBoxes) > 0 {
					keys := make([]string, 0, len(p.Runs[ri].VML.textBoxes))
					for k := range p.Runs[ri].VML.textBoxes {
						keys = append(keys, k)
					}
					sort.Strings(keys)
					for _, k := range keys {
						applyPageFieldsInBlocks(secIdx, p.Runs[ri].VML.textBoxes[k], isHF)
					}
				}
				if p.Runs[ri].SDT != nil {
					var sdtChg bool
					p.Runs[ri].SDT.Runs, sdtChg = evalRichIfRuns(p.Runs[ri].SDT.Runs, bmTexts, logicalBMPages, curPg, totalPages, secPgs, secIdx)
					if sdtChg {
						changedAny = true
					}
					for sri := range p.Runs[ri].SDT.Runs {
						applyPageFieldsInRun(&p.Runs[ri].SDT.Runs[sri], secIdx, curPg, secPgs, curTop, isHF)
					}
				}
			}
		}
		applyPageFieldsInShape = func(secIdx int, sh *WordShape, isHF bool) {
			if sh == nil {
				return
			}
			if len(sh.Blocks) > 0 {
				applyPageFieldsInBlocks(secIdx, sh.Blocks, isHF)
			}
			for ci := range sh.Children {
				applyPageFieldsInShape(secIdx, sh.Children[ci], isHF)
			}
		}
		applyPageFieldsInBlocks = func(secIdx int, blks []WordBlock, isHF bool) {
			for i := range blks {
				blk := &blks[i]
				switch docxNormalizeBlockKind(*blk) {
				case "paragraph":
					applyPageFieldsInPara(secIdx, blk.Paragraph, isHF)
				case "table":
					if blk.Table != nil {
						for ri := range blk.Table.Rows {
							for ci := range blk.Table.Rows[ri].Cells {
								applyPageFieldsInBlocks(secIdx, blk.Table.Rows[ri].Cells[ci].Blocks, isHF)
							}
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						applyPageFieldsInBlocks(secIdx, blk.SDT.Blocks, isHF)
					}
				}
			}
		}
		seenHF := make(map[*WordHeaderFooter]bool)
		for si, sec := range d.Sections {
			if sec == nil {
				continue
			}
			applyPageFieldsInBlocks(si, sec.Blocks, false)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil && !seenHF[hf] {
					seenHF[hf] = true
					applyPageFieldsInBlocks(si, hf.Blocks, true)
				}
			}
		}
		for i := range d.Footnotes {
			applyPageFieldsInBlocks(0, d.Footnotes[i].Blocks, true)
		}
		for i := range d.Endnotes {
			applyPageFieldsInBlocks(0, d.Endnotes[i].Blocks, true)
		}
		for i := range d.Comments {
			applyPageFieldsInBlocks(0, d.Comments[i].Blocks, true)
		}
		tocSig := ""
		if hasTOC {
			tocSig = d.updateTOCWithPages(0, logicalBMPages, false, opts...)
		}
		if hasIdxTOA {
			idxPages := make(map[string]int, len(logicalBMPages))
			idxEndPages := make(map[string]int, len(bmLastPara))
			for k, v := range logicalBMPages {
				if strings.HasPrefix(k, "__ooxgo_ufbe_") {
					idxEndPages[strings.TrimPrefix(k, "__ooxgo_ufbe_")] = v
				} else {
					idxPages[k] = v
				}
			}
			paraRealPages := make(map[*WordParagraph]int, len(paraTrackMap))
			for p, tr := range paraTrackMap {
				if lp, ok := logicalBMPages[tr.bmName]; ok && lp > 0 {
					paraRealPages[p] = lp
					for _, bm := range p.Bookmarks {
						if bm != "" && idxPages[bm] <= 0 {
							idxPages[bm] = lp
						}
					}
				}
			}
			d.updateIndexAndTOAWithRanges(idxPages, idxEndPages, paraRealPages)
		}
		bmNames := make([]string, 0, len(d.Bookmarks))
		for _, bm := range d.Bookmarks {
			if bm.Name != "" && !strings.HasPrefix(bm.Name, "__ooxgo_uf") {
				bmNames = append(bmNames, bm.Name)
			}
		}
		sort.Strings(bmNames)
		for _, name := range bmNames {
			pageFieldSig.WriteString(name)
			pageFieldSig.WriteByte('@')
			pageFieldSig.WriteString(strconv.Itoa(logicalBMPages[name]))
			pageFieldSig.WriteByte(';')
		}
		curSig := pageFieldSig.String() + "|TOC:" + tocSig
		if !changedAny && ((round == 0 && !hasTOC && !hasIdxTOA) || (round > 0 && curSig == prevSig)) {
			break
		}
		prevSig = curSig
	}
	words, chars := docxCountDocWordsAndChars(d)
	d.Properties.Words = words
	d.Properties.Characters = chars
	return nil
}

// ReplacePlaceholderWithBlocks 将文档各节正文、表格单元格、SDT、页眉页脚、脚注、尾注与批注内命中placeholder的段落替换为指定WordBlock切片并返回命中总次数
// 入参: placeholder 目标占位符文本, blocks 待替换插入的块切片
// 返回: int 替换命中总次数
func (d *WordDocument) ReplacePlaceholderWithBlocks(placeholder string, blocks []WordBlock) int {
	if d == nil || placeholder == "" {
		return 0
	}
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		nb, cnt := docxReplacePlaceholderInBlockSlice(sec.Blocks, placeholder, blocks)
		sec.Blocks = nb
		total += cnt
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				nhb, hcnt := docxReplacePlaceholderInBlockSlice(hf.Blocks, placeholder, blocks)
				hf.Blocks = nhb
				total += hcnt
			}
		}
	}
	for i := range d.Footnotes {
		nb, cnt := docxReplacePlaceholderInBlockSlice(d.Footnotes[i].Blocks, placeholder, blocks)
		d.Footnotes[i].Blocks = nb
		total += cnt
	}
	for i := range d.Endnotes {
		nb, cnt := docxReplacePlaceholderInBlockSlice(d.Endnotes[i].Blocks, placeholder, blocks)
		d.Endnotes[i].Blocks = nb
		total += cnt
	}
	for i := range d.Comments {
		nb, cnt := docxReplacePlaceholderInBlockSlice(d.Comments[i].Blocks, placeholder, blocks)
		d.Comments[i].Blocks = nb
		total += cnt
	}
	d.SDTs = docxCollectAllSDTs(d)
	return total
}

// AddPageBreak 向文档最后一节追加显式分页符段落并返回指针
// 返回: *WordParagraph 分页符段落指针
func (d *WordDocument) AddPageBreak() *WordParagraph {
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{{PageBreak: true}},
	})
}

// DeleteBlock 按节索引与块索引删除指定正文块（开启TrackRevisions时转为w:del修订留痕而非物理移除）
// 入参: sectionIdx 节0基索引, blockIdx 块0基索引
// 返回: error 空文档或索引越界错误
func (d *WordDocument) DeleteBlock(sectionIdx, blockIdx int) error {
	if d == nil {
		return ErrNilArgument
	}
	if sectionIdx < 0 || sectionIdx >= len(d.Sections) || d.Sections[sectionIdx] == nil {
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, sectionIdx, len(d.Sections))
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx >= len(sec.Blocks) {
		return fmt.Errorf("%w: block index %d out of range [0,%d)", ErrOutOfRange, blockIdx, len(sec.Blocks))
	}
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		docxMarkBlockRevision(&sec.Blocks[blockIdx], "del", author, date, &nextID)
		return nil
	}
	sec.Blocks = append(sec.Blocks[:blockIdx], sec.Blocks[blockIdx+1:]...)
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// Compare 将当前基准文档与修订后文档执行段落、表格与Run结构化Diff并生成带标准w:ins/w:del修订的新文档
// 入参: other 对比目标新文档指针, opts 可选比对作者与时间戳配置
// 返回: *WordDocument 含标准修订标记的比对文档, error 空文档错误
func (d *WordDocument) Compare(other *WordDocument, opts ...WordCompareOptions) (*WordDocument, error) {
	return d.CompareContext(context.Background(), other, opts...)
}

// CompareContext 携带上下文将当前基准文档与修订后文档执行结构化Diff并生成带标准修订的新文档
// 入参: ctx 取消上下文，nil采用Background, other 对比目标新文档指针, opts 可选比对配置
// 返回: *WordDocument 含标准修订标记的比对文档, error 空文档或取消错误
func (d *WordDocument) CompareContext(ctx context.Context, other *WordDocument, opts ...WordCompareOptions) (*WordDocument, error) {
	return docxCompareDocumentsContext(ctx, d, other, opts...)
}

// ExtractSection 提取指定0基索引的节并生成独立完整的WordDocument（保留样式、主题、列表、属性及该节引用的注释与书签）
// 入参: index 目标节0基索引
// 返回: *WordDocument 提取后的独立文档, error 空文档或索引越界错误
func (d *WordDocument) ExtractSection(index int) (*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if index < 0 || index >= len(d.Sections) || d.Sections[index] == nil {
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, index, len(d.Sections))
	}
	out := docxCloneDocShell(d)
	sec := docxCloneSection(d.Sections[index])
	out.Sections = []*WordSection{sec}
	docxAttachUsedAuxToDoc(d, out)
	return out, nil
}

// SplitByHeading 按大纲级别不超过maxLevel的标题段落将文档拆分为多个独立WordDocument切片
// 入参: maxLevel 触发拆分的最大标题级别（<=0默认1）
// 返回: []*WordDocument 拆分后的子文档切片, error 空文档错误
func (d *WordDocument) SplitByHeading(maxLevel int) ([]*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if maxLevel <= 0 {
		maxLevel = 1
	}
	var docs []*WordDocument
	var curDoc *WordDocument
	var curSec *WordSection
	startNewDoc := func(templateSec *WordSection) {
		curDoc = docxCloneDocShell(d)
		curSec = docxCloneSection(templateSec)
		curSec.Blocks = nil
		curDoc.Sections = []*WordSection{curSec}
		docs = append(docs, curDoc)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, blk := range sec.Blocks {
			isSplitHeading := false
			if docxNormalizeBlockKind(blk) == "paragraph" && blk.Paragraph != nil {
				hl := docxParagraphHeadingLevel(blk.Paragraph)
				if hl >= 1 && hl <= maxLevel {
					isSplitHeading = true
				}
			}
			if isSplitHeading {
				if curDoc == nil || len(curSec.Blocks) > 0 {
					startNewDoc(sec)
				}
			} else if curDoc == nil {
				startNewDoc(sec)
			}
			curSec.Blocks = append(curSec.Blocks, blk.Clone())
		}
	}
	if len(docs) == 0 {
		cp := docxCloneDocument(d)
		cp.srcPkg = nil
		cp.srcMainPart = ""
		cp.hasOrigSnapshot = false
		cp.SDTs = docxCollectAllSDTs(cp)
		return []*WordDocument{cp}, nil
	}
	for _, sub := range docs {
		docxAttachUsedAuxToDoc(d, sub)
	}
	return docs, nil
}

// AddBookmarkRange 在单个段落指定rune起止偏移或跨段落起止偏移范围绑定书签
// 入参: name 书签名称, startPara 起始段落指针, startOffset 起始段0基rune偏移, endPara 结束段落指针, endOffset 结束段0基rune偏移
// 返回: error 参数无效、越界或段落未找到错误
func (d *WordDocument) AddBookmarkRange(name string, startPara *WordParagraph, startOffset int, endPara *WordParagraph, endOffset int) error {
	if d == nil || startPara == nil || endPara == nil {
		return ErrNilArgument
	}
	bmName := strings.TrimSpace(name)
	if bmName == "" {
		return fmt.Errorf("%w: bookmark name is empty", ErrInvalidArgument)
	}
	tagRun := func(r *WordRun) {
		if !docxStringSliceContains(r.BookmarkNames, bmName) {
			r.BookmarkNames = append(r.BookmarkNames, bmName)
		}
	}
	if startPara == endPara {
		if err := docxSplitAndTagParaRange(startPara, startOffset, endOffset, tagRun); err != nil {
			return err
		}
	} else {
		paras := docxCollectOrderedBodyParas(d)
		si, ei := -1, -1
		for i, p := range paras {
			if p == startPara && si < 0 {
				si = i
			}
			if p == endPara {
				ei = i
			}
		}
		if si < 0 || ei < 0 {
			return fmt.Errorf("%w: bookmark range paragraph", ErrNotFound)
		}
		if si > ei {
			return fmt.Errorf("%w: start paragraph appears after end paragraph", ErrInvalidArgument)
		}
		startLen := docxParagraphRuneLen(startPara)
		if startOffset < 0 || startOffset > startLen {
			return fmt.Errorf("%w: start offset %d out of [0,%d]", ErrOutOfRange, startOffset, startLen)
		}
		endLen := docxParagraphRuneLen(endPara)
		if endOffset < 0 || endOffset > endLen {
			return fmt.Errorf("%w: end offset %d out of [0,%d]", ErrOutOfRange, endOffset, endLen)
		}
		if err := docxSplitAndTagParaRange(startPara, startOffset, startLen, tagRun); err != nil {
			return err
		}
		for k := si + 1; k < ei; k++ {
			if err := docxSplitAndTagParaRange(paras[k], 0, docxParagraphRuneLen(paras[k]), tagRun); err != nil {
				return err
			}
		}
		if err := docxSplitAndTagParaRange(endPara, 0, endOffset, tagRun); err != nil {
			return err
		}
	}
	exists := false
	maxID := 0
	for _, bm := range d.Bookmarks {
		if bm.Name == bmName {
			exists = true
		}
		if id, err := strconv.Atoi(strings.TrimSpace(bm.ID)); err == nil && id > maxID {
			maxID = id
		}
	}
	if !exists {
		d.Bookmarks = append(d.Bookmarks, WordBookmark{ID: strconv.Itoa(maxID + 1), Name: bmName})
	}
	return nil
}

// AddCommentRange 在单个段落指定rune起止偏移或跨段落起止偏移范围绑定批注并返回分配的批注ID
// 入参: comment 批注条目定义, startPara 起始段落指针, startOffset 起始段0基rune偏移, endPara 结束段落指针, endOffset 结束段0基rune偏移
// 返回: int 分配的批注ID, error 参数无效、越界或段落未找到错误
func (d *WordDocument) AddCommentRange(comment WordComment, startPara *WordParagraph, startOffset int, endPara *WordParagraph, endOffset int) (int, error) {
	if d == nil || startPara == nil || endPara == nil {
		return 0, ErrNilArgument
	}
	if comment.ID < 0 {
		return 0, fmt.Errorf("%w: negative comment ID %d", ErrInvalidArgument, comment.ID)
	}
	existingIDs := make(map[int]bool, len(d.Comments))
	usedParaIDs := make(map[string]bool, len(d.Comments))
	maxID := 0
	for _, c := range d.Comments {
		existingIDs[c.ID] = true
		if c.ID > maxID {
			maxID = c.ID
		}
		if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
			usedParaIDs[pid] = true
		}
	}
	cid := comment.ID
	if cid == 0 {
		cid = maxID + 1
	} else if existingIDs[cid] {
		return 0, fmt.Errorf("%w: comment ID %d already exists", ErrInvalidArgument, cid)
	}
	explicitParaID := strings.ToUpper(strings.TrimSpace(comment.ParaID))
	if explicitParaID != "" && usedParaIDs[explicitParaID] {
		return 0, fmt.Errorf("%w: comment ParaID %q already exists", ErrInvalidArgument, explicitParaID)
	}
	tagRun := func(r *WordRun) {
		r.CommentIDs = docxAppendUniqueInt(r.CommentIDs, cid)
	}
	tagPara := func(p *WordParagraph) {
		if p != nil {
			p.CommentIDs = docxAppendUniqueInt(p.CommentIDs, cid)
		}
	}
	if startPara == endPara {
		if err := docxSplitAndTagParaRange(startPara, startOffset, endOffset, tagRun); err != nil {
			return 0, err
		}
	} else {
		paras := docxCollectOrderedBodyParas(d)
		si, ei := -1, -1
		for i, p := range paras {
			if p == startPara && si < 0 {
				si = i
			}
			if p == endPara {
				ei = i
			}
		}
		if si < 0 || ei < 0 {
			return 0, fmt.Errorf("%w: comment range paragraph", ErrNotFound)
		}
		if si > ei {
			return 0, fmt.Errorf("%w: start paragraph appears after end paragraph", ErrInvalidArgument)
		}
		startLen := docxParagraphRuneLen(startPara)
		if startOffset < 0 || startOffset > startLen {
			return 0, fmt.Errorf("%w: start offset %d out of [0,%d]", ErrOutOfRange, startOffset, startLen)
		}
		endLen := docxParagraphRuneLen(endPara)
		if endOffset < 0 || endOffset > endLen {
			return 0, fmt.Errorf("%w: end offset %d out of [0,%d]", ErrOutOfRange, endOffset, endLen)
		}
		if startOffset == 0 {
			tagPara(startPara)
		} else {
			if err := docxSplitAndTagParaRange(startPara, startOffset, startLen, tagRun); err != nil {
				return 0, err
			}
		}
		for k := si + 1; k < ei; k++ {
			tagPara(paras[k])
		}
		if endOffset == endLen && endLen > 0 {
			tagPara(endPara)
		} else {
			if err := docxSplitAndTagParaRange(endPara, 0, endOffset, tagRun); err != nil {
				return 0, err
			}
		}
	}
	cm := comment
	cm.ID = cid
	if cm.Date == "" {
		cm.Date = time.Now().UTC().Format(time.RFC3339)
	}
	if explicitParaID != "" {
		cm.ParaID = explicitParaID
	} else {
		cm.ParaID = docxAllocUniqueCommentParaID(d.Comments)
	}
	cm.Blocks = docxCloneBlocks(comment.Blocks)
	if len(comment.Mentions) > 0 {
		cm.Mentions = append([]WordCommentMention(nil), comment.Mentions...)
	} else {
		cm.Mentions = docxExtractCommentMentions(cm.Blocks, comment.RawExtXML)
	}
	if len(comment.Reactions) > 0 {
		cm.Reactions = make([]WordCommentReaction, len(comment.Reactions))
		for i, rx := range comment.Reactions {
			cm.Reactions[i] = WordCommentReaction{
				Type:  rx.Type,
				Users: append([]WordCommentReactionUser(nil), rx.Users...),
			}
		}
	}
	if comment.Task != nil {
		tk := *comment.Task
		if len(comment.Task.AssignedTo) > 0 {
			tk.AssignedTo = append([]WordCommentTaskUser(nil), comment.Task.AssignedTo...)
		}
		cm.Task = &tk
	}
	cm.RawExtXML = bytes.Clone(comment.RawExtXML)
	d.Comments = append(d.Comments, cm)
	return cid, nil
}

// ReplaceTextWithRuns 跨Run精准定位整份文档中所有匹配target并替换为富文本Run切片（支持TrackRevisions留痕）
// 入参: target 待替换目标文本, replacement 替换后的富文本Run切片
// 返回: int 实际替换总次数
func (d *WordDocument) ReplaceTextWithRuns(target string, replacement []WordRun) int {
	if d == nil || target == "" {
		return 0
	}
	author, date := "", ""
	nextID := 1
	if d.TrackRevisions {
		author, date = docxDefaultRevisionAuthor(d)
		nextID = docxNextRevisionID(d)
	}
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				total += docxReplaceBlocksWithRuns(hf.Blocks, target, replacement, d.TrackRevisions, author, date, &nextID)
			}
		}
		total += docxReplaceBlocksWithRuns(sec.Blocks, target, replacement, d.TrackRevisions, author, date, &nextID)
	}
	for i := range d.Footnotes {
		total += docxReplaceBlocksWithRuns(d.Footnotes[i].Blocks, target, replacement, d.TrackRevisions, author, date, &nextID)
	}
	for i := range d.Endnotes {
		total += docxReplaceBlocksWithRuns(d.Endnotes[i].Blocks, target, replacement, d.TrackRevisions, author, date, &nextID)
	}
	for i := range d.Comments {
		total += docxReplaceBlocksWithRuns(d.Comments[i].Blocks, target, replacement, d.TrackRevisions, author, date, &nextID)
	}
	return total
}

// SplitTable 在指定0基行索引处将表格原地拆分为两个独立表格并安全解除跨切点纵向合并
// 入参: tbl 待拆分目标表格指针, splitRow 拆分行索引（1..len(Rows)-1）
// 返回: *WordTable 拆分产生的后半表格指针, error 参数空、越界或未找到错误
func (d *WordDocument) SplitTable(tbl *WordTable, splitRow int) (*WordTable, error) {
	if d == nil || tbl == nil {
		return nil, ErrNilArgument
	}
	if splitRow <= 0 || splitRow >= len(tbl.Rows) {
		return nil, fmt.Errorf("%w: splitRow %d out of range (0,%d)", ErrOutOfRange, splitRow, len(tbl.Rows))
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if t2, ok := docxSplitTableInBlocks(&sec.Blocks, tbl, splitRow); ok {
			return t2, nil
		}
	}
	return nil, fmt.Errorf("%w: target table", ErrNotFound)
}

// MergeParagraphs 将后一段落内容并入前一段落末尾并从所在块列表中移除后一段落（开启TrackRevisions时标记前段段落标记为w:del修订）
// 入参: first 前驱目标段落指针, second 后继被合并段落指针
// 返回: error 参数空或段落未找到错误
func (d *WordDocument) MergeParagraphs(first, second *WordParagraph) error {
	if d == nil || first == nil || second == nil {
		return ErrNilArgument
	}
	if first == second {
		return nil
	}
	foundFirst := false
	for _, sec := range d.Sections {
		if sec != nil && docxContainsParaInBlocks(sec.Blocks, first) {
			foundFirst = true
			break
		}
	}
	if !foundFirst {
		return fmt.Errorf("%w: first paragraph", ErrNotFound)
	}
	if d.TrackRevisions {
		foundSecond := false
		for _, sec := range d.Sections {
			if sec != nil && docxContainsParaInBlocks(sec.Blocks, second) {
				foundSecond = true
				break
			}
		}
		if !foundSecond {
			return fmt.Errorf("%w: second paragraph", ErrNotFound)
		}
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		if first.MarkRun == nil {
			first.MarkRun = &WordRun{}
		}
		first.MarkRun.Revision = &WordRevision{Type: "del", ID: nextID, Author: author, Date: date}
		return nil
	}
	removed := false
	for _, sec := range d.Sections {
		if sec != nil && docxRemoveParaFromBlocks(&sec.Blocks, second) {
			removed = true
			break
		}
	}
	if !removed {
		return fmt.Errorf("%w: second paragraph", ErrNotFound)
	}
	if second.MathPara != nil {
		if first.MathPara == nil && len(first.Runs) == 0 && len(second.Runs) == 0 {
			first.MathPara = docxCloneMath(second.MathPara)
		} else {
			if first.MathPara != nil && len(first.Runs) == 0 {
				for _, im := range docxDemoteMathParaToInline(first.MathPara) {
					first.Runs = append(first.Runs, WordRun{Math: im})
				}
				first.MathPara = nil
			}
			for _, im := range docxDemoteMathParaToInline(second.MathPara) {
				first.Runs = append(first.Runs, WordRun{Math: im})
			}
		}
	} else if first.MathPara != nil && len(first.Runs) == 0 && len(second.Runs) > 0 {
		for _, im := range docxDemoteMathParaToInline(first.MathPara) {
			first.Runs = append(first.Runs, WordRun{Math: im})
		}
		first.MathPara = nil
	}
	for _, r := range second.Runs {
		first.Runs = append(first.Runs, docxCloneRun(r))
	}
	for _, bm := range second.Bookmarks {
		if !docxStringSliceContains(first.Bookmarks, bm) {
			first.Bookmarks = append(first.Bookmarks, bm)
		}
	}
	for _, cid := range second.CommentIDs {
		first.CommentIDs = docxAppendUniqueInt(first.CommentIDs, cid)
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// FindList 按列表编号ID查找对应的WordListDef定义指针
// 入参: listID 目标列表编号ID
// 返回: *WordListDef 命中的列表定义指针, bool 是否存在
func (d *WordDocument) FindList(listID int) (*WordListDef, bool) {
	if d == nil || listID <= 0 {
		return nil, false
	}
	for i := range d.Lists {
		if d.Lists[i].ID == listID {
			return &d.Lists[i], true
		}
	}
	return nil, false
}

// DeleteList 按列表编号ID删除文档中的编号列表定义并同步清理全文档段落残留ListID/ListLevel（未找到返回ErrNotFound）
// 入参: listID 待删除列表编号ID
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteList(listID int) error {
	if d == nil {
		return ErrNilArgument
	}
	for i := range d.Lists {
		if d.Lists[i].ID == listID {
			d.Lists = append(d.Lists[:i], d.Lists[i+1:]...)
			docxClearParagraphListID(d, listID)
			return nil
		}
	}
	return fmt.Errorf("%w: list %d", ErrNotFound, listID)
}

// UpdateList 按def.ID原地更新文档中已存在的编号列表定义（未找到返回ErrNotFound）
// 入参: def 更新后的列表定义
// 返回: error 空文档、ID非法或未找到错误
func (d *WordDocument) UpdateList(def WordListDef) error {
	if d == nil {
		return ErrNilArgument
	}
	if def.ID <= 0 {
		return fmt.Errorf("%w: list ID must be positive", ErrInvalidArgument)
	}
	for i := range d.Lists {
		if d.Lists[i].ID == def.ID {
			d.Lists[i] = def
			return nil
		}
	}
	return fmt.Errorf("%w: list %d", ErrNotFound, def.ID)
}

// AddXE 向目标段落追加标准XE索引项隐藏域Run
// 入参: p 目标段落指针, entry 索引词条文本（支持主词:子词）, switches 可选附加开关（如\b/\i/\r bm/\t "See..."）
// 返回: error 参数无效错误
func (d *WordDocument) AddXE(p *WordParagraph, entry string, switches ...string) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	e := strings.TrimSpace(entry)
	if e == "" {
		return fmt.Errorf("%w: XE entry is empty", ErrInvalidArgument)
	}
	var sb strings.Builder
	sb.WriteString(`XE "`)
	sb.WriteString(strings.ReplaceAll(e, `"`, `\"`))
	sb.WriteByte('"')
	for _, sw := range switches {
		if s := strings.TrimSpace(sw); s != "" {
			sb.WriteByte(' ')
			sb.WriteString(s)
		}
	}
	p.Runs = append(p.Runs, WordRun{FieldInstr: sb.String(), Hidden: true, ExplicitHidden: true})
	return nil
}

// AddTA 向目标段落追加标准TA引文表项隐藏域Run
// 入参: p 目标段落指针, longCitation 长引文文本, category 分类号（1..16，<=0默认1）, shortCitation 可选短引文标识
// 返回: error 参数无效错误
func (d *WordDocument) AddTA(p *WordParagraph, longCitation string, category int, shortCitation ...string) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	lc := strings.TrimSpace(longCitation)
	if lc == "" {
		return fmt.Errorf("%w: TA citation is empty", ErrInvalidArgument)
	}
	if category <= 0 || category > 16 {
		category = 1
	}
	var sb strings.Builder
	sb.WriteString(`TA \l "`)
	sb.WriteString(strings.ReplaceAll(lc, `"`, `\"`))
	sb.WriteByte('"')
	if len(shortCitation) > 0 && strings.TrimSpace(shortCitation[0]) != "" {
		sb.WriteString(` \s "`)
		sb.WriteString(strings.ReplaceAll(strings.TrimSpace(shortCitation[0]), `"`, `\"`))
		sb.WriteByte('"')
	}
	sb.WriteString(` \c `)
	sb.WriteString(strconv.Itoa(category))
	p.Runs = append(p.Runs, WordRun{FieldInstr: sb.String(), Hidden: true, ExplicitHidden: true})
	return nil
}

// AddTC 向目标段落追加标准TC目录项隐藏域Run
// 入参: p 目标段落指针, text 目录项标题文本, level 目录层级（1..9，<=0默认1）, tableID 可选目录类别标识（\f）
// 返回: error 参数无效错误
func (d *WordDocument) AddTC(p *WordParagraph, text string, level int, tableID ...string) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	t := strings.TrimSpace(text)
	if t == "" {
		return fmt.Errorf("%w: TC text is empty", ErrInvalidArgument)
	}
	if level <= 0 || level > 9 {
		level = 1
	}
	var sb strings.Builder
	sb.WriteString(`TC "`)
	sb.WriteString(strings.ReplaceAll(t, `"`, `\"`))
	sb.WriteString(`" \l `)
	sb.WriteString(strconv.Itoa(level))
	if len(tableID) > 0 && strings.TrimSpace(tableID[0]) != "" {
		sb.WriteString(` \f `)
		sb.WriteString(strings.TrimSpace(tableID[0]))
	}
	p.Runs = append(p.Runs, WordRun{FieldInstr: sb.String(), Hidden: true, ExplicitHidden: true})
	return nil
}

// InsertBlock 在指定节的指定块位置插入新块（支持插在末尾，开启TrackRevisions时自动生成w:ins修订）
// 入参: sectionIdx 节0基索引, blockIdx 目标插入0基索引, blk 待插入块
// 返回: error 空文档或索引越界错误
func (d *WordDocument) InsertBlock(sectionIdx, blockIdx int, blk WordBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	if sectionIdx < 0 || sectionIdx >= len(d.Sections) || d.Sections[sectionIdx] == nil {
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, sectionIdx, len(d.Sections))
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx > len(sec.Blocks) {
		return fmt.Errorf("%w: block index %d out of range [0,%d]", ErrOutOfRange, blockIdx, len(sec.Blocks))
	}
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		docxMarkBlockInsertedIfUntracked(&blk, author, date, &nextID)
	}
	sec.Blocks = append(sec.Blocks, WordBlock{})
	copy(sec.Blocks[blockIdx+1:], sec.Blocks[blockIdx:])
	sec.Blocks[blockIdx] = blk
	return nil
}

// SetProtection 设置文档编辑保护与写保护配置（prot.Edit空值默认"readOnly"，合法值"readOnly"/"comments"/"trackedChanges"/"forms"，非空Password/WritePassword自动派生SHA-512哈希）
// 入参: prot 文档保护配置
// 返回: error 空文档、非法保护模式或口令哈希错误
func (d *WordDocument) SetProtection(prot WordProtection) error {
	if d == nil {
		return ErrNilArgument
	}
	norm, err := docxNormalizeWordProtection(prot)
	if err != nil {
		return err
	}
	d.Protection = norm
	return nil
}

// SetWriteProtection 设置文档修改写保护与可选只读推荐及SHA-512口令哈希
// 入参: password 写保护明文口令，为空表示无口令写保护, recommended 是否启用只读打开推荐提示
// 返回: error 空文档或口令哈希错误
func (d *WordDocument) SetWriteProtection(password []byte, recommended bool) error {
	if d == nil {
		return ErrNilArgument
	}
	if d.Protection == nil {
		d.Protection = &WordProtection{}
	}
	d.Protection.WriteProtect = true
	d.Protection.WriteProtectRecommended = recommended
	if len(password) > 0 {
		ph, err := hashProtectionPassword(password, "SHA-512", 100000)
		if err != nil {
			return err
		}
		d.Protection.WriteHash = ph
	} else {
		d.Protection.WriteHash = ProtectionHash{}
	}
	return nil
}

// VerifyProtectionPassword 校验给定明文口令是否匹配文档编辑保护或写保护口令哈希
// 入参: pw 待校验明文口令字节
// 返回: bool 口令是否匹配
func (d *WordDocument) VerifyProtectionPassword(pw []byte) bool {
	ok, err := d.VerifyProtectionPasswordContext(context.Background(), pw)
	return err == nil && ok
}

// VerifyProtectionPasswordContext 携带上下文校验给定明文口令是否匹配文档编辑保护或写保护口令哈希
// 入参: ctx 取消上下文，nil采用Background, pw 待校验明文口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (d *WordDocument) VerifyProtectionPasswordContext(ctx context.Context, pw []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if d == nil {
		return false, nil
	}
	return d.Protection.VerifyPasswordContext(ctx, pw)
}

// WriteToContext 携带上下文将WordDocument按ECMA-376标准与OPC增量保真写出至目标流（若文档来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil采用Background, w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出、加密或取消错误
func (d *WordDocument) WriteToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	return d.writeToContext(ctx, w, opts...)
}

// SaveFileContext 携带上下文将WordDocument写出并保存为本地DOCX文件（原地覆写先写临时文件再原子替换；若文档来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消上下文，nil采用Background, path 目标文件路径, opts 写出选项列表
// 返回: error 保存或取消错误
func (d *WordDocument) SaveFileContext(ctx context.Context, path string, opts ...WriteOption) error {
	if d == nil {
		return ErrNilArgument
	}
	return saveOOXMLFileAtomic(ctx, path, func(w io.Writer) (int64, error) {
		return d.WriteToContext(ctx, w, opts...)
	})
}

// WriteTo 将WordDocument按ECMA-376标准明文写出至目标流并满足io.WriterTo接口
// 入参: w 目标输出流
// 返回: int64 写入字节总数, error 写出错误
func (d *WordDocument) WriteTo(w io.Writer) (int64, error) {
	return d.writeToContext(context.Background(), w)
}

// WriteToWithOptions 携带写出选项将WordDocument按ECMA-376标准打包并通过流式加密Sink、OPC增量保真与额外部件透传写出至目标流
// 入参: w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出或加密错误
func (d *WordDocument) WriteToWithOptions(w io.Writer, opts ...WriteOption) (int64, error) {
	return d.writeToContext(context.Background(), w, opts...)
}

// SaveFile 将WordDocument写出并保存为本地DOCX文件（支持加密、增量保真与元数据选项）
// 入参: path 目标文件路径, opts 写出选项列表
// 返回: error 保存错误
func (d *WordDocument) SaveFile(path string, opts ...WriteOption) error {
	return d.SaveFileContext(context.Background(), path, opts...)
}

// writeToContext 执行带上下文取消检查与OPC源包增量保真的核心DOCX写出流程
// 入参: ctx 取消上下文，nil采用Background, w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出、加密或取消错误
func (d *WordDocument) writeToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	if d == nil || w == nil {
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
	}()
	var props DocumentProperties
	if cfg.hasProps {
		var perr error
		props, perr = opcMergeCustomPropsFromPkgStrict(d.srcPkg, cfg.hasProps, cfg.props)
		if perr != nil {
			return 0, perr
		}
	} else if !d.Properties.isZero() {
		props = d.Properties
	}
	docPart := "word/document.xml"
	mainCT := ctWordMain
	preserve := d.srcPkg != nil && cfg.shouldPreserveOriginal()
	if preserve {
		if d.srcMainPart != "" {
			docPart = cleanOPCPartPath(d.srcMainPart)
		}
		if origCT := d.srcPkg.contentType(docPart); origCT != "" {
			mainCT = origCT
		}
	}
	st := &docxWriterState{
		ow:                  newOPCWriter(),
		srcPkg:              nil,
		nextDocPrID:         1,
		nextParaID:          0x10000001,
		partRelSeq:          make(map[string]int),
		partRelCache:        make(map[string]string),
		mediaCache:          make(map[string]string),
		copiedSrcParts:      make(map[string]string),
		numByListID:         make(map[int]int),
		hfRIDCache:          make(map[*WordHeaderFooter]string),
		commentReplies:      make(map[int][]int),
		activeComments:      make(map[int]bool),
		activeBookmarks:     make(map[string]int),
		wroteCustomXMLParts: make(map[string]bool),
	}
	if cfg.hasCompressionLevel {
		st.ow.setCompressionLevel(cfg.compressionLevel)
	}
	st.prepareComments(d.Comments)
	if preserve {
		st.srcPkg = d.srcPkg
	}
	st.ow.setProperties(props)
	st.ow.addRootRel("rId1", relTypeOfficeDocument, docPart)
	st.buildPackageWithPart(d, docPart, mainCT, preserve)
	if preserve {
		managedParts := map[string]bool{
			normalizeOPCPartName(docPart): true,
			"word/styles.xml":             true,
			"word/settings.xml":           true,
			"word/footnotes.xml":          true,
			"word/endnotes.xml":           true,
			"word/comments.xml":           true,
			"word/commentsextended.xml":   true,
			"word/commentsextensible.xml": true,
			"word/commentsids.xml":        true,
			"word/tasks.xml":              true,
			"word/people.xml":             true,
			"docprops/core.xml":           true,
			"docprops/app.xml":            true,
			"docprops/custom.xml":         true,
		}
		markSrcRelManaged := func(rt string) {
			if rel, ok := d.srcPkg.firstRelByType(docPart, rt); ok {
				if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
					managedParts[normalizeOPCPartName(target)] = true
				}
			}
		}
		for _, rt := range []string{
			docxRelTypeStyles,
			docxRelTypeSettings,
			relTypeFootnotes,
			relTypeEndnotes,
			relTypeComments,
			docxRelTypeCommentsExtended,
			docxRelTypeCommentsExtensible,
			docxRelTypeCommentsIDs,
			docxRelTypeTasks,
			docxRelTypePeople,
		} {
			markSrcRelManaged(rt)
		}
		if st.wroteGlossaryPart || d.glossaryModified {
			managedParts["word/glossary/document.xml"] = true
			gPart := "word/glossary/document.xml"
			if rel, ok := d.srcPkg.firstRelByType(docPart, docxRelTypeGlossary); ok {
				if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
					gPart = target
					managedParts[normalizeOPCPartName(target)] = true
				}
			}
			if gRels, gerr := d.srcPkg.partRelsList(gPart); gerr == nil {
				for _, rel := range gRels {
					if target := d.srcPkg.resolveTarget(gPart, rel.Target); target != "" {
						managedParts[normalizeOPCPartName(target)] = true
					}
				}
			}
		}
		if len(d.WebSettingsXML) > 0 {
			managedParts["word/websettings.xml"] = true
			markSrcRelManaged(docxRelTypeWebSettings)
		}
		if !st.preserveNumbering {
			managedParts["word/numbering.xml"] = true
			markSrcRelManaged(docxRelTypeNumbering)
		}
		if st.wroteThemePart || d.Theme == nil {
			managedParts["word/theme/theme1.xml"] = true
			markSrcRelManaged(relTypeTheme)
		}
		for p := range st.wroteCustomXMLParts {
			managedParts[p] = true
		}
		if d.customXMLCleared || d.sourcesModified || len(st.wroteCustomXMLParts) > 0 {
			for _, sp := range d.srcPkg.listParts() {
				sn := normalizeOPCPartName(sp)
				if strings.HasPrefix(sn, "customxml/") {
					managedParts[sn] = true
				}
			}
			if srcRels, rerr := d.srcPkg.partRelsList(docPart); rerr == nil {
				for _, rel := range srcRels {
					if matchRelType(rel.Type, relTypeCustomXML) {
						if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
							managedParts[normalizeOPCPartName(target)] = true
							if cRels, cerr := d.srcPkg.partRelsList(target); cerr == nil {
								for _, cr := range cRels {
									if ctTarget := d.srcPkg.resolveTarget(target, cr.Target); ctTarget != "" {
										managedParts[normalizeOPCPartName(ctTarget)] = true
									}
								}
							}
						}
					}
				}
			}
		}
		if st.wroteFontTable {
			managedParts["word/fonttable.xml"] = true
			ftPart := "word/fontTable.xml"
			if rel, ok := d.srcPkg.firstRelByType(docPart, docxRelTypeFontTable); ok {
				if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
					ftPart = target
					managedParts[normalizeOPCPartName(target)] = true
				}
			}
			if fRels, ferr := d.srcPkg.partRelsList(ftPart); ferr == nil {
				for _, rel := range fRels {
					if target := d.srcPkg.resolveTarget(ftPart, rel.Target); target != "" {
						managedParts[normalizeOPCPartName(target)] = true
					}
				}
			}
		}
		if srcRels, rerr := d.srcPkg.partRelsList(docPart); rerr == nil {
			for _, rel := range srcRels {
				if matchRelType(rel.Type, docxRelTypeHeader) || matchRelType(rel.Type, docxRelTypeFooter) {
					if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
						managedParts[normalizeOPCPartName(target)] = true
					}
				}
			}
		}
		skipDocRels := map[string]bool{
			docxRelTypeStyles:             true,
			docxRelTypeSettings:           true,
			docxRelTypeHeader:             true,
			docxRelTypeFooter:             true,
			relTypeFootnotes:              true,
			relTypeEndnotes:               true,
			relTypeComments:               true,
			docxRelTypeCommentsExtended:   true,
			docxRelTypeCommentsExtensible: true,
			docxRelTypeCommentsIDs:        true,
			docxRelTypeTasks:              true,
			docxRelTypePeople:             true,
			relTypeHyperlink:              true,
			relTypeImage:                  true,
			relTypeChart:                  true,
			relTypeChartEx:                true,
			relTypeDiagramData:            true,
			relTypeDiagramLayout:          true,
			relTypeDiagramQuickStyle:      true,
			relTypeDiagramColors:          true,
			relTypeDiagramDrawing:         true,
			docxRelTypeControl:            true,
			docxRelTypeAltChunk:           true,
			docxRelTypeContentPart:        true,
		}
		if st.wroteGlossaryPart || d.glossaryModified {
			skipDocRels[docxRelTypeGlossary] = true
		}
		if len(d.WebSettingsXML) > 0 {
			skipDocRels[docxRelTypeWebSettings] = true
		}
		if !st.preserveNumbering {
			skipDocRels[docxRelTypeNumbering] = true
		}
		if st.wroteThemePart || d.Theme == nil {
			skipDocRels[relTypeTheme] = true
		}
		if len(st.wroteCustomXMLParts) > 0 || d.customXMLCleared || d.sourcesModified {
			skipDocRels[relTypeCustomXML] = true
		}
		if st.wroteFontTable {
			skipDocRels[docxRelTypeFontTable] = true
		}
		if cfg.stripMacros {
			managedParts["word/vbaproject.bin"] = true
			managedParts["word/vbadata.xml"] = true
			managedParts["word/vbasignature.bin"] = true
			skipDocRels[relTypeVBAProject] = true
			skipDocRels[relTypeVBAData] = true
			skipDocRels[relTypeVBASig] = true
		}
		if err := st.ow.mergePreservedPartRels(d.srcPkg, docPart, skipDocRels); err != nil {
			return 0, err
		}
		stylesPart := st.resolveAuxPartPath(docPart, docxRelTypeStyles, "word/styles.xml")
		if d.srcPkg.hasPart(stylesPart) {
			if err := st.ow.mergePreservedPartRels(d.srcPkg, stylesPart, nil); err != nil {
				return 0, err
			}
		}
		if st.mergedNumbering {
			numPart := st.resolveAuxPartPath(docPart, docxRelTypeNumbering, "word/numbering.xml")
			if err := st.ow.mergePreservedPartRels(d.srcPkg, numPart, nil); err != nil {
				return 0, err
			}
		}
		skipSettingsRels := map[string]bool{
			docxRelTypeMailMergeSource:       true,
			docxRelTypeMailMergeHeaderSource: true,
		}
		settingsPart := st.resolveAuxPartPath(docPart, docxRelTypeSettings, "word/settings.xml")
		if err := st.ow.mergePreservedPartRels(d.srcPkg, settingsPart, skipSettingsRels); err != nil {
			return 0, err
		}
		orphanCandidates := make(map[string]bool)
		for _, sp := range d.srcPkg.listParts() {
			sn := normalizeOPCPartName(sp)
			if strings.HasPrefix(sn, "word/media/") || strings.HasPrefix(sn, "word/charts/") || strings.HasPrefix(sn, "word/diagrams/") {
				if !st.ow.hasPart(sn) {
					orphanCandidates[sn] = true
					managedParts[sn] = true
				}
			}
		}
		if len(orphanCandidates) > 0 {
			visitedRef := make(map[string]bool)
			var refQueue []string
			enqueueRef := func(p string) {
				cp := cleanOPCPartPath(p)
				np := normalizeOPCPartName(cp)
				if np == "" || visitedRef[np] {
					return
				}
				visitedRef[np] = true
				refQueue = append(refQueue, cp)
			}
			for _, wp := range st.ow.parts {
				enqueueRef(wp.name)
			}
			for _, sp := range d.srcPkg.listParts() {
				sn := normalizeOPCPartName(sp)
				if sn != "" && sn != "[content_types].xml" && !strings.HasSuffix(sn, ".rels") && !isOPCSignaturePart(sn) && !managedParts[sn] {
					enqueueRef(sp)
				}
			}
			for head := 0; head < len(refQueue); head++ {
				cur := refQueue[head]
				var rels []opcRel
				if st.ow.hasPart(cur) {
					rels = st.ow.partRels[cleanOPCPartPath(cur)]
				} else if rlist, rerr := d.srcPkg.partRelsList(cur); rerr == nil {
					rels = rlist
				}
				for _, rel := range rels {
					if strings.EqualFold(rel.TargetMode, "External") {
						continue
					}
					tgt := d.srcPkg.resolveTarget(cur, rel.Target)
					tn := normalizeOPCPartName(tgt)
					if orphanCandidates[tn] && managedParts[tn] {
						delete(managedParts, tn)
						enqueueRef(tgt)
					}
				}
			}
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if cfg.hasThumbnail {
			managedRootRels[relTypeThumbnail] = true
			for _, tp := range opcCollectThumbnailParts(d.srcPkg) {
				managedParts[tp] = true
			}
		}
		if err := st.ow.copyPreservedParts(d.srcPkg, managedParts, managedRootRels); err != nil {
			return 0, err
		}
	}
	st.ow.applyExtra(cfg)
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	sinkCfg := cfg
	sinkCfg.stripMacros = false
	sinkCfg.stripPrinterSettings = false
	sinkCfg.stripExternalLinks = false
	sinkCfg.deterministic = false
	sinkCfg.documentVariant = ""
	sinkCfg.vbaProject = nil
	sinkCfg.hasThumbnail = false
	sinkCfg.sensitivityLabels = nil
	sinkCfg.strictConformance = false
	sinkCfg.hasProps = false
	sinkCfg.extraParts = nil
	sinkCfg.extraRels = nil
	sinkCfg.extraContentTypes = nil
	sinkCfg.customXMLParts = nil
	sink, err := newOOXMLStreamSink(w, sinkCfg)
	if err != nil {
		return 0, err
	}
	if err := st.ow.writeTo(sink); err != nil {
		sink.Abort()
		var written int64
		if sink.outCW != nil {
			written = sink.outCW.n
		}
		return written, err
	}
	return sink.FinishContext(ctx)
}

// resolveAuxPartPath 按源包关系解析辅助部件实际路径，源包无对应部件时回退默认路径
// 入参: docPart 主文档部件路径, relType 关系类型URI, defaultPath 默认部件路径
// 返回: string 规范化后的辅助部件目标路径
func (s *docxWriterState) resolveAuxPartPath(docPart, relType, defaultPath string) string {
	if s != nil && s.srcPkg != nil {
		if rel, ok := s.srcPkg.firstRelByType(docPart, relType); ok {
			if target := s.srcPkg.resolveTarget(docPart, rel.Target); target != "" && s.srcPkg.hasPart(target) {
				if orig := s.srcPkg.partOriginalName(target); orig != "" {
					return orig
				}
				return cleanOPCPartPath(target)
			}
		}
	}
	return defaultPath
}

// reserveSrcPartRelIDs 扫描源OPC包指定部件已有关系并将其非签名关系ID登记至预留表以防止新关系抢占透传XML引用的rId
// 入参: part 源部件路径, skipRelTypes 明确被替换无需预留的关系类型集合
func (s *docxWriterState) reserveSrcPartRelIDs(part string, skipRelTypes map[string]bool) {
	if s == nil || s.srcPkg == nil {
		return
	}
	key := cleanOPCPartPath(part)
	norm := normalizeOPCPartName(key)
	if s.scannedSrcRels == nil {
		s.scannedSrcRels = make(map[string]bool)
	}
	s.scannedSrcRels[norm] = true
	rels, err := s.srcPkg.partRelsList(key)
	if err != nil || len(rels) == 0 {
		return
	}
	if s.reservedRelIDs == nil {
		s.reservedRelIDs = make(map[string]map[string]bool)
	}
	used := s.reservedRelIDs[norm]
	if used == nil {
		used = make(map[string]bool, len(rels))
		s.reservedRelIDs[norm] = used
	}
	for _, rel := range rels {
		if isOPCSignatureRel(s.srcPkg, key, rel) {
			continue
		}
		if len(skipRelTypes) > 0 && opcRelMatchesSet(rel.Type, skipRelTypes) {
			continue
		}
		if id := strings.ToLower(strings.TrimSpace(rel.ID)); id != "" {
			used[id] = true
		}
	}
}

// nextRelID 为指定部件分配顺序递增且避开源包保留关系ID的关系标识rIdN
// 入参: part 源部件路径
// 返回: string 新分配的关系ID
func (s *docxWriterState) nextRelID(part string) string {
	key := cleanOPCPartPath(part)
	norm := normalizeOPCPartName(key)
	if s.srcPkg != nil && !s.scannedSrcRels[norm] {
		s.reserveSrcPartRelIDs(key, nil)
	}
	res := s.reservedRelIDs[norm]
	for {
		s.partRelSeq[key]++
		cand := "rId" + strconv.Itoa(s.partRelSeq[key])
		low := strings.ToLower(cand)
		if res != nil && res[low] {
			continue
		}
		conflict := false
		if s.ow != nil {
			for _, er := range s.ow.partRels[key] {
				if strings.EqualFold(er.ID, cand) {
					conflict = true
					break
				}
			}
		}
		if !conflict {
			return cand
		}
	}
}

// addExternalRel 向指定部件追加TargetMode="External"的外部超链接关系并返回rId
// 入参: part 源部件路径, relType 关系类型URI, target 外部目标URI
// 返回: string 分配或复用的关系ID
func (s *docxWriterState) addExternalRel(part, relType, target string) string {
	cleaned := cleanOPCPartPath(part)
	cacheKey := cleaned + "|ext|" + relType + "|" + target
	if rid, ok := s.partRelCache[cacheKey]; ok {
		return rid
	}
	rid := s.nextRelID(cleaned)
	s.ow.partRels[cleaned] = append(s.ow.partRels[cleaned], opcRel{
		ID:         rid,
		Type:       relType,
		Target:     target,
		TargetMode: "External",
	})
	s.partRelCache[cacheKey] = rid
	return rid
}

// addInternalRel 向指定部件追加内部部件关系并按目标路径去重返回rId
// 入参: part 源部件路径, relType 关系类型URI, target 内部相对目标路径
// 返回: string 分配或复用的关系ID
func (s *docxWriterState) addInternalRel(part, relType, target string) string {
	cleaned := cleanOPCPartPath(part)
	cacheKey := cleaned + "|int|" + relType + "|" + target
	if rid, ok := s.partRelCache[cacheKey]; ok {
		return rid
	}
	rid := s.nextRelID(cleaned)
	s.ow.addPartRel(cleaned, rid, relType, target)
	s.partRelCache[cacheKey] = rid
	return rid
}

// registerMediaBytes 对媒体字节按SHA-256哈希去重写入word/media并在指定部件注册图片关系返回rId
// 入参: part 引用媒体资源的源部件路径, format 媒体格式名, data 原始媒体字节
// 返回: string 分配或复用的图片关系ID
func (s *docxWriterState) registerMediaBytes(part, format string, data []byte) string {
	ext, mime := normalizeImageExtAndCT(data, format)
	s.ow.setDefaultContentType(ext, mime)
	sum := sha256.Sum256(data)
	cacheKey := ext + ":" + hex.EncodeToString(sum[:])
	fileName, ok := s.mediaCache[cacheKey]
	if !ok {
		for {
			s.nextMediaID++
			cand := "image" + strconv.Itoa(s.nextMediaID) + "." + ext
			full := "word/media/" + cand
			if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
				fileName = cand
				break
			}
		}
		s.ow.addPart("word/media/"+fileName, "", data)
		s.mediaCache[cacheKey] = fileName
	}
	return s.addInternalRel(part, relTypeImage, docxRelTargetPath(part, "word/media/"+fileName))
}

// registerImagePair 注册图像字节并返回主blip关系ID及可选svgBlip关系ID（SVG自动同时嵌入PNG回退图与SVG源）
// 入参: part 引用图像的源部件路径, img 图像对象指针
// 返回: string 主图像关系ID, string SVG扩展图像关系ID
func (s *docxWriterState) registerImagePair(part string, img *WordImage) (mainRID, svgRID string) {
	isSVG := len(img.SVGData) > 0 || strings.EqualFold(img.Format, "svg") || baseimg.Detect(img.Data) == "svg"
	if isSVG {
		svgBytes := img.SVGData
		if len(svgBytes) == 0 {
			svgBytes = img.Data
		}
		var pngBytes []byte
		if len(img.Data) > 0 && !strings.EqualFold(img.Format, "svg") && baseimg.Detect(img.Data) != "svg" {
			pngBytes = img.Data
		} else if gen, _, _, perr := buildSVGBlipFallbackPNG(svgBytes, img.Width, img.Height); perr == nil && len(gen) > 0 {
			pngBytes = gen
		} else if gen, ok := rasterizeSVGToFallbackPNG(svgBytes, img.Width, img.Height, nil); ok {
			pngBytes = gen
		}
		if len(pngBytes) > 0 {
			mainRID = s.registerMediaBytes(part, "png", pngBytes)
			svgRID = s.registerMediaBytes(part, "svg", svgBytes)
			return mainRID, svgRID
		}
		return s.registerMediaBytes(part, "svg", svgBytes), ""
	}
	return s.registerMediaBytes(part, img.Format, img.Data), ""
}

// registerWordLists 将WordDocument.Lists中显式声明的多级列表预注册到numbering表（持久化递增abstractNumId并在同ID更新时原地替换）
// 入参: lists 多级列表定义切片
func (s *docxWriterState) registerWordLists(lists []WordListDef) {
	usedID := make(map[int]bool, len(s.numDefs)+len(lists)+len(s.numByListID))
	existingIdx := make(map[int]int, len(s.numDefs))
	nextAbs := s.baseAbstractID
	nextID := s.baseNumID + 1
	for i, d := range s.numDefs {
		if d.id > 0 {
			usedID[d.id] = true
			existingIdx[d.id] = i
			if d.id >= nextID {
				nextID = d.id + 1
			}
		}
		if d.abstractID >= nextAbs {
			nextAbs = d.abstractID + 1
		}
	}
	for _, nid := range s.numByListID {
		if nid > 0 {
			usedID[nid] = true
			if nid >= nextID {
				nextID = nid + 1
			}
		}
	}
	for _, ld := range lists {
		if ld.ID > 0 {
			usedID[ld.ID] = true
		}
		if ld.HasAbstractID && ld.AbstractID >= nextAbs {
			nextAbs = ld.AbstractID + 1
		}
	}
	allocID := func() int {
		for usedID[nextID] {
			nextID++
		}
		usedID[nextID] = true
		return nextID
	}
	definedAbs := make(map[int]bool, len(lists))
	for _, ld := range lists {
		if ld.HasAbstractID && (len(ld.Levels) > 0 || ld.NumStyleLink != "" || ld.StyleLink != "") {
			definedAbs[ld.AbstractID] = true
		}
	}
	for _, ld := range lists {
		if len(ld.Levels) == 0 && ld.NumStyleLink == "" && ld.StyleLink == "" && len(ld.Overrides) == 0 && !(ld.HasAbstractID && definedAbs[ld.AbstractID]) {
			continue
		}
		id := ld.ID
		if id <= 0 {
			id = allocID()
		}
		if idx, exists := existingIdx[id]; exists {
			absID := nextAbs
			if ld.HasAbstractID {
				absID = ld.AbstractID
			} else {
				curAbs := s.numDefs[idx].abstractID
				shared := false
				for oi := range s.numDefs {
					if oi != idx && s.numDefs[oi].abstractID == curAbs {
						shared = true
						break
					}
				}
				if !shared {
					absID = curAbs
				} else {
					nextAbs++
				}
			}
			s.numDefs[idx] = docxWriteNumDef{
				id:           id,
				abstractID:   absID,
				multiLevel:   ld.MultiLevel || len(ld.Levels) > 1,
				numStyleLink: ld.NumStyleLink,
				styleLink:    ld.StyleLink,
				levels:       ld.Levels,
				overrides:    ld.Overrides,
			}
			if ld.ID > 0 {
				s.numByListID[ld.ID] = id
			}
			continue
		}
		absID := nextAbs
		if ld.HasAbstractID {
			absID = ld.AbstractID
		} else {
			nextAbs++
		}
		existingIdx[id] = len(s.numDefs)
		s.numDefs = append(s.numDefs, docxWriteNumDef{
			id:           id,
			abstractID:   absID,
			multiLevel:   ld.MultiLevel || len(ld.Levels) > 1,
			numStyleLink: ld.NumStyleLink,
			styleLink:    ld.StyleLink,
			levels:       ld.Levels,
			overrides:    ld.Overrides,
		})
		if ld.ID > 0 {
			s.numByListID[ld.ID] = id
		}
	}
	if nextAbs > s.baseAbstractID {
		s.baseAbstractID = nextAbs
	}
}

// registerListLabel 为段落ListID或相邻无ListID的ListLabel注册自动编号定义并返回numId与ilvl
// 入参: p 段落指针
// 返回: int 注册后的numId, int 列表层级ilvl
func (s *docxWriterState) registerListLabel(p *WordParagraph) (int, int) {
	if p.ListID > 0 {
		s.activeAutoListKey = ""
		s.activeAutoListNumID = 0
		if numID, ok := s.numByListID[p.ListID]; ok {
			return numID, max(0, min(p.ListLevel, 8))
		}
	}
	if p.ListLabel == "" {
		return 0, 0
	}
	numFmt, lvlText, suff := docxInferAutoListSpec(p.ListLabel)
	if p.ListSuffix != "" {
		suff = p.ListSuffix
	}
	if numFmt == "" {
		return 0, 0
	}
	key := numFmt + "|" + lvlText + "|" + suff
	if s.activeAutoListKey == key && s.activeAutoListNumID > 0 {
		return s.activeAutoListNumID, max(0, min(p.ListLevel, 8))
	}
	if s.preserveNumbering {
		s.preserveNumbering = false
	}
	maxID := s.baseNumID
	maxAbs := s.baseAbstractID - 1
	for _, d := range s.numDefs {
		if d.id > maxID {
			maxID = d.id
		}
		if d.abstractID > maxAbs {
			maxAbs = d.abstractID
		}
	}
	for _, nid := range s.numByListID {
		if nid > maxID {
			maxID = nid
		}
	}
	id := maxID + 1
	absID := maxAbs + 1
	s.numDefs = append(s.numDefs, docxWriteNumDef{
		id:         id,
		abstractID: absID,
		multiLevel: false,
		levels: []WordListLevel{
			{
				Level:      0,
				Start:      1,
				Format:     numFmt,
				Text:       lvlText,
				Suffix:     suff,
				Align:      p.ListAlign,
				IndentLeft: p.IndentLeft,
				FirstLine:  p.FirstLine,
			},
		},
	})
	s.activeAutoListKey = key
	s.activeAutoListNumID = id
	return id, 0
}

// buildNumberingXML 生成完整支持numPicBullet、lvlRestart、pStyle、样式链接、共享abstractNumId、lvlOverride、完整rPr与级别制表位的word/numbering.xml部件字节
// 返回: []byte 编号定义XML字节切片
func (s *docxWriterState) buildNumberingXML() []byte {
	numPart := "word/numbering.xml"
	var picBullets []docxPicBulletItem
	picBulletIDByLvl := make(map[*WordListLevel]int)
	nextPBID := 0
	registerPicBullet := func(lv *WordListLevel) {
		if lv == nil || lv.PictureBullet == nil || (len(lv.PictureBullet.Data) == 0 && len(lv.PictureBullet.SVGData) == 0) {
			return
		}
		rid, _ := s.registerImagePair(numPart, lv.PictureBullet)
		pbid := lv.PictureBulletID
		if pbid < 0 {
			pbid = nextPBID
		}
		for _, ex := range picBullets {
			if ex.id == pbid {
				pbid = nextPBID
				break
			}
		}
		if pbid >= nextPBID {
			nextPBID = pbid + 1
		}
		wPt, hPt := lv.PictureBullet.Width, lv.PictureBullet.Height
		if wPt <= 0 {
			wPt = 9.0
		}
		if hPt <= 0 {
			hPt = 9.0
		}
		picBullets = append(picBullets, docxPicBulletItem{id: pbid, rid: rid, wPt: wPt, hPt: hPt})
		picBulletIDByLvl[lv] = pbid
	}
	type absGroup struct {
		absID int
		def   *docxWriteNumDef
	}
	var absGroups []absGroup
	seenAbs := make(map[int]bool, len(s.numDefs))
	for i := range s.numDefs {
		def := &s.numDefs[i]
		if !seenAbs[def.abstractID] {
			seenAbs[def.abstractID] = true
			absGroups = append(absGroups, absGroup{absID: def.abstractID, def: def})
			for li := range def.levels {
				registerPicBullet(&def.levels[li])
			}
		}
		for oi := range def.overrides {
			if def.overrides[oi].LevelDef != nil {
				registerPicBullet(def.overrides[oi].LevelDef)
			}
		}
	}
	writeLvl := func(b *bytes.Buffer, lv *WordListLevel) {
		start := lv.Start
		if start <= 0 {
			start = 1
		}
		fmtName := lv.Format
		if fmtName == "" {
			fmtName = "decimal"
		}
		suff := lv.Suffix
		if suff == "" {
			suff = "tab"
		}
		b.WriteString(`<w:lvl w:ilvl="`)
		docxWriteInt(b, int64(lv.Level))
		b.WriteString(`"><w:start w:val="`)
		docxWriteInt(b, int64(start))
		b.WriteString(`"/><w:numFmt w:val="`)
		writeXMLEscaped(b, fmtName)
		b.WriteString(`"/>`)
		if lv.RestartLevel != nil {
			b.WriteString(`<w:lvlRestart w:val="`)
			docxWriteInt(b, int64(*lv.RestartLevel))
			b.WriteString(`"/>`)
		}
		if lv.ParagraphStyleID != "" {
			b.WriteString(`<w:pStyle w:val="`)
			writeXMLEscaped(b, lv.ParagraphStyleID)
			b.WriteString(`"/>`)
		}
		if lv.IsLegal {
			b.WriteString(`<w:isLgl/>`)
		}
		b.WriteString(`<w:suff w:val="`)
		writeXMLEscaped(b, suff)
		b.WriteString(`"/><w:lvlText w:val="`)
		writeXMLEscaped(b, lv.Text)
		b.WriteString(`"/>`)
		if pbid, ok := picBulletIDByLvl[lv]; ok {
			b.WriteString(`<w:lvlPicBulletId w:val="`)
			docxWriteInt(b, int64(pbid))
			b.WriteString(`"/>`)
		}
		lvlAlign := lv.Align
		if lvlAlign == "" {
			lvlAlign = "left"
		}
		b.WriteString(`<w:lvlJc w:val="`)
		writeXMLEscaped(b, lvlAlign)
		b.WriteString(`"/>`)
		if lv.IndentLeft != 0 || lv.FirstLine != 0 || len(lv.TabStops) > 0 {
			b.WriteString(`<w:pPr>`)
			if len(lv.TabStops) > 0 {
				b.WriteString(`<w:tabs>`)
				for _, ts := range lv.TabStops {
					al := ts.Align
					if al == "" {
						al = "num"
					}
					b.WriteString(`<w:tab w:val="`)
					writeXMLEscaped(b, al)
					b.WriteByte('"')
					if ts.Leader != "" && ts.Leader != "none" {
						b.WriteString(` w:leader="`)
						writeXMLEscaped(b, ts.Leader)
						b.WriteByte('"')
					}
					b.WriteString(` w:pos="`)
					docxWriteInt(b, docxPtToTwips(ts.Pos))
					b.WriteString(`"/>`)
				}
				b.WriteString(`</w:tabs>`)
			}
			if lv.IndentLeft != 0 || lv.FirstLine != 0 {
				b.WriteString(`<w:ind`)
				if lv.IndentLeft != 0 {
					b.WriteString(` w:left="`)
					docxWriteInt(b, docxPtToTwips(lv.IndentLeft))
					b.WriteByte('"')
				}
				if lv.FirstLine < 0 {
					b.WriteString(` w:hanging="`)
					docxWriteInt(b, docxPtToTwips(-lv.FirstLine))
					b.WriteByte('"')
				} else if lv.FirstLine > 0 {
					b.WriteString(` w:firstLine="`)
					docxWriteInt(b, docxPtToTwips(lv.FirstLine))
					b.WriteByte('"')
				}
				b.WriteString(`/>`)
			}
			b.WriteString(`</w:pPr>`)
		}
		if lv.Run != nil {
			docxWriteRPr(b, *lv.Run)
		} else if lv.FontFamily != "" {
			b.WriteString(`<w:rPr><w:rFonts w:ascii="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`" w:hAnsi="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`" w:eastAsia="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`"/></w:rPr>`)
		}
		b.WriteString(`</w:lvl>`)
	}
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:numbering xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`" xmlns:v="`)
	b.WriteString(docxNSVML)
	b.WriteString(`" xmlns:o="`)
	b.WriteString(docxNSOffice)
	b.WriteString(`" xmlns:w14="`)
	b.WriteString(docxNSW14)
	b.WriteString(`">`)
	for _, pb := range picBullets {
		b.WriteString(`<w:numPicBullet w:numPicBulletId="`)
		docxWriteInt(&b, int64(pb.id))
		b.WriteString(`"><w:pict><v:shape id="_x0000_i`)
		docxWriteInt(&b, int64(1025+pb.id))
		b.WriteString(`" style="width:`)
		b.WriteString(docxFormatFloat(pb.wPt, 1))
		b.WriteString(`pt;height:`)
		b.WriteString(docxFormatFloat(pb.hPt, 1))
		b.WriteString(`pt"><v:imagedata r:id="`)
		b.WriteString(pb.rid)
		b.WriteString(`" o:title=""/></v:shape></w:pict></w:numPicBullet>`)
	}
	for _, grp := range absGroups {
		def := grp.def
		b.WriteString(`<w:abstractNum w:abstractNumId="`)
		docxWriteInt(&b, int64(grp.absID))
		b.WriteString(`">`)
		if def.multiLevel {
			b.WriteString(`<w:multiLevelType w:val="multilevel"/>`)
		} else {
			b.WriteString(`<w:multiLevelType w:val="singleLevel"/>`)
		}
		if def.styleLink != "" {
			b.WriteString(`<w:styleLink w:val="`)
			writeXMLEscaped(&b, def.styleLink)
			b.WriteString(`"/>`)
		}
		if def.numStyleLink != "" {
			b.WriteString(`<w:numStyleLink w:val="`)
			writeXMLEscaped(&b, def.numStyleLink)
			b.WriteString(`"/>`)
		}
		for li := range def.levels {
			writeLvl(&b, &def.levels[li])
		}
		b.WriteString(`</w:abstractNum>`)
	}
	for i := range s.numDefs {
		def := &s.numDefs[i]
		b.WriteString(`<w:num w:numId="`)
		docxWriteInt(&b, int64(def.id))
		b.WriteString(`"><w:abstractNumId w:val="`)
		docxWriteInt(&b, int64(def.abstractID))
		b.WriteString(`"/>`)
		for oi := range def.overrides {
			ov := &def.overrides[oi]
			b.WriteString(`<w:lvlOverride w:ilvl="`)
			docxWriteInt(&b, int64(ov.Level))
			b.WriteString(`">`)
			if ov.StartOverride != nil {
				b.WriteString(`<w:startOverride w:val="`)
				docxWriteInt(&b, int64(*ov.StartOverride))
				b.WriteString(`"/>`)
			}
			if ov.LevelDef != nil {
				writeLvl(&b, ov.LevelDef)
			}
			b.WriteString(`</w:lvlOverride>`)
		}
		b.WriteString(`</w:num>`)
	}
	b.WriteString(`</w:numbering>`)
	return b.Bytes()
}

// writeNotesPart 写出word/footnotes.xml或word/endnotes.xml部件（支持自定义分隔线与续注提示）并在document.xml注册关系
// 入参: docPart 主文档部件路径, isFootnote true写出脚注，false写出尾注, notes 注释条目切片, sep 自定义分隔线块, contSep 自定义续页分隔线块, contNotice 自定义续注提示块, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeNotesPart(docPart string, isFootnote bool, notes []WordNote, sep, contSep, contNotice []WordBlock, secAvailW float64) {
	if len(notes) == 0 && len(sep) == 0 && len(contSep) == 0 && len(contNotice) == 0 {
		return
	}
	var partPath, rootTag, itemTag, ct, relType string
	if isFootnote {
		rootTag = "footnotes"
		itemTag = "footnote"
		ct = docxCTFootnotes
		relType = relTypeFootnotes
		partPath = s.resolveAuxPartPath(docPart, relType, "word/footnotes.xml")
	} else {
		rootTag = "endnotes"
		itemTag = "endnote"
		ct = docxCTEndnotes
		relType = relTypeEndnotes
		partPath = s.resolveAuxPartPath(docPart, relType, "word/endnotes.xml")
	}
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:`)
	b.WriteString(rootTag)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	b.WriteString(`<w:`)
	b.WriteString(itemTag)
	b.WriteString(` w:type="separator" w:id="-1">`)
	if len(sep) > 0 {
		s.writeBlocks(&b, partPath, sep, "", secAvailW)
	} else {
		b.WriteString(`<w:p><w:r><w:separator/></w:r></w:p>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	b.WriteString(`<w:`)
	b.WriteString(itemTag)
	b.WriteString(` w:type="continuationSeparator" w:id="0">`)
	if len(contSep) > 0 {
		s.writeBlocks(&b, partPath, contSep, "", secAvailW)
	} else {
		b.WriteString(`<w:p><w:r><w:continuationSeparator/></w:r></w:p>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	if len(contNotice) > 0 {
		b.WriteString(`<w:`)
		b.WriteString(itemTag)
		b.WriteString(` w:type="continuationNotice" w:id="-2">`)
		s.writeBlocks(&b, partPath, contNotice, "", secAvailW)
		b.WriteString(`</w:`)
		b.WriteString(itemTag)
		b.WriteByte('>')
	}
	for _, n := range notes {
		if n.ID <= 0 {
			continue
		}
		b.WriteString(`<w:`)
		b.WriteString(itemTag)
		b.WriteString(` w:id="`)
		docxWriteInt(&b, int64(n.ID))
		b.WriteString(`">`)
		if len(n.Blocks) == 0 {
			b.WriteString(`<w:p/>`)
		} else {
			beforeLen := b.Len()
			s.writeBlocks(&b, partPath, n.Blocks, "", secAvailW)
			if b.Len() == beforeLen {
				b.WriteString(`<w:p/>`)
			}
		}
		b.WriteString(`</w:`)
		b.WriteString(itemTag)
		b.WriteByte('>')
	}
	b.WriteString(`</w:`)
	b.WriteString(rootTag)
	b.WriteByte('>')
	s.ow.addPart(partPath, ct, b.Bytes())
	s.addInternalRel(docPart, relType, docxRelTargetPath(docPart, partPath))
}

// allocParaID 分配不重复的8位十六进制合法w14:paraId字符串（00000001..7FFFFFFF，遇上界回绕至1）
// 返回: string 8位大写十六进制paraId
func (s *docxWriterState) allocParaID() string {
	if s.nextParaID == 0 || s.nextParaID > 0x7FFFFFFF {
		s.nextParaID = 0x10000001
	}
	v := s.nextParaID
	if s.nextParaID >= 0x7FFFFFFF {
		s.nextParaID = 1
	} else {
		s.nextParaID++
	}
	return docxFormatParaID(v)
}

// prepareComments 统一为全部批注分配全局唯一合法paraId并建立权威父子线程回复映射表
// 入参: comments 批注条目切片
func (s *docxWriterState) prepareComments(comments []WordComment) {
	s.commentParaIDs = nil
	if len(comments) == 0 {
		return
	}
	usedAll := make(map[string]bool, len(comments)+len(s.usedCommentParaIDs))
	for k := range s.usedCommentParaIDs {
		if valid, ok := docxIsValidHexParaID(k); ok {
			usedAll[valid] = true
		}
	}
	for _, c := range comments {
		if valid, ok := docxIsValidHexParaID(c.ParaID); ok {
			usedAll[valid] = true
			if v, err := strconv.ParseUint(valid, 16, 32); err == nil {
				uv := uint32(v)
				if uv >= 0x7FFFFFFF {
					s.nextParaID = 1
				} else if uv >= s.nextParaID {
					s.nextParaID = uv + 1
				}
			}
		}
	}
	assigned := make(map[string]bool, len(comments)+len(s.usedCommentParaIDs))
	for k := range s.usedCommentParaIDs {
		if valid, ok := docxIsValidHexParaID(k); ok {
			assigned[valid] = true
		}
	}
	allocUniqueParaID := func() string {
		for i := 0; i <= len(usedAll)+len(assigned)+4; i++ {
			cand := s.allocParaID()
			if !usedAll[cand] && !assigned[cand] {
				usedAll[cand] = true
				assigned[cand] = true
				return cand
			}
		}
		for seq := uint32(1); seq <= 0x7FFFFFFF; seq++ {
			cand := docxFormatHexUpper(uint64(seq), 8)
			if !usedAll[cand] && !assigned[cand] {
				usedAll[cand] = true
				assigned[cand] = true
				return cand
			}
		}
		return "00000001"
	}
	s.commentParaIDs = make([]string, len(comments))
	idByPara := make(map[string]int, len(comments))
	for i, c := range comments {
		pid := ""
		if valid, ok := docxIsValidHexParaID(c.ParaID); ok && !assigned[valid] {
			pid = valid
			assigned[valid] = true
		} else {
			pid = allocUniqueParaID()
		}
		s.commentParaIDs[i] = pid
		if c.ID >= 0 {
			idByPara[pid] = c.ID
		}
	}
	if s.commentReplies == nil {
		s.commentReplies = make(map[int][]int)
	}
	for _, c := range comments {
		if c.ID < 0 {
			continue
		}
		ppid, ok := docxIsValidHexParaID(c.ParentParaID)
		if !ok {
			continue
		}
		if parentID, hit := idByPara[ppid]; hit && parentID != c.ID {
			s.commentReplies[parentID] = docxAppendUniqueInt(s.commentReplies[parentID], c.ID)
		}
	}
}

// writeCommentsPart 写出含完整命名空间的word/comments.xml及Office 365现代线程批注辅助部件
// 入参: docPart 主文档部件路径, comments 批注条目切片, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeCommentsPart(docPart string, comments []WordComment, secAvailW float64) {
	if len(comments) == 0 {
		return
	}
	if len(s.commentParaIDs) != len(comments) {
		s.prepareComments(comments)
	}
	partPath := s.resolveAuxPartPath(docPart, relTypeComments, "word/comments.xml")
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:comments`)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	type threadedItem struct {
		paraID       string
		parentParaID string
		done         bool
		durableID    string
		date         string
		dateUTC      string
		author       string
		userID       string
		providerID   string
		reactions    []WordCommentReaction
		task         *WordCommentTask
		rawExtXML    []byte
	}
	items := make([]threadedItem, 0, len(comments))
	usedDurableIDs := make(map[string]bool, len(comments)+len(s.usedDurableIDs))
	for k := range s.usedDurableIDs {
		if did, ok := docxNormalizeValidDurableID(k); ok {
			usedDurableIDs[did] = true
		}
	}
	for _, c := range comments {
		if did, ok := docxNormalizeValidDurableID(c.DurableID); ok {
			usedDurableIDs[did] = true
		}
	}
	hasModernMeta := false
	for ci, c := range comments {
		if c.ParaID != "" || c.ParentParaID != "" || c.Done || c.DurableID != "" || c.DateUTC != "" || c.UserID != "" || c.ProviderID != "" || len(c.Reactions) > 0 || c.Task != nil || len(c.RawExtXML) > 0 {
			hasModernMeta = true
		}
		pid := s.commentParaIDs[ci]
		b.WriteString(`<w:comment w:id="`)
		docxWriteInt(&b, int64(c.ID))
		b.WriteByte('"')
		if c.Author != "" {
			b.WriteString(` w:author="`)
			writeXMLEscaped(&b, c.Author)
			b.WriteString(`"`)
		}
		if c.Initials != "" {
			b.WriteString(` w:initials="`)
			writeXMLEscaped(&b, c.Initials)
			b.WriteString(`"`)
		}
		if c.Date != "" {
			b.WriteString(` w:date="`)
			writeXMLEscaped(&b, c.Date)
			b.WriteString(`"`)
		}
		b.WriteString(`>`)
		if len(c.Blocks) == 0 {
			b.WriteString(`<w:p w14:paraId="`)
			b.WriteString(pid)
			b.WriteString(`" w14:textId="77777777"/>`)
		} else {
			lastIdx := len(c.Blocks) - 1
			lastIsPara := docxNormalizeBlockKind(c.Blocks[lastIdx]) == "paragraph" && c.Blocks[lastIdx].Paragraph != nil
			for bi := range c.Blocks {
				blk := &c.Blocks[bi]
				if lastIsPara && bi == lastIdx {
					s.writeParagraphWithParaID(&b, partPath, blk.Paragraph, "", secAvailW, pid)
				} else {
					s.writeBlocks(&b, partPath, c.Blocks[bi:bi+1], "", secAvailW)
				}
			}
			if !lastIsPara {
				b.WriteString(`<w:p w14:paraId="`)
				b.WriteString(pid)
				b.WriteString(`" w14:textId="77777777"/>`)
			}
		}
		b.WriteString(`</w:comment>`)
		validParent, _ := docxIsValidHexParaID(c.ParentParaID)
		items = append(items, threadedItem{
			paraID:       pid,
			parentParaID: validParent,
			done:         c.Done,
			durableID:    strings.TrimSpace(c.DurableID),
			date:         strings.TrimSpace(c.Date),
			dateUTC:      strings.TrimSpace(c.DateUTC),
			author:       c.Author,
			userID:       c.UserID,
			providerID:   strings.TrimSpace(c.ProviderID),
			reactions:    c.Reactions,
			task:         c.Task,
			rawExtXML:    c.RawExtXML,
		})
	}
	b.WriteString(`</w:comments>`)
	s.ow.addPart(partPath, docxCTComments, b.Bytes())
	s.addInternalRel(docPart, relTypeComments, docxRelTargetPath(docPart, partPath))
	if !hasModernMeta {
		return
	}
	var exBuf bytes.Buffer
	exBuf.WriteString(docxXMLHeader)
	exBuf.WriteString(`<w15:commentsEx xmlns:w15="`)
	exBuf.WriteString(docxNSW15)
	exBuf.WriteString(`" xmlns:mc="`)
	exBuf.WriteString(docxNSMC)
	exBuf.WriteString(`" mc:Ignorable="w15">`)
	for _, it := range items {
		exBuf.WriteString(`<w15:commentEx w15:paraId="`)
		writeXMLEscaped(&exBuf, it.paraID)
		exBuf.WriteByte('"')
		if it.parentParaID != "" {
			exBuf.WriteString(` w15:paraIdParent="`)
			writeXMLEscaped(&exBuf, it.parentParaID)
			exBuf.WriteByte('"')
		}
		if it.done {
			exBuf.WriteString(` w15:done="1"`)
		} else {
			exBuf.WriteString(` w15:done="0"`)
		}
		exBuf.WriteString(`/>`)
	}
	exBuf.WriteString(`</w15:commentsEx>`)
	commentsExtPart := s.resolveAuxPartPath(docPart, docxRelTypeCommentsExtended, "word/commentsExtended.xml")
	s.ow.addPart(commentsExtPart, docxCTCommentsExtended, exBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsExtended, docxRelTargetPath(docPart, commentsExtPart))
	var cidBuf bytes.Buffer
	cidBuf.WriteString(docxXMLHeader)
	cidBuf.WriteString(`<w16cid:commentsIds xmlns:w16cid="`)
	cidBuf.WriteString(docxNSW16CID)
	cidBuf.WriteString(`" xmlns:mc="`)
	cidBuf.WriteString(docxNSMC)
	cidBuf.WriteString(`" mc:Ignorable="w16cid">`)
	rootExtNS := make(map[string]string)
	rootExtNSConflict := make(map[string]bool)
	var rootExtNSOrder []string
	for _, it := range items {
		if len(it.rawExtXML) == 0 {
			continue
		}
		extraNS, keptExts := docxExtractNonConflictCommentExts(it.rawExtXML)
		if len(keptExts) == 0 {
			continue
		}
		for _, ns := range extraNS {
			if ns[0] == "xmlns:w16cex" || ns[0] == "xmlns:w16" || ns[0] == "xmlns:mc" {
				continue
			}
			if prev, exists := rootExtNS[ns[0]]; !exists {
				rootExtNS[ns[0]] = ns[1]
				rootExtNSOrder = append(rootExtNSOrder, ns[0])
			} else if prev != ns[1] {
				rootExtNSConflict[ns[0]] = true
			}
		}
	}
	for k := range rootExtNSConflict {
		delete(rootExtNS, k)
	}
	var cexBuf bytes.Buffer
	cexBuf.WriteString(docxXMLHeader)
	cexBuf.WriteString(`<w16cex:commentsExtensible xmlns:w16cex="`)
	cexBuf.WriteString(docxNSW16CEX)
	cexBuf.WriteString(`" xmlns:w16="`)
	cexBuf.WriteString(docxNSW16)
	cexBuf.WriteString(`" xmlns:mc="`)
	cexBuf.WriteString(docxNSMC)
	cexBuf.WriteByte('"')
	for _, k := range rootExtNSOrder {
		if uri, ok := rootExtNS[k]; ok {
			cexBuf.WriteByte(' ')
			cexBuf.WriteString(k)
			cexBuf.WriteString(`="`)
			writeXMLEscaped(&cexBuf, uri)
			cexBuf.WriteByte('"')
		}
	}
	cexBuf.WriteString(` mc:Ignorable="w16cex w16">`)
	var taskEntries []docxTaskWriteEntry
	durableSeq := uint32(1)
	assignedDurable := make(map[string]bool, len(items)+len(s.usedDurableIDs))
	for k := range s.usedDurableIDs {
		if did, ok := docxNormalizeValidDurableID(k); ok {
			assignedDurable[did] = true
		}
	}
	for _, it := range items {
		did, validDid := docxNormalizeValidDurableID(it.durableID)
		if !validDid || assignedDurable[did] {
			for {
				cand := docxFormatHexUpper(uint64(0x20000000+durableSeq), 8)
				durableSeq++
				if !usedDurableIDs[cand] && !assignedDurable[cand] {
					usedDurableIDs[cand] = true
					assignedDurable[cand] = true
					did = cand
					break
				}
			}
		} else {
			assignedDurable[did] = true
		}
		if it.task != nil {
			evDateUTC := it.dateUTC
			if evDateUTC == "" {
				evDateUTC = docxNormalizeUTCDateTime(it.date, "")
			}
			taskEntries = append(taskEntries, docxTaskWriteEntry{
				durableID:  did,
				dateUTC:    evDateUTC,
				author:     it.author,
				userID:     it.userID,
				providerID: it.providerID,
				task:       it.task,
			})
		}
		cidBuf.WriteString(`<w16cid:commentId w16cid:paraId="`)
		writeXMLEscaped(&cidBuf, it.paraID)
		cidBuf.WriteString(`" w16cid:durableId="`)
		writeXMLEscaped(&cidBuf, did)
		cidBuf.WriteString(`"/>`)
		cexBuf.WriteString(`<w16cex:commentExtensible w16cex:durableId="`)
		writeXMLEscaped(&cexBuf, did)
		cexBuf.WriteByte('"')
		if it.dateUTC != "" {
			cexBuf.WriteString(` w16cex:dateUtc="`)
			writeXMLEscaped(&cexBuf, it.dateUTC)
			cexBuf.WriteString(`"`)
		}
		if len(it.reactions) > 0 || len(it.rawExtXML) > 0 {
			var extBuf bytes.Buffer
			docxWriteCommentExtMetadataXMLWithRootNS(&extBuf, it.reactions, it.rawExtXML, rootExtNS)
			if extBuf.Len() > 0 {
				cexBuf.WriteByte('>')
				cexBuf.Write(extBuf.Bytes())
				cexBuf.WriteString(`</w16cex:commentExtensible>`)
			} else {
				cexBuf.WriteString(`/>`)
			}
		} else {
			cexBuf.WriteString(`/>`)
		}
	}
	cidBuf.WriteString(`</w16cid:commentsIds>`)
	commentsIdsPart := s.resolveAuxPartPath(docPart, docxRelTypeCommentsIDs, "word/commentsIds.xml")
	s.ow.addPart(commentsIdsPart, docxCTCommentsIDs, cidBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsIDs, docxRelTargetPath(docPart, commentsIdsPart))
	cexBuf.WriteString(`</w16cex:commentsExtensible>`)
	commentsExtensiblePart := s.resolveAuxPartPath(docPart, docxRelTypeCommentsExtensible, "word/commentsExtensible.xml")
	s.ow.addPart(commentsExtensiblePart, docxCTCommentsExtensible, cexBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsExtensible, docxRelTargetPath(docPart, commentsExtensiblePart))
	if len(taskEntries) > 0 {
		var tasksBuf bytes.Buffer
		docxWriteDocumentTasksXML(&tasksBuf, taskEntries)
		tasksPart := s.resolveAuxPartPath(docPart, docxRelTypeTasks, "word/tasks.xml")
		s.ow.addPart(tasksPart, docxCTTasks, tasksBuf.Bytes())
		s.addInternalRel(docPart, docxRelTypeTasks, docxRelTargetPath(docPart, tasksPart))
	}
	seenAuthor := make(map[string]bool)
	var pplBuf bytes.Buffer
	pplBuf.WriteString(docxXMLHeader)
	pplBuf.WriteString(`<w15:people xmlns:w15="`)
	pplBuf.WriteString(docxNSW15)
	pplBuf.WriteString(`">`)
	for _, person := range s.people {
		if person.Author == "" || seenAuthor[person.Author] {
			continue
		}
		seenAuthor[person.Author] = true
		pplBuf.WriteString(`<w15:person w15:author="`)
		writeXMLEscaped(&pplBuf, person.Author)
		pplBuf.WriteString(`">`)
		uid := person.UserID
		if uid == "" {
			uid = person.Author
		}
		provID := person.ProviderID
		if provID == "" {
			provID = "None"
		}
		pplBuf.WriteString(`<w15:presenceInfo w15:providerId="`)
		writeXMLEscaped(&pplBuf, provID)
		pplBuf.WriteString(`" w15:userId="`)
		writeXMLEscaped(&pplBuf, uid)
		pplBuf.WriteString(`"/></w15:person>`)
	}
	for _, it := range items {
		if it.author == "" || seenAuthor[it.author] {
			continue
		}
		seenAuthor[it.author] = true
		pplBuf.WriteString(`<w15:person w15:author="`)
		writeXMLEscaped(&pplBuf, it.author)
		pplBuf.WriteString(`">`)
		uid := it.userID
		if uid == "" {
			uid = it.author
		}
		provID := it.providerID
		if provID == "" {
			provID = "None"
		}
		pplBuf.WriteString(`<w15:presenceInfo w15:providerId="`)
		writeXMLEscaped(&pplBuf, provID)
		pplBuf.WriteString(`" w15:userId="`)
		writeXMLEscaped(&pplBuf, uid)
		pplBuf.WriteString(`"/></w15:person>`)
	}
	pplBuf.WriteString(`</w15:people>`)
	peoplePart := s.resolveAuxPartPath(docPart, docxRelTypePeople, "word/people.xml")
	s.ow.addPart(peoplePart, docxCTPeople, pplBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypePeople, docxRelTargetPath(docPart, peoplePart))
}

// writeFontTablePart 将WordDocument.EmbeddedFonts按(family,style)去重、TTC字面匹配提取、可选子集裁剪、自动ODTTF混淆、SHA-256部件复用与模板非内嵌字体保留写出至word/fonts/与word/fontTable.xml
// 入参: docPart 主文档部件路径, fonts 文档内嵌字体切片, usedRunes 文档实际用字集合
func (s *docxWriterState) writeFontTablePart(docPart string, fonts []WordEmbeddedFont, usedRunes map[rune]bool) {
	if len(fonts) == 0 {
		return
	}
	fontTablePart := s.resolveAuxPartPath(docPart, docxRelTypeFontTable, "word/fontTable.xml")
	slotForStyle := func(style string) string {
		st := strings.ToLower(strings.TrimSpace(style))
		switch {
		case strings.Contains(st, "bold") && strings.Contains(st, "italic"):
			return "embedBoldItalic"
		case strings.Contains(st, "bold"):
			return "embedBold"
		case strings.Contains(st, "italic"):
			return "embedItalic"
		default:
			return "embedRegular"
		}
	}
	slotOrder := [4]string{"embedRegular", "embedBold", "embedItalic", "embedBoldItalic"}
	type preparedSlot struct {
		tag     string
		outData []byte
		guid    string
		ext     string
		ct      string
		metaSrc []byte
	}
	type fontGroup struct {
		family   string
		slots    map[string]WordEmbeddedFont
		prepared []preparedSlot
		metaSrc  []byte
	}
	var groups []*fontGroup
	byFamily := make(map[string]*fontGroup)
	for _, ef := range fonts {
		fam := strings.TrimSpace(ef.Family)
		if fam == "" || len(ef.Data) == 0 {
			continue
		}
		grp := byFamily[fam]
		if grp == nil {
			grp = &fontGroup{family: fam, slots: make(map[string]WordEmbeddedFont, 4)}
			byFamily[fam] = grp
			groups = append(groups, grp)
		}
		grp.slots[slotForStyle(ef.Style)] = ef
	}
	if len(groups) == 0 {
		return
	}
	validGroups := make([]*fontGroup, 0, len(groups))
	writtenFamilies := make(map[string]bool, len(groups))
	for _, grp := range groups {
		for _, tag := range slotOrder {
			ef, ok := grp.slots[tag]
			if !ok {
				continue
			}
			outData := ef.Data
			guid := strings.TrimSpace(ef.GUID)
			ext := "ttf"
			ct := docxCTTrueTypeFont
			var metaSrc []byte
			if docxIsTTC(outData) {
				faceIdx := docxSelectTTCFaceIndex(outData, grp.family, ef.Style)
				var single []byte
				if ef.Subset && len(usedRunes) > 0 {
					if sub, serr := basefont.SubsetSFNTFace(outData, faceIdx, usedRunes); serr == nil && docxIsPlainSFNT(sub) {
						single = sub
					}
				}
				if len(single) == 0 {
					if extFace, okExt := docxExtractTTCSingleFace(outData, faceIdx); okExt && docxIsPlainSFNT(extFace) {
						single = extFace
					}
				}
				if len(single) == 0 {
					continue
				}
				metaSrc = single
				outData = single
				if obf, normGUID, done := docxObfuscateODTTF(outData, guid); done {
					outData = obf
					guid = normGUID
					ext = "odttf"
					ct = docxCTObfuscatedFont
				}
			} else if docxIsPlainSFNT(outData) {
				metaSrc = outData
				if ef.Subset && len(usedRunes) > 0 {
					if sub, err := basefont.SubsetSFNTFace(outData, 0, usedRunes); err == nil && docxIsPlainSFNT(sub) {
						outData = sub
					}
				}
				if obf, normGUID, done := docxObfuscateODTTF(outData, guid); done {
					outData = obf
					guid = normGUID
					ext = "odttf"
					ct = docxCTObfuscatedFont
				}
			} else if guid != "" {
				normGUID, _, okStrict := docxParseStrictODTTFGUID(guid)
				if !okStrict {
					continue
				}
				guid = normGUID
				ext = "odttf"
				ct = docxCTObfuscatedFont
				if plain, derr := basefont.DeobfuscateODTTF(outData, normGUID); derr == nil {
					if docxIsTTC(plain) {
						faceIdx := docxSelectTTCFaceIndex(plain, grp.family, ef.Style)
						var single []byte
						if ef.Subset && len(usedRunes) > 0 {
							if sub, serr := basefont.SubsetSFNTFace(plain, faceIdx, usedRunes); serr == nil && docxIsPlainSFNT(sub) {
								single = sub
							}
						}
						if len(single) == 0 {
							if extFace, okExt := docxExtractTTCSingleFace(plain, faceIdx); okExt && docxIsPlainSFNT(extFace) {
								single = extFace
							}
						}
						if len(single) > 0 {
							metaSrc = single
							if reObf, oerr := basefont.ObfuscateODTTF(single, normGUID); oerr == nil && len(reObf) > 0 {
								outData = reObf
							}
						}
					} else if docxIsPlainSFNT(plain) {
						metaSrc = plain
						if ef.Subset && len(usedRunes) > 0 {
							if sub, serr := basefont.SubsetSFNTFace(plain, 0, usedRunes); serr == nil && docxIsPlainSFNT(sub) {
								if reObf, oerr := basefont.ObfuscateODTTF(sub, normGUID); oerr == nil && len(reObf) > 0 {
									outData = reObf
								}
							}
						}
					}
				}
			} else {
				continue
			}
			if len(grp.metaSrc) == 0 && len(metaSrc) > 0 {
				grp.metaSrc = metaSrc
			}
			grp.prepared = append(grp.prepared, preparedSlot{
				tag:     tag,
				outData: outData,
				guid:    guid,
				ext:     ext,
				ct:      ct,
				metaSrc: metaSrc,
			})
		}
		if len(grp.prepared) > 0 {
			validGroups = append(validGroups, grp)
			writtenFamilies[strings.ToLower(grp.family)] = true
		}
	}
	if len(validGroups) == 0 {
		return
	}
	var preservedFrags [][]byte
	if s.srcPkg != nil {
		origFTPart := fontTablePart
		if rel, ok := s.srcPkg.firstRelByType(docPart, docxRelTypeFontTable); ok {
			if target := s.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
				origFTPart = target
			}
		}
		if origFTBytes, err := s.srcPkg.readPart(origFTPart); err == nil && len(origFTBytes) > 0 {
			preservedFrags = docxExtractPreservedNonEmbedFonts(origFTBytes, writtenFamilies)
		}
	}
	fontPartByHash := make(map[string]string)
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:fonts xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`">`)
	for _, frag := range preservedFrags {
		b.Write(frag)
	}
	for _, grp := range validGroups {
		panose, charset, familyCls, pitch, sig := docxExtractSFNTFontMeta(grp.metaSrc)
		b.WriteString(`<w:font w:name="`)
		writeXMLEscaped(&b, grp.family)
		b.WriteString(`">`)
		b.WriteString(`<w:panose1 w:val="`)
		b.WriteString(panose)
		b.WriteString(`"/><w:charset w:val="`)
		b.WriteString(charset)
		b.WriteString(`"/><w:family w:val="`)
		b.WriteString(familyCls)
		b.WriteString(`"/><w:pitch w:val="`)
		b.WriteString(pitch)
		b.WriteString(`"/><w:sig w:usb0="`)
		b.WriteString(sig[0])
		b.WriteString(`" w:usb1="`)
		b.WriteString(sig[1])
		b.WriteString(`" w:usb2="`)
		b.WriteString(sig[2])
		b.WriteString(`" w:usb3="`)
		b.WriteString(sig[3])
		b.WriteString(`" w:csb0="`)
		b.WriteString(sig[4])
		b.WriteString(`" w:csb1="`)
		b.WriteString(sig[5])
		b.WriteString(`"/>`)
		for _, ps := range grp.prepared {
			sum := sha256.Sum256(ps.outData)
			hashKey := ps.ext + ":" + hex.EncodeToString(sum[:])
			fileName, reused := fontPartByHash[hashKey]
			if !reused {
				for {
					s.nextFontID++
					cand := "font" + strconv.Itoa(s.nextFontID) + "." + ps.ext
					full := "word/fonts/" + cand
					if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
						fileName = cand
						break
					}
				}
				s.ow.setDefaultContentType(ps.ext, ps.ct)
				s.ow.addPart("word/fonts/"+fileName, "", ps.outData)
				fontPartByHash[hashKey] = fileName
			}
			rid := s.addInternalRel(fontTablePart, relTypeFont, docxRelTargetPath(fontTablePart, "word/fonts/"+fileName))
			b.WriteString(`<w:`)
			b.WriteString(ps.tag)
			b.WriteString(` r:id="`)
			b.WriteString(rid)
			b.WriteByte('"')
			if ps.guid != "" {
				b.WriteString(` w:fontKey="`)
				writeXMLEscaped(&b, ps.guid)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		b.WriteString(`</w:font>`)
	}
	b.WriteString(`</w:fonts>`)
	s.ow.addPart(fontTablePart, docxCTFontTable, b.Bytes())
	s.addInternalRel(docPart, docxRelTypeFontTable, docxRelTargetPath(docPart, fontTablePart))
	s.wroteFontTable = true
}

// writePageBackground 写出文档级纯色、渐变或图片页面背景<w:background>节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, bg 页面背景画刷指针
func (s *docxWriterState) writePageBackground(b *bytes.Buffer, part string, bg *ScenePaint) {
	if bg == nil || bg.Kind == ScenePaintNone {
		return
	}
	switch bg.Kind {
	case ScenePaintSolid:
		b.WriteString(`<w:background w:color="`)
		b.WriteString(formatHexRGB(bg.Color))
		b.WriteString(`"/>`)
	case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient:
		c1, c2 := gfxgo.White, gfxgo.White
		var startPt, endPt gfxgo.Point
		if bg.Extra != nil {
			if len(bg.Extra.Stops) > 0 {
				c1 = bg.Extra.Stops[0].Color
				c2 = bg.Extra.Stops[len(bg.Extra.Stops)-1].Color
			}
			startPt, endPt = bg.Extra.Start, bg.Extra.End
		}
		h1 := formatHexRGB(c1)
		h2 := formatHexRGB(c2)
		ft := "gradient"
		if bg.Kind != ScenePaintLinear {
			ft = "gradientRadial"
		}
		ang := docxRoundInt64(math.Atan2(endPt.X-startPt.X, endPt.Y-startPt.Y) * 180.0 / math.Pi)
		b.WriteString(`<w:background w:color="`)
		b.WriteString(h1)
		b.WriteString(`"><v:background id="_x0000_s1025" fillcolor="#`)
		b.WriteString(h1)
		b.WriteString(`"><v:fill color="#`)
		b.WriteString(h1)
		b.WriteString(`" color2="#`)
		b.WriteString(h2)
		b.WriteString(`" angle="`)
		docxWriteInt(b, ang)
		b.WriteString(`" type="`)
		b.WriteString(ft)
		b.WriteString(`"/></v:background></w:background>`)
	case ScenePaintImage:
		if bg.Extra == nil || len(bg.Extra.ImageData) == 0 {
			return
		}
		rid := s.registerMediaBytes(part, bg.Extra.ImageFormat, bg.Extra.ImageData)
		ft := "frame"
		if bg.Extra.Tile {
			ft = "tile"
		}
		b.WriteString(`<w:background w:color="FFFFFF"><v:background id="_x0000_s1025" fillcolor="#FFFFFF"><v:fill r:id="`)
		b.WriteString(rid)
		b.WriteString(`" type="`)
		b.WriteString(ft)
		b.WriteString(`"/></v:background></w:background>`)
	case ScenePaintPattern:
		b.WriteString(`<w:background w:color="`)
		b.WriteString(formatHexRGB(bg.Color))
		b.WriteString(`"/>`)
	}
}

// writeThemePart 将WordDocument.Theme序列化为word/theme/theme1.xml并在主文档注册主题关系
// 入参: docPart 主文档部件路径, theme 文档主题指针
func (s *docxWriterState) writeThemePart(docPart string, theme *Theme) {
	if theme == nil {
		return
	}
	data, err := theme.MarshalXMLBytes()
	if err != nil || len(data) == 0 {
		return
	}
	themePart := s.resolveAuxPartPath(docPart, relTypeTheme, "word/theme/theme1.xml")
	s.ow.addPart(themePart, docxCTTheme, data)
	s.addInternalRel(docPart, relTypeTheme, docxRelTargetPath(docPart, themePart))
	s.wroteThemePart = true
}

// writeCustomXMLParts 将文档CustomXML部件与itemProps元数据写入OPC包并挂接至主文档关系
// 入参: docPart 主文档部件路径, parts 自定义XML部件切片
func (s *docxWriterState) writeCustomXMLParts(docPart string, parts []CustomXMLPart) {
	if len(parts) == 0 {
		return
	}
	occupied := make(map[string]bool, len(parts)*2)
	for _, cp := range parts {
		if len(cp.Data) == 0 {
			continue
		}
		selfItem := normalizeOPCPartName(cp.Path)
		selfProps := normalizeOPCPartName(cp.ItemPropsPath)
		exists := func(norm string) bool {
			if occupied[norm] || s.ow.hasPart(norm) {
				return true
			}
			if norm == selfItem || norm == selfProps {
				return false
			}
			return s.srcPkg != nil && s.srcPkg.hasPart(norm)
		}
		itemPath, propsPath := allocCustomXMLPaths(cp, exists)
		occupied[normalizeOPCPartName(itemPath)] = true
		occupied[normalizeOPCPartName(propsPath)] = true
		s.ow.addPart(itemPath, "", cp.Data)
		propsData := cp.PropsXML
		if len(propsData) == 0 {
			propsData = buildCustomXMLProps(cp.ItemID, cp.SchemaURIs)
		}
		s.ow.addPart(propsPath, ctCustomXMLProps, propsData)
		propsRelTarget := opcRelRelativePath(itemPath, propsPath)
		s.addInternalRel(itemPath, relTypeCustomXMLProps, propsRelTarget)
		itemRelTarget := opcRelRelativePath(docPart, itemPath)
		s.addInternalRel(docPart, relTypeCustomXML, itemRelTarget)
		if s.wroteCustomXMLParts != nil {
			s.wroteCustomXMLParts[normalizeOPCPartName(itemPath)] = true
			s.wroteCustomXMLParts[normalizeOPCPartName(propsPath)] = true
		}
	}
}

// buildTOCOverridesForWrite 在不修改原WordDocument且不执行整书深拷贝的前提下计算需要刷新的TOC覆写块与临时书签
// 入参: d 源文档指针
// 返回: *docxTOCOverrides 覆写表，若无需刷新任何TOC则返回nil
func (d *WordDocument) buildTOCOverridesForWrite() *docxTOCOverrides {
	if d == nil {
		return nil
	}
	type tocTask struct {
		secIdx int
		start  int
		end    int
		isSDT  bool
		sdt    *WordSDT
		spec   docxTOCSwitchSpec
		availW float64
	}
	var tasks []tocTask
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		norm := docxNormalizeSection(*sec)
		availW := math.Max(72.0, norm.PageWidth-norm.MarginLeft-norm.MarginRight-norm.Gutter)
		for i := 0; i < len(sec.Blocks); i++ {
			blk := sec.Blocks[i]
			bk := docxNormalizeBlockKind(blk)
			if bk == "sdt" && docxIsTOCSDT(blk.SDT) {
				if !blk.SDT.tocAutoGenerated && docxTOCBlocksHaveCachedContent(blk.SDT.Blocks, blk.SDT.tocTitle) {
					continue
				}
				lvl := blk.SDT.tocMaxLvl
				if lvl <= 0 {
					lvl = 3
				}
				if lvl > 9 {
					lvl = 9
				}
				instr := strings.TrimSpace(blk.SDT.TOCInstr)
				if instr == "" {
					instr = `TOC \o "1-` + strconv.Itoa(lvl) + `" \h \z \u`
				}
				tasks = append(tasks, tocTask{secIdx: si, start: i, end: i, isSDT: true, sdt: blk.SDT, spec: docxParseTOCSwitches(instr, lvl), availW: availW})
				continue
			}
			if bk == "paragraph" && blk.Paragraph != nil {
				bareInstr := ""
				for _, r := range blk.Paragraph.Runs {
					if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
						bareInstr = strings.TrimSpace(r.FieldInstr)
						break
					}
				}
				if bareInstr != "" {
					endIdx := i
					for j := i + 1; j < len(sec.Blocks); j++ {
						if docxNormalizeBlockKind(sec.Blocks[j]) != "paragraph" || sec.Blocks[j].Paragraph == nil {
							break
						}
						sid := strings.ToUpper(sec.Blocks[j].Paragraph.StyleID)
						hasEnd := false
						for _, r := range sec.Blocks[j].Paragraph.Runs {
							if r.tocFieldRole == "end" {
								hasEnd = true
								break
							}
						}
						if strings.HasPrefix(sid, "TOC") || hasEnd {
							endIdx = j
							if hasEnd {
								break
							}
							continue
						}
						break
					}
					if docxTOCBlocksHaveCachedContent(sec.Blocks[i:endIdx+1], "") {
						i = endIdx
						continue
					}
					tasks = append(tasks, tocTask{secIdx: si, start: i, end: endIdx, spec: docxParseTOCSwitches(bareInstr, 0), availW: availW})
					i = endIdx
				}
			}
		}
	}
	if len(tasks) == 0 {
		return nil
	}
	ov := &docxTOCOverrides{
		secBlocks:    make(map[int][]WordBlock, len(tasks)),
		paraExtraBMs: make(map[*WordParagraph][]string),
	}
	usedBM := make(map[string]bool, len(d.Bookmarks))
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			usedBM[bm.Name] = true
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			docxCollectBookmarksInBlocks(sec.Blocks, usedBM)
		}
	}
	tocSeq := 10001
	allocBM := func() string {
		for {
			name := "_Toc" + strconv.Itoa(tocSeq)
			tocSeq++
			if !usedBM[name] {
				usedBM[name] = true
				return name
			}
		}
	}
	var cachedBMPage map[string]int
	layoutDone := false
	getBMPage := func() map[string]int {
		if layoutDone {
			return cachedBMPage
		}
		layoutDone = true
		if len(ov.paraExtraBMs) == 0 {
			if _, bms, err := d.layoutScenesAndBookmarks(context.Background()); err == nil {
				cachedBMPage = make(map[string]int, len(bms))
				for _, bm := range bms {
					if bm.Name != "" {
						cachedBMPage[bm.Name] = bm.Page + 1
					}
				}
			}
			return cachedBMPage
		}
		saved := make(map[*WordParagraph][]string, len(ov.paraExtraBMs))
		for p, extra := range ov.paraExtraBMs {
			saved[p] = p.Bookmarks
			merged := make([]string, len(p.Bookmarks)+len(extra))
			copy(merged, p.Bookmarks)
			copy(merged[len(p.Bookmarks):], extra)
			p.Bookmarks = merged
		}
		_, bms, err := d.layoutScenesAndBookmarks(context.Background())
		for p, orig := range saved {
			p.Bookmarks = orig
		}
		if err == nil {
			cachedBMPage = make(map[string]int, len(bms))
			for _, bm := range bms {
				if bm.Name != "" {
					cachedBMPage[bm.Name] = bm.Page + 1
				}
			}
		}
		return cachedBMPage
	}
	styleNameByID := make(map[string]string, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" && st.Name != "" {
			styleNameByID[strings.ToLower(st.ID)] = strings.ToLower(st.Name)
		}
	}
	collectNoMutate := func(spec docxTOCSwitchSpec) []docxTOCHeadingEntry {
		ensureBM := func(p *WordParagraph, fallbackPage int) string {
			for _, existing := range p.Bookmarks {
				if strings.HasPrefix(existing, "_Toc") {
					return existing
				}
			}
			for _, existing := range ov.paraExtraBMs[p] {
				if strings.HasPrefix(existing, "_Toc") {
					return existing
				}
			}
			if len(p.Bookmarks) > 0 && p.Bookmarks[0] != "" {
				return p.Bookmarks[0]
			}
			bmName := allocBM()
			ov.paraExtraBMs[p] = append(ov.paraExtraBMs[p], bmName)
			ov.extraDocBMs = append(ov.extraDocBMs, WordBookmark{Name: bmName, Page: max(fallbackPage-1, 0)})
			return bmName
		}
		var entries []docxTOCHeadingEntry
		curPage := 1
		curY := 0.0
		curSeqPrefix := ""
		seqPrefixCount := 0
		scopeWant := strings.ToLower(strings.TrimSpace(spec.bookmarkScope))
		inScope := scopeWant == ""
		paraHasScopeBM := func(p *WordParagraph) bool {
			if scopeWant == "" {
				return true
			}
			for _, bm := range p.Bookmarks {
				if strings.EqualFold(strings.TrimSpace(bm), scopeWant) {
					return true
				}
			}
			for _, r := range p.Runs {
				for _, bm := range r.BookmarkNames {
					if strings.EqualFold(strings.TrimSpace(bm), scopeWant) {
						return true
					}
				}
			}
			return false
		}
		stripCaptionLabel := func(txt, label string) string {
			s := strings.TrimSpace(txt)
			low := strings.ToLower(s)
			llow := strings.ToLower(strings.TrimSpace(label))
			if strings.HasPrefix(low, llow) {
				s = strings.TrimSpace(s[len(label):])
				s = strings.TrimSpace(strings.TrimLeft(s, "0123456789.-:： "))
			}
			return s
		}
		for si, sec := range d.Sections {
			if sec == nil {
				continue
			}
			norm := docxNormalizeSection(*sec)
			pageH := math.Max(144.0, norm.PageHeight-norm.MarginTop-norm.MarginBottom)
			if si > 0 && !strings.EqualFold(sec.SectionType, "continuous") {
				curPage++
				curY = 0
			}
			var walk func(blks []WordBlock)
			walk = func(blks []WordBlock) {
				for i := range blks {
					blk := &blks[i]
					bk := docxNormalizeBlockKind(*blk)
					if bk == "sdt" && blk.SDT != nil {
						if blk.SDT.isTOC {
							curY += float64(max(len(blk.SDT.Blocks), 1)) * 18.0
							continue
						}
						walk(blk.SDT.Blocks)
						continue
					}
					if bk == "table" && blk.Table != nil {
						for ri := range blk.Table.Rows {
							for ci := range blk.Table.Rows[ri].Cells {
								walk(blk.Table.Rows[ri].Cells[ci].Blocks)
							}
						}
						estH := float64(max(len(blk.Table.Rows), 1)) * 22.0
						if curY > 0 && curY+estH > pageH {
							curPage++
							curY = 0
						}
						curY += estH
						continue
					}
					if bk == "paragraph" && blk.Paragraph != nil {
						p := blk.Paragraph
						if p.PageBreakBefore && curY > 0 {
							curPage++
							curY = 0
						}
						if spec.seqPrefix != "" {
							for _, r := range p.Runs {
								fp := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr))
								if fp.cmd == "SEQ" && len(fp.args) > 0 && strings.EqualFold(strings.TrimSpace(fp.args[0]), spec.seqPrefix) {
									if _, isC := fp.switches[`\c`]; !isC {
										if rv, hasR := fp.switches[`\r`]; hasR {
											if n, err := strconv.Atoi(strings.TrimSpace(rv)); err == nil {
												seqPrefixCount = n
											}
										} else {
											seqPrefixCount++
										}
									}
									if seqPrefixCount > 0 {
										curSeqPrefix = strconv.Itoa(seqPrefixCount)
									}
								}
							}
						}
						isBareTOC := false
						for _, r := range p.Runs {
							if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
								isBareTOC = true
								break
							}
						}
						matchedScope := inScope || paraHasScopeBM(p)
						if !isBareTOC && matchedScope {
							if spec.seqLabel != "" && docxParagraphHasSEQLabel(p, spec.seqLabel) {
								if txt := strings.TrimSpace(docxParagraphPlainText(p)); txt != "" {
									bmName := ensureBM(p, curPage)
									omit := spec.omitAllPages || (spec.omitPageMin > 0 && 1 >= spec.omitPageMin && 1 <= spec.omitPageMax)
									entries = append(entries, docxTOCHeadingEntry{title: txt, level: 1, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
								}
							}
							if spec.captionNoLabel != "" && docxParagraphHasSEQLabel(p, spec.captionNoLabel) {
								if txt := stripCaptionLabel(docxParagraphPlainText(p), spec.captionNoLabel); txt != "" {
									bmName := ensureBM(p, curPage)
									omit := spec.omitAllPages || (spec.omitPageMin > 0 && 1 >= spec.omitPageMin && 1 <= spec.omitPageMax)
									entries = append(entries, docxTOCHeadingEntry{title: txt, level: 1, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
								}
							}
							if spec.useTC {
								for _, r := range p.Runs {
									if tcTitle, tcType, tcLvl, tcOmit, ok := docxParseTCField(r.FieldInstr); ok {
										if (spec.tcType == "" || strings.EqualFold(spec.tcType, tcType)) && (spec.tcMaxLevel == 0 || (tcLvl >= max(spec.tcMinLevel, 1) && tcLvl <= spec.tcMaxLevel)) {
											bmName := ensureBM(p, curPage)
											omit := tcOmit || spec.omitAllPages || (spec.omitPageMin > 0 && tcLvl >= spec.omitPageMin && tcLvl <= spec.omitPageMax)
											entries = append(entries, docxTOCHeadingEntry{title: tcTitle, level: tcLvl, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
										}
									}
								}
							}
							lvl := 0
							if spec.maxLevel > 0 {
								hl := docxParagraphHeadingLevel(p)
								if hl >= max(spec.minLevel, 1) && hl <= spec.maxLevel {
									lvl = hl
								}
							}
							if lvl == 0 && len(spec.customStyles) > 0 && p.StyleID != "" {
								sidLow := strings.ToLower(strings.TrimSpace(p.StyleID))
								if cl, ok := spec.customStyles[sidLow]; ok {
									lvl = cl
								} else if sName, ok := styleNameByID[sidLow]; ok {
									if cl, ok2 := spec.customStyles[sName]; ok2 {
										lvl = cl
									}
								}
							}
							if lvl >= 1 && lvl <= 9 {
								if txt := strings.TrimSpace(docxParagraphPlainText(p)); txt != "" {
									bmName := ensureBM(p, curPage)
									omit := spec.omitAllPages || (spec.omitPageMin > 0 && lvl >= spec.omitPageMin && lvl <= spec.omitPageMax)
									entries = append(entries, docxTOCHeadingEntry{title: txt, level: lvl, bookmark: bmName, page: curPage, seqPrefix: curSeqPrefix, omitPage: omit})
								}
							}
						}
						estH := math.Max(16.0, p.SpaceBefore+p.SpaceAfter+15.0)
						if curY+estH > pageH {
							curPage++
							curY = estH
						} else {
							curY += estH
						}
						for _, r := range p.Runs {
							if r.PageBreak {
								curPage++
								curY = 0
							}
						}
					}
				}
			}
			walk(sec.Blocks)
		}
		return entries
	}
	taskEntries := make([][]docxTOCHeadingEntry, len(tasks))
	anyEntries := false
	for ti, tk := range tasks {
		entries := collectNoMutate(tk.spec)
		taskEntries[ti] = entries
		if len(entries) > 0 {
			anyEntries = true
		}
	}
	if anyEntries {
		if bmPage := getBMPage(); len(bmPage) > 0 {
			for ti := range taskEntries {
				for ei := range taskEntries[ti] {
					if pg, ok := bmPage[taskEntries[ti][ei].bookmark]; ok && pg >= 1 {
						taskEntries[ti][ei].page = pg
					}
				}
			}
			for i := range ov.extraDocBMs {
				if pg, ok := bmPage[ov.extraDocBMs[i].Name]; ok && pg >= 1 {
					ov.extraDocBMs[i].Page = pg - 1
				}
			}
		}
	}
	tasksBySec := make(map[int][]int)
	for ti, tk := range tasks {
		tasksBySec[tk.secIdx] = append(tasksBySec[tk.secIdx], ti)
	}
	for si, tIdxs := range tasksBySec {
		origBlks := d.Sections[si].Blocks
		newBlks := make([]WordBlock, 0, len(origBlks))
		cursor := 0
		changed := false
		for _, ti := range tIdxs {
			tk := tasks[ti]
			entries := taskEntries[ti]
			if tk.isSDT {
				if len(entries) == 0 && docxTOCBlocksHaveCachedContent(tk.sdt.Blocks, tk.sdt.tocTitle) {
					continue
				}
				newBlks = append(newBlks, origBlks[cursor:tk.start]...)
				sdtCopy := *tk.sdt
				sdtCopy.Blocks = docxBuildTOCCacheBlocksWithStyles(entries, tk.sdt.tocTitle, tk.spec, tk.availW, d.Styles)
				blkCopy := origBlks[tk.start]
				blkCopy.SDT = &sdtCopy
				newBlks = append(newBlks, blkCopy)
				cursor = tk.end + 1
				changed = true
			} else {
				if len(entries) == 0 && docxTOCBlocksHaveCachedContent(origBlks[tk.start:tk.end+1], "") {
					continue
				}
				newBlks = append(newBlks, origBlks[cursor:tk.start]...)
				newBlks = append(newBlks, docxBuildTOCCacheBlocksWithStyles(entries, "", tk.spec, tk.availW, d.Styles)...)
				cursor = tk.end + 1
				changed = true
			}
		}
		if changed {
			newBlks = append(newBlks, origBlks[cursor:]...)
			ov.secBlocks[si] = newBlks
		}
	}
	if len(ov.secBlocks) == 0 && len(ov.paraExtraBMs) == 0 {
		return nil
	}
	return ov
}

// buildPackageWithPart 按指定主文档部件与内容类型装配DOCX全部标准、现代批注、TOC、主题、CustomXML与内嵌字体部件（PreserveOriginal保真合并且零内存副作用）
// 入参: d 待写出文档对象, docPart 主文档部件路径, mainCT 主文档内容类型, preserve 是否启用源包增量保真
func (s *docxWriterState) buildPackageWithPart(d *WordDocument, docPart, mainCT string, preserve bool) {
	srcModified := d.modifiedStyles
	hasOrigSnap := d.hasOrigSnapshot
	origStylesHash := d.origStylesHash
	origStyleHashes := d.origStyleHashes
	origLatentHash := d.origLatentHash
	origHadLatent := d.origHadLatent
	origDefaultsHash := d.origDocDefaultsHash
	origListsHash := d.origListsHash
	origThemeHash := d.origThemeHash
	origNumXML := d.origNumberingXML
	var tocOv *docxTOCOverrides
	if docxHasTOCSDT(d) {
		tocOv = d.buildTOCOverridesForWrite()
		if tocOv != nil && len(tocOv.paraExtraBMs) > 0 {
			s.tocExtraBMs = tocOv.paraExtraBMs
		}
	}
	sections := make([]*WordSection, 0, len(d.Sections))
	sectionOrigIdx := make([]int, 0, len(d.Sections))
	for si, sec := range d.Sections {
		if sec != nil {
			sections = append(sections, sec)
			sectionOrigIdx = append(sectionOrigIdx, si)
		}
	}
	if len(sections) == 0 {
		def := docxDefaultSection()
		sections = []*WordSection{&def}
		sectionOrigIdx = []int{-1}
	}
	secBlocksFor := func(i int) []WordBlock {
		if tocOv != nil && i >= 0 && i < len(sectionOrigIdx) {
			if blks, ok := tocOv.secBlocks[sectionOrigIdx[i]]; ok {
				return blks
			}
		}
		return sections[i].Blocks
	}
	keepOrigNum := preserve && len(origNumXML) > 0 && hasOrigSnap && docxHashListsSnapshot(d.Lists) == origListsHash
	if docPart == "" {
		docPart = "word/document.xml"
	}
	if mainCT == "" {
		mainCT = ctWordMain
	}
	resolveSrcPart := func(rt, defPath string) string {
		if s.srcPkg != nil {
			if rel, ok := s.srcPkg.firstRelByType(docPart, rt); ok {
				if target := s.srcPkg.resolveTarget(docPart, rel.Target); target != "" && s.srcPkg.hasPart(target) {
					return target
				}
			}
		}
		return defPath
	}
	srcNumPart := resolveSrcPart(docxRelTypeNumbering, "word/numbering.xml")
	if preserve && s.srcPkg != nil {
		for _, p := range []string{
			docPart,
			resolveSrcPart(docxRelTypeStyles, "word/styles.xml"),
			resolveSrcPart(docxRelTypeSettings, "word/settings.xml"),
			srcNumPart,
			resolveSrcPart(relTypeFootnotes, "word/footnotes.xml"),
			resolveSrcPart(relTypeEndnotes, "word/endnotes.xml"),
			resolveSrcPart(relTypeComments, "word/comments.xml"),
			resolveSrcPart(docxRelTypeFontTable, "word/fontTable.xml"),
			resolveSrcPart(docxRelTypeGlossary, "word/glossary/document.xml"),
		} {
			s.reserveSrcPartRelIDs(p, nil)
		}
	}
	if keepOrigNum {
		s.preserveNumbering = true
		maxAbs, maxNum := -1, 0
		scNum := newXMLScanner(origNumXML)
		for scNum.next() {
			if scNum.kind != xmlStart && scNum.kind != xmlSelfClose {
				continue
			}
			if scNum.isLocal("abstractNum") {
				if v, ok := parseIntBytes(attrOrEmpty(scNum, "abstractNumId")); ok && int(v) > maxAbs {
					maxAbs = int(v)
				}
			} else if scNum.isLocal("num") {
				if v, ok := parseIntBytes(attrOrEmpty(scNum, "numId")); ok && int(v) > maxNum {
					maxNum = int(v)
				}
			}
		}
		if maxAbs+1 > s.baseAbstractID {
			s.baseAbstractID = maxAbs + 1
		}
		if maxNum > s.baseNumID {
			s.baseNumID = maxNum
		}
		if s.srcPkg != nil {
			if numRels, nerr := s.srcPkg.partRelsList(srcNumPart); nerr == nil {
				maxNR := 0
				for _, rel := range numRels {
					if n := docxStreamParseTrailingInt(rel.ID); n > maxNR {
						maxNR = n
					}
				}
				if maxNR > s.partRelSeq[srcNumPart] {
					s.partRelSeq[srcNumPart] = maxNR
				}
			}
		}
		for _, ld := range d.Lists {
			if ld.ID > 0 {
				s.numByListID[ld.ID] = ld.ID
			}
		}
	} else {
		s.registerWordLists(d.Lists)
	}
	evenOdd := false
	gutterTop := false
	for _, sec := range sections {
		if docxSectionEvenOdd(*sec) {
			evenOdd = true
		}
		if sec.GutterTop {
			gutterTop = true
		}
	}
	if d.Theme != nil {
		srcThemePart := resolveSrcPart(relTypeTheme, "word/theme/theme1.xml")
		keepOrigTheme := preserve && hasOrigSnap && docxHashThemeSnapshot(d.Theme) == origThemeHash && s.srcPkg != nil && s.srcPkg.hasPart(srcThemePart)
		if !keepOrigTheme {
			s.writeThemePart(docPart, d.Theme)
		}
	}
	var stylesBytes []byte
	stylesRawCopied := false
	srcStylesPart := resolveSrcPart(docxRelTypeStyles, "word/styles.xml")
	if preserve && s.srcPkg != nil && s.srcPkg.hasPart(srcStylesPart) {
		stylesChanged := !hasOrigSnap || docxHashStylesSnapshot(d.Styles, d.LatentStyles) != origStylesHash
		defaultsChanged := !hasOrigSnap || docxHashDocDefaultsSnapshot(d.DocDefaults) != origDefaultsHash
		latentChanged := false
		if hasOrigSnap {
			latentChanged = (d.LatentStyles != nil) != origHadLatent || (d.LatentStyles != nil && docxHashLatentStyles(d.LatentStyles) != origLatentHash)
		} else if d.LatentStyles != nil {
			latentChanged = true
		}
		if !stylesChanged && !defaultsChanged && !latentChanged && len(srcModified) == 0 && len(d.deletedStyles) == 0 {
			stylesRawCopied = s.addRawSrcPart(srcStylesPart, docxCTStyles)
		}
		if !stylesRawCopied {
			if origStyles, err := s.srcPkg.readPart(srcStylesPart); err == nil && len(origStyles) > 0 {
				mergeIDs := make(map[string]bool, len(srcModified))
				for k, v := range srcModified {
					if v {
						mergeIDs[k] = true
					}
				}
				deletedIDs := make(map[string]bool, len(d.deletedStyles))
				for k, v := range d.deletedStyles {
					if v {
						deletedIDs[k] = true
					}
				}
				if stylesChanged {
					if len(origStyleHashes) > 0 {
						curLow := make(map[string]bool, len(d.Styles))
						for _, st := range d.Styles {
							low := strings.ToLower(strings.TrimSpace(st.ID))
							if low == "" {
								continue
							}
							curLow[low] = true
							if oh, ok := origStyleHashes[low]; !ok || docxHashSingleStyleDef(st) != oh {
								mergeIDs[st.ID] = true
							}
						}
						for origLow := range origStyleHashes {
							if !curLow[origLow] {
								deletedIDs[origLow] = true
							}
						}
					} else {
						for _, st := range d.Styles {
							if st.ID != "" {
								mergeIDs[st.ID] = true
							}
						}
					}
				}
				curStyleByLow := make(map[string]string, len(d.Styles))
				for _, st := range d.Styles {
					if low := strings.ToLower(strings.TrimSpace(st.ID)); low != "" {
						curStyleByLow[low] = st.ID
					}
				}
				for dk := range deletedIDs {
					if curID, alive := curStyleByLow[strings.ToLower(strings.TrimSpace(dk))]; alive {
						delete(deletedIDs, dk)
						mergeIDs[curID] = true
					}
				}
				replaceLatent := latentChanged
				if len(mergeIDs) > 0 || len(deletedIDs) > 0 || defaultsChanged || replaceLatent {
					stylesBytes = docxMergeStylesXML(origStyles, d.Styles, mergeIDs, deletedIDs, d.DocDefaults, defaultsChanged, d.LatentStyles, replaceLatent)
				} else {
					stylesBytes = origStyles
				}
			}
		}
	}
	if !stylesRawCopied {
		if len(stylesBytes) == 0 {
			stylesBytes = docxBuildStylesXMLWithCustom(d.Styles, d.DocDefaults, d.LatentStyles)
		}
		s.ow.addPart(srcStylesPart, docxCTStyles, stylesBytes)
	}
	s.addInternalRel(docPart, docxRelTypeStyles, docxRelTargetPath(docPart, srcStylesPart))
	srcSettingsPart := resolveSrcPart(docxRelTypeSettings, "word/settings.xml")
	settingsAddExtRel := func(relType, target string) string {
		return s.addExternalRel(srcSettingsPart, relType, target)
	}
	var settingsBytes []byte
	if preserve && s.srcPkg != nil && s.srcPkg.hasPart(srcSettingsPart) {
		if origSettings, err := s.srcPkg.readPart(srcSettingsPart); err == nil && len(origSettings) > 0 {
			settingsBytes = docxMergeSettingsXMLWithRel(origSettings, d, evenOdd, gutterTop, settingsAddExtRel)
		}
	}
	if len(settingsBytes) == 0 {
		settingsBytes = docxBuildSettingsXMLDocWithRel(d, evenOdd, gutterTop, settingsAddExtRel)
	}
	s.ow.addPart(srcSettingsPart, docxCTSettings, settingsBytes)
	s.addInternalRel(docPart, docxRelTypeSettings, docxRelTargetPath(docPart, srcSettingsPart))
	s.people = d.People
	if len(d.Bookmarks) > 0 || (tocOv != nil && len(tocOv.extraDocBMs) > 0) {
		extraCnt := 0
		if tocOv != nil {
			extraCnt = len(tocOv.extraDocBMs)
		}
		s.bookmarkMeta = make(map[string]WordBookmark, len(d.Bookmarks)+extraCnt)
		for _, bm := range d.Bookmarks {
			if bm.Name != "" {
				s.bookmarkMeta[bm.Name] = bm
			}
		}
		if tocOv != nil {
			for _, bm := range tocOv.extraDocBMs {
				if bm.Name != "" {
					s.bookmarkMeta[bm.Name] = bm
				}
			}
		}
	}
	firstAvailW := docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	if len(sections) > 0 {
		s0 := docxNormalizeSection(*sections[0])
		firstAvailW = math.Max(72.0, s0.PageWidth-s0.MarginLeft-s0.MarginRight-s0.Gutter)
	}
	glossaryPart := resolveSrcPart(docxRelTypeGlossary, "word/glossary/document.xml")
	s.glossaryPart = glossaryPart
	if d.Glossary != nil && len(d.Glossary.Entries) > 0 {
		gBytes := s.buildGlossaryXML(d.Glossary, firstAvailW)
		s.ow.addPart(glossaryPart, docxCTGlossary, gBytes)
		s.addInternalRel(docPart, docxRelTypeGlossary, docxRelTargetPath(docPart, glossaryPart))
		s.wroteGlossaryPart = true
	} else if len(d.rawGlossaryXML) > 0 && !d.glossaryModified {
		s.ow.addPart(glossaryPart, docxCTGlossary, d.rawGlossaryXML)
		s.addInternalRel(docPart, docxRelTypeGlossary, docxRelTargetPath(docPart, glossaryPart))
		s.wroteGlossaryPart = true
	}
	if len(d.WebSettingsXML) > 0 {
		webSettingsPart := resolveSrcPart(docxRelTypeWebSettings, "word/webSettings.xml")
		s.ow.addPart(webSettingsPart, docxCTWebSettings, d.WebSettingsXML)
		s.addInternalRel(docPart, docxRelTypeWebSettings, docxRelTargetPath(docPart, webSettingsPart))
	}
	if len(d.CustomXML) > 0 || len(d.Sources) > 0 {
		cxmlCopy := make([]CustomXMLPart, 0, len(d.CustomXML))
		for _, cp := range d.CustomXML {
			if len(d.Sources) == 0 && d.sourcesModified && docxIsBibliographyPart(cp) {
				continue
			}
			cxmlCopy = append(cxmlCopy, CustomXMLPart{
				Path:          cp.Path,
				ItemPropsPath: cp.ItemPropsPath,
				ItemID:        cp.ItemID,
				SchemaURIs:    append([]string(nil), cp.SchemaURIs...),
				Data:          bytes.Clone(cp.Data),
				PropsXML:      bytes.Clone(cp.PropsXML),
			})
		}
		if len(d.Sources) > 0 {
			cxmlCopy = docxUpsertBibliographyCustomXML(cxmlCopy, d.Sources)
		}
		if len(cxmlCopy) > 0 {
			docxSyncCustomXMLFromDoc(d, cxmlCopy)
			s.writeCustomXMLParts(docPart, cxmlCopy)
		}
	}
	var docBuf bytes.Buffer
	docBuf.WriteString(docxXMLHeader)
	docBuf.WriteString(`<w:document`)
	docBuf.WriteString(docxRootXMLNS)
	docBuf.WriteByte('>')
	effBg := d.PageBackground
	if effBg == nil {
		for _, sec := range sections {
			if sec.Background != nil {
				sp := SolidScenePaint(*sec.Background)
				effBg = &sp
				break
			}
		}
	}
	s.writePageBackground(&docBuf, docPart, effBg)
	docBuf.WriteString(`<w:body>`)
	allBodyBlocks := make([]WordBlock, 0)
	for si := range sections {
		allBodyBlocks = append(allBodyBlocks, secBlocksFor(si)...)
	}
	savedCEnd, savedBEnd := s.commentEndPara, s.bookmarkEndPara
	s.commentEndPara, s.bookmarkEndPara = docxScanBlockSpanEnds(allBodyBlocks, s.expandCommentIDs)
	var prevSec *WordSection
	for si, rawSec := range sections {
		sec := docxNormalizeSection(*rawSec)
		secBlks := secBlocksFor(si)
		secAvailW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		if si == 0 {
			firstAvailW = secAvailW
		}
		sectXML := s.buildSectPrXMLWithPrev(docPart, sec, prevSec, secAvailW)
		isLastSec := si == len(sections)-1
		if isLastSec {
			s.writeBlocksInScope(&docBuf, docPart, secBlks, "", secAvailW)
			if len(d.rawBodyExtXML) > 0 {
				docBuf.Write(d.rawBodyExtXML)
			}
			docBuf.WriteString(sectXML)
		} else {
			if len(secBlks) > 0 && docxNormalizeBlockKind(secBlks[len(secBlks)-1]) == "paragraph" && secBlks[len(secBlks)-1].Paragraph != nil {
				s.writeBlocksInScope(&docBuf, docPart, secBlks[:len(secBlks)-1], "", secAvailW)
				s.writeParagraph(&docBuf, docPart, secBlks[len(secBlks)-1].Paragraph, sectXML, secAvailW)
			} else {
				s.writeBlocksInScope(&docBuf, docPart, sec.Blocks, "", secAvailW)
				docBuf.WriteString(`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`)
				docBuf.WriteString(sectXML)
				docBuf.WriteString(`</w:pPr></w:p>`)
			}
		}
		prevSec = rawSec
	}
	s.commentEndPara, s.bookmarkEndPara = savedCEnd, savedBEnd
	docBuf.WriteString(`</w:body></w:document>`)
	s.writeNotesPart(docPart, true, d.Footnotes, d.FootnoteSeparator, d.FootnoteContinuationSeparator, d.FootnoteContinuationNotice, firstAvailW)
	s.writeNotesPart(docPart, false, d.Endnotes, d.EndnoteSeparator, d.EndnoteContinuationSeparator, d.EndnoteContinuationNotice, firstAvailW)
	s.writeCommentsPart(docPart, d.Comments, firstAvailW)
	peoplePart := resolveSrcPart(docxRelTypePeople, "word/people.xml")
	if len(d.People) > 0 && !s.ow.hasPart(peoplePart) {
		s.writePeoplePart(docPart, d.People)
	}
	var usedRunes map[rune]bool
	for _, ef := range d.EmbeddedFonts {
		if ef.Subset {
			usedRunes = docxCollectDocumentRunes(d)
			break
		}
	}
	s.writeFontTablePart(docPart, d.EmbeddedFonts, usedRunes)
	if !s.preserveNumbering && len(s.numDefs) > 0 {
		numBytes := s.buildNumberingXML()
		if keepOrigNum && len(origNumXML) > 0 {
			numBytes = docxStreamMergeNumberingXML(origNumXML, numBytes)
			s.mergedNumbering = true
		} else if preserve && len(origNumXML) > 0 {
			numBytes = docxMergeNumberingXML(origNumXML, numBytes)
			s.mergedNumbering = true
		}
		s.ow.addPart(srcNumPart, docxCTNumbering, numBytes)
		s.addInternalRel(docPart, docxRelTypeNumbering, docxRelTargetPath(docPart, srcNumPart))
	} else if !s.preserveNumbering && len(origNumXML) > 0 && len(s.numDefs) == 0 && len(d.Lists) > 0 {
		s.registerWordLists(d.Lists)
		if len(s.numDefs) > 0 {
			numBytes := s.buildNumberingXML()
			if preserve {
				numBytes = docxMergeNumberingXML(origNumXML, numBytes)
				s.mergedNumbering = true
			}
			s.ow.addPart(srcNumPart, docxCTNumbering, numBytes)
			s.addInternalRel(docPart, docxRelTypeNumbering, docxRelTargetPath(docPart, srcNumPart))
		}
	}
	s.ow.addPart(docPart, mainCT, docBuf.Bytes())
}

// writeHeaderFooterPart 写出单个headerN.xml或footerN.xml部件（按指针去重复用）并在document.xml注册关系返回rId
// 入参: docPart 主文档部件路径, isHeader true写出页眉，false写出页脚, hf 页眉页脚内容指针, secAvailW 正文可用宽度，单位pt
// 返回: string 页眉或页脚关系ID，hf为nil时返回空串
func (s *docxWriterState) writeHeaderFooterPart(docPart string, isHeader bool, hf *WordHeaderFooter, secAvailW float64) string {
	if hf == nil {
		return ""
	}
	if rid, ok := s.hfRIDCache[hf]; ok {
		return rid
	}
	var fileName, rootTag, ct, relType string
	if isHeader {
		s.nextHeaderID++
		fileName = "header" + strconv.Itoa(s.nextHeaderID) + ".xml"
		rootTag = "hdr"
		ct = docxCTHeader
		relType = docxRelTypeHeader
	} else {
		s.nextFooterID++
		fileName = "footer" + strconv.Itoa(s.nextFooterID) + ".xml"
		rootTag = "ftr"
		ct = docxCTFooter
		relType = docxRelTypeFooter
	}
	partPath := "word/" + fileName
	savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
	s.activeAutoListKey, s.activeAutoListNumID = "", 0
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:`)
	b.WriteString(rootTag)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	if len(hf.Blocks) == 0 {
		b.WriteString(`<w:p/>`)
	} else {
		beforeLen := b.Len()
		s.writeBlocks(&b, partPath, hf.Blocks, "", secAvailW)
		if b.Len() == beforeLen {
			b.WriteString(`<w:p/>`)
		}
	}
	b.WriteString(`</w:`)
	b.WriteString(rootTag)
	b.WriteByte('>')
	s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
	s.ow.addPart(partPath, ct, b.Bytes())
	rid := s.addInternalRel(docPart, relType, docxRelTargetPath(docPart, partPath))
	if s.hfRIDCache != nil {
		s.hfRIDCache[hf] = rid
	}
	return rid
}

// buildSectPrXMLWithPrev 按ECMA-376顺序生成单节<w:sectPr>元素，支持显式LinkToPrevious断开链接、艺术页面边框与sectPrChange修订
// 入参: docPart 主文档部件路径, sec 当前节配置, prevSec 上一节原始指针（首节为nil）, secAvailW 节正文可用宽度，单位pt
// 返回: string 序列化后的sectPr节点XML字符串
func (s *docxWriterState) buildSectPrXMLWithPrev(docPart string, sec WordSection, prevSec *WordSection, secAvailW float64) string {
	var b bytes.Buffer
	b.WriteString(`<w:sectPr>`)
	forceUnlinkAll := sec.LinkToPrevious != nil && !*sec.LinkToPrevious
	forceLinkAll := sec.LinkToPrevious != nil && *sec.LinkToPrevious
	if prevSec == nil {
		s.effHeader, s.effFirstHeader, s.effEvenHeader = nil, nil, nil
		s.effFooter, s.effFirstFooter, s.effEvenFooter = nil, nil, nil
	}
	emitHF := func(isHeader bool, kind string, cur, prev *WordHeaderFooter, effSlot **WordHeaderFooter, slotUnlinked bool) {
		unlinked := forceUnlinkAll || slotUnlinked
		effPrev := *effSlot
		if prevSec != nil && effPrev == nil && prev != nil {
			effPrev = prev
		}
		if cur == nil {
			if unlinked && prevSec != nil && effPrev != nil {
				emptyHF := &WordHeaderFooter{}
				if rid := s.writeHeaderFooterPart(docPart, isHeader, emptyHF, secAvailW); rid != "" {
					if isHeader {
						b.WriteString(`<w:headerReference w:type="`)
					} else {
						b.WriteString(`<w:footerReference w:type="`)
					}
					b.WriteString(kind)
					b.WriteString(`" r:id="`)
					b.WriteString(rid)
					b.WriteString(`"/>`)
				}
				*effSlot = nil
			} else if unlinked {
				*effSlot = nil
			} else {
				*effSlot = effPrev
			}
			return
		}
		if prevSec != nil && !unlinked && (cur == effPrev || forceLinkAll || (effPrev != nil && reflect.DeepEqual(cur, effPrev))) {
			*effSlot = effPrev
			return
		}
		if rid := s.writeHeaderFooterPart(docPart, isHeader, cur, secAvailW); rid != "" {
			if isHeader {
				b.WriteString(`<w:headerReference w:type="`)
			} else {
				b.WriteString(`<w:footerReference w:type="`)
			}
			b.WriteString(kind)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
		*effSlot = cur
	}
	var pH, pFH, pEH, pF, pFF, pEF *WordHeaderFooter
	if prevSec != nil {
		pH, pFH, pEH = prevSec.Header, prevSec.FirstHeader, prevSec.EvenHeader
		pF, pFF, pEF = prevSec.Footer, prevSec.FirstFooter, prevSec.EvenFooter
	}
	emitHF(true, "default", sec.Header, pH, &s.effHeader, sec.headerUnlinked)
	emitHF(true, "first", sec.FirstHeader, pFH, &s.effFirstHeader, sec.firstHeaderUnlinked)
	emitHF(true, "even", sec.EvenHeader, pEH, &s.effEvenHeader, sec.evenHeaderUnlinked)
	emitHF(false, "default", sec.Footer, pF, &s.effFooter, sec.footerUnlinked)
	emitHF(false, "first", sec.FirstFooter, pFF, &s.effFirstFooter, sec.firstFooterUnlinked)
	emitHF(false, "even", sec.EvenFooter, pEF, &s.effEvenFooter, sec.evenFooterUnlinked)
	if sec.FootnoteProperties != nil {
		docxWriteNotePropsXML(&b, "footnotePr", sec.FootnoteProperties)
	}
	if sec.EndnoteProperties != nil {
		docxWriteNotePropsXML(&b, "endnotePr", sec.EndnoteProperties)
	}
	if sec.SectionType != "" {
		b.WriteString(`<w:type w:val="`)
		writeXMLEscaped(&b, sec.SectionType)
		b.WriteString(`"/>`)
	}
	b.WriteString(`<w:pgSz w:w="`)
	docxWriteInt(&b, docxPtToTwips(sec.PageWidth))
	b.WriteString(`" w:h="`)
	docxWriteInt(&b, docxPtToTwips(sec.PageHeight))
	b.WriteByte('"')
	if sec.Landscape {
		b.WriteString(` w:orient="landscape"`)
	}
	if sec.PaperCode > 0 {
		b.WriteString(` w:code="`)
		docxWriteInt(&b, int64(sec.PaperCode))
		b.WriteByte('"')
	}
	b.WriteString(`/>`)
	b.WriteString(`<w:pgMar w:top="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginTop))
	b.WriteString(`" w:right="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginRight))
	b.WriteString(`" w:bottom="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginBottom))
	b.WriteString(`" w:left="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginLeft))
	b.WriteString(`" w:header="`)
	docxWriteInt(&b, docxPtToTwips(sec.HeaderDist))
	b.WriteString(`" w:footer="`)
	docxWriteInt(&b, docxPtToTwips(sec.FooterDist))
	b.WriteString(`" w:gutter="`)
	docxWriteInt(&b, docxPtToTwips(sec.Gutter))
	b.WriteString(`"/>`)
	if sec.PageBorders != nil {
		pgb := sec.PageBorders
		b.WriteString(`<w:pgBorders`)
		if pgb.OffsetFrom != "" {
			b.WriteString(` w:offsetFrom="`)
			writeXMLEscaped(&b, pgb.OffsetFrom)
			b.WriteByte('"')
		}
		if pgb.ZOrder != "" {
			b.WriteString(` w:zOrder="`)
			writeXMLEscaped(&b, pgb.ZOrder)
			b.WriteByte('"')
		}
		if pgb.Display != "" {
			b.WriteString(` w:display="`)
			writeXMLEscaped(&b, pgb.Display)
			b.WriteByte('"')
		}
		b.WriteString(`>`)
		docxWritePageBorderTag(&b, "top", pgb.Borders[0], pgb.Styles[0], pgb.Art[0], pgb.ArtSize[0], pgb.Space[0], pgb.Shadow[0])
		docxWritePageBorderTag(&b, "left", pgb.Borders[3], pgb.Styles[3], pgb.Art[3], pgb.ArtSize[3], pgb.Space[3], pgb.Shadow[3])
		docxWritePageBorderTag(&b, "bottom", pgb.Borders[2], pgb.Styles[2], pgb.Art[2], pgb.ArtSize[2], pgb.Space[2], pgb.Shadow[2])
		docxWritePageBorderTag(&b, "right", pgb.Borders[1], pgb.Styles[1], pgb.Art[1], pgb.ArtSize[1], pgb.Space[1], pgb.Shadow[1])
		b.WriteString(`</w:pgBorders>`)
	}
	if sec.LineNumbers != nil {
		ln := sec.LineNumbers
		b.WriteString(`<w:lnNumType`)
		if ln.CountBy > 0 {
			b.WriteString(` w:countBy="`)
			docxWriteInt(&b, int64(ln.CountBy))
			b.WriteByte('"')
		}
		if ln.Start > 0 {
			b.WriteString(` w:start="`)
			docxWriteInt(&b, int64(ln.Start-1))
			b.WriteByte('"')
		}
		if ln.Distance > 0 {
			b.WriteString(` w:distance="`)
			docxWriteInt(&b, docxPtToTwips(ln.Distance))
			b.WriteByte('"')
		}
		if ln.Restart != "" {
			b.WriteString(` w:restart="`)
			writeXMLEscaped(&b, ln.Restart)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.HasPageNumStart || sec.PageNumFormat != "" || sec.PageNumChapStyle > 0 || sec.PageNumChapSep != "" {
		b.WriteString(`<w:pgNumType`)
		if sec.PageNumFormat != "" {
			b.WriteString(` w:fmt="`)
			writeXMLEscaped(&b, sec.PageNumFormat)
			b.WriteByte('"')
		}
		if sec.HasPageNumStart {
			b.WriteString(` w:start="`)
			docxWriteInt(&b, int64(sec.PageNumStart))
			b.WriteByte('"')
		}
		if sec.PageNumChapStyle >= 1 && sec.PageNumChapStyle <= 9 {
			b.WriteString(` w:chapStyle="`)
			docxWriteInt(&b, int64(sec.PageNumChapStyle))
			b.WriteByte('"')
		}
		if sec.PageNumChapSep != "" {
			b.WriteString(` w:chapSep="`)
			writeXMLEscaped(&b, sec.PageNumChapSep)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.Columns != nil && (sec.Columns.Count > 1 || len(sec.Columns.Cols) > 1) {
		cols := sec.Columns
		b.WriteString(`<w:cols`)
		if cols.Count > 1 {
			b.WriteString(` w:num="`)
			docxWriteInt(&b, int64(cols.Count))
			b.WriteByte('"')
		}
		if cols.Space > 0 {
			b.WriteString(` w:space="`)
			docxWriteInt(&b, docxPtToTwips(cols.Space))
			b.WriteByte('"')
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(` w:equalWidth="0"`)
		}
		if cols.Separator {
			b.WriteString(` w:sep="1"`)
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(`>`)
			for _, col := range cols.Cols {
				b.WriteString(`<w:col w:w="`)
				docxWriteInt(&b, docxPtToTwips(col.Width))
				b.WriteString(`" w:space="`)
				docxWriteInt(&b, docxPtToTwips(col.Space))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:cols>`)
		} else {
			b.WriteString(`/>`)
		}
	}
	if sec.FormProtection {
		b.WriteString(`<w:formProt/>`)
	}
	if sec.VerticalAlign != "" {
		b.WriteString(`<w:vAlign w:val="`)
		writeXMLEscaped(&b, sec.VerticalAlign)
		b.WriteString(`"/>`)
	}
	if sec.NoEndnote {
		b.WriteString(`<w:noEndnote/>`)
	}
	if docxSectionTitlePg(sec) {
		b.WriteString(`<w:titlePg/>`)
	}
	if sec.TextDirection != "" {
		b.WriteString(`<w:textDirection w:val="`)
		writeXMLEscaped(&b, sec.TextDirection)
		b.WriteString(`"/>`)
	}
	if sec.RTL {
		b.WriteString(`<w:bidi/>`)
	}
	if sec.RTLGutter {
		b.WriteString(`<w:rtlGutter/>`)
	}
	if sec.DocGrid != nil && (sec.DocGrid.LinePitch > 0 || sec.DocGrid.Type != "") {
		b.WriteString(`<w:docGrid`)
		if sec.DocGrid.Type != "" {
			b.WriteString(` w:type="`)
			writeXMLEscaped(&b, sec.DocGrid.Type)
			b.WriteByte('"')
		}
		if sec.DocGrid.LinePitch > 0 {
			b.WriteString(` w:linePitch="`)
			docxWriteInt(&b, docxPtToTwips(sec.DocGrid.LinePitch))
			b.WriteByte('"')
		}
		if sec.DocGrid.CharSpace != 0 {
			b.WriteString(` w:charSpace="`)
			docxWriteInt(&b, docxRoundInt64(sec.DocGrid.CharSpace*4096.0))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.Revision != nil && strings.EqualFold(sec.Revision.Type, "sectPrChange") {
		docxWriteRevChangeTag(&b, "sectPrChange", "sectPr", sec.Revision)
	}
	b.WriteString(`</w:sectPr>`)
	return b.String()
}

// writeSDTPr 序列化<w:sdtPr>内容控件属性元素（含dataBinding、lock、placeholder、appearance、date完整属性、checkbox自定义字形与repeatingSection）
// 入参: b 目标字节缓冲区, sdt 内容控件对象指针
func (s *docxWriterState) writeSDTPr(b *bytes.Buffer, sdt *WordSDT) {
	b.WriteString(`<w:sdtPr>`)
	if sdt.Alias != "" {
		b.WriteString(`<w:alias w:val="`)
		writeXMLEscaped(b, sdt.Alias)
		b.WriteString(`"/>`)
	}
	if sdt.Tag != "" {
		b.WriteString(`<w:tag w:val="`)
		writeXMLEscaped(b, sdt.Tag)
		b.WriteString(`"/>`)
	}
	if sdt.ID != "" {
		b.WriteString(`<w:id w:val="`)
		writeXMLEscaped(b, sdt.ID)
		b.WriteString(`"/>`)
	}
	if sdt.Lock != "" {
		b.WriteString(`<w:lock w:val="`)
		writeXMLEscaped(b, sdt.Lock)
		b.WriteString(`"/>`)
	}
	if sdt.Placeholder != "" {
		b.WriteString(`<w:placeholder><w:docPart w:val="`)
		writeXMLEscaped(b, sdt.Placeholder)
		b.WriteString(`"/></w:placeholder>`)
	}
	if sdt.ShowingPlaceholder {
		b.WriteString(`<w:showingPlcHdr/>`)
	}
	if sdt.DataBinding != nil && (sdt.DataBinding.XPath != "" || sdt.DataBinding.StoreItemID != "" || sdt.DataBinding.PrefixMappings != "") {
		b.WriteString(`<w:dataBinding`)
		if sdt.DataBinding.PrefixMappings != "" {
			b.WriteString(` w:prefixMappings="`)
			writeXMLEscaped(b, sdt.DataBinding.PrefixMappings)
			b.WriteByte('"')
		}
		if sdt.DataBinding.XPath != "" {
			b.WriteString(` w:xpath="`)
			writeXMLEscaped(b, sdt.DataBinding.XPath)
			b.WriteByte('"')
		}
		if sdt.DataBinding.StoreItemID != "" {
			b.WriteString(` w:storeItemID="`)
			writeXMLEscaped(b, sdt.DataBinding.StoreItemID)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sdt.Appearance != "" {
		b.WriteString(`<w15:appearance w15:val="`)
		writeXMLEscaped(b, sdt.Appearance)
		b.WriteString(`"/>`)
	}
	typ := strings.ToLower(strings.TrimSpace(sdt.Type))
	isTOC := sdt.isTOC || strings.TrimSpace(sdt.TOCInstr) != ""
	if typ == "" && isTOC {
		typ = "docpartobj"
	}
	switch typ {
	case "docpartobj":
		gallery := strings.TrimSpace(sdt.DocPartGallery)
		category := strings.TrimSpace(sdt.DocPartCategory)
		unique := sdt.DocPartUnique
		if isTOC {
			if gallery == "" {
				gallery = "Table of Contents"
			}
			unique = true
		}
		if gallery == "" && category == "" && !unique {
			b.WriteString(`<w:docPartObj/>`)
		} else {
			b.WriteString(`<w:docPartObj>`)
			if gallery != "" {
				b.WriteString(`<w:docPartGallery w:val="`)
				writeXMLEscaped(b, gallery)
				b.WriteString(`"/>`)
			}
			if category != "" {
				b.WriteString(`<w:docPartCategory w:val="`)
				writeXMLEscaped(b, category)
				b.WriteString(`"/>`)
			}
			if unique {
				b.WriteString(`<w:docPartUnique/>`)
			}
			b.WriteString(`</w:docPartObj>`)
		}
	case "plaintext":
		b.WriteString(`<w:text/>`)
	case "date":
		b.WriteString(`<w:date`)
		if sdt.FullDate != "" {
			b.WriteString(` w:fullDate="`)
			writeXMLEscaped(b, sdt.FullDate)
			b.WriteByte('"')
		}
		b.WriteByte('>')
		if sdt.DateFormat != "" {
			b.WriteString(`<w:dateFormat w:val="`)
			writeXMLEscaped(b, sdt.DateFormat)
			b.WriteString(`"/>`)
		}
		if sdt.DateLocale != "" {
			b.WriteString(`<w:lid w:val="`)
			writeXMLEscaped(b, sdt.DateLocale)
			b.WriteString(`"/>`)
		}
		if sdt.DateCalendar != "" {
			b.WriteString(`<w:calendar w:val="`)
			writeXMLEscaped(b, sdt.DateCalendar)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:date>`)
	case "dropdownlist":
		b.WriteString(`<w:dropDownList>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			writeXMLEscaped(b, it.DisplayText)
			b.WriteString(`" w:value="`)
			writeXMLEscaped(b, it.Value)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:dropDownList>`)
	case "combobox":
		b.WriteString(`<w:comboBox>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			writeXMLEscaped(b, it.DisplayText)
			b.WriteString(`" w:value="`)
			writeXMLEscaped(b, it.Value)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:comboBox>`)
	case "checkbox":
		val := "0"
		if sdt.Checked {
			val = "1"
		}
		b.WriteString(`<w14:checkbox><w14:checked w14:val="`)
		b.WriteString(val)
		b.WriteString(`"/>`)
		if sdt.CheckedGlyph != "" || sdt.CheckedFont != "" {
			b.WriteString(`<w14:checkedState`)
			if sdt.CheckedGlyph != "" {
				b.WriteString(` w14:val="`)
				writeXMLEscaped(b, sdt.CheckedGlyph)
				b.WriteByte('"')
			}
			if sdt.CheckedFont != "" {
				b.WriteString(` w14:font="`)
				writeXMLEscaped(b, sdt.CheckedFont)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		if sdt.UncheckedGlyph != "" || sdt.UncheckedFont != "" {
			b.WriteString(`<w14:uncheckedState`)
			if sdt.UncheckedGlyph != "" {
				b.WriteString(` w14:val="`)
				writeXMLEscaped(b, sdt.UncheckedGlyph)
				b.WriteByte('"')
			}
			if sdt.UncheckedFont != "" {
				b.WriteString(` w14:font="`)
				writeXMLEscaped(b, sdt.UncheckedFont)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		b.WriteString(`</w14:checkbox>`)
	case "picture":
		b.WriteString(`<w:picture/>`)
	case "repeatingsection":
		b.WriteString(`<w15:repeatingSection>`)
		if sdt.RepeatingSectionTitle != "" {
			b.WriteString(`<w15:sectionTitle w15:val="`)
			writeXMLEscaped(b, sdt.RepeatingSectionTitle)
			b.WriteString(`"/>`)
		}
		if sdt.DoNotAllowInsertDelete {
			b.WriteString(`<w15:doNotAllowInsertDeleteSection/>`)
		}
		b.WriteString(`</w15:repeatingSection>`)
	case "repeatingsectionitem":
		b.WriteString(`<w15:repeatingSectionItem/>`)
	case "", "richtext":
		b.WriteString(`<w:richText/>`)
		if len(sdt.RawTypeXML) > 0 && !bytes.Contains(sdt.RawTypeXML, []byte("<w:richText")) {
			b.Write(sdt.RawTypeXML)
		}
	case "citation":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w:citation/>`)
		}
	case "bibliography":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w:bibliography/>`)
		}
	case "equation":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w:equation/>`)
		}
	case "group":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w:group/>`)
		}
	case "entitypicker":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w15:entityPicker/>`)
		}
	case "docpartlist":
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		} else {
			b.WriteString(`<w:docPartList/>`)
		}
	default:
		if len(sdt.RawTypeXML) > 0 {
			b.Write(sdt.RawTypeXML)
		}
	}
	if len(sdt.RawTypeXML) > 0 {
		switch strings.ToLower(strings.TrimSpace(sdt.Type)) {
		case "plaintext", "date", "dropdownlist", "combobox", "checkbox", "picture", "repeatingsection", "repeatingsectionitem", "docpartobj":
			b.Write(sdt.RawTypeXML)
		}
	}
	b.WriteString(`</w:sdtPr>`)
}

// writeBlockSDT 序列化块级<w:sdt>内容控件及其全部内部块并在配置TOCInstr时自动执行标准复杂TOC域跨段包裹
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sdt 块级内容控件指针, trailingSectPr 末尾附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlockSDT(b *bytes.Buffer, part string, sdt *WordSDT, trailingSectPr string, secAvailW float64) {
	if sdt == nil {
		return
	}
	var chain []*WordSDT
	seen := make(map[*WordSDT]bool)
	for cur := sdt; cur != nil && !seen[cur]; cur = cur.OuterSDT {
		seen[cur] = true
		chain = append(chain, cur)
	}
	for i := len(chain) - 1; i >= 0; i-- {
		b.WriteString(`<w:sdt>`)
		s.writeSDTPr(b, chain[i])
		b.WriteString(`<w:sdtContent>`)
	}
	tocInstr := strings.TrimSpace(sdt.TOCInstr)
	if len(sdt.Blocks) == 0 {
		if tocInstr != "" {
			b.WriteString(`<w:p>`)
			if trailingSectPr != "" {
				b.WriteString(`<w:pPr>`)
				b.WriteString(trailingSectPr)
				b.WriteString(`</w:pPr>`)
			}
			b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> `)
			writeXMLEscaped(b, tocInstr)
			b.WriteString(` </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`)
		} else if trailingSectPr != "" {
			b.WriteString(`<w:p><w:pPr>`)
			b.WriteString(trailingSectPr)
			b.WriteString(`</w:pPr></w:p>`)
		} else {
			b.WriteString(`<w:p/>`)
		}
	} else {
		blks := sdt.Blocks
		var alias map[*WordParagraph]*WordParagraph
		if tocInstr != "" && !docxBlocksHaveTOCField(blks) {
			blks, alias = docxWrapBlocksWithTOCField(blks, tocInstr)
		}
		beforeLen := b.Len()
		if len(alias) > 0 {
			savedAlias := s.paraAlias
			mergedAlias := make(map[*WordParagraph]*WordParagraph, len(savedAlias)+len(alias))
			for k, v := range savedAlias {
				mergedAlias[k] = v
			}
			for k, v := range alias {
				if orig, ok := savedAlias[v]; ok && orig != nil {
					mergedAlias[k] = orig
				} else {
					mergedAlias[k] = v
				}
			}
			s.paraAlias = mergedAlias
			s.writeBlocksInScope(b, part, blks, trailingSectPr, secAvailW)
			s.paraAlias = savedAlias
		} else {
			s.writeBlocksInScope(b, part, blks, trailingSectPr, secAvailW)
		}
		if b.Len() == beforeLen {
			if trailingSectPr != "" {
				b.WriteString(`<w:p><w:pPr>`)
				b.WriteString(trailingSectPr)
				b.WriteString(`</w:pPr></w:p>`)
			} else {
				b.WriteString(`<w:p/>`)
			}
		} else if trailingSectPr != "" && !docxBytesEndWithPara(b.Bytes()[beforeLen:]) {
			b.WriteString(`<w:p><w:pPr>`)
			b.WriteString(trailingSectPr)
			b.WriteString(`</w:pPr></w:p>`)
		}
	}
	for range chain {
		b.WriteString(`</w:sdtContent></w:sdt>`)
	}
}

// writeInlineSDT 序列化行内级<w:sdt>内容控件及其全部内部Run，聚合内部局部多Run书签与批注区间并避免重复输出外层已管辖范围
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sdt 行内内容控件指针, secAvailW 正文可用宽度，单位pt, paraComments 外层段落已覆盖的批注ID集合, paraBookmarks 外层段落已覆盖的书签名集合
func (s *docxWriterState) writeInlineSDT(b *bytes.Buffer, part string, sdt *WordSDT, secAvailW float64, paraComments map[int]bool, paraBookmarks map[string]bool) {
	if sdt == nil {
		return
	}
	var chain []*WordSDT
	seen := make(map[*WordSDT]bool)
	for cur := sdt; cur != nil && !seen[cur]; cur = cur.OuterSDT {
		seen[cur] = true
		chain = append(chain, cur)
	}
	for i := len(chain) - 1; i >= 0; i-- {
		b.WriteString(`<w:sdt>`)
		s.writeSDTPr(b, chain[i])
		b.WriteString(`<w:sdtContent>`)
	}
	firstBM := make(map[string]int)
	lastBM := make(map[string]int)
	var bmOrder []string
	firstCmt := make(map[int]int)
	lastCmt := make(map[int]int)
	var cmtOrder []int
	var collectInner func(r WordRun, seenC map[int]bool, seenB map[string]bool, ri int)
	collectInner = func(r WordRun, seenC map[int]bool, seenB map[string]bool, ri int) {
		for _, bm := range r.BookmarkNames {
			if bm == "" || paraBookmarks[bm] || seenB[bm] {
				continue
			}
			seenB[bm] = true
			if _, ok := firstBM[bm]; !ok {
				firstBM[bm] = ri
				bmOrder = append(bmOrder, bm)
			}
			lastBM[bm] = ri
		}
		for _, cid := range s.expandCommentIDs(r.CommentIDs) {
			if cid < 0 || paraComments[cid] || seenC[cid] {
				continue
			}
			seenC[cid] = true
			if _, ok := firstCmt[cid]; !ok {
				firstCmt[cid] = ri
				cmtOrder = append(cmtOrder, cid)
			}
			lastCmt[cid] = ri
		}
		if r.SDT != nil {
			for _, sr := range r.SDT.Runs {
				collectInner(sr, seenC, seenB, ri)
			}
		}
	}
	for ri, r := range sdt.Runs {
		collectInner(r, make(map[int]bool), make(map[string]bool), ri)
	}
	innerCmtSet := make(map[int]bool, len(paraComments)+len(firstCmt))
	for k := range paraComments {
		innerCmtSet[k] = true
	}
	for k := range firstCmt {
		innerCmtSet[k] = true
	}
	innerBMSet := make(map[string]bool, len(paraBookmarks)+len(firstBM))
	for k := range paraBookmarks {
		innerBMSet[k] = true
	}
	for k := range firstBM {
		innerBMSet[k] = true
	}
	openBMIDs := make(map[string]int, len(firstBM))
	openInlineRanges := func(ri int) {
		for _, cid := range cmtOrder {
			if firstCmt[cid] == ri {
				if s.emittedComments != nil {
					s.emittedComments[cid] = true
				}
				b.WriteString(`<w:commentRangeStart w:id="`)
				docxWriteInt(b, int64(cid))
				b.WriteString(`"/>`)
			}
		}
		for _, bm := range bmOrder {
			if firstBM[bm] == ri {
				s.nextBookmarkID++
				openBMIDs[bm] = s.nextBookmarkID
				s.writeBookmarkStartTag(b, s.nextBookmarkID, bm)
			}
		}
	}
	closeInlineRanges := func(ri int) {
		for _, bm := range bmOrder {
			if lastBM[bm] == ri {
				if bid, ok := openBMIDs[bm]; ok {
					b.WriteString(`<w:bookmarkEnd w:id="`)
					docxWriteInt(b, int64(bid))
					b.WriteString(`"/>`)
					delete(openBMIDs, bm)
				}
			}
		}
		for _, cid := range cmtOrder {
			if lastCmt[cid] == ri {
				idStr := strconv.Itoa(cid)
				b.WriteString(`<w:commentRangeEnd w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/><w:r><w:commentReference w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/></w:r>`)
			}
		}
	}
	for ri := 0; ri < len(sdt.Runs); {
		r := sdt.Runs[ri]
		if r.SDT != nil {
			openInlineRanges(ri)
			s.writeInlineSDT(b, part, r.SDT, secAvailW, innerCmtSet, innerBMSet)
			closeInlineRanges(ri)
			ri++
			continue
		}
		if r.LinkURI != "" || r.LinkAnchor != "" {
			j := ri + 1
			for j < len(sdt.Runs) && docxSameHyperlinkRun(r, sdt.Runs[j]) && sdt.Runs[j].SDT == nil {
				j++
			}
			s.writeHyperlinkOpenTag(b, part, r)
			for k := ri; k < j; k++ {
				openInlineRanges(k)
				s.writeRunScopedWithBookmarks(b, part, sdt.Runs[k], secAvailW, innerCmtSet, innerBMSet)
				closeInlineRanges(k)
			}
			b.WriteString(`</w:hyperlink>`)
			ri = j
			continue
		}
		openInlineRanges(ri)
		s.writeRunScopedWithBookmarks(b, part, r, secAvailW, innerCmtSet, innerBMSet)
		closeInlineRanges(ri)
		ri++
	}
	for range chain {
		b.WriteString(`</w:sdtContent></w:sdt>`)
	}
}

// writeBlocks 为独立块流建立跨段批注与书签结束位置表并顺序写出全部段落、表格与块级内容控件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, blocks 块级内容切片, trailingSectPr 末块附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlocks(b *bytes.Buffer, part string, blocks []WordBlock, trailingSectPr string, secAvailW float64) {
	savedActiveC, savedActiveB := s.activeComments, s.activeBookmarks
	savedEndC, savedEndB := s.commentEndPara, s.bookmarkEndPara
	s.activeComments = make(map[int]bool)
	s.activeBookmarks = make(map[string]int)
	s.commentEndPara, s.bookmarkEndPara = docxScanBlockSpanEnds(blocks, s.expandCommentIDs)
	s.writeBlocksInScope(b, part, blocks, trailingSectPr, secAvailW)
	s.activeComments, s.activeBookmarks = savedActiveC, savedActiveB
	s.commentEndPara, s.bookmarkEndPara = savedEndC, savedEndB
}

// writeBlocksInScope 在当前跨段批注与书签作用域内顺序写出块流内的全部段落、表格与块级内容控件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, blocks 块级内容切片, trailingSectPr 末块附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlocksInScope(b *bytes.Buffer, part string, blocks []WordBlock, trailingSectPr string, secAvailW float64) {
	for i := range blocks {
		blk := &blocks[i]
		sectPr := ""
		if i == len(blocks)-1 {
			sectPr = trailingSectPr
		}
		switch docxNormalizeBlockKind(*blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				if blk.Paragraph.ListID <= 0 && blk.Paragraph.ListLabel == "" {
					s.activeAutoListKey = ""
					s.activeAutoListNumID = 0
				}
				s.writeParagraph(b, part, blk.Paragraph, sectPr, secAvailW)
			}
		case "table":
			s.activeAutoListKey = ""
			s.activeAutoListNumID = 0
			if blk.Table != nil {
				s.writeTable(b, part, blk.Table, secAvailW)
			}
		case "sdt":
			s.activeAutoListKey = ""
			s.activeAutoListNumID = 0
			if blk.SDT != nil {
				s.writeBlockSDT(b, part, blk.SDT, sectPr, secAvailW)
			}
		case "altChunk":
			s.activeAutoListKey = ""
			s.activeAutoListNumID = 0
			if blk.AltChunk != nil {
				s.writeAltChunkBlock(b, part, blk.AltChunk)
			}
		}
	}
}

// writeParagraph 按ECMA-376顺序序列化单个段落（保留显式0段距、左对齐与无边框，支持制表位、首字下沉、书签、公式、编号与SDT）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, p 段落指针, sectPrXML 内嵌的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeParagraph(b *bytes.Buffer, part string, p *WordParagraph, sectPrXML string, secAvailW float64) {
	s.writeParagraphWithParaID(b, part, p, sectPrXML, secAvailW, "")
}

// writeParagraphWithParaID 按ECMA-376顺序序列化单个段落，确保跨段落批注与书签仅首次出现写Start、末次结束写End并支持可选w14:paraId
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, p 段落指针, sectPrXML 内嵌的分节属性XML, secAvailW 正文可用宽度，单位pt, paraID 可选8位十六进制paraId
func (s *docxWriterState) writeParagraphWithParaID(b *bytes.Buffer, part string, p *WordParagraph, sectPrXML string, secAvailW float64, paraID string) {
	effParaID := paraID
	if effParaID == "" {
		effParaID = p.paraID
	}
	effTextID := p.textID
	if effParaID != "" && effTextID == "" {
		effTextID = "77777777"
	}
	b.WriteString(`<w:p`)
	if effParaID != "" {
		b.WriteString(` w14:paraId="`)
		writeXMLEscaped(b, effParaID)
		b.WriteByte('"')
	}
	if effTextID != "" {
		b.WriteString(` w14:textId="`)
		writeXMLEscaped(b, effTextID)
		b.WriteByte('"')
	}
	if p.rsidR != "" {
		b.WriteString(` w:rsidR="`)
		writeXMLEscaped(b, p.rsidR)
		b.WriteByte('"')
	}
	if p.rsidRPr != "" {
		b.WriteString(` w:rsidRPr="`)
		writeXMLEscaped(b, p.rsidRPr)
		b.WriteByte('"')
	}
	if p.rsidRDefault != "" {
		b.WriteString(` w:rsidRDefault="`)
		writeXMLEscaped(b, p.rsidRDefault)
		b.WriteByte('"')
	}
	if p.rsidP != "" {
		b.WriteString(` w:rsidP="`)
		writeXMLEscaped(b, p.rsidP)
		b.WriteByte('"')
	}
	if p.rsidDel != "" {
		b.WriteString(` w:rsidDel="`)
		writeXMLEscaped(b, p.rsidDel)
		b.WriteByte('"')
	}
	b.WriteByte('>')
	pprMark := b.Len()
	b.WriteString(`<w:pPr>`)
	pprBodyStart := b.Len()
	numID, ilvl := 0, 0
	if p.ListID > 0 || p.ListLabel != "" {
		inheritStyleNum := p.parsedDirect != nil && !p.parsedDirect.hasNum && p.StyleID == p.parsedDirect.styleID && p.ListID == p.parsedDirect.listID && p.ListLevel == p.parsedDirect.listLevel
		if !inheritStyleNum {
			numID, ilvl = s.registerListLabel(p)
		}
	}
	docxWritePPrBody(b, p, true, numID, ilvl)
	if p.MarkRun != nil {
		docxWriteMarkRPr(b, *p.MarkRun, s)
	}
	if sectPrXML != "" {
		b.WriteString(sectPrXML)
	}
	if p.Revision != nil && strings.EqualFold(p.Revision.Type, "pPrChange") {
		docxWriteRevChangeTag(b, "pPrChange", "pPr", p.Revision)
	}
	if len(p.rawExtLstXML) > 0 {
		b.Write(p.rawExtLstXML)
	}
	if b.Len() == pprBodyStart {
		b.Truncate(pprMark)
	} else {
		b.WriteString(`</w:pPr>`)
	}
	canonP := p
	if s.paraAlias != nil {
		if orig := s.paraAlias[p]; orig != nil {
			canonP = orig
		}
	}
	var extraBMs []string
	if s.tocExtraBMs != nil {
		extraBMs = s.tocExtraBMs[canonP]
	}
	hasParaMeta := len(p.Bookmarks) > 0 || len(p.CommentIDs) > 0 || len(extraBMs) > 0
	if !hasParaMeta {
		for ri := range p.Runs {
			r := &p.Runs[ri]
			if len(r.BookmarkNames) > 0 || len(r.CommentIDs) > 0 || r.SDT != nil {
				hasParaMeta = true
				break
			}
		}
	}
	if !hasParaMeta {
		if len(p.EditableRanges) > 0 {
			docxWritePermRanges(b, p.EditableRanges)
		}
		if p.MathPara != nil {
			if raw := docxMarshalWordMath(p.MathPara, true); len(raw) > 0 {
				b.Write(raw)
			}
		}
		for i := 0; i < len(p.Runs); {
			r := p.Runs[i]
			if (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF") {
				span := r.fieldResultLen
				if span <= 0 {
					span = 1
				}
				if i+span > len(p.Runs) {
					span = len(p.Runs) - i
				}
				noop := func(int) {}
				s.writeRichIfFieldRuns(b, part, p.Runs[i:i+span], secAvailW, nil, nil, i, noop, noop)
				i += span
				continue
			}
			if r.LinkURI != "" || r.LinkAnchor != "" {
				startTOC := r.tocFieldRole == "begin" || r.tocFieldRole == "single"
				endTOC := r.tocFieldRole == "end" || r.tocFieldRole == "single"
				j := i + 1
				if !endTOC {
					for j < len(p.Runs) && docxSameHyperlinkRun(r, p.Runs[j]) && p.Runs[j].SDT == nil && len(p.Runs[j].IfTrueRuns) == 0 && len(p.Runs[j].IfFalseRuns) == 0 {
						role := p.Runs[j].tocFieldRole
						if role == "" {
							j++
							continue
						}
						if role == "end" {
							endTOC = true
							j++
						}
						break
					}
				}
				if startTOC && strings.TrimSpace(r.FieldInstr) != "" {
					docxWriteFieldBeginTag(b, r, true)
					s.writeFieldInstrWithNested(b, "w:instrText", strings.TrimSpace(r.FieldInstr), 0)
					b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
				}
				s.writeHyperlinkOpenTag(b, part, r)
				for k := i; k < j; k++ {
					rk := p.Runs[k]
					if rk.tocFieldRole != "" {
						if rk.tocFieldRole == "begin" || rk.tocFieldRole == "single" {
							rk.FieldInstr = ""
						}
						rk.tocFieldRole = ""
					}
					s.writeRunScopedWithBookmarks(b, part, rk, secAvailW, nil, nil)
				}
				b.WriteString(`</w:hyperlink>`)
				if endTOC {
					b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
				}
				i = j
				continue
			}
			s.writeRunScopedWithBookmarks(b, part, r, secAvailW, nil, nil)
			i++
		}
		b.WriteString(`</w:p>`)
		return
	}
	runFirstBM := make(map[string]int)
	runLastBM := make(map[string]int)
	var runBMOrder []string
	runFirstCmt := make(map[int]int)
	runLastCmt := make(map[int]int)
	var runCmtOrder []int
	runCmtCount := make(map[int]int)
	runBMCount := make(map[string]int)
	var collectSDTMeta func(sdt *WordSDT, seenC map[int]bool, cids *[]int, seenB map[string]bool, bms *[]string)
	collectSDTMeta = func(sdt *WordSDT, seenC map[int]bool, cids *[]int, seenB map[string]bool, bms *[]string) {
		if sdt == nil {
			return
		}
		for _, sr := range sdt.Runs {
			for _, cid := range s.expandCommentIDs(sr.CommentIDs) {
				if cid >= 0 && !seenC[cid] {
					seenC[cid] = true
					*cids = append(*cids, cid)
				}
			}
			for _, bm := range sr.BookmarkNames {
				if bm != "" && !seenB[bm] {
					seenB[bm] = true
					*bms = append(*bms, bm)
				}
			}
			if sr.SDT != nil {
				collectSDTMeta(sr.SDT, seenC, cids, seenB, bms)
			}
		}
	}
	runSDTCmts := make([][]int, len(p.Runs))
	runSDTBMs := make([][]string, len(p.Runs))
	for ri, r := range p.Runs {
		if len(r.CommentIDs) == 0 && len(r.BookmarkNames) == 0 && r.SDT == nil {
			continue
		}
		seenR := make(map[int]bool)
		seenB := make(map[string]bool)
		for _, cid := range s.expandCommentIDs(r.CommentIDs) {
			if cid >= 0 && !seenR[cid] {
				seenR[cid] = true
				runCmtCount[cid]++
			}
		}
		for _, bm := range r.BookmarkNames {
			if bm != "" && !seenB[bm] {
				seenB[bm] = true
				runBMCount[bm]++
			}
		}
		if r.SDT != nil {
			var scids []int
			var sbms []string
			collectSDTMeta(r.SDT, seenR, &scids, seenB, &sbms)
			runSDTCmts[ri] = scids
			runSDTBMs[ri] = sbms
			for _, cid := range scids {
				runCmtCount[cid]++
			}
			for _, bm := range sbms {
				runBMCount[bm]++
			}
		}
	}
	expandedCids := s.expandCommentIDs(p.CommentIDs)
	paraCommentSet := make(map[int]bool, len(expandedCids))
	for _, cid := range expandedCids {
		if cid < 0 || paraCommentSet[cid] {
			continue
		}
		isOpenBefore := s.activeComments != nil && s.activeComments[cid]
		continuesAfter := s.commentEndPara != nil && s.commentEndPara[cid] != nil && s.commentEndPara[cid] != canonP
		if !isOpenBefore && !continuesAfter && len(p.Runs) > 0 && runCmtCount[cid] > 0 && runCmtCount[cid] < len(p.Runs) {
			continue
		}
		paraCommentSet[cid] = true
		if s.activeComments == nil {
			s.activeComments = make(map[int]bool)
		}
		if !s.activeComments[cid] {
			s.activeComments[cid] = true
			if s.emittedComments != nil {
				s.emittedComments[cid] = true
			}
			b.WriteString(`<w:commentRangeStart w:id="`)
			docxWriteInt(b, int64(cid))
			b.WriteString(`"/>`)
		}
	}
	paraBookmarkSet := make(map[string]bool, len(p.Bookmarks)+len(extraBMs))
	orderedBMs := make([]string, 0, len(p.Bookmarks)+len(extraBMs))
	addParaBM := func(bm string) {
		if bm == "" || paraBookmarkSet[bm] {
			return
		}
		paraBookmarkSet[bm] = true
		orderedBMs = append(orderedBMs, bm)
		if s.activeBookmarks == nil {
			s.activeBookmarks = make(map[string]int)
		}
		if _, open := s.activeBookmarks[bm]; !open {
			s.nextBookmarkID++
			s.activeBookmarks[bm] = s.nextBookmarkID
			s.writeBookmarkStartTag(b, s.nextBookmarkID, bm)
		}
	}
	for _, bm := range p.Bookmarks {
		addParaBM(bm)
	}
	for _, bm := range extraBMs {
		addParaBM(bm)
	}
	for ri, r := range p.Runs {
		for _, bm := range r.BookmarkNames {
			if bm == "" || paraBookmarkSet[bm] {
				continue
			}
			if _, ok := runFirstBM[bm]; !ok {
				runFirstBM[bm] = ri
				runBMOrder = append(runBMOrder, bm)
			}
			runLastBM[bm] = ri
		}
		for _, bm := range runSDTBMs[ri] {
			if bm == "" || paraBookmarkSet[bm] {
				continue
			}
			isOpenBefore := false
			if s.activeBookmarks != nil {
				_, isOpenBefore = s.activeBookmarks[bm]
			}
			continuesAfter := s.bookmarkEndPara != nil && s.bookmarkEndPara[bm] != nil && s.bookmarkEndPara[bm] != canonP
			if !isOpenBefore && !continuesAfter && runBMCount[bm] <= 1 {
				continue
			}
			if _, ok := runFirstBM[bm]; !ok {
				runFirstBM[bm] = ri
				runBMOrder = append(runBMOrder, bm)
			}
			runLastBM[bm] = ri
		}
		for _, cid := range s.expandCommentIDs(r.CommentIDs) {
			if cid < 0 || paraCommentSet[cid] {
				continue
			}
			if _, ok := runFirstCmt[cid]; !ok {
				runFirstCmt[cid] = ri
				runCmtOrder = append(runCmtOrder, cid)
			}
			runLastCmt[cid] = ri
		}
		for _, cid := range runSDTCmts[ri] {
			if cid < 0 || paraCommentSet[cid] {
				continue
			}
			isOpenBefore := s.activeComments != nil && s.activeComments[cid]
			continuesAfter := s.commentEndPara != nil && s.commentEndPara[cid] != nil && s.commentEndPara[cid] != canonP
			if !isOpenBefore && !continuesAfter && runCmtCount[cid] <= 1 {
				continue
			}
			if _, ok := runFirstCmt[cid]; !ok {
				runFirstCmt[cid] = ri
				runCmtOrder = append(runCmtOrder, cid)
			}
			runLastCmt[cid] = ri
		}
	}
	openRunRanges := func(idx int) {
		for _, cid := range runCmtOrder {
			if runFirstCmt[cid] == idx {
				if s.activeComments == nil {
					s.activeComments = make(map[int]bool)
				}
				if !s.activeComments[cid] {
					s.activeComments[cid] = true
					if s.emittedComments != nil {
						s.emittedComments[cid] = true
					}
					b.WriteString(`<w:commentRangeStart w:id="`)
					docxWriteInt(b, int64(cid))
					b.WriteString(`"/>`)
				}
			}
		}
		for _, bm := range runBMOrder {
			if runFirstBM[bm] == idx {
				if s.activeBookmarks == nil {
					s.activeBookmarks = make(map[string]int)
				}
				if _, ok := s.activeBookmarks[bm]; !ok {
					s.nextBookmarkID++
					s.activeBookmarks[bm] = s.nextBookmarkID
					s.writeBookmarkStartTag(b, s.nextBookmarkID, bm)
				}
			}
		}
	}
	closeRunRanges := func(idx int) {
		for _, bm := range runBMOrder {
			if runLastBM[bm] == idx && (s.bookmarkEndPara == nil || s.bookmarkEndPara[bm] == nil || s.bookmarkEndPara[bm] == canonP) {
				if bid, ok := s.activeBookmarks[bm]; ok {
					b.WriteString(`<w:bookmarkEnd w:id="`)
					docxWriteInt(b, int64(bid))
					b.WriteString(`"/>`)
					delete(s.activeBookmarks, bm)
				}
			}
		}
		for _, cid := range runCmtOrder {
			if runLastCmt[cid] == idx && (s.commentEndPara == nil || s.commentEndPara[cid] == nil || s.commentEndPara[cid] == canonP) {
				if s.activeComments[cid] {
					idStr := strconv.Itoa(cid)
					b.WriteString(`<w:commentRangeEnd w:id="`)
					b.WriteString(idStr)
					b.WriteString(`"/><w:r><w:commentReference w:id="`)
					b.WriteString(idStr)
					b.WriteString(`"/></w:r>`)
					delete(s.activeComments, cid)
				}
			}
		}
	}
	managedRunBMSet := make(map[string]bool, len(paraBookmarkSet)+len(runFirstBM))
	for k := range paraBookmarkSet {
		managedRunBMSet[k] = true
	}
	for k := range runFirstBM {
		managedRunBMSet[k] = true
	}
	managedRunCmtSet := make(map[int]bool, len(paraCommentSet)+len(runFirstCmt))
	for k := range paraCommentSet {
		managedRunCmtSet[k] = true
	}
	for k := range runFirstCmt {
		managedRunCmtSet[k] = true
	}
	if len(p.EditableRanges) > 0 {
		docxWritePermRanges(b, p.EditableRanges)
	}
	if p.MathPara != nil {
		if raw := docxMarshalWordMath(p.MathPara, true); len(raw) > 0 {
			b.Write(raw)
		}
	}
	for i := 0; i < len(p.Runs); {
		r := p.Runs[i]
		if r.pointBookmark && len(r.BookmarkNames) > 0 && r.Text == "" && r.Image == nil && r.Shape == nil && r.Math == nil && r.VML == nil && r.SDT == nil && r.FieldInstr == "" && r.contentPartRelID == "" && len(r.contentPartData) == 0 {
			openRunRanges(i)
			closeRunRanges(i)
			i++
			continue
		}
		if (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF") {
			span := r.fieldResultLen
			if span <= 0 {
				span = 1
			}
			if i+span > len(p.Runs) {
				span = len(p.Runs) - i
			}
			openRunRanges(i)
			s.writeRichIfFieldRuns(b, part, p.Runs[i:i+span], secAvailW, managedRunCmtSet, managedRunBMSet, i, openRunRanges, closeRunRanges)
			closeRunRanges(i)
			i += span
			continue
		}
		if r.SDT != nil {
			openRunRanges(i)
			s.writeInlineSDT(b, part, r.SDT, secAvailW, managedRunCmtSet, managedRunBMSet)
			closeRunRanges(i)
			i++
			continue
		}
		if r.LinkURI != "" || r.LinkAnchor != "" {
			startTOC := r.tocFieldRole == "begin" || r.tocFieldRole == "single"
			endTOC := r.tocFieldRole == "end" || r.tocFieldRole == "single"
			j := i + 1
			if !endTOC {
				for j < len(p.Runs) && docxSameHyperlinkRun(r, p.Runs[j]) && p.Runs[j].SDT == nil && len(p.Runs[j].IfTrueRuns) == 0 && len(p.Runs[j].IfFalseRuns) == 0 {
					role := p.Runs[j].tocFieldRole
					if role == "" {
						j++
						continue
					}
					if role == "end" {
						endTOC = true
						j++
					}
					break
				}
			}
			if startTOC && strings.TrimSpace(r.FieldInstr) != "" {
				docxWriteFieldBeginTag(b, r, true)
				s.writeFieldInstrWithNested(b, "w:instrText", strings.TrimSpace(r.FieldInstr), 0)
				b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
			}
			s.writeHyperlinkOpenTag(b, part, r)
			for k := i; k < j; k++ {
				openRunRanges(k)
				rk := p.Runs[k]
				if rk.tocFieldRole != "" {
					if rk.tocFieldRole == "begin" || rk.tocFieldRole == "single" {
						rk.FieldInstr = ""
					}
					rk.tocFieldRole = ""
				}
				s.writeRunScopedWithBookmarks(b, part, rk, secAvailW, managedRunCmtSet, managedRunBMSet)
				closeRunRanges(k)
			}
			b.WriteString(`</w:hyperlink>`)
			if endTOC {
				b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
			}
			i = j
			continue
		}
		openRunRanges(i)
		s.writeRunScopedWithBookmarks(b, part, r, secAvailW, managedRunCmtSet, managedRunBMSet)
		closeRunRanges(i)
		i++
	}
	for _, bm := range orderedBMs {
		if s.bookmarkEndPara == nil || s.bookmarkEndPara[bm] == nil || s.bookmarkEndPara[bm] == canonP {
			if bid, ok := s.activeBookmarks[bm]; ok {
				b.WriteString(`<w:bookmarkEnd w:id="`)
				docxWriteInt(b, int64(bid))
				b.WriteString(`"/>`)
				delete(s.activeBookmarks, bm)
			}
		}
	}
	emittedCommentEnd := make(map[int]bool, len(expandedCids))
	for _, cid := range expandedCids {
		if cid < 0 || !paraCommentSet[cid] || emittedCommentEnd[cid] {
			continue
		}
		emittedCommentEnd[cid] = true
		if s.commentEndPara == nil || s.commentEndPara[cid] == nil || s.commentEndPara[cid] == canonP {
			if s.activeComments[cid] {
				idStr := strconv.Itoa(cid)
				b.WriteString(`<w:commentRangeEnd w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/><w:r><w:commentReference w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/></w:r>`)
				delete(s.activeComments, cid)
			}
		}
	}
	b.WriteString(`</w:p>`)
}

// expandCommentIDs 将批注锚点ID列表展开为包含全部现代线程子回复ID的有序去重切片
// 入参: ids 原始批注ID切片
// 返回: []int 展开子回复后的有序去重批注ID切片
func (s *docxWriterState) expandCommentIDs(ids []int) []int {
	if len(ids) == 0 {
		return nil
	}
	out := make([]int, 0, len(ids))
	seen := make(map[int]bool, len(ids))
	var visit func(cid int)
	visit = func(cid int) {
		if cid < 0 || seen[cid] {
			return
		}
		seen[cid] = true
		out = append(out, cid)
		for _, rid := range s.commentReplies[cid] {
			visit(rid)
		}
	}
	for _, cid := range ids {
		visit(cid)
	}
	return out
}

// writeRunScopedWithBookmarks 序列化单个WordRun并在存在Run级独立书签、批注或修订痕迹时包裹标准范围标签
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 待写出文本片段, secAvailW 正文可用宽度，单位pt, paraComments 外层段落已覆盖的批注ID集合, paraBookmarks 外层段落已覆盖的书签名集合
func (s *docxWriterState) writeRunScopedWithBookmarks(b *bytes.Buffer, part string, r WordRun, secAvailW float64, paraComments map[int]bool, paraBookmarks map[string]bool) {
	if r.SDT != nil {
		s.writeInlineSDT(b, part, r.SDT, secAvailW, paraComments, paraBookmarks)
		return
	}
	var localCids []int
	for _, cid := range s.expandCommentIDs(r.CommentIDs) {
		if cid >= 0 && !paraComments[cid] {
			localCids = docxAppendUniqueInt(localCids, cid)
		}
	}
	for _, cid := range localCids {
		if s.emittedComments != nil {
			s.emittedComments[cid] = true
		}
		b.WriteString(`<w:commentRangeStart w:id="`)
		docxWriteInt(b, int64(cid))
		b.WriteString(`"/>`)
	}
	var localBmIDs []int
	for _, bm := range r.BookmarkNames {
		if bm == "" || paraBookmarks[bm] {
			continue
		}
		s.nextBookmarkID++
		localBmIDs = append(localBmIDs, s.nextBookmarkID)
		s.writeBookmarkStartTag(b, s.nextBookmarkID, bm)
	}
	if len(r.EditableRanges) > 0 {
		docxWritePermRanges(b, r.EditableRanges)
	}
	writeMoveRangeTag := func(mr WordMoveRange) {
		tag := "moveFromRangeStart"
		if strings.EqualFold(mr.Type, "moveTo") {
			if mr.End {
				tag = "moveToRangeEnd"
			} else {
				tag = "moveToRangeStart"
			}
		} else if mr.End {
			tag = "moveFromRangeEnd"
		}
		b.WriteString(`<w:`)
		b.WriteString(tag)
		b.WriteString(` w:id="`)
		docxWriteInt(b, int64(mr.ID))
		b.WriteByte('"')
		if !mr.End {
			if mr.Name != "" {
				b.WriteString(` w:name="`)
				writeXMLEscaped(b, mr.Name)
				b.WriteByte('"')
			}
			if mr.Author != "" {
				b.WriteString(` w:author="`)
				writeXMLEscaped(b, mr.Author)
				b.WriteByte('"')
			}
			if mr.Date != "" {
				b.WriteString(` w:date="`)
				writeXMLEscaped(b, mr.Date)
				b.WriteByte('"')
			}
		}
		b.WriteString(`/>`)
	}
	if len(r.MoveRanges) > 0 {
		for _, mr := range r.MoveRanges {
			if !mr.End {
				writeMoveRangeTag(mr)
			}
		}
	}
	var revChain []*WordRevision
	for _, rv := range r.outerRevisions {
		if rv != nil {
			revChain = append(revChain, rv)
		}
	}
	if r.Revision != nil {
		revChain = append(revChain, r.Revision)
	}
	var openedTags []string
	inDel := false
	for _, rv := range revChain {
		revTag := ""
		switch strings.ToLower(strings.TrimSpace(rv.Type)) {
		case "ins":
			revTag = "ins"
		case "del":
			revTag = "del"
			inDel = true
		case "movefrom":
			revTag = "moveFrom"
		case "moveto":
			revTag = "moveTo"
		}
		if revTag == "" {
			continue
		}
		revID := rv.ID
		if revID <= 0 {
			s.nextRevID++
			revID = s.nextRevID
		} else if revID > s.nextRevID {
			s.nextRevID = revID
		}
		b.WriteString(`<w:`)
		b.WriteString(revTag)
		b.WriteString(` w:id="`)
		docxWriteInt(b, int64(revID))
		b.WriteByte('"')
		if rv.Author != "" {
			b.WriteString(` w:author="`)
			writeXMLEscaped(b, rv.Author)
			b.WriteString(`"`)
		}
		if rv.Date != "" {
			b.WriteString(` w:date="`)
			writeXMLEscaped(b, rv.Date)
			b.WriteString(`"`)
		}
		b.WriteString(`>`)
		openedTags = append(openedTags, revTag)
	}
	s.writeRunCore(b, part, r, secAvailW, inDel)
	for ti := len(openedTags) - 1; ti >= 0; ti-- {
		b.WriteString(`</w:`)
		b.WriteString(openedTags[ti])
		b.WriteByte('>')
	}
	if len(r.MoveRanges) > 0 {
		for _, mr := range r.MoveRanges {
			if mr.End {
				writeMoveRangeTag(mr)
			}
		}
	}
	for _, bid := range localBmIDs {
		b.WriteString(`<w:bookmarkEnd w:id="`)
		docxWriteInt(b, int64(bid))
		b.WriteString(`"/>`)
	}
	for _, cid := range localCids {
		idStr := strconv.Itoa(cid)
		b.WriteString(`<w:commentRangeEnd w:id="`)
		b.WriteString(idStr)
		b.WriteString(`"/><w:r><w:commentReference w:id="`)
		b.WriteString(idStr)
		b.WriteString(`"/></w:r>`)
	}
}

// writeRun 序列化单个WordRun（支持复杂域、页眉页脚动态域、制表符/ptab、分栏/清除换行、脚注/尾注、拼音、公式、图片、形状、图表、SmartArt与VML）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 待写出文本片段, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeRun(b *bytes.Buffer, part string, r WordRun, secAvailW float64) {
	s.writeRunCore(b, part, r, secAvailW, false)
}

// writeFieldInstrWithNested 序列化复杂域指令并将内部动态令牌或花括号嵌套子域递归还原为标准fldChar嵌套域而非字面文本
// 入参: b 目标字节缓冲区, instrTag 指令标签名（w:instrText或w:delInstrText）, instr 域指令文本, depth 当前嵌套深度
func (s *docxWriterState) writeFieldInstrWithNested(b *bytes.Buffer, instrTag, instr string, depth int) {
	writeLit := func(txt string) {
		if txt == "" {
			return
		}
		b.WriteString(`<w:r><`)
		b.WriteString(instrTag)
		b.WriteString(` xml:space="preserve">`)
		writeXMLEscaped(b, txt)
		b.WriteString(`</`)
		b.WriteString(instrTag)
		b.WriteString(`></w:r>`)
	}
	if !strings.ContainsRune(instr, '{') {
		writeLit(" " + strings.TrimSpace(instr) + " ")
		return
	}
	raw := " " + strings.TrimSpace(instr) + " "
	pos := 0
	litStart := 0
	for pos < len(raw) {
		rel := strings.IndexByte(raw[pos:], '{')
		if rel < 0 {
			break
		}
		idx := pos + rel
		end := docxFindMatchingBrace(raw, idx)
		if end <= idx {
			pos = idx + 1
			continue
		}
		tok := raw[idx : end+1]
		subInstr := ""
		matched := false
		switch tok {
		case docxFieldPageToken:
			subInstr, matched = "PAGE", true
		case docxFieldNumPagesToken:
			subInstr, matched = "NUMPAGES", true
		case docxFieldSectionPagesToken:
			subInstr, matched = "SECTIONPAGES", true
		case docxFieldSectionToken:
			subInstr, matched = "SECTION", true
		case docxFieldNumWordsToken:
			subInstr, matched = "NUMWORDS", true
		case docxFieldNumCharsToken:
			subInstr, matched = "NUMCHARS", true
		default:
			if strings.HasPrefix(tok, docxFieldPageRefPrefix) {
				subInstr, matched = "PAGEREF "+strings.TrimSpace(tok[len(docxFieldPageRefPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldRefPrefix) {
				subInstr, matched = "REF "+strings.TrimSpace(tok[len(docxFieldRefPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldStyleRefPrefix) {
				subInstr, matched = "STYLEREF "+strings.TrimSpace(tok[len(docxFieldStyleRefPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldNoteRefPrefix) {
				subInstr, matched = "NOTEREF "+strings.TrimSpace(tok[len(docxFieldNoteRefPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldDocVarPrefix) {
				subInstr, matched = "DOCVARIABLE "+strings.TrimSpace(tok[len(docxFieldDocVarPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldDocPropPrefix) {
				subInstr, matched = "DOCPROPERTY "+strings.TrimSpace(tok[len(docxFieldDocPropPrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldIfPagePrefix) {
				subInstr, matched = strings.TrimSpace(tok[len(docxFieldIfPagePrefix):len(tok)-1]), true
			} else if strings.HasPrefix(tok, docxFieldComparePrefix) {
				body := strings.TrimSpace(tok[len(docxFieldComparePrefix) : len(tok)-1])
				if !strings.HasPrefix(strings.ToUpper(body), "COMPARE") {
					body = "COMPARE " + body
				}
				subInstr, matched = body, true
			} else if strings.HasPrefix(tok, docxFieldAutoTextPrefix) {
				subInstr, matched = "AUTOTEXT "+strings.TrimSpace(tok[len(docxFieldAutoTextPrefix):len(tok)-1]), true
			} else {
				inner := strings.TrimSpace(raw[idx+1 : end])
				if docxIsKnownNestedFieldInstr(inner) {
					subInstr, matched = inner, true
				}
			}
		}
		if !matched {
			pos = idx + 1
			continue
		}
		if idx > litStart {
			writeLit(raw[litStart:idx])
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>`)
		s.writeFieldInstrWithNested(b, instrTag, subInstr, depth+1)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
		pos = end + 1
		litStart = pos
	}
	if litStart < len(raw) {
		writeLit(raw[litStart:])
	}
}

// writeRunCore 序列化单个WordRun并在inDel为真时按删除修订规则输出delText/delInstrText同时完整保留非文本子节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 待写出文本片段, secAvailW 正文可用宽度，单位pt, inDel 是否处于<w:del>上下文内
func (s *docxWriterState) writeRunCore(b *bytes.Buffer, part string, r WordRun, secAvailW float64, inDel bool) {
	textTag := "w:t"
	instrTag := "w:instrText"
	if inDel {
		textTag = "w:delText"
		instrTag = "w:delInstrText"
	} else if r.DeletedFieldInstr {
		instrTag = "w:delInstrText"
	}
	writeRunOpen := func() {
		b.WriteString(`<w:r`)
		if r.rsidR != "" {
			b.WriteString(` w:rsidR="`)
			writeXMLEscaped(b, r.rsidR)
			b.WriteByte('"')
		}
		if r.rsidRPr != "" {
			b.WriteString(` w:rsidRPr="`)
			writeXMLEscaped(b, r.rsidRPr)
			b.WriteByte('"')
		}
		if r.rsidDel != "" {
			b.WriteString(` w:rsidDel="`)
			writeXMLEscaped(b, r.rsidDel)
			b.WriteByte('"')
		}
		b.WriteByte('>')
	}
	hasVisualObj := (r.Image != nil && (len(r.Image.Data) > 0 || len(r.Image.SVGData) > 0)) ||
		(r.Shape != nil && (r.Shape.Width > 0 && r.Shape.Height > 0 || r.Shape.IsGroup || len(r.Shape.Children) > 0 || len(r.Shape.ChildImages) > 0 || len(r.Shape.ChildCharts) > 0 || len(r.Shape.ChildSmartArts) > 0)) ||
		r.VML != nil
	wrapVisualField := r.FormField == nil && r.tocFieldRole == "" && strings.TrimSpace(r.FieldInstr) != "" && !r.DeletedFieldInstr && r.Text == "" && hasVisualObj
	writeNoteRefRun := func(refTag string, id int) {
		b.WriteString(`<w:r>`)
		mark := b.Len()
		docxWriteRPr(b, r)
		if b.Len() == mark {
			b.WriteString(`<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>`)
		}
		b.WriteString(`<w:`)
		b.WriteString(refTag)
		b.WriteString(` w:id="`)
		docxWriteInt(b, int64(id))
		b.WriteByte('"')
		if r.NoteCustomMarkFollows || r.NoteCustomMark != "" {
			b.WriteString(` w:customMarkFollows="1"`)
		}
		b.WriteString(`/>`)
		if r.NoteCustomMark != "" {
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, r.NoteCustomMark)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteByte('>')
		}
		b.WriteString(`</w:r>`)
	}
	if r.Tab {
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:tab/></w:r>`)
	}
	if r.PosTab != nil {
		al := r.PosTab.Align
		if al == "" {
			al = "right"
		}
		relTo := r.PosTab.RelativeTo
		if relTo == "" {
			relTo = "margin"
		}
		ldr := r.PosTab.Leader
		if ldr == "" {
			ldr = "none"
		}
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:ptab w:relativeTo="`)
		writeXMLEscaped(b, relTo)
		b.WriteString(`" w:alignment="`)
		writeXMLEscaped(b, al)
		b.WriteString(`" w:leader="`)
		writeXMLEscaped(b, ldr)
		b.WriteString(`"/></w:r>`)
	}
	if r.FootnoteID > 0 {
		writeNoteRefRun("footnoteReference", r.FootnoteID)
	}
	if r.EndnoteID > 0 {
		writeNoteRefRun("endnoteReference", r.EndnoteID)
	}
	if r.IsFootnoteRef {
		b.WriteString(`<w:r>`)
		mark := b.Len()
		docxWriteRPr(b, r)
		if b.Len() == mark {
			b.WriteString(`<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>`)
		}
		b.WriteString(`<w:footnoteRef/></w:r>`)
	}
	if r.IsEndnoteRef {
		b.WriteString(`<w:r>`)
		mark := b.Len()
		docxWriteRPr(b, r)
		if b.Len() == mark {
			b.WriteString(`<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>`)
		}
		b.WriteString(`<w:endnoteRef/></w:r>`)
	}
	if r.Ruby != nil {
		s.writeRubyRun(b, part, r.Ruby, secAvailW)
	}
	if r.Math != nil {
		disp := r.Math.Display && !inDel && r.Revision == nil && len(r.outerRevisions) == 0 && r.LinkURI == "" && r.LinkAnchor == ""
		if raw := docxMarshalWordMath(r.Math, disp); len(raw) > 0 {
			b.Write(raw)
		}
	}
	if r.FormField != nil {
		ff := r.FormField
		ffType := strings.ToUpper(strings.TrimSpace(ff.Type))
		switch ffType {
		case "CHECKBOX", "FORMCHECKBOX":
			ffType = "FORMCHECKBOX"
		case "DROPDOWN", "FORMDROPDOWN":
			ffType = "FORMDROPDOWN"
		default:
			ffType = "FORMTEXT"
		}
		docxWriteFieldBeginTag(b, r, false)
		b.WriteString(`<w:ffData>`)
		if ff.Name != "" {
			b.WriteString(`<w:name w:val="`)
			writeXMLEscaped(b, ff.Name)
			b.WriteString(`"/>`)
		}
		if ff.Enabled != nil && !*ff.Enabled {
			b.WriteString(`<w:enabled w:val="0"/>`)
		} else {
			b.WriteString(`<w:enabled/>`)
		}
		if ff.CalcOnExit {
			b.WriteString(`<w:calcOnExit w:val="1"/>`)
		}
		if ff.HelpText != "" {
			b.WriteString(`<w:helpText w:type="text" w:val="`)
			writeXMLEscaped(b, ff.HelpText)
			b.WriteString(`"/>`)
		}
		if ff.StatusText != "" {
			b.WriteString(`<w:statusText w:type="text" w:val="`)
			writeXMLEscaped(b, ff.StatusText)
			b.WriteString(`"/>`)
		}
		switch ffType {
		case "FORMCHECKBOX":
			b.WriteString(`<w:checkBox><w:sizeAuto/>`)
			if ff.DefaultChecked {
				b.WriteString(`<w:default w:val="1"/>`)
			} else {
				b.WriteString(`<w:default w:val="0"/>`)
			}
			if ff.Checked {
				b.WriteString(`<w:checked w:val="1"/>`)
			} else {
				b.WriteString(`<w:checked w:val="0"/>`)
			}
			b.WriteString(`</w:checkBox>`)
		case "FORMDROPDOWN":
			b.WriteString(`<w:ddList>`)
			if ff.SelectedIndex >= 0 {
				b.WriteString(`<w:result w:val="`)
				docxWriteInt(b, int64(ff.SelectedIndex))
				b.WriteString(`"/>`)
			}
			for _, ent := range ff.ListEntries {
				b.WriteString(`<w:listEntry w:val="`)
				writeXMLEscaped(b, ent)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:ddList>`)
		default:
			b.WriteString(`<w:textInput>`)
			if ff.DefaultText != "" {
				b.WriteString(`<w:default w:val="`)
				writeXMLEscaped(b, ff.DefaultText)
				b.WriteString(`"/>`)
			}
			if ff.MaxLength > 0 {
				b.WriteString(`<w:maxLength w:val="`)
				docxWriteInt(b, int64(ff.MaxLength))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:textInput>`)
		}
		b.WriteString(`</w:ffData></w:fldChar></w:r>`)
		b.WriteString(`<w:r><`)
		b.WriteString(instrTag)
		b.WriteString(` xml:space="preserve"> `)
		b.WriteString(ffType)
		b.WriteString(` </`)
		b.WriteString(instrTag)
		b.WriteString(`></w:r>`)
		if ffType != "FORMCHECKBOX" {
			disp := ff.TextValue
			if ffType == "FORMDROPDOWN" {
				if ff.SelectedIndex >= 0 && ff.SelectedIndex < len(ff.ListEntries) {
					disp = ff.ListEntries[ff.SelectedIndex]
				}
			} else if disp == "" {
				disp = ff.DefaultText
			}
			if disp == "" {
				disp = r.Text
			}
			b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, disp)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	} else if r.tocFieldRole == "begin" && strings.TrimSpace(r.FieldInstr) != "" {
		instr := strings.TrimSpace(r.FieldInstr)
		if fmtSw := strings.TrimSpace(r.FieldFormat); fmtSw != "" && !strings.Contains(instr, `\*`) && !strings.Contains(instr, `\#`) && !strings.Contains(instr, `\@`) {
			instr += ` \* ` + fmtSw
		}
		docxWriteFieldBeginTag(b, r, true)
		s.writeFieldInstrWithNested(b, instrTag, instr, 0)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
		if r.Text != "" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
		}
	} else if r.tocFieldRole == "end" {
		if strings.TrimSpace(r.FieldInstr) != "" {
			instr := strings.TrimSpace(r.FieldInstr)
			if fmtSw := strings.TrimSpace(r.FieldFormat); fmtSw != "" && !strings.Contains(instr, `\*`) && !strings.Contains(instr, `\#`) && !strings.Contains(instr, `\@`) {
				instr += ` \* ` + fmtSw
			}
			disp := r.Text
			if docxIsDynamicFieldToken(disp) {
				disp = ""
			}
			docxWriteFieldBeginTag(b, r, true)
			s.writeFieldInstrWithNested(b, instrTag, instr, 0)
			b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, disp)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
			b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
		} else if r.Text != "" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
		}
		if !hasVisualObj {
			b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
		}
	} else if strings.TrimSpace(r.FieldInstr) != "" && !wrapVisualField {
		instr := strings.TrimSpace(r.FieldInstr)
		if fmtSw := strings.TrimSpace(r.FieldFormat); fmtSw != "" && !strings.Contains(instr, `\*`) && !strings.Contains(instr, `\#`) && !strings.Contains(instr, `\@`) {
			instr += ` \* ` + fmtSw
		}
		if r.DeletedFieldInstr && r.Text == "" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:delInstrText xml:space="preserve">`)
			writeXMLEscaped(b, instr)
			b.WriteString(`</w:delInstrText></w:r>`)
		} else {
			disp := r.Text
			if docxIsDynamicFieldToken(disp) {
				disp = ""
			}
			docxWriteFieldBeginTag(b, r, true)
			s.writeFieldInstrWithNested(b, instrTag, instr, 0)
			b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, disp)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
			b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
		}
	} else if r.Text != "" {
		if !inDel && docxIsHeaderFooterPart(part) {
			for _, fp := range docxSplitFieldParts(r.Text) {
				if fp.instr != "" {
					b.WriteString(`<w:fldSimple w:instr="`)
					writeXMLEscaped(b, fp.instr)
					b.WriteString(`"><w:r>`)
					docxWriteRPr(b, r)
					b.WriteString(`<w:t>1</w:t></w:r></w:fldSimple>`)
				} else if fp.text != "" {
					b.WriteString(`<w:r>`)
					docxWriteRPr(b, r)
					b.WriteString(`<w:t xml:space="preserve">`)
					writeXMLEscaped(b, fp.text)
					b.WriteString(`</w:t></w:r>`)
				}
			}
		} else {
			writeRunOpen()
			docxWriteRPr(b, r)
			b.WriteString(`<`)
			b.WriteString(textTag)
			b.WriteString(` xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</`)
			b.WriteString(textTag)
			b.WriteString(`></w:r>`)
		}
	}
	if wrapVisualField {
		instr := strings.TrimSpace(r.FieldInstr)
		if fmtSw := strings.TrimSpace(r.FieldFormat); fmtSw != "" && !strings.Contains(instr, `\*`) && !strings.Contains(instr, `\#`) && !strings.Contains(instr, `\@`) {
			instr += ` \* ` + fmtSw
		}
		docxWriteFieldBeginTag(b, r, true)
		s.writeFieldInstrWithNested(b, instrTag, instr, 0)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
	}
	if r.Image != nil && (len(r.Image.Data) > 0 || len(r.Image.SVGData) > 0) {
		writeRunOpen()
		s.writeDrawingImage(b, part, r.Image)
		b.WriteString(`</w:r>`)
	}
	if r.Shape != nil && (r.Shape.Width > 0 && r.Shape.Height > 0 || r.Shape.IsGroup || len(r.Shape.Children) > 0 || len(r.Shape.ChildImages) > 0 || len(r.Shape.ChildCharts) > 0 || len(r.Shape.ChildSmartArts) > 0) {
		writeRunOpen()
		s.writeDrawingShape(b, part, r.Shape, secAvailW)
		b.WriteString(`</w:r>`)
	}
	if r.Chart != nil && (r.Chart.Chart != nil || (r.Chart.pkg != nil && r.Chart.PartPath != "")) {
		writeRunOpen()
		s.writeDrawingChart(b, part, r.Chart)
		b.WriteString(`</w:r>`)
	}
	if r.SmartArt != nil {
		writeRunOpen()
		s.writeDrawingSmartArt(b, part, r.SmartArt)
		b.WriteString(`</w:r>`)
	}
	if r.VML != nil {
		s.writeVMLRun(b, part, r.VML)
	}
	if wrapVisualField || (r.tocFieldRole == "end" && hasVisualObj) {
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	}
	if r.contentPartRelID != "" || len(r.contentPartData) > 0 {
		relType := r.contentPartRelType
		if relType == "" {
			relType = docxRelTypeContentPart
		}
		targetPath := cleanOPCPartPath(r.contentPartPath)
		if targetPath == "" && len(r.contentPartData) > 0 {
			s.nextContentPartID++
			targetPath = "word/ink/ink" + strconv.Itoa(s.nextContentPartID) + ".xml"
			for s.ow.hasPart(targetPath) {
				s.nextContentPartID++
				targetPath = "word/ink/ink" + strconv.Itoa(s.nextContentPartID) + ".xml"
			}
		}
		if len(r.contentPartData) > 0 && targetPath != "" {
			ct := r.contentPartCT
			if ct == "" {
				ct = "application/inkml+xml"
			}
			if !s.ow.hasPart(targetPath) {
				s.ow.addPart(targetPath, ct, r.contentPartData)
			}
		}
		rid := r.contentPartRelID
		if targetPath != "" {
			rid = s.addInternalRel(part, relType, docxRelTargetPath(part, targetPath))
		}
		if rid != "" {
			b.WriteString(`<w:contentPart r:id="`)
			writeXMLEscaped(b, rid)
			b.WriteString(`"/>`)
		}
	}
	if r.Control != nil {
		s.writeControlRun(b, part, r.Control)
	}
	if r.SignatureLine != nil {
		docxWriteSignatureLineRun(b, r.SignatureLine)
	}
	if r.Break {
		if r.BreakClear != "" {
			b.WriteString(`<w:r><w:br w:clear="`)
			writeXMLEscaped(b, r.BreakClear)
			b.WriteString(`"/></w:r>`)
		} else {
			b.WriteString(`<w:r><w:br/></w:r>`)
		}
	}
	if r.ColumnBreak {
		b.WriteString(`<w:r><w:br w:type="column"/></w:r>`)
	}
	if r.PageBreak {
		b.WriteString(`<w:r><w:br w:type="page"/></w:r>`)
	}
}

// writeAltChunkBlock 将WordAltChunk外部嵌入部件无损写出至OPC包并输出<w:altChunk r:id="..."/>
// 入参: b 目标缓冲区, part 所属文档部件路径, ac altChunk指针
func (s *docxWriterState) writeAltChunkBlock(b *bytes.Buffer, part string, ac *WordAltChunk) {
	if ac == nil {
		return
	}
	targetPath := cleanOPCPartPath(ac.PartPath)
	ct := ac.ContentType
	if targetPath == "" {
		s.nextAltChunkID++
		ext := ".html"
		if strings.Contains(strings.ToLower(ct), "wordprocessingml") || (len(ac.Data) >= 4 && ac.Data[0] == 'P' && ac.Data[1] == 'K' && ac.Data[2] == 0x03 && ac.Data[3] == 0x04) {
			ext = ".docx"
			if ct == "" {
				ct = ctWordMain
			}
		} else if strings.Contains(strings.ToLower(ct), "text/plain") {
			ext = ".txt"
		} else if ct == "" {
			ct = "text/html"
		}
		targetPath = "word/afchunk" + strconv.Itoa(s.nextAltChunkID) + ext
	}
	if ct == "" {
		switch strings.ToLower(path.Ext(targetPath)) {
		case ".docx":
			ct = ctWordMain
		case ".txt":
			ct = "text/plain"
		default:
			ct = "text/html"
		}
	}
	if len(ac.Data) > 0 && !s.ow.hasPart(targetPath) {
		s.ow.addPart(targetPath, ct, ac.Data)
	}
	rid := s.addInternalRel(part, docxRelTypeAltChunk, docxRelTargetPath(part, targetPath))
	b.WriteString(`<w:altChunk r:id="`)
	writeXMLEscaped(b, rid)
	b.WriteString(`"/>`)
}

// writeControlRun 将WordControl ActiveX控件节点及其关联部件与关系无损写出至当前正文Run与OPC容器
// 入参: b 目标字节缓冲区, part 所属文档部件路径, ctrl ActiveX控件指针
func (s *docxWriterState) writeControlRun(b *bytes.Buffer, part string, ctrl *WordControl) {
	if ctrl == nil {
		return
	}
	relType := ctrl.RelType
	if relType == "" {
		relType = docxRelTypeControl
	}
	rid := ""
	targetPath := cleanOPCPartPath(ctrl.PartPath)
	if len(ctrl.Data) > 0 {
		if targetPath == "" {
			s.nextControlID++
			targetPath = "word/activeX/activeX" + strconv.Itoa(s.nextControlID) + ".xml"
		}
		ct := ctrl.ContentType
		if ct == "" {
			ct = docxCTActiveX
		}
		addedPart := !s.ow.hasPart(targetPath)
		if addedPart {
			s.ow.addPart(targetPath, ct, ctrl.Data)
		}
		for _, ep := range ctrl.ExtraParts {
			epPath := cleanOPCPartPath(ep.Path)
			if epPath == "" || len(ep.Data) == 0 {
				continue
			}
			epCT := ep.ContentType
			if epCT == "" && strings.HasSuffix(strings.ToLower(epPath), ".bin") {
				epCT = docxCTActiveXBin
			}
			if !s.ow.hasPart(epPath) {
				s.ow.addPart(epPath, epCT, ep.Data)
			}
		}
		if ctrl.BinPath != "" && len(ctrl.BinData) > 0 {
			bp := cleanOPCPartPath(ctrl.BinPath)
			if bp != "" && !s.ow.hasPart(bp) {
				s.ow.addPart(bp, docxCTActiveXBin, ctrl.BinData)
			}
		}
		if addedPart {
			for _, rel := range ctrl.Rels {
				if strings.EqualFold(rel.TargetMode, "External") {
					s.ow.addPartRelWithMode(targetPath, rel.ID, rel.Type, rel.Target, "External")
				} else {
					s.ow.addPartRel(targetPath, rel.ID, rel.Type, rel.Target)
				}
			}
		}
		relTarget := docxRelTargetPath(part, targetPath)
		rid = s.addInternalRel(part, relType, relTarget)
	} else if targetPath != "" && s.srcPkg != nil {
		if dst, ok := s.copySourcePartTree(s.srcPkg, targetPath); ok {
			rid = s.addInternalRel(part, relType, docxRelTargetPath(part, dst))
		}
	}
	b.WriteString(`<w:r><w:control`)
	if ctrl.Name != "" {
		b.WriteString(` w:name="`)
		writeXMLEscaped(b, ctrl.Name)
		b.WriteByte('"')
	}
	if ctrl.ShapeID != "" {
		b.WriteString(` w:shapeid="`)
		writeXMLEscaped(b, ctrl.ShapeID)
		b.WriteByte('"')
	}
	if rid != "" {
		b.WriteString(` r:id="`)
		writeXMLEscaped(b, rid)
		b.WriteByte('"')
	} else if ctrl.RelID != "" {
		b.WriteString(` r:id="`)
		writeXMLEscaped(b, ctrl.RelID)
		b.WriteByte('"')
	}
	b.WriteString(`/></w:r>`)
}

// copySourcePartTree 将源OPC部件及其所有下级相对关系依赖无损复制到当前opcWriter并返回目标部件路径
// 入参: srcPkg 源OPC容器包, srcPart 源部件路径
// 返回: string 目标部件路径, bool 是否复制成功
func (s *docxWriterState) copySourcePartTree(srcPkg *opcPackage, srcPart string) (string, bool) {
	if srcPkg == nil || srcPart == "" {
		return "", false
	}
	cleaned := cleanOPCPartPath(srcPart)
	if dst, ok := s.copiedSrcParts[cleaned]; ok {
		return dst, true
	}
	data, err := srcPkg.readPart(cleaned)
	if err != nil {
		return "", false
	}
	ct := srcPkg.partOverrideContentType(cleaned)
	if ct == "" {
		ext := strings.TrimPrefix(path.Ext(cleaned), ".")
		if ext != "" {
			if m := srcPkg.contentType(cleaned); m != "" {
				s.ow.setDefaultContentType(ext, m)
			}
		}
	}
	if !s.ow.hasPart(cleaned) {
		s.ow.addPart(cleaned, ct, data)
	}
	s.copiedSrcParts[cleaned] = cleaned
	if rels, rerr := srcPkg.partRelsList(cleaned); rerr == nil && len(rels) > 0 {
		for _, rel := range rels {
			if isOPCSignatureRel(srcPkg, cleaned, rel) {
				continue
			}
			if strings.EqualFold(rel.TargetMode, "External") {
				s.ow.partRels[cleaned] = upsertOPCRel(s.ow.partRels[cleaned], rel)
				continue
			}
			if subTarget := srcPkg.resolveTarget(cleaned, rel.Target); subTarget != "" {
				_, _ = s.copySourcePartTree(srcPkg, subTarget)
			}
			s.ow.partRels[cleaned] = upsertOPCRel(s.ow.partRels[cleaned], rel)
		}
	}
	return cleaned, true
}

// emitSmartArtRels 优先使用自包含SmartArtParts或源包部件树写出SmartArt全部子部件并返回四类关系ID，同时同步更新dataModelExt/@relId
// 入参: part 宿主部件路径, sa SmartArt图示对象指针
// 返回: string data关系ID, string layout关系ID, string quickStyle关系ID, string color关系ID
func (s *docxWriterState) emitSmartArtRels(part string, sa *WordSmartArt) (dmRID, loRID, qsRID, csRID string) {
	if sa == nil {
		return "", "", "", ""
	}
	if sa.Parts != nil && (len(sa.Parts.DataXML) > 0 || len(sa.Parts.LayoutXML) > 0 || len(sa.Parts.DrawingXML) > 0) {
		idx := s.nextSmartArtID + 1
		for {
			numStr := strconv.Itoa(idx)
			if !s.ow.hasPart("word/diagrams/data"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/layout"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/quickStyle"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/colors"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/drawing"+numStr+".xml") {
				break
			}
			idx++
		}
		s.nextSmartArtID = idx
		partsCopy := *sa.Parts
		drRID := ""
		if len(partsCopy.DrawingXML) > 0 {
			drPath := "word/diagrams/drawing" + strconv.Itoa(idx) + ".xml"
			drRID = s.addInternalRel(part, relTypeDiagramDrawing, opcRelRelativePath(part, drPath))
			if len(partsCopy.DataXML) > 0 {
				partsCopy.DataXML = pptxRewriteDataModelDrawingRelID(partsCopy.DataXML, drRID)
			}
		}
		dTarget, lTarget, sTarget, cTarget, _ := writeSmartArtParts(s.ow, "word", idx, &partsCopy)
		if dTarget != "" {
			dmRID = s.addInternalRel(part, relTypeDiagramData, opcRelRelativePath(part, dTarget))
		}
		if lTarget != "" {
			loRID = s.addInternalRel(part, relTypeDiagramLayout, opcRelRelativePath(part, lTarget))
		}
		if sTarget != "" {
			qsRID = s.addInternalRel(part, relTypeDiagramQuickStyle, opcRelRelativePath(part, sTarget))
		}
		if cTarget != "" {
			csRID = s.addInternalRel(part, relTypeDiagramColors, opcRelRelativePath(part, cTarget))
		}
		return dmRID, loRID, qsRID, csRID
	}
	srcPkg := sa.pkg
	if srcPkg == nil {
		srcPkg = s.srcPkg
	}
	srcPart := sa.sourcePart
	if srcPart == "" {
		srcPart = part
	}
	var dataDstPath string
	copyRel := func(origRID, relType string) (string, string) {
		if srcPkg == nil || origRID == "" {
			return "", ""
		}
		target, ok := srcPkg.resolveRel(srcPart, origRID)
		if !ok || target == "" {
			return "", ""
		}
		dst, okCopy := s.copySourcePartTree(srcPkg, target)
		if !okCopy {
			return "", ""
		}
		return s.addInternalRel(part, relType, opcRelRelativePath(part, dst)), dst
	}
	dmRID, dataDstPath = copyRel(sa.dataRID, relTypeDiagramData)
	loRID, _ = copyRel(sa.layoutRID, relTypeDiagramLayout)
	qsRID, _ = copyRel(sa.quickStyleRID, relTypeDiagramQuickStyle)
	csRID, _ = copyRel(sa.colorRID, relTypeDiagramColors)
	if sa.drawingRID != "" {
		if newDrRID, _ := copyRel(sa.drawingRID, relTypeDiagramDrawing); newDrRID != "" && dataDstPath != "" {
			if pi, ok := s.ow.partIndex[strings.ToLower(cleanOPCPartPath(dataDstPath))]; ok && pi >= 0 && pi < len(s.ow.parts) {
				s.ow.parts[pi].data = pptxRewriteDataModelDrawingRelID(s.ow.parts[pi].data, newDrRID)
			}
		}
	}
	return dmRID, loRID, qsRID, csRID
}

// writeDrawingSmartArt 写出SmartArt图示（优先写出自包含SmartArtParts或原包部件树，完全缺失时回退矢量形状）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sa SmartArt图示对象指针
func (s *docxWriterState) writeDrawingSmartArt(b *bytes.Buffer, part string, sa *WordSmartArt) {
	if sa == nil {
		return
	}
	w, h := sa.Width, sa.Height
	if w <= 0 {
		w = 240.0
	}
	if h <= 0 {
		h = 120.0
	}
	dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
	if dmRID == "" && loRID == "" {
		alt := sa.Alt
		if alt == "" {
			alt = "SmartArt"
		}
		fallbackFill := SolidScenePaint(rgb8Color(0xE8, 0xF0, 0xFE))
		fallback := &WordShape{
			PresetGeometry: "roundRect",
			Width:          w,
			Height:         h,
			Inline:         sa.Inline,
			X:              sa.X,
			Y:              sa.Y,
			BehindDoc:      sa.BehindDoc,
			Wrap:           sa.Wrap,
			Anchor:         sa.Anchor,
			Fill:           &fallbackFill,
			Stroke:         &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x44, 0x72, 0xC4)), Width: 1.0},
			Blocks:         []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{Align: "center", Runs: []WordRun{{Text: alt, FontSize: 10.5, Color: gfxgo.Black}}}}},
		}
		s.writeDrawingShape(b, part, fallback, w)
		return
	}
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Diagram " + docPrID
	descr := sa.Alt
	if descr == "" {
		descr = name
	}
	isInline := sa.Inline || (sa.Anchor == nil && sa.Wrap == "" && sa.X == 0 && sa.Y == 0 && !sa.BehindDoc)
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		s.writeDocPr(b, part, docPrID, name, descr, sa.Anchor)
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	} else {
		s.writeAnchorPrefix(b, part, cx, cy, docPrID, name, descr, sa.X, sa.Y, sa.Wrap, sa.BehindDoc, sa.Anchor, false)
	}
	b.WriteString(`<a:graphic><a:graphicData uri="`)
	b.WriteString(docxNSDiagram)
	b.WriteString(`"><dgm:relIds xmlns:dgm="`)
	b.WriteString(docxNSDiagram)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteByte('"')
	if dmRID != "" {
		b.WriteString(` r:dm="`)
		b.WriteString(dmRID)
		b.WriteByte('"')
	}
	if loRID != "" {
		b.WriteString(` r:lo="`)
		b.WriteString(loRID)
		b.WriteByte('"')
	}
	if qsRID != "" {
		b.WriteString(` r:qs="`)
		b.WriteString(qsRID)
		b.WriteByte('"')
	}
	if csRID != "" {
		b.WriteString(` r:cs="`)
		b.WriteString(csRID)
		b.WriteByte('"')
	}
	b.WriteString(`/></a:graphicData></a:graphic>`)
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		s.writeAnchorSuffix(b, sa.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeVMLRun 写出<w:pict>或<w:object>原始VML，自动回写已编辑的文本框内容并单遍无碰撞重映射关系ID
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, v VML或OLE对象指针
func (s *docxWriterState) writeVMLRun(b *bytes.Buffer, part string, v *WordVML) {
	if v == nil {
		return
	}
	if len(v.RawXML) == 0 && v.IsOLE && len(v.OLEData) > 0 {
		s.writeSyntheticOLEObjectRun(b, part, v)
		return
	}
	if len(v.RawXML) == 0 {
		return
	}
	rawBytes := v.RawXML
	if len(v.textBoxOrder) > 0 && len(v.textBoxes) > 0 {
		dirty := false
		newTexts := make([]string, len(v.textBoxOrder))
		for i, key := range v.textBoxOrder {
			cur := docxBlocksPlainText(v.textBoxes[key])
			newTexts[i] = cur
			if orig, ok := v.textBoxOrig[key]; ok && cur != orig {
				dirty = true
			}
		}
		if dirty {
			rawBytes = patchVMLTextBoxes(rawBytes, newTexts)
		}
	}
	srcPkg := v.pkg
	if srcPkg == nil {
		srcPkg = s.srcPkg
	}
	srcPart := v.PartPath
	if srcPart == "" {
		srcPart = part
	}
	if srcPkg != nil {
		if rels, err := srcPkg.partRelsList(srcPart); err == nil && len(rels) > 0 {
			idMap := make(map[string]string)
			for _, rel := range rels {
				if rel.ID == "" {
					continue
				}
				needleDQ := []byte(`"` + rel.ID + `"`)
				needleSQ := []byte(`'` + rel.ID + `'`)
				if !bytes.Contains(rawBytes, needleDQ) && !bytes.Contains(rawBytes, needleSQ) {
					continue
				}
				var newRID string
				if strings.EqualFold(rel.TargetMode, "External") {
					newRID = s.addExternalRel(part, rel.Type, rel.Target)
				} else if target := srcPkg.resolveTarget(srcPart, rel.Target); target != "" {
					if dst, ok := s.copySourcePartTree(srcPkg, target); ok {
						newRID = s.addInternalRel(part, rel.Type, opcRelRelativePath(part, dst))
					}
				}
				if newRID != "" && newRID != rel.ID {
					idMap[rel.ID] = newRID
				}
			}
			if len(idMap) > 0 {
				rawBytes = remapVMLRelIDs(rawBytes, idMap)
			}
		}
	}
	b.WriteString(`<w:r>`)
	b.Write(rawBytes)
	b.WriteString(`</w:r>`)
}

// emitChartPart 写出经典或ChartEx图表部件、内嵌Excel工作簿（按需）及样式配色扩展部件并返回宿主关系ID
// 入参: part 宿主部件路径, ch 图表对象指针
// 返回: string 宿主关系ID, bool 是否为ChartEx扩展图表
func (s *docxWriterState) emitChartPart(part string, ch *WordChart) (string, bool) {
	if ch == nil {
		return "", false
	}
	ct, relType, extPrefix, isEx := chartPartMeta(ch.Chart)
	var chartPart string
	if ch.Chart == nil && (ch.pkg == nil || ch.PartPath == "") {
		return "", false
	}
	var rawXML []byte
	var embBytes []byte
	if ch.Chart != nil {
		if chartShouldEmbedWorkbook(ch.Chart) {
			if wb, err := buildChartEmbeddedWorkbook(ch.Chart); err == nil && len(wb) > 0 {
				embBytes = wb
			}
		}
	} else if ch.pkg != nil && ch.PartPath != "" {
		if data, err := ch.pkg.readPart(ch.PartPath); err == nil {
			rawXML = data
			if ch.pkg.contentType(ch.PartPath) == chartExContentType || bytes.Contains(rawXML, []byte("chartex")) {
				ct, relType, extPrefix, isEx = chartExContentType, relTypeChartEx, "chartEx", true
			}
		}
	}
	for {
		s.nextChartID++
		cand := extPrefix + strconv.Itoa(s.nextChartID) + ".xml"
		full := "word/charts/" + cand
		if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
			chartPart = full
			break
		}
	}
	if ch.Chart != nil {
		extRelID := ""
		if len(embBytes) > 0 {
			var embName, embPath string
			for {
				s.nextEmbedID++
				cand := "Microsoft_Excel_Worksheet" + strconv.Itoa(s.nextEmbedID) + ".xlsx"
				full := "word/embeddings/" + cand
				if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
					embName = cand
					embPath = full
					break
				}
			}
			s.ow.setDefaultContentType("xlsx", chartEmbeddedWorkbookCT)
			s.ow.addPart(embPath, chartEmbeddedWorkbookCT, embBytes)
			extRelID = s.addInternalRel(chartPart, chartRelTypePackage, "../embeddings/"+embName)
		}
		rawXML = buildChartSpaceXMLWithExternalRel(ch.Chart, extRelID)
	}
	if len(rawXML) == 0 {
		return "", false
	}
	s.ow.addPart(chartPart, ct, rawXML)
	rid := s.addInternalRel(part, relType, opcRelRelativePath(part, chartPart))
	if stXML, csXML := chartResolveAuxStyleParts(ch.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
		if len(stXML) > 0 {
			stName := "style" + strconv.Itoa(s.nextChartID) + ".xml"
			s.ow.addPart("word/charts/"+stName, docxCTChartStyle, stXML)
			s.addInternalRel(chartPart, docxRelTypeChartStyle, stName)
		}
		if len(csXML) > 0 {
			csName := "colors" + strconv.Itoa(s.nextChartID) + ".xml"
			s.ow.addPart("word/charts/"+csName, docxCTChartColorStyle, csXML)
			s.addInternalRel(chartPart, docxRelTypeChartColorStyle, csName)
		}
	}
	return rid, isEx
}

// writeDrawingChart 写出经典c:chart或ChartEx的cx:chart、内嵌Excel工作簿及样式扩展部件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, ch 图表对象指针
func (s *docxWriterState) writeDrawingChart(b *bytes.Buffer, part string, ch *WordChart) {
	rid, isEx := s.emitChartPart(part, ch)
	if rid == "" {
		return
	}
	w, h := ch.Width, ch.Height
	if w <= 0 {
		w = 360.0
	}
	if h <= 0 {
		h = 220.0
	}
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Chart " + docPrID
	descr := ch.Alt
	if descr == "" && ch.Chart != nil {
		descr = ch.Chart.Title
	}
	if descr == "" {
		descr = name
	}
	isInline := ch.Inline || (ch.Anchor == nil && ch.Wrap == "" && ch.X == 0 && ch.Y == 0 && !ch.BehindDoc)
	if isEx {
		b.WriteString(`<mc:AlternateContent><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">`)
	}
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		s.writeDocPr(b, part, docPrID, name, descr, ch.Anchor)
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	} else {
		s.writeAnchorPrefix(b, part, cx, cy, docPrID, name, descr, ch.X, ch.Y, ch.Wrap, ch.BehindDoc, ch.Anchor, false)
	}
	if isEx {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSCX)
		b.WriteString(`">`)
		b.WriteString(`<cx:chart xmlns:cx="`)
		b.WriteString(docxNSCX)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteString(`" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSChart)
		b.WriteString(`">`)
		b.WriteString(`<c:chart xmlns:c="`)
		b.WriteString(docxNSChart)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteString(`" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
		b.WriteString(`</a:graphicData></a:graphic>`)
	}
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		s.writeAnchorSuffix(b, ch.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
	if isEx {
		b.WriteString(`</mc:Choice><mc:Fallback><w:t>[ChartEx]</w:t></mc:Fallback></mc:AlternateContent>`)
	}
}

// writeRubyRun 序列化<w:ruby>东亚拼音注音节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, rb 拼音注音对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeRubyRun(b *bytes.Buffer, part string, rb *WordRuby, secAvailW float64) {
	al := rb.Align
	if al == "" {
		al = "distributeSpace"
	}
	hps := int64(10)
	if rb.FontSize > 0 {
		hps = docxPtToHalfPt(rb.FontSize)
	}
	baseHps := int64(21)
	if rb.BaseSize > 0 {
		baseHps = docxPtToHalfPt(rb.BaseSize)
	}
	raise := int64(18)
	if rb.Raise > 0 {
		raise = docxPtToHalfPt(rb.Raise)
	}
	b.WriteString(`<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="`)
	writeXMLEscaped(b, al)
	b.WriteString(`"/><w:hps w:val="`)
	docxWriteInt(b, hps)
	b.WriteString(`"/><w:hpsRaise w:val="`)
	docxWriteInt(b, raise)
	b.WriteString(`"/><w:hpsBaseText w:val="`)
	docxWriteInt(b, baseHps)
	b.WriteString(`"/></w:rubyPr><w:rt>`)
	for _, rr := range rb.RubyText {
		s.writeRun(b, part, rr, secAvailW)
	}
	b.WriteString(`</w:rt><w:rubyBase>`)
	for _, br := range rb.Base {
		s.writeRun(b, part, br, secAvailW)
	}
	b.WriteString(`</w:rubyBase></w:ruby></w:r>`)
}

// writeAnchorPrefix 写出<wp:anchor>通用定位、simplePos、百分比位置、参照系、effectExtent、绕排与docPr前导XML片段
// 入参: b 目标字节缓冲区, part 所属文档OPC部件路径, cx 宽度EMU文本, cy 高度EMU文本, docPrID 图形对象唯一ID文本, name 图形对象名称, descr 替代描述文本, x 默认水平偏移，单位pt, y 默认垂直偏移，单位pt, wrap 环绕模式, behindDoc 是否置于文字下方, anc 可选锚点定位配置, lockAspect 是否锁定纵横比
func (s *docxWriterState) writeAnchorPrefix(b *bytes.Buffer, part, cx, cy, docPrID, name, descr string, x, y float64, wrap string, behindDoc bool, anc *WordAnchor, lockAspect bool) {
	behind := "0"
	if behindDoc || (anc != nil && anc.BehindDoc) {
		behind = "1"
	}
	relH := "column"
	relV := "paragraph"
	distT, distB, distL, distR := int64(0), int64(0), int64(114300), int64(114300)
	relHeight := "251658240"
	wrapText := "bothSides"
	alignH, alignV := "", ""
	simplePos := false
	hasPctH, hasPctV := false, false
	pctH, pctV := 0.0, 0.0
	if anc != nil {
		if anc.RelFromH != "" {
			relH = anc.RelFromH
		}
		if anc.RelFromV != "" {
			relV = anc.RelFromV
		}
		distT = ptToEMU(anc.DistTop)
		distB = ptToEMU(anc.DistBottom)
		distL = ptToEMU(anc.DistLeft)
		distR = ptToEMU(anc.DistRight)
		if anc.RelativeHeight != 0 {
			relHeight = strconv.Itoa(anc.RelativeHeight)
		}
		if anc.WrapText != "" {
			wrapText = anc.WrapText
		}
		alignH = anc.HorizontalAlign
		alignV = anc.VerticalAlign
		simplePos = anc.SimplePos
		hasPctH = anc.HasPctPosH
		hasPctV = anc.HasPctPosV
		pctH = anc.PctPosH
		pctV = anc.PctPosV
		if anc.HasPosX {
			x = anc.PosX
		}
		if anc.HasPosY {
			y = anc.PosY
		}
	}
	layoutInCell := "1"
	allowOverlap := "1"
	if anc != nil {
		if !anc.LayoutInCell {
			layoutInCell = "0"
		}
		if !anc.AllowOverlap {
			allowOverlap = "0"
		}
	}
	b.WriteString(`<wp:anchor distT="`)
	docxWriteInt(b, distT)
	b.WriteString(`" distB="`)
	docxWriteInt(b, distB)
	b.WriteString(`" distL="`)
	docxWriteInt(b, distL)
	b.WriteString(`" distR="`)
	docxWriteInt(b, distR)
	if simplePos {
		b.WriteString(`" simplePos="1" relativeHeight="`)
	} else {
		b.WriteString(`" simplePos="0" relativeHeight="`)
	}
	b.WriteString(relHeight)
	b.WriteString(`" behindDoc="`)
	b.WriteString(behind)
	if anc != nil && anc.Locked {
		b.WriteString(`" locked="1" layoutInCell="`)
	} else {
		b.WriteString(`" locked="0" layoutInCell="`)
	}
	b.WriteString(layoutInCell)
	b.WriteString(`" allowOverlap="`)
	b.WriteString(allowOverlap)
	b.WriteString(`">`)
	if simplePos {
		b.WriteString(`<wp:simplePos x="`)
		docxWriteInt(b, ptToEMU(x))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(y))
		b.WriteString(`"/>`)
	} else {
		b.WriteString(`<wp:simplePos x="0" y="0"/>`)
	}
	if alignH != "" {
		b.WriteString(`<wp:positionH relativeFrom="`)
		writeXMLEscaped(b, relH)
		b.WriteString(`"><wp:align>`)
		writeXMLEscaped(b, alignH)
		b.WriteString(`</wp:align></wp:positionH>`)
	} else if hasPctH {
		b.WriteString(`<wp:positionH relativeFrom="`)
		writeXMLEscaped(b, relH)
		b.WriteString(`"><wp14:pctPosHOffset>`)
		docxWriteInt(b, docxRoundInt64(pctH*100000.0))
		b.WriteString(`</wp14:pctPosHOffset></wp:positionH>`)
	} else {
		b.WriteString(`<wp:positionH relativeFrom="`)
		writeXMLEscaped(b, relH)
		b.WriteString(`"><wp:posOffset>`)
		docxWriteInt(b, ptToEMU(x))
		b.WriteString(`</wp:posOffset></wp:positionH>`)
	}
	if alignV != "" {
		b.WriteString(`<wp:positionV relativeFrom="`)
		writeXMLEscaped(b, relV)
		b.WriteString(`"><wp:align>`)
		writeXMLEscaped(b, alignV)
		b.WriteString(`</wp:align></wp:positionV>`)
	} else if hasPctV {
		b.WriteString(`<wp:positionV relativeFrom="`)
		writeXMLEscaped(b, relV)
		b.WriteString(`"><wp14:pctPosVOffset>`)
		docxWriteInt(b, docxRoundInt64(pctV*100000.0))
		b.WriteString(`</wp14:pctPosVOffset></wp:positionV>`)
	} else {
		b.WriteString(`<wp:positionV relativeFrom="`)
		writeXMLEscaped(b, relV)
		b.WriteString(`"><wp:posOffset>`)
		docxWriteInt(b, ptToEMU(y))
		b.WriteString(`</wp:posOffset></wp:positionV>`)
	}
	b.WriteString(`<wp:extent cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/>`)
	if anc != nil && (anc.EffectExtent[0] > 0 || anc.EffectExtent[1] > 0 || anc.EffectExtent[2] > 0 || anc.EffectExtent[3] > 0) {
		b.WriteString(`<wp:effectExtent l="`)
		docxWriteInt(b, ptToEMU(anc.EffectExtent[0]))
		b.WriteString(`" t="`)
		docxWriteInt(b, ptToEMU(anc.EffectExtent[1]))
		b.WriteString(`" r="`)
		docxWriteInt(b, ptToEMU(anc.EffectExtent[2]))
		b.WriteString(`" b="`)
		docxWriteInt(b, ptToEMU(anc.EffectExtent[3]))
		b.WriteString(`"/>`)
	} else {
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
	}
	writeWrapPoly := func() {
		b.WriteString(`<wp:wrapPolygon edited="0">`)
		if anc != nil && len(anc.WrapPolygon) >= 3 {
			for i, pt := range anc.WrapPolygon {
				xs := strconv.FormatInt(docxRoundInt64(pt.X), 10)
				ys := strconv.FormatInt(docxRoundInt64(pt.Y), 10)
				if i == 0 {
					b.WriteString(`<wp:start x="`)
					b.WriteString(xs)
					b.WriteString(`" y="`)
					b.WriteString(ys)
					b.WriteString(`"/>`)
				} else {
					b.WriteString(`<wp:lineTo x="`)
					b.WriteString(xs)
					b.WriteString(`" y="`)
					b.WriteString(ys)
					b.WriteString(`"/>`)
				}
			}
			p0 := anc.WrapPolygon[0]
			b.WriteString(`<wp:lineTo x="`)
			docxWriteInt(b, docxRoundInt64(p0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, docxRoundInt64(p0.Y))
			b.WriteString(`"/>`)
		} else {
			b.WriteString(`<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/>`)
		}
		b.WriteString(`</wp:wrapPolygon>`)
	}
	switch wrap {
	case "square":
		b.WriteString(`<wp:wrapSquare wrapText="`)
		writeXMLEscaped(b, wrapText)
		b.WriteString(`"/>`)
	case "tight":
		b.WriteString(`<wp:wrapTight wrapText="`)
		writeXMLEscaped(b, wrapText)
		b.WriteString(`">`)
		writeWrapPoly()
		b.WriteString(`</wp:wrapTight>`)
	case "through":
		b.WriteString(`<wp:wrapThrough wrapText="`)
		writeXMLEscaped(b, wrapText)
		b.WriteString(`">`)
		writeWrapPoly()
		b.WriteString(`</wp:wrapThrough>`)
	case "topAndBottom":
		b.WriteString(`<wp:wrapTopAndBottom/>`)
	default:
		b.WriteString(`<wp:wrapNone/>`)
	}
	s.writeDocPr(b, part, docPrID, name, descr, anc)
	if lockAspect {
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	}
}

// addRawSrcPart 在源OPC容器存在未变更条目时优先通过opcWriter零重压直拷原始压缩流以大幅加速增量保存
// 入参: partPath 目标部件路径, contentType 部件内容类型
// 返回: bool 是否成功通过零重压直拷写入
func (s *docxWriterState) addRawSrcPart(partPath, contentType string) bool {
	if s == nil || s.srcPkg == nil || s.ow == nil {
		return false
	}
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return false
	}
	if s.srcPkg.fastZip != nil {
		if fidx, fok := s.srcPkg.fastZip.lookup(norm); fok {
			var zf *zip.File
			if s.srcPkg.files != nil {
				zf = s.srcPkg.files[norm]
			}
			s.ow.addRawFastPart(partPath, contentType, s.srcPkg.fastZip, fidx, zf)
			return true
		}
	}
	if s.srcPkg.files != nil {
		if zf, ok := s.srcPkg.files[norm]; ok && zf != nil {
			s.ow.addRawZipPart(partPath, contentType, zf)
			return true
		}
	}
	return false
}

// writeDocPr 统一序列化<wp:docPr>并完整保留行内与浮动图形的Hidden与LinkURI超链接属性
// 入参: b 目标字节缓冲区, part 所属文档OPC部件路径, docPrID 对象唯一ID文本, name 名称, descr 替代描述, anc 可选锚点元信息指针
func (s *docxWriterState) writeDocPr(b *bytes.Buffer, part, docPrID, name, descr string, anc *WordAnchor) {
	b.WriteString(`<wp:docPr id="`)
	b.WriteString(docPrID)
	b.WriteString(`" name="`)
	writeXMLEscaped(b, name)
	if descr != "" {
		b.WriteString(`" descr="`)
		writeXMLEscaped(b, descr)
	}
	b.WriteByte('"')
	if anc != nil && anc.Hidden {
		b.WriteString(` hidden="1"`)
	}
	if anc != nil && anc.LinkURI != "" && part != "" {
		linkRID := s.addExternalRel(part, relTypeHyperlink, anc.LinkURI)
		b.WriteString(`><a:hlinkClick xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteString(`" r:id="`)
		b.WriteString(linkRID)
		b.WriteString(`"/></wp:docPr>`)
	} else {
		b.WriteString(`/>`)
	}
}

// writeRichIfFieldRuns 序列化含富文本真假分支（样式、超链接、图片）的复杂IF域，还原条件中嵌套域占位符并无损写出结果Run切片及次级Run书签批注
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, resultRuns 当前生效结果Run切片（首项含FieldInstr与分支定义）, secAvailW 节正文可用宽度, paraCommentSet 段落级批注集合, paraBookmarkSet 段落级书签集合, startIdx 首项在段落Run切片中的下标, openRunRanges 打开Run级书签批注回调, closeRunRanges 关闭Run级书签批注回调
func (s *docxWriterState) writeRichIfFieldRuns(b *bytes.Buffer, part string, resultRuns []WordRun, secAvailW float64, paraCommentSet map[int]bool, paraBookmarkSet map[string]bool, startIdx int, openRunRanges, closeRunRanges func(int)) {
	if len(resultRuns) == 0 {
		return
	}
	head := resultRuns[0]
	toks := docxTokenizeFieldInstr(strings.TrimSpace(head.FieldInstr))
	docxWriteFieldBeginTag(b, head, true)
	findNestedToken := func(s string) (start, end int, instr string, found bool) {
		fixed := [6][2]string{
			{docxFieldPageToken, " PAGE "},
			{docxFieldNumPagesToken, " NUMPAGES "},
			{docxFieldSectionPagesToken, " SECTIONPAGES "},
			{docxFieldSectionToken, " SECTION "},
			{docxFieldNumWordsToken, " NUMWORDS "},
			{docxFieldNumCharsToken, " NUMCHARS "},
		}
		bestPos := -1
		for _, pair := range fixed {
			if idx := strings.Index(s, pair[0]); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				bestPos = idx
				start = idx
				end = idx + len(pair[0])
				instr = pair[1]
				found = true
			}
		}
		prefixed := [4][2]string{
			{docxFieldPageRefPrefix, " PAGEREF "},
			{docxFieldRefPrefix, " REF "},
			{docxFieldStyleRefPrefix, " STYLEREF "},
			{docxFieldNoteRefPrefix, " NOTEREF "},
		}
		for _, pair := range prefixed {
			if idx := strings.Index(s, pair[0]); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				if closeOff := strings.Index(s[idx+len(pair[0]):], docxFieldTokenSuffix); closeOff >= 0 {
					arg := strings.TrimSpace(s[idx+len(pair[0]) : idx+len(pair[0])+closeOff])
					bestPos = idx
					start = idx
					end = idx + len(pair[0]) + closeOff + len(docxFieldTokenSuffix)
					instr = pair[1] + arg + " "
					found = true
				}
			}
		}
		return start, end, instr, found
	}
	writeEscInstr := func(txt string) {
		if txt == "" {
			return
		}
		b.WriteString(`<w:r><w:instrText xml:space="preserve">`)
		writeXMLEscaped(b, txt)
		b.WriteString(`</w:instrText></w:r>`)
	}
	writeNestedSubField := func(instr string) {
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">`)
		writeXMLEscaped(b, instr)
		b.WriteString(`</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	}
	writeCondArg := func(v string) {
		st, en, instr, ok := findNestedToken(v)
		if !ok {
			writeEscInstr(`"` + strings.ReplaceAll(strings.ReplaceAll(v, `\`, `\\`), `"`, `\"`) + `"`)
			return
		}
		if st == 0 && en == len(v) {
			writeNestedSubField(instr)
			return
		}
		writeEscInstr(`"`)
		rem := v
		for len(rem) > 0 {
			s0, e0, ins, hit := findNestedToken(rem)
			if !hit {
				writeEscInstr(strings.ReplaceAll(strings.ReplaceAll(rem, `\`, `\\`), `"`, `\"`))
				break
			}
			if s0 > 0 {
				lit := rem[:s0]
				writeEscInstr(strings.ReplaceAll(strings.ReplaceAll(lit, `\`, `\\`), `"`, `\"`))
			}
			writeNestedSubField(ins)
			rem = rem[e0:]
		}
		writeEscInstr(`"`)
	}
	writeBranchInstr := func(branch []WordRun) {
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> "</w:instrText></w:r>`)
		for _, br := range branch {
			if br.LinkURI != "" {
				if strings.HasPrefix(br.LinkURI, "#") {
					b.WriteString(`<w:hyperlink w:anchor="`)
					writeXMLEscaped(b, strings.TrimPrefix(br.LinkURI, "#"))
					b.WriteString(`">`)
				} else {
					rid := s.addExternalRel(part, relTypeHyperlink, br.LinkURI)
					b.WriteString(`<w:hyperlink r:id="`)
					b.WriteString(rid)
					b.WriteString(`">`)
				}
			}
			if br.Text != "" {
				esc := strings.ReplaceAll(strings.ReplaceAll(br.Text, `\`, `\\`), `"`, `\"`)
				b.WriteString(`<w:r>`)
				docxWriteRPr(b, br)
				b.WriteString(`<w:instrText xml:space="preserve">`)
				writeXMLEscaped(b, esc)
				b.WriteString(`</w:instrText></w:r>`)
			}
			if br.Image != nil && (len(br.Image.Data) > 0 || len(br.Image.SVGData) > 0) {
				b.WriteString(`<w:r>`)
				s.writeDrawingImage(b, part, br.Image)
				b.WriteString(`</w:r>`)
			}
			if br.LinkURI != "" {
				b.WriteString(`</w:hyperlink>`)
			}
		}
		b.WriteString(`<w:r><w:instrText xml:space="preserve">"</w:instrText></w:r>`)
	}
	if len(toks) >= 4 {
		writeEscInstr(" IF ")
		writeCondArg(toks[1])
		writeEscInstr(" " + toks[2] + " ")
		writeCondArg(toks[3])
	} else {
		rem := strings.TrimSpace(head.FieldInstr)
		writeEscInstr(" ")
		for len(rem) > 0 {
			s0, e0, ins, hit := findNestedToken(rem)
			if !hit {
				writeEscInstr(rem)
				break
			}
			if s0 > 0 {
				writeEscInstr(rem[:s0])
			}
			writeNestedSubField(ins)
			rem = rem[e0:]
		}
	}
	writeBranchInstr(head.IfTrueRuns)
	writeBranchInstr(head.IfFalseRuns)
	b.WriteString(`<w:r><w:instrText xml:space="preserve"> </w:instrText></w:r>`)
	b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
	for i := range resultRuns {
		if i > 0 && openRunRanges != nil {
			openRunRanges(startIdx + i)
		}
		cp := resultRuns[i]
		cp.FieldInstr = ""
		cp.FieldFormat = ""
		cp.IfTrueRuns = nil
		cp.IfFalseRuns = nil
		if cp.LinkURI != "" {
			if strings.HasPrefix(cp.LinkURI, "#") {
				b.WriteString(`<w:hyperlink w:anchor="`)
				writeXMLEscaped(b, strings.TrimPrefix(cp.LinkURI, "#"))
				b.WriteString(`">`)
			} else {
				rid := s.addExternalRel(part, relTypeHyperlink, cp.LinkURI)
				b.WriteString(`<w:hyperlink r:id="`)
				b.WriteString(rid)
				b.WriteString(`">`)
			}
			s.writeRunScopedWithBookmarks(b, part, cp, secAvailW, paraCommentSet, paraBookmarkSet)
			b.WriteString(`</w:hyperlink>`)
		} else {
			s.writeRunScopedWithBookmarks(b, part, cp, secAvailW, paraCommentSet, paraBookmarkSet)
		}
		if i > 0 && closeRunRanges != nil {
			closeRunRanges(startIdx + i)
		}
	}
	b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
}

// writeAnchorSuffix 在</wp:anchor>前写出wp14:sizeRelH与wp14:sizeRelV相对百分比尺寸节点（优先使用独立SizeRelFromH/SizeRelFromV）
// 入参: b 目标字节缓冲区, anc 可选锚点定位配置
func (s *docxWriterState) writeAnchorSuffix(b *bytes.Buffer, anc *WordAnchor) {
	if anc == nil {
		return
	}
	if anc.PctWidth > 0 {
		relH := strings.TrimSpace(anc.SizeRelFromH)
		if relH == "" {
			relH = strings.TrimSpace(anc.RelFromH)
		}
		if relH == "" || relH == "column" || relH == "character" {
			relH = "margin"
		}
		b.WriteString(`<wp14:sizeRelH relativeFrom="`)
		writeXMLEscaped(b, relH)
		b.WriteString(`"><wp14:pctWidth>`)
		docxWriteInt(b, docxRoundInt64(anc.PctWidth*100000.0))
		b.WriteString(`</wp14:pctWidth></wp14:sizeRelH>`)
	}
	if anc.PctHeight > 0 {
		relV := strings.TrimSpace(anc.SizeRelFromV)
		if relV == "" {
			relV = strings.TrimSpace(anc.RelFromV)
		}
		if relV == "" || relV == "paragraph" || relV == "line" {
			relV = "margin"
		}
		b.WriteString(`<wp14:sizeRelV relativeFrom="`)
		writeXMLEscaped(b, relV)
		b.WriteString(`"><wp14:pctHeight>`)
		docxWriteInt(b, docxRoundInt64(anc.PctHeight*100000.0))
		b.WriteString(`</wp14:pctHeight></wp14:sizeRelV>`)
	}
}

// writePicBody 序列化单个<pic:pic>元素（支持SVG与PNG回退图并存、像素效果、裁剪、旋转翻转、预设几何调节值、描边与视觉特效）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, img 图像对象指针, picID 图片对象ID文本, name 图片名称, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writePicBody(b *bytes.Buffer, part string, img *WordImage, picID, name string, offX, offY float64) {
	mainRID, svgRID := s.registerImagePair(part, img)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(math.Max(docxFiniteOrZero(img.Width), 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(docxFiniteOrZero(img.Height), 1)), 10)
	b.WriteString(`<pic:pic><pic:nvPicPr><pic:cNvPr id="`)
	b.WriteString(picID)
	b.WriteString(`" name="`)
	writeXMLEscaped(b, name)
	b.WriteString(`"/><pic:cNvPicPr/></pic:nvPicPr>`)
	b.WriteString(`<pic:blipFill>`)
	var blipInner bytes.Buffer
	docxWriteDMLBlipEffectsWithSVG(&blipInner, img.ImageEffects, svgRID)
	b.WriteString(`<a:blip r:embed="`)
	b.WriteString(mainRID)
	if blipInner.Len() > 0 {
		b.WriteString(`">`)
		b.Write(blipInner.Bytes())
		b.WriteString(`</a:blip>`)
	} else {
		b.WriteString(`"/>`)
	}
	if !img.Crop.Empty() && (img.Crop.Min.X > 0 || img.Crop.Min.Y > 0 || img.Crop.Max.X < 1 || img.Crop.Max.Y < 1) {
		l := strconv.FormatInt(docxRoundInt64(clamp01(img.Crop.Min.X)*100000), 10)
		t := strconv.FormatInt(docxRoundInt64(clamp01(img.Crop.Min.Y)*100000), 10)
		r := strconv.FormatInt(docxRoundInt64(clamp01(1-img.Crop.Max.X)*100000), 10)
		bt := strconv.FormatInt(docxRoundInt64(clamp01(1-img.Crop.Max.Y)*100000), 10)
		b.WriteString(`<a:srcRect l="`)
		b.WriteString(l)
		b.WriteString(`" t="`)
		b.WriteString(t)
		b.WriteString(`" r="`)
		b.WriteString(r)
		b.WriteString(`" b="`)
		b.WriteString(bt)
		b.WriteString(`"/>`)
	}
	b.WriteString(`<a:stretch><a:fillRect/></a:stretch></pic:blipFill>`)
	b.WriteString(`<pic:spPr><a:xfrm`)
	if img.Rotation != 0 && !math.IsNaN(img.Rotation) && !math.IsInf(img.Rotation, 0) {
		b.WriteString(` rot="`)
		docxWriteInt(b, docxRoundInt64(img.Rotation*60000.0))
		b.WriteByte('"')
	}
	if img.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if img.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/></a:xfrm>`)
	preset := img.PresetGeometry
	if preset == "" {
		preset = "rect"
	}
	b.WriteString(`<a:prstGeom prst="`)
	writeXMLEscaped(b, preset)
	b.WriteString(`">`)
	docxWriteDMLAdjustValues(b, img.AdjustValues)
	b.WriteString(`</a:prstGeom>`)
	docxWriteDMLStroke(b, img.Stroke)
	docxWriteDMLEffects(b, img.Effects)
	b.WriteString(`</pic:spPr></pic:pic>`)
}

// writeDrawingImage 按Word16严格Schema顺序写出内嵌或浮动图像（支持哈希去重、SVG与PNG回退图并存、旋转翻转、像素效果、预设裁剪、边框与视觉特效）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, img 图像对象指针
func (s *docxWriterState) writeDrawingImage(b *bytes.Buffer, part string, img *WordImage) {
	cx := strconv.FormatInt(ptToEMU(math.Max(img.Width, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(img.Height, 1)), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	picID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := strings.TrimSpace(img.Name)
	if name == "" {
		name = "Picture " + docPrID
	}
	descr := img.Alt
	if descr == "" {
		descr = name
	}
	isInline := img.Inline || (img.Anchor == nil && img.Wrap == "" && img.X == 0 && img.Y == 0 && !img.BehindDoc)
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		s.writeDocPr(b, part, docPrID, name, descr, img.Anchor)
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		s.writeAnchorPrefix(b, part, cx, cy, docPrID, name, descr, img.X, img.Y, img.Wrap, img.BehindDoc, img.Anchor, true)
	}
	b.WriteString(`<a:graphic><a:graphicData uri="`)
	b.WriteString(docxNSPic)
	b.WriteString(`">`)
	s.writePicBody(b, part, img, picID, name, 0, 0)
	b.WriteString(`</a:graphicData></a:graphic>`)
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		s.writeAnchorSuffix(b, img.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeWSPShapeBody 序列化单个<wps:wsp>矢量形状或连接线元素体（含自定义几何、调节值、效果、裁剪与必需的wps:bodyPr）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sh 矢量形状对象指针, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writeWSPShapeBody(b *bytes.Buffer, part string, sh *WordShape, offX, offY float64) {
	w := math.Max(docxFiniteOrZero(sh.Width), 1)
	h := math.Max(docxFiniteOrZero(sh.Height), 1)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	preset := sh.PresetGeometry
	if preset == "" {
		if sh.IsConnector {
			preset = "line"
		} else {
			preset = "rect"
		}
	}
	if sh.IsConnector {
		b.WriteString(`<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm`)
	} else {
		b.WriteString(`<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm`)
	}
	if sh.Rotation != 0 && !math.IsNaN(sh.Rotation) && !math.IsInf(sh.Rotation, 0) {
		b.WriteString(` rot="`)
		docxWriteInt(b, docxRoundInt64(sh.Rotation*60000.0))
		b.WriteByte('"')
	}
	if sh.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if sh.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/></a:xfrm>`)
	if sh.CustomPath != nil && !sh.CustomPath.Empty() {
		docxWriteDMLCustomGeom(b, sh.CustomPath, sh.CustomTextRect, w, h)
	} else {
		b.WriteString(`<a:prstGeom prst="`)
		writeXMLEscaped(b, preset)
		b.WriteString(`">`)
		docxWriteDMLAdjustValues(b, sh.AdjustValues)
		b.WriteString(`</a:prstGeom>`)
	}
	if len(sh.ImageData) > 0 {
		rid := s.registerMediaBytes(part, sh.ImageFormat, sh.ImageData)
		var blipInner bytes.Buffer
		docxWriteDMLBlipEffects(&blipInner, sh.ImageEffects)
		b.WriteString(`<a:blipFill><a:blip r:embed="`)
		b.WriteString(rid)
		if blipInner.Len() > 0 {
			b.WriteString(`">`)
			b.Write(blipInner.Bytes())
			b.WriteString(`</a:blip>`)
		} else {
			b.WriteString(`"/>`)
		}
		if !sh.Crop.Empty() && (sh.Crop.Min.X > 0 || sh.Crop.Min.Y > 0 || sh.Crop.Max.X < 1 || sh.Crop.Max.Y < 1) {
			b.WriteString(`<a:srcRect l="`)
			docxWriteInt(b, docxRoundInt64(clamp01(sh.Crop.Min.X)*100000))
			b.WriteString(`" t="`)
			docxWriteInt(b, docxRoundInt64(clamp01(sh.Crop.Min.Y)*100000))
			b.WriteString(`" r="`)
			docxWriteInt(b, docxRoundInt64(clamp01(1-sh.Crop.Max.X)*100000))
			b.WriteString(`" b="`)
			docxWriteInt(b, docxRoundInt64(clamp01(1-sh.Crop.Max.Y)*100000))
			b.WriteString(`"/>`)
		}
		b.WriteString(`<a:stretch><a:fillRect/></a:stretch></a:blipFill>`)
	} else {
		docxWriteDMLFill(b, sh.Fill)
	}
	docxWriteDMLStroke(b, sh.Stroke)
	docxWriteDMLEffects(b, sh.Effects)
	if sh.Scene3D != nil || sh.Shape3D != nil {
		b.Write(appendDML3DXML(nil, sh.Scene3D, sh.Shape3D))
	}
	b.WriteString(`</wps:spPr>`)
	if !sh.IsConnector {
		if sh.IsLinkedTextBox && sh.TextBoxID > 0 {
			b.WriteString(`<wps:linkedTxbx id="`)
			docxWriteInt(b, int64(sh.TextBoxID))
			b.WriteString(`" seq="`)
			docxWriteInt(b, int64(sh.TextBoxSequence))
			b.WriteString(`"/>`)
		} else if len(sh.Blocks) > 0 {
			savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
			s.activeAutoListKey, s.activeAutoListNumID = "", 0
			b.WriteString(`<wps:txbx`)
			if sh.TextBoxID > 0 {
				b.WriteString(` id="`)
				docxWriteInt(b, int64(sh.TextBoxID))
				b.WriteByte('"')
			}
			b.WriteString(`><w:txbxContent>`)
			s.writeBlocks(b, part, sh.Blocks, "", math.Max(w-14.4, 24.0))
			b.WriteString(`</w:txbxContent></wps:txbx>`)
			s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
		} else if sh.TextBoxID > 0 {
			b.WriteString(`<wps:txbx id="`)
			docxWriteInt(b, int64(sh.TextBoxID))
			b.WriteString(`"><w:txbxContent><w:p/></w:txbxContent></wps:txbx>`)
		}
		b.WriteString(`<wps:bodyPr`)
		if sh.HasTextPadding[3] {
			b.WriteString(` lIns="`)
			docxWriteInt(b, ptToEMU(sh.TextPadding[3]))
			b.WriteByte('"')
		}
		if sh.HasTextPadding[0] {
			b.WriteString(` tIns="`)
			docxWriteInt(b, ptToEMU(sh.TextPadding[0]))
			b.WriteByte('"')
		}
		if sh.HasTextPadding[1] {
			b.WriteString(` rIns="`)
			docxWriteInt(b, ptToEMU(sh.TextPadding[1]))
			b.WriteByte('"')
		}
		if sh.HasTextPadding[2] {
			b.WriteString(` bIns="`)
			docxWriteInt(b, ptToEMU(sh.TextPadding[2]))
			b.WriteByte('"')
		}
		if sh.TextVerticalAlign != "" {
			b.WriteString(` anchor="`)
			writeXMLEscaped(b, sh.TextVerticalAlign)
			b.WriteByte('"')
		}
		if sh.TextDirection != "" {
			b.WriteString(` vert="`)
			writeXMLEscaped(b, sh.TextDirection)
			b.WriteByte('"')
		}
		if sh.TextWrap != "" {
			b.WriteString(` wrap="`)
			writeXMLEscaped(b, sh.TextWrap)
			b.WriteByte('"')
		}
		af := strings.ToLower(strings.TrimSpace(sh.TextAutoFit))
		var bodyInner bytes.Buffer
		if sh.TextWarp != "" {
			bodyInner.WriteString(`<a:prstTxWarp prst="`)
			writeXMLEscaped(&bodyInner, sh.TextWarp)
			bodyInner.WriteString(`">`)
			docxWriteDMLAdjustValues(&bodyInner, sh.TextWarpAdjusts)
			bodyInner.WriteString(`</a:prstTxWarp>`)
		}
		if af == "shape" || af == "spautofit" {
			bodyInner.WriteString(`<a:spAutoFit/>`)
		} else if af == "none" || af == "noautofit" {
			bodyInner.WriteString(`<a:noAutofit/>`)
		} else if af == "norm" || af == "normautofit" || (sh.TextFontScale > 0 && sh.TextFontScale < 0.999) || sh.TextLineSpacingReduction > 0 {
			bodyInner.WriteString(`<a:normAutofit`)
			if sh.TextFontScale > 0 && sh.TextFontScale < 0.999 {
				bodyInner.WriteString(` fontScale="`)
				docxWriteInt(&bodyInner, docxRoundInt64(sh.TextFontScale*100000.0))
				bodyInner.WriteByte('"')
			}
			if sh.TextLineSpacingReduction > 0 {
				bodyInner.WriteString(` lnSpcReduction="`)
				docxWriteInt(&bodyInner, docxRoundInt64(sh.TextLineSpacingReduction*100000.0))
				bodyInner.WriteByte('"')
			}
			bodyInner.WriteString(`/>`)
		}
		if bodyInner.Len() > 0 {
			b.WriteByte('>')
			b.Write(bodyInner.Bytes())
			b.WriteString(`</wps:bodyPr>`)
		} else {
			b.WriteString(`/>`)
		}
	} else {
		b.WriteString(`<wps:bodyPr/>`)
	}
	b.WriteString(`</wps:wsp>`)
}

// writeWPGGroupBody 递归序列化<wpg:wgp>组合形状及其子形状、子图片、子图表与子SmartArt
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, grp 组合形状对象指针, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writeWPGGroupBody(b *bytes.Buffer, part string, grp *WordShape, offX, offY float64) {
	w := math.Max(grp.Width, 1)
	h := math.Max(grp.Height, 1)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	chOffX, chOffY, chExtW, chExtH := int64(0), int64(0), ptToEMU(w), ptToEMU(h)
	if grp.groupXfrm != nil && grp.groupXfrm.ChW > 0 && grp.groupXfrm.ChH > 0 {
		chOffX = ptToEMU(grp.groupXfrm.ChX)
		chOffY = ptToEMU(grp.groupXfrm.ChY)
		chExtW = ptToEMU(grp.groupXfrm.ChW)
		chExtH = ptToEMU(grp.groupXfrm.ChH)
	}
	b.WriteString(`<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm`)
	if grp.Rotation != 0 && !math.IsNaN(grp.Rotation) && !math.IsInf(grp.Rotation, 0) {
		b.WriteString(` rot="`)
		docxWriteInt(b, docxRoundInt64(grp.Rotation*60000.0))
		b.WriteByte('"')
	}
	if grp.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if grp.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/>`)
	b.WriteString(`<a:chOff x="`)
	docxWriteInt(b, chOffX)
	b.WriteString(`" y="`)
	docxWriteInt(b, chOffY)
	b.WriteString(`"/>`)
	b.WriteString(`<a:chExt cx="`)
	docxWriteInt(b, chExtW)
	b.WriteString(`" cy="`)
	docxWriteInt(b, chExtH)
	b.WriteString(`"/></a:xfrm>`)
	docxWriteDMLEffects(b, grp.Effects)
	b.WriteString(`</wpg:grpSpPr>`)
	for _, ch := range grp.Children {
		if ch == nil {
			continue
		}
		if ch.IsGroup || len(ch.Children) > 0 || len(ch.ChildImages) > 0 || len(ch.ChildCharts) > 0 || len(ch.ChildSmartArts) > 0 {
			s.writeWPGGroupBody(b, part, ch, ch.X, ch.Y)
		} else {
			s.writeWSPShapeBody(b, part, ch, ch.X, ch.Y)
		}
	}
	if len(grp.Blocks) > 0 {
		tbX, tbY, tbW, tbH := 0.0, 0.0, w, h
		if grp.groupXfrm != nil && grp.groupXfrm.ChW > 0 && grp.groupXfrm.ChH > 0 {
			tbX, tbY, tbW, tbH = grp.groupXfrm.ChX, grp.groupXfrm.ChY, grp.groupXfrm.ChW, grp.groupXfrm.ChH
		}
		s.writeWSPShapeBody(b, part, &WordShape{
			PresetGeometry: "rect",
			Width:          tbW,
			Height:         tbH,
			Blocks:         grp.Blocks,
		}, tbX, tbY)
	}
	for _, im := range grp.ChildImages {
		if im == nil || (len(im.Data) == 0 && len(im.SVGData) == 0) {
			continue
		}
		picID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		s.writePicBody(b, part, im, picID, "Picture "+picID, im.X, im.Y)
	}
	for _, ch := range grp.ChildCharts {
		rid, isEx := s.emitChartPart(part, ch)
		if rid == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Chart `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(ch.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(ch.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Height, 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
		if isEx {
			b.WriteString(docxNSCX)
			b.WriteString(`"><cx:chart xmlns:cx="`)
			b.WriteString(docxNSCX)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		} else {
			b.WriteString(docxNSChart)
			b.WriteString(`"><c:chart xmlns:c="`)
			b.WriteString(docxNSChart)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	for _, sa := range grp.ChildSmartArts {
		dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
		if dmRID == "" && loRID == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Diagram `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(sa.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(sa.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Height, 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSDiagram)
		b.WriteString(`"><dgm:relIds xmlns:dgm="`)
		b.WriteString(docxNSDiagram)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteByte('"')
		if dmRID != "" {
			b.WriteString(` r:dm="`)
			b.WriteString(dmRID)
			b.WriteByte('"')
		}
		if loRID != "" {
			b.WriteString(` r:lo="`)
			b.WriteString(loRID)
			b.WriteByte('"')
		}
		if qsRID != "" {
			b.WriteString(` r:qs="`)
			b.WriteString(qsRID)
			b.WriteByte('"')
		}
		if csRID != "" {
			b.WriteString(` r:cs="`)
			b.WriteString(csRID)
			b.WriteByte('"')
		}
		b.WriteString(`/></a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	b.WriteString(`</wpg:wgp>`)
}

// writeWPCCanvasBody 序列化<wpc:wpc>Word绘图画布及其背景、整体边框与内部全部子形状/组合/图片/图表/SmartArt
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, cv 绘图画布对象指针
func (s *docxWriterState) writeWPCCanvasBody(b *bytes.Buffer, part string, cv *WordShape) {
	b.WriteString(`<wpc:wpc>`)
	if cv.Fill != nil {
		b.WriteString(`<wpc:bg>`)
		docxWriteDMLFill(b, cv.Fill)
		b.WriteString(`</wpc:bg>`)
	} else {
		b.WriteString(`<wpc:bg/>`)
	}
	if cv.Stroke != nil || cv.Effects != nil {
		b.WriteString(`<wpc:whole>`)
		docxWriteDMLStroke(b, cv.Stroke)
		docxWriteDMLEffects(b, cv.Effects)
		b.WriteString(`</wpc:whole>`)
	} else {
		b.WriteString(`<wpc:whole/>`)
	}
	for _, ch := range cv.Children {
		if ch == nil {
			continue
		}
		if ch.IsGroup || len(ch.Children) > 0 || len(ch.ChildImages) > 0 || len(ch.ChildCharts) > 0 || len(ch.ChildSmartArts) > 0 {
			s.writeWPGGroupBody(b, part, ch, ch.X, ch.Y)
		} else {
			s.writeWSPShapeBody(b, part, ch, ch.X, ch.Y)
		}
	}
	if len(cv.Blocks) > 0 {
		s.writeWSPShapeBody(b, part, &WordShape{
			PresetGeometry: "rect",
			Width:          math.Max(docxFiniteOrZero(cv.Width), 1),
			Height:         math.Max(docxFiniteOrZero(cv.Height), 1),
			Blocks:         cv.Blocks,
		}, 0, 0)
	}
	for _, im := range cv.ChildImages {
		if im == nil || (len(im.Data) == 0 && len(im.SVGData) == 0) {
			continue
		}
		picID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		s.writePicBody(b, part, im, picID, "Picture "+picID, im.X, im.Y)
	}
	for _, ch := range cv.ChildCharts {
		rid, isEx := s.emitChartPart(part, ch)
		if rid == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Chart `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(ch.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(ch.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(ch.Width), 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(ch.Height), 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
		if isEx {
			b.WriteString(docxNSCX)
			b.WriteString(`"><cx:chart xmlns:cx="`)
			b.WriteString(docxNSCX)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		} else {
			b.WriteString(docxNSChart)
			b.WriteString(`"><c:chart xmlns:c="`)
			b.WriteString(docxNSChart)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	for _, sa := range cv.ChildSmartArts {
		dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
		if dmRID == "" && loRID == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Diagram `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(sa.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(sa.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(sa.Width), 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(docxFiniteOrZero(sa.Height), 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSDiagram)
		b.WriteString(`"><dgm:relIds xmlns:dgm="`)
		b.WriteString(docxNSDiagram)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteByte('"')
		if dmRID != "" {
			b.WriteString(` r:dm="`)
			b.WriteString(dmRID)
			b.WriteByte('"')
		}
		if loRID != "" {
			b.WriteString(` r:lo="`)
			b.WriteString(loRID)
			b.WriteByte('"')
		}
		if qsRID != "" {
			b.WriteString(` r:qs="`)
			b.WriteString(qsRID)
			b.WriteByte('"')
		}
		if csRID != "" {
			b.WriteString(` r:cs="`)
			b.WriteString(csRID)
			b.WriteByte('"')
		}
		b.WriteString(`/></a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	b.WriteString(`</wpc:wpc>`)
}

// writeDrawingShape 写出DrawingML矢量形状、<wpg:wgp>组合形状或<wpc:wpc>绘图画布
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sh 矢量形状、组合或画布对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeDrawingShape(b *bytes.Buffer, part string, sh *WordShape, secAvailW float64) {
	w, h := sh.Width, sh.Height
	isCanvas := sh.IsCanvas
	isGroup := !isCanvas && (sh.IsGroup || len(sh.Children) > 0 || len(sh.ChildImages) > 0 || len(sh.ChildCharts) > 0 || len(sh.ChildSmartArts) > 0)
	if (w <= 0 || h <= 0) && (isGroup || isCanvas) {
		for _, ch := range sh.Children {
			if ch != nil {
				if ch.X+ch.Width > w {
					w = ch.X + ch.Width
				}
				if ch.Y+ch.Height > h {
					h = ch.Y + ch.Height
				}
			}
		}
		for _, im := range sh.ChildImages {
			if im != nil {
				if im.X+im.Width > w {
					w = im.X + im.Width
				}
				if im.Y+im.Height > h {
					h = im.Y + im.Height
				}
			}
		}
		for _, ch := range sh.ChildCharts {
			if ch != nil {
				if ch.X+ch.Width > w {
					w = ch.X + ch.Width
				}
				if ch.Y+ch.Height > h {
					h = ch.Y + ch.Height
				}
			}
		}
		for _, sa := range sh.ChildSmartArts {
			if sa != nil {
				if sa.X+sa.Width > w {
					w = sa.X + sa.Width
				}
				if sa.Y+sa.Height > h {
					h = sa.Y + sa.Height
				}
			}
		}
	}
	cx := strconv.FormatInt(ptToEMU(math.Max(w, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(h, 1)), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := strings.TrimSpace(sh.Name)
	if name == "" {
		name = "Shape " + docPrID
		if isCanvas {
			name = "Canvas " + docPrID
		} else if isGroup {
			name = "Group " + docPrID
		}
	}
	descr := sh.Alt
	b.WriteString(`<w:drawing>`)
	if sh.Inline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		s.writeDocPr(b, part, docPrID, name, descr, sh.Anchor)
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	} else {
		if descr == "" {
			descr = name
		}
		s.writeAnchorPrefix(b, part, cx, cy, docPrID, name, descr, sh.X, sh.Y, sh.Wrap, sh.BehindDoc, sh.Anchor, false)
	}
	if isCanvas {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPC)
		b.WriteString(`">`)
		s.writeWPCCanvasBody(b, part, sh)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else if isGroup {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPG)
		b.WriteString(`">`)
		s.writeWPGGroupBody(b, part, sh, 0, 0)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPS)
		b.WriteString(`">`)
		s.writeWSPShapeBody(b, part, sh, 0, 0)
		b.WriteString(`</a:graphicData></a:graphic>`)
	}
	if sh.Inline {
		b.WriteString(`</wp:inline>`)
	} else {
		s.writeAnchorSuffix(b, sh.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
	_ = secAvailW
}

// writeTable 按ECMA-376规范写出<w:tbl>（适配当前节宽、支持显式0边距/无边框/斜线/竖排/单元格间距/gridBefore与浮动表格）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, tbl 表格对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeTable(b *bytes.Buffer, part string, tbl *WordTable, secAvailW float64) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	colCap := docxTableColCap(tbl)
	numCols := docxTableTotalCols(tbl)
	if numCols == 0 {
		return
	}
	if secAvailW <= 0 {
		secAvailW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	colWidths := make([]float64, numCols)
	totalW := 0.0
	for i := 0; i < numCols; i++ {
		if i < len(tbl.ColWidths) && tbl.ColWidths[i] > 0 {
			colWidths[i] = tbl.ColWidths[i]
		} else {
			colWidths[i] = secAvailW / float64(numCols)
		}
		totalW += colWidths[i]
	}
	b.WriteString(`<w:tbl><w:tblPr>`)
	if tbl.StyleID != "" {
		b.WriteString(`<w:tblStyle w:val="`)
		writeXMLEscaped(b, tbl.StyleID)
		b.WriteString(`"/>`)
	}
	if tbl.Floating != nil {
		tf := tbl.Floating
		b.WriteString(`<w:tblpPr`)
		if tf.HorizontalAnchor != "" {
			b.WriteString(` w:horzAnchor="`)
			writeXMLEscaped(b, tf.HorizontalAnchor)
			b.WriteByte('"')
		}
		if tf.VerticalAnchor != "" {
			b.WriteString(` w:vertAnchor="`)
			writeXMLEscaped(b, tf.VerticalAnchor)
			b.WriteByte('"')
		}
		if tf.HasX {
			b.WriteString(` w:tblpX="`)
			docxWriteInt(b, docxPtToTwips(tf.X))
			b.WriteByte('"')
		}
		if tf.HasY {
			b.WriteString(` w:tblpY="`)
			docxWriteInt(b, docxPtToTwips(tf.Y))
			b.WriteByte('"')
		}
		if tf.HorizontalAlign != "" {
			b.WriteString(` w:tblpXSpec="`)
			writeXMLEscaped(b, tf.HorizontalAlign)
			b.WriteByte('"')
		}
		if tf.VerticalAlign != "" {
			b.WriteString(` w:tblpYSpec="`)
			writeXMLEscaped(b, tf.VerticalAlign)
			b.WriteByte('"')
		}
		if tf.HasLeftFromText || tf.LeftFromText > 0 {
			b.WriteString(` w:leftFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.LeftFromText))
			b.WriteByte('"')
		}
		if tf.HasRightFromText || tf.RightFromText > 0 {
			b.WriteString(` w:rightFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.RightFromText))
			b.WriteByte('"')
		}
		if tf.HasTopFromText || tf.TopFromText > 0 {
			b.WriteString(` w:topFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.TopFromText))
			b.WriteByte('"')
		}
		if tf.HasBottomFromText || tf.BottomFromText > 0 {
			b.WriteString(` w:bottomFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.BottomFromText))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
		if tf.Overlap != "" {
			b.WriteString(`<w:tblOverlap w:val="`)
			writeXMLEscaped(b, tf.Overlap)
			b.WriteString(`"/>`)
		}
	}
	if tbl.RTL {
		b.WriteString(`<w:bidiVisual/>`)
	}
	if strings.EqualFold(tbl.WidthType, "auto") {
		b.WriteString(`<w:tblW w:w="0" w:type="auto"/>`)
	} else if strings.EqualFold(tbl.WidthType, "nil") {
		b.WriteString(`<w:tblW w:w="0" w:type="nil"/>`)
	} else if tbl.WidthType == "pct" && tbl.Width > 0 {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, docxRoundInt64(tbl.Width*5000.0))
		b.WriteString(`" w:type="pct"/>`)
	} else {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, docxPtToTwips(totalW))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Align != "" {
		b.WriteString(`<w:jc w:val="`)
		writeXMLEscaped(b, tbl.Align)
		b.WriteString(`"/>`)
	}
	if tbl.CellSpacing > 0 {
		b.WriteString(`<w:tblCellSpacing w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.CellSpacing))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Indent != 0 {
		b.WriteString(`<w:tblInd w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.Indent))
		b.WriteString(`" w:type="dxa"/>`)
	}
	hasTblBdr := false
	for i := 0; i < 6; i++ {
		if tbl.Borders[i] != nil || tbl.ExplicitBorders[i] {
			hasTblBdr = true
			break
		}
	}
	if hasTblBdr {
		b.WriteString(`<w:tblBorders>`)
		docxWriteBorderTagEx(b, "top", tbl.Borders[0], tbl.BorderStyles[0], tbl.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(b, "left", tbl.Borders[3], tbl.BorderStyles[3], tbl.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(b, "bottom", tbl.Borders[2], tbl.BorderStyles[2], tbl.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(b, "right", tbl.Borders[1], tbl.BorderStyles[1], tbl.ExplicitBorders[1], 0)
		docxWriteBorderTagEx(b, "insideH", tbl.Borders[4], tbl.BorderStyles[4], tbl.ExplicitBorders[4], 0)
		docxWriteBorderTagEx(b, "insideV", tbl.Borders[5], tbl.BorderStyles[5], tbl.ExplicitBorders[5], 0)
		b.WriteString(`</w:tblBorders>`)
	}
	docxWriteWordShd(b, tbl.Shading, tbl.ShadingPaint)
	if tbl.HasLayout && tbl.LayoutFixed {
		b.WriteString(`<w:tblLayout w:type="fixed"/>`)
	} else {
		b.WriteString(`<w:tblLayout w:type="autofit"/>`)
	}
	if tbl.HasDefaultPadding[0] || tbl.HasDefaultPadding[1] || tbl.HasDefaultPadding[2] || tbl.HasDefaultPadding[3] {
		b.WriteString(`<w:tblCellMar>`)
		if tbl.HasDefaultPadding[0] {
			b.WriteString(`<w:top w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[0]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[3] {
			b.WriteString(`<w:left w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[3]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[2] {
			b.WriteString(`<w:bottom w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[2]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[1] {
			b.WriteString(`<w:right w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[1]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		b.WriteString(`</w:tblCellMar>`)
	}
	if tbl.Look != nil {
		docxWriteTableLookXML(b, tbl.Look)
	}
	if tbl.Caption != "" {
		b.WriteString(`<w:tblCaption w:val="`)
		writeXMLEscaped(b, tbl.Caption)
		b.WriteString(`"/>`)
	}
	if tbl.Description != "" {
		b.WriteString(`<w:tblDescription w:val="`)
		writeXMLEscaped(b, tbl.Description)
		b.WriteString(`"/>`)
	}
	if tbl.Revision != nil && strings.EqualFold(tbl.Revision.Type, "tblPrChange") {
		docxWriteRevChangeTag(b, "tblPrChange", "tblPr", tbl.Revision)
	}
	if len(tbl.rawExtLstXML) > 0 {
		b.Write(tbl.rawExtLstXML)
	}
	b.WriteString(`</w:tblPr><w:tblGrid>`)
	for _, cw := range colWidths {
		b.WriteString(`<w:gridCol w:w="`)
		docxWriteInt(b, docxPtToTwips(cw))
		b.WriteString(`"/>`)
	}
	if tbl.GridRevision != nil {
		rid := tbl.GridRevision.ID
		if rid <= 0 {
			s.nextRevID++
			rid = s.nextRevID
		} else if rid > s.nextRevID {
			s.nextRevID = rid
		}
		b.WriteString(`<w:tblGridChange w:id="`)
		docxWriteInt(b, int64(rid))
		b.WriteString(`"><w:tblGrid>`)
		for _, cw := range tbl.GridRevision.PrevGridCols {
			b.WriteString(`<w:gridCol w:w="`)
			docxWriteInt(b, docxPtToTwips(cw))
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:tblGrid></w:tblGridChange>`)
	}
	b.WriteString(`</w:tblGrid>`)
	var openRowSDTs []*WordSDT
	sdtChain := func(sdt *WordSDT) []*WordSDT {
		if sdt == nil {
			return nil
		}
		var rev []*WordSDT
		seen := make(map[*WordSDT]bool)
		for cur := sdt; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			rev = append(rev, cur)
		}
		for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
			rev[i], rev[j] = rev[j], rev[i]
		}
		return rev
	}
	syncOpenSDTs := func(open *[]*WordSDT, want []*WordSDT) {
		common := 0
		for common < len(*open) && common < len(want) && (*open)[common] == want[common] {
			common++
		}
		for i := len(*open) - 1; i >= common; i-- {
			b.WriteString(`</w:sdtContent></w:sdt>`)
		}
		*open = (*open)[:common]
		for i := common; i < len(want); i++ {
			b.WriteString(`<w:sdt>`)
			s.writeSDTPr(b, want[i])
			b.WriteString(`<w:sdtContent>`)
			*open = append(*open, want[i])
		}
	}
	for _, row := range tbl.Rows {
		syncOpenSDTs(&openRowSDTs, sdtChain(row.SDT))
		rowWrapTag := ""
		if row.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
			if rt == "movefrom" {
				rowWrapTag = "moveFrom"
			} else if rt == "moveto" {
				rowWrapTag = "moveTo"
			}
		}
		if rowWrapTag != "" {
			rid := row.Revision.ID
			if rid <= 0 {
				s.nextRevID++
				rid = s.nextRevID
			} else if rid > s.nextRevID {
				s.nextRevID = rid
			}
			b.WriteString(`<w:`)
			b.WriteString(rowWrapTag)
			b.WriteString(` w:id="`)
			docxWriteInt(b, int64(rid))
			b.WriteByte('"')
			if row.Revision.Author != "" {
				b.WriteString(` w:author="`)
				writeXMLEscaped(b, row.Revision.Author)
				b.WriteByte('"')
			}
			if row.Revision.Date != "" {
				b.WriteString(` w:date="`)
				writeXMLEscaped(b, row.Revision.Date)
				b.WriteByte('"')
			}
			b.WriteByte('>')
		}
		b.WriteString(`<w:tr`)
		if row.paraID != "" {
			b.WriteString(` w14:paraId="`)
			writeXMLEscaped(b, row.paraID)
			b.WriteByte('"')
		}
		if row.textID != "" {
			b.WriteString(` w14:textId="`)
			writeXMLEscaped(b, row.textID)
			b.WriteByte('"')
		}
		if row.rsidR != "" {
			b.WriteString(` w:rsidR="`)
			writeXMLEscaped(b, row.rsidR)
			b.WriteByte('"')
		}
		if row.rsidTr != "" {
			b.WriteString(` w:rsidTr="`)
			writeXMLEscaped(b, row.rsidTr)
			b.WriteByte('"')
		}
		b.WriteByte('>')
		if row.HasConditionalStyle || row.Height > 0 || row.CantSplit || row.IsHeader || row.GridBefore > 0 || row.GridAfter > 0 || row.WidthBefore > 0 || row.WidthAfter > 0 || row.Revision != nil || len(row.rawExtLstXML) > 0 {
			b.WriteString(`<w:trPr>`)
			if row.HasConditionalStyle {
				b.WriteString(`<w:cnfStyle w:val="`)
				b.WriteString(docxFormatCnfStyleBits(row.ConditionalStyle))
				b.WriteString(`"/>`)
			}
			if row.GridBefore > 0 {
				b.WriteString(`<w:gridBefore w:val="`)
				docxWriteInt(b, int64(row.GridBefore))
				b.WriteString(`"/>`)
			}
			if row.GridAfter > 0 {
				b.WriteString(`<w:gridAfter w:val="`)
				docxWriteInt(b, int64(row.GridAfter))
				b.WriteString(`"/>`)
			}
			if row.WidthBefore > 0 {
				b.WriteString(`<w:wBefore w:w="`)
				docxWriteInt(b, docxPtToTwips(row.WidthBefore))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if row.WidthAfter > 0 {
				b.WriteString(`<w:wAfter w:w="`)
				docxWriteInt(b, docxPtToTwips(row.WidthAfter))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if row.CantSplit {
				b.WriteString(`<w:cantSplit/>`)
			}
			if row.Height > 0 {
				rule := "atLeast"
				if row.ExactHeight {
					rule = "exact"
				}
				b.WriteString(`<w:trHeight w:val="`)
				docxWriteInt(b, docxPtToTwips(row.Height))
				b.WriteString(`" w:hRule="`)
				b.WriteString(rule)
				b.WriteString(`"/>`)
			}
			if row.IsHeader {
				b.WriteString(`<w:tblHeader/>`)
			}
			if row.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
				if rt == "ins" || rt == "del" {
					rid := row.Revision.ID
					if rid <= 0 {
						s.nextRevID++
						rid = s.nextRevID
					} else if rid > s.nextRevID {
						s.nextRevID = rid
					}
					b.WriteString(`<w:`)
					b.WriteString(rt)
					b.WriteString(` w:id="`)
					docxWriteInt(b, int64(rid))
					b.WriteByte('"')
					if row.Revision.Author != "" {
						b.WriteString(` w:author="`)
						writeXMLEscaped(b, row.Revision.Author)
						b.WriteByte('"')
					}
					if row.Revision.Date != "" {
						b.WriteString(` w:date="`)
						writeXMLEscaped(b, row.Revision.Date)
						b.WriteByte('"')
					}
					b.WriteString(`/>`)
				} else if rt == "trprchange" {
					docxWriteRevChangeTag(b, "trPrChange", "trPr", row.Revision)
				}
			}
			if len(row.rawExtLstXML) > 0 {
				b.Write(row.rawExtLstXML)
			}
			b.WriteString(`</w:trPr>`)
		}
		col := docxClampGridCount(row.GridBefore, numCols)
		var openCellSDTs []*WordSDT
		for _, cell := range row.Cells {
			span := max(docxClampGridCount(cell.ColSpan, colCap), 1)
			cw := cell.Width
			if cw <= 0 {
				for k := 0; k < span && col+k < len(colWidths); k++ {
					cw += colWidths[col+k]
				}
			}
			syncOpenSDTs(&openCellSDTs, sdtChain(cell.SDT))
			b.WriteString(`<w:tc><w:tcPr>`)
			if cell.HasConditionalStyle {
				b.WriteString(`<w:cnfStyle w:val="`)
				b.WriteString(docxFormatCnfStyleBits(cell.ConditionalStyle))
				b.WriteString(`"/>`)
			}
			if strings.EqualFold(cell.WidthType, "auto") {
				b.WriteString(`<w:tcW w:w="0" w:type="auto"/>`)
			} else if strings.EqualFold(cell.WidthType, "nil") {
				b.WriteString(`<w:tcW w:w="0" w:type="nil"/>`)
			} else if cell.WidthType == "pct" || cell.WidthPct > 0 {
				b.WriteString(`<w:tcW w:w="`)
				docxWriteInt(b, docxRoundInt64(cell.WidthPct*5000.0))
				b.WriteString(`" w:type="pct"/>`)
			} else {
				b.WriteString(`<w:tcW w:w="`)
				docxWriteInt(b, docxPtToTwips(cw))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if span > 1 {
				b.WriteString(`<w:gridSpan w:val="`)
				docxWriteInt(b, int64(span))
				b.WriteString(`"/>`)
			}
			if cell.VMergeContinue {
				b.WriteString(`<w:vMerge/>`)
			} else if cell.RowSpan > 1 {
				b.WriteString(`<w:vMerge w:val="restart"/>`)
			}
			hasCBdr := cell.DiagTLBR != nil || cell.DiagBLTR != nil
			for i := 0; i < 4; i++ {
				if cell.Borders[i] != nil || cell.ExplicitBorders[i] {
					hasCBdr = true
					break
				}
			}
			if hasCBdr {
				b.WriteString(`<w:tcBorders>`)
				docxWriteBorderTagEx(b, "top", cell.Borders[0], cell.BorderStyles[0], cell.ExplicitBorders[0], 0)
				docxWriteBorderTagEx(b, "left", cell.Borders[3], cell.BorderStyles[3], cell.ExplicitBorders[3], 0)
				docxWriteBorderTagEx(b, "bottom", cell.Borders[2], cell.BorderStyles[2], cell.ExplicitBorders[2], 0)
				docxWriteBorderTagEx(b, "right", cell.Borders[1], cell.BorderStyles[1], cell.ExplicitBorders[1], 0)
				if cell.DiagTLBR != nil {
					docxWriteBorderTagEx(b, "tl2br", cell.DiagTLBR, cell.DiagTLBRStyle, false, 0)
				}
				if cell.DiagBLTR != nil {
					docxWriteBorderTagEx(b, "tr2bl", cell.DiagBLTR, cell.DiagBLTRStyle, false, 0)
				}
				b.WriteString(`</w:tcBorders>`)
			}
			docxWriteWordShd(b, cell.Shading, cell.ShadingPaint)
			if cell.NoWrap {
				b.WriteString(`<w:noWrap/>`)
			}
			hasMar := cell.HasPadding[0] || cell.HasPadding[1] || cell.HasPadding[2] || cell.HasPadding[3]
			if hasMar {
				b.WriteString(`<w:tcMar>`)
				if cell.HasPadding[0] {
					b.WriteString(`<w:top w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[0]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[3] {
					b.WriteString(`<w:left w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[3]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[2] {
					b.WriteString(`<w:bottom w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[2]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[1] {
					b.WriteString(`<w:right w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[1]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				b.WriteString(`</w:tcMar>`)
			}
			if cell.TextDirection != "" {
				b.WriteString(`<w:textDirection w:val="`)
				writeXMLEscaped(b, cell.TextDirection)
				b.WriteString(`"/>`)
			}
			if cell.FitText {
				b.WriteString(`<w:tcFitText/>`)
			}
			if cell.VerticalAlign != "" {
				b.WriteString(`<w:vAlign w:val="`)
				writeXMLEscaped(b, cell.VerticalAlign)
				b.WriteString(`"/>`)
			}
			if cell.HideMark {
				b.WriteString(`<w:hideMark/>`)
			}
			if cell.CellRevision != nil {
				crt := strings.ToLower(strings.TrimSpace(cell.CellRevision.Type))
				tag := ""
				switch crt {
				case "cellins":
					tag = "cellIns"
				case "celldel":
					tag = "cellDel"
				case "cellmerge":
					tag = "cellMerge"
				}
				if tag != "" {
					rid := cell.CellRevision.ID
					if rid <= 0 {
						s.nextRevID++
						rid = s.nextRevID
					} else if rid > s.nextRevID {
						s.nextRevID = rid
					}
					b.WriteString(`<w:`)
					b.WriteString(tag)
					b.WriteString(` w:id="`)
					docxWriteInt(b, int64(rid))
					b.WriteByte('"')
					if cell.CellRevision.Author != "" {
						b.WriteString(` w:author="`)
						writeXMLEscaped(b, cell.CellRevision.Author)
						b.WriteByte('"')
					}
					if cell.CellRevision.Date != "" {
						b.WriteString(` w:date="`)
						writeXMLEscaped(b, cell.CellRevision.Date)
						b.WriteByte('"')
					}
					if tag == "cellMerge" {
						if cell.CellRevision.VMerge != "" {
							b.WriteString(` w:vMerge="`)
							writeXMLEscaped(b, cell.CellRevision.VMerge)
							b.WriteByte('"')
						}
						if cell.CellRevision.VMergeOrig != "" {
							b.WriteString(` w:vMergeOrig="`)
							writeXMLEscaped(b, cell.CellRevision.VMergeOrig)
							b.WriteByte('"')
						}
					}
					b.WriteString(`/>`)
				}
			}
			if cell.Revision != nil && strings.EqualFold(cell.Revision.Type, "tcPrChange") {
				docxWriteRevChangeTag(b, "tcPrChange", "tcPr", cell.Revision)
			}
			if len(cell.rawExtLstXML) > 0 {
				b.Write(cell.rawExtLstXML)
			}
			b.WriteString(`</w:tcPr>`)
			if len(cell.Blocks) == 0 {
				b.WriteString(`<w:p/>`)
			} else {
				beforeLen := b.Len()
				savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
				s.activeAutoListKey, s.activeAutoListNumID = "", 0
				s.writeBlocksInScope(b, part, cell.Blocks, "", math.Max(cw-10.0, 24.0))
				s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
				if b.Len() == beforeLen || !docxBytesEndWithPara(b.Bytes()[beforeLen:]) {
					b.WriteString(`<w:p/>`)
				}
			}
			b.WriteString(`</w:tc>`)
			if col < colCap {
				if span > colCap-col {
					col = colCap
				} else {
					col += span
				}
			}
		}
		syncOpenSDTs(&openCellSDTs, nil)
		b.WriteString(`</w:tr>`)
		if rowWrapTag != "" {
			b.WriteString(`</w:`)
			b.WriteString(rowWrapTag)
			b.WriteByte('>')
		}
	}
	syncOpenSDTs(&openRowSDTs, nil)
	b.WriteString(`</w:tbl>`)
}
