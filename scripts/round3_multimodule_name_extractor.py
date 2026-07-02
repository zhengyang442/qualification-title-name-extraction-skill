#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Round 3 title-only name extraction for regulatory appointment approvals.

The extractor uses four independent modules and a fusion/voting layer:
A. strict template extraction
B. key-interval surname scan
C. organization/position stripping
D. multi-person / deng / tongzhi special handling

Only the title field is used for extraction. The result workbook preserves the
original first sheet and appends exactly two columns: 提取姓名 and 姓名字数.
"""

from __future__ import annotations

import argparse
import logging
import re
import shutil
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook


EXPORT_RISK_REPORT = True

TITLE_COL = "标题"
EXTRACTED_NAME_COL = "提取姓名"
NAME_LENGTH_COL = "姓名字数"

DEFAULT_INPUT = Path("/Users/qinzhengyang/Downloads/测试题100条.xlsx")
DEFAULT_OUTPUT_DIR = Path("/Users/qinzhengyang/Documents/姓名抽取测试/outputs/round3_test_name_extraction")

LOGGER = logging.getLogger("round3_name_extractor")


# =========================
# Dictionary configuration
# =========================

COMMON_SINGLE_SURNAMES = set(
    "赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜戚谢邹喻柏水窦章云苏潘葛奚范彭郎鲁韦昌马苗凤花方俞任袁柳鲍史唐费廉岑薛雷贺倪汤滕殷罗毕郝邬安常乐于时傅皮卞齐康伍余元卜顾孟平黄和穆萧尹姚邵湛汪祁毛禹狄米贝明臧计伏成戴谈宋茅庞熊纪舒屈项祝董梁杜阮蓝闵席季麻强贾路娄危江童颜郭梅盛林刁钟徐邱骆高夏蔡田胡凌霍虞万支柯昝管卢莫经房裘缪干解应宗丁宣邓郁单杭洪包诸左石崔吉龚程嵇邢裴陆荣翁荀羊於惠甄曲家封芮羿储靳汲邴糜松井段富巫乌焦巴弓牧隗山谷车侯宓蓬全郗班仰秋仲伊宫宁仇栾暴甘斜厉戎祖武符刘景詹龙叶幸司韶郜黎蓟薄印宿白怀蒲台从鄂索咸籍赖卓蔺屠蒙池乔阴胥能苍双闻莘党翟谭贡劳逄姬申扶堵冉宰郦雍却璩桑桂濮牛寿通边扈燕冀郏浦尚农温别庄晏柴瞿阎充慕连茹习宦艾鱼容向古易慎戈廖庾终暨居衡步都耿满弘匡国文寇广禄阙东欧殳沃利蔚越夔隆师巩厍聂晁勾敖融冷訾辛阚那简饶空曾毋沙乜养鞠须丰巢关蒯相查后荆红游竺权逯盖益桓公仉督晋楚闫法汝鄢涂钦归海岳帅缑亢况有琴商牟佘佴伯赏墨哈谯笪年爱阳佟言福南火铁迟漆官冼真展繁檀祭密敬揭舜楼疏冒浑挚胶随皋原种练弥仓眭蹇覃阿门恽来綦召仪风介巨木京狐郸银扬泉鹿鲜出卡黑揣闾靖紫蹉税荤绪愚锐令"
)

# Additional surnames seen in regulatory samples or common modern variants.
COMMON_SINGLE_SURNAMES |= {
    "贠", "付", "朴", "肖", "招", "苟", "苑", "宇", "麦", "朵", "亓", "邰", "代", "樊",
    "仵", "贲", "钮", "莽", "建", "兰", "谌", "锁", "庚", "操", "初", "丹", "楜",
    "豪", "多", "冮", "朗", "拉", "栗",
    "秘", "区", "玄", "占", "佐", "化", "禤", "芦", "菊",
    "凃", "舍", "营", "念",
}

COMPOUND_SURNAMES = {
    "欧阳", "太史", "端木", "上官", "司马", "东方", "独孤", "南宫", "万俟", "闻人",
    "夏侯", "诸葛", "尉迟", "公羊", "赫连", "澹台", "皇甫", "宗政", "濮阳", "公冶",
    "太叔", "申屠", "公孙", "慕容", "仲孙", "钟离", "长孙", "宇文", "司徒", "鲜于",
    "司空", "闾丘", "子车", "亓官", "司寇", "巫马", "公西", "颛孙", "壤驷", "公良",
    "漆雕", "乐正", "宰父", "谷梁", "拓跋", "夹谷", "轩辕", "令狐", "段干", "百里",
    "呼延", "东郭", "南门", "羊舌", "微生", "公户", "公玉", "公仪", "梁丘", "公仲",
    "公上", "公门", "公山", "公坚", "左丘", "公伯", "西门", "公祖", "第五", "公乘",
    "贯丘", "公皙", "南荣", "东里", "东宫", "仲长", "子书", "子桑", "即墨", "达奚",
    "褚师",
}

POSITION_WORDS = [
    "高级管理人员", "董事会秘书", "首席风险官", "财务负责人", "合规负责人", "主要负责人",
    "总精算师", "内控与风险合规部负责人", "合规风险法务部门负责人", "法务部门负责人",
    "内控与风险合规部", "合规风险法务部门", "部门负责人", "风险法务部门", "法务部门",
    "资金营运中心", "科技金融服务中心", "住宅金融事业部", "合规风险管理部",
    "风险管理部", "审计中心", "信用卡中心", "分中心", "银行业金融机构",
    "财务会计部", "合规总监", "财务总监", "独立理事", "总会计师", "总审计师", "总裁助理",
    "首席财务官", "董事总经理",
    "资金营运", "金融服务中心", "金融事业部", "事业部",
    "首席信息官", "首席合规官", "首席运营官", "风险内控部", "风险合规部", "内审部门", "合规部门",
    "支行行长", "分行行长", "中心支公司总经理", "行长助理", "风险总监", "副董事长",
    "独立董事", "执行董事", "职工董事", "职工理事", "副总经理", "副总裁", "副理事长", "副主任",
    "副经理", "副行长", "董事长", "理事长", "监事长", "总经理", "负责人", "拟任董事",
    "拟任行长", "拟任经理", "任职资格", "董事", "理事", "监事", "行长", "经理", "主任",
    "总裁", "助理", "代理", "高管",
]

INSTITUTION_WORDS = [
    "国家金融监督管理总局", "中国银行保险监督管理委员会", "中国农业发展银行", "农村信用合作联社", "信用合作联社",
    "英大泰和财产保险股份有限公司", "英大泰和财产保险", "和财产保险股份有限公司",
    "鼎和财产保险股份有限公司", "和泰人寿保险股份有限公司", "平和农商银行",
    "和顺农商银行", "太和农村商业银行", "南和农商银行", "浦银理财有限责任公司",
    "云和农商银行", "汉口银行", "紫金财险", "紫金财产保险", "爱和谊日生同和财产保险",
    "雅安雨城惠民村镇银行有限责任公司", "雅安雨城惠民村镇银行", "民生银行保定分行",
    "华夏银行", "联通集团财务有限公司", "联通集团", "中化集团财务有限责任公司",
    "中化集团", "国家电投集团财务有限公司", "国家电投集团", "中国建设银行股份有限公司",
    "中国建设银行", "国家开发银行", "中国银行股份有限公司", "北部湾金融租赁有限公司",
    "北京汽车集团财务有限公司", "国机财务有限责任公司", "小米消金", "太平洋寿险",
    "天津信唐货币经纪有限责任公司", "巧家农村商业银行", "河北武强农村商业银行",
    "交通银行", "合水县农村信用合作联社", "科尔沁区农村信用合作联社",
    "中国渔业互助保险社", "渔业互助保险社", "互助保险社", "保险社",
    "日本财产保险", "日本三菱日联信托银行", "三菱日联银行",
    "农村商业银行", "股份有限公司", "有限责任公司", "中心支公司", "汽车金融", "消费金融",
    "金融租赁", "资产管理", "保险代理", "保险经纪", "保险销售", "财产保险", "人寿保险",
    "商业银行", "村镇银行", "农商银行", "保险公司", "监管分局", "银保监局", "金融监管局",
    "有限公司", "农村信用社", "联合社", "信用社", "办事处", "营业部", "分公司", "支公司", "农商行",
    "监管局", "集团", "信托", "证券", "基金", "联社", "银行", "保险", "公司", "分行",
    "支行", "农商", "商行", "农合行", "农行", "中行", "浦银理财", "理财",
]

FUNCTION_WORDS = [
    "不予核准", "核准其任职资格", "核准其", "行政许可", "任职资格", "关于", "撤销", "取消",
    "核准", "准予", "批复", "许可", "审核", "审查", "同意", "不同意", "请示", "回复", "决定",
    "资格", "任职", "拟任", "担任", "进行", "申请", "同志", "等", "之", "及", "和", "与",
    "的", "人", "名", "开业",
]

ACTION_WORDS = ["不予核准", "不予许可", "终止审查", "核准", "准予", "拟任", "撤销", "取消", "同意", "审查"]

# Used only as boundary evidence or false-positive blocking, not as extraction input.
ORG_PREFIX_WORDS = {
    "中国", "北京", "上海", "天津", "重庆", "河北", "山西", "内蒙古", "辽宁", "吉林", "黑龙江",
    "江苏", "浙江", "安徽", "福建", "江西", "山东", "河南", "湖北", "湖南", "广东", "广西",
    "海南", "四川", "贵州", "云南", "陕西", "甘肃", "青海", "宁夏", "新疆", "西藏", "昌黎",
    "应县", "湟源", "渤海", "定海", "保通", "申能", "泸县", "永安", "兴福", "民生", "台前",
    "友利", "沈阳", "邮政", "航油", "泰康", "海峡", "宜黄", "沙湾", "东乡", "茂名", "沈本",
    "百年", "交通", "南漳", "苏州", "天府", "镇坪", "红塔", "韩亚", "光大", "成都", "石河子",
    "建设", "太平", "招银", "金都", "饶河", "珠海", "焦作", "周口", "乌海", "自贡", "贵港",
    "昆明", "陇南", "德阳", "淮北", "梧州", "石家庄", "敦煌", "楚雄", "红河", "浙江",
    "宁波", "大理",
    "耿马", "松原", "利安", "陆家嘴", "鄂尔多斯", "阿鲁科尔沁", "南宫", "衡阳",
    "易县", "安平", "阿克苏", "工商", "农村", "商业", "喀什", "广发", "锦泰",
    "江门", "巴中", "张家界", "乌兰察", "乌兰察布",
    "晋商", "宜丰", "上高", "樟树", "九江", "赣州", "万载", "大连普兰店", "普兰店",
    "南京江北新区", "安利顺",
    "阿巴嘎旗", "阿巴嘎", "扎鲁特", "乌兰察布", "乌兰察", "汾阳", "南京浦口",
    "浦口", "石家庄鹿泉", "鹿泉", "海门", "江苏海门", "新蒲", "长征", "遵义",
    "遵义新蒲长征", "奉新", "奉新九银", "九银", "咸阳", "秦都", "平乐", "贺州",
    "贺州市", "平凉", "长顺县", "长顺", "和财产保险", "鼎和财产保险", "和泰人寿",
    "和顺农商", "太和农村商业", "南和农商", "和农村商业银行", "和农商银行",
    "太平洋财险", "浦银理财", "左云", "左云长青", "长青", "长青村镇", "乌兰",
    "顺德", "汉口", "呼和浩特", "金茂中心", "金茂", "昌都市", "昌都", "丽江市",
    "丽江", "牡丹江市", "牡丹江", "玉溪", "六盘水", "钟山", "襄阳", "南昌",
    "大丰", "南昌大丰", "衡山", "王益区", "雅安", "雨城", "雅安雨城",
    "保定", "抚州", "册亨", "进贤", "大同", "塔城",
    "金谷", "西咸新区", "西咸", "锡林浩特", "黎平", "扎鲁特", "科尔沁区",
    "科尔沁", "合水", "乐至", "雄安", "河北雄安", "武强", "巧家", "泰州",
    "北部湾", "华夏", "联通", "中化", "国家", "国家电投", "国家开发", "英大泰和", "英大泰",
    "小米消金", "太平洋寿险", "平和", "鼎和", "太和", "和顺", "南和",
    "瑞安", "西和县", "西和", "中关村", "兴安", "济源", "瑞丽", "莱芜",
    "安义", "常宁", "渭南", "浦东", "吐哈", "昆仑", "中原", "富滇",
    "国任", "来凤", "南丹县", "南丹", "共和", "宏利",
}

NON_NAME_EXACT = set(POSITION_WORDS + INSTITUTION_WORDS + FUNCTION_WORDS)
NOISE_NAME_FRAGMENTS = {
    "有限", "责任", "财务", "资本", "资产", "金融", "管理", "中心", "省分", "江苏", "陕西",
    "敦煌", "贵港", "德阳", "沈阳", "自贡", "红河", "浙江", "云南", "楚雄", "乌海",
    "独立", "主要", "高级", "副总", "总经", "经理", "行长", "董事", "支行", "分行",
    "银行", "保险", "公司", "农商", "商行", "联社", "集团", "副", "总", "家庄", "县农",
    "工商", "中国", "农村", "商业", "喀什", "负责", "阿克", "苏地", "门负", "家界",
    "乌兰察", "乌兰察布",
    "风险内控部", "风险合规部", "内审部门", "首席信息官", "首席合规官", "首席运营官",
    "南京江北新区", "大连普兰店", "赣州经开区",
    "阿巴嘎", "阿巴嘎旗", "乌兰", "乌兰察", "乌兰察布", "风险法", "法务部门",
    "内控", "部门", "理财", "浦银", "海门", "鹿泉", "新蒲", "长征", "奉新", "九银",
    "咸阳", "秦都", "汾阳", "平凉", "农合行", "村镇", "京浦口", "阿巴", "京浦",
    "营运中心", "服务中心", "事业部", "管理部", "审计中心", "信用卡中心", "分中心",
    "银行业金融机构", "金融机构", "金茂中心", "江市中", "江市中心", "都市中",
    "都市中心", "科技金融", "住宅金融", "管理部副", "和高级", "高级管", "水钟山",
    "阳中心", "卡中心", "紫金财", "和财产", "和张磊", "武玉溪", "农业发",
    "家庄", "石家", "衡山", "和浩特",
}

OBVIOUS_NON_NAME_CANDIDATES = {
    "阿巴", "京浦", "左云长", "任公", "银理财", "庄鹿泉", "蒲长征", "阳秦都",
    "终止审", "文龙内", "龙内控", "苏海门", "风险法", "法务部门", "银村镇",
    "会秘书", "社林文豪", "周素珍云", "吴振宇云", "石家", "家庄",
    "卡中", "庄分中", "助理", "代理", "安分", "国家开", "英大泰", "财务会计部",
    "合规总监", "财务总监", "总会计师", "总裁", "总裁助理", "西咸新区", "锡林浩特",
    "黎平", "金谷", "国家", "国家开发", "阿克", "苏地", "和财产",
    "连分中", "中信", "海再", "乌拉", "乌拉特", "乌拉特中旗", "齐齐", "人员", "管人员", "高管人员", "三名", "两名", "四名", "五名",
    "管理", "金融", "国民", "黑龙", "龙江", "安雁", "江省分", "林分", "浦分",
}

ACCEPTED_SIMPLE_NAMES = {
    "芳芳", "栗旭强", "吴忠云", "韩豪日钦夫", "丹治芳树",
    "韩国良", "拉毛才让", "村上祐一", "尼美旦真", "久美朗珍", "普布旺拉",
    "朗雄波", "豪谦", "多俊华", "冮强", "栗江",
    "萨仁图雅", "阿拉坦花尔", "西村直辅", "秘利建", "先巴吉", "尔古打",
    "区瑞光", "化学骞", "玄俊峰", "占慧丽", "佐卫", "朝纯", "塔娜",
    "营瑞雄", "舍晓雄", "常德龙", "奕锋", "叶俊国", "德格吉热", "凃俊", "格日乐",
    "呼和格日乐", "格根陶力古尔", "牙哈甫江·阿不都拉", "珠岚",
    "森山健太郎", "植田匡志", "岩田知大", "南海维", "龙文彬",
    "渠慎顺", "卿敬勖", "底晓勇", "老建荣", "赵人茂",
    "邢健鑫", "和雪峰", "苏涛", "褚晔", "王创成", "路达", "念科敏",
    "范厚红", "许平", "高欣",
    "虎林", "拉巴顿珠", "陈旭东",
    "江宁", "武强", "龙泉", "乌兰",
    "陈", "金华", "金阳",
}

NON_NAME_INTERNAL_FRAGMENTS = {
    "风险", "法务", "内控", "部门", "理财", "村镇", "农合", "支行", "分行",
    "银行", "保险", "公司", "联社", "有限", "责任", "农村", "商业", "工商",
    "喀什", "负责", "中心", "营运", "服务", "事业部", "金融机构", "高级管",
    "农业", "发展", "会计", "会计师", "总监", "总裁", "合规", "独立", "财务会计部",
}


def load_word_file(filename: str) -> set[str]:
    script_dir = Path(__file__).resolve().parent
    candidate_paths = [
        script_dir / "data" / filename,
        script_dir.parent / "assets" / "data" / filename,
        Path.cwd() / "data" / filename,
    ]
    path = next((item for item in candidate_paths if item.exists()), None)
    if path is None:
        return set()
    words: set[str] = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        value = line.strip()
        if not value or value.startswith("#"):
            continue
        words.add(value)
    return words


EXTERNAL_REGION_WORDS = (
    load_word_file("china_admin_regions_all.txt")
    or load_word_file("china_admin_regions.txt")
)
LEGACY_REGION_WORDS = load_word_file("china_admin_regions.txt")
REGION_AMBIGUOUS_WORDS = load_word_file("china_admin_regions_ambiguous.txt")
REGION_PROVINCE_WORDS = load_word_file("china_admin_regions_province.txt")
REGION_BOUNDARY_WORDS = (EXTERNAL_REGION_WORDS | LEGACY_REGION_WORDS) - REGION_AMBIGUOUS_WORDS
EXTERNAL_ORG_WORDS = load_word_file("org_brand_terms.txt")
EXTERNAL_POSITION_WORDS = load_word_file("position_department_terms.txt")
POSITION_WORDS[:] = sorted(set(POSITION_WORDS) | EXTERNAL_POSITION_WORDS, key=len, reverse=True)
INSTITUTION_WORDS[:] = sorted(set(INSTITUTION_WORDS) | EXTERNAL_ORG_WORDS, key=len, reverse=True)
NON_NAME_EXACT.update(POSITION_WORDS + INSTITUTION_WORDS)
ORG_PREFIX_WORDS |= REGION_BOUNDARY_WORDS
ORG_PREFIX_WORDS |= {word for word in EXTERNAL_ORG_WORDS if 2 <= len(word) <= 8}
NOISE_NAME_FRAGMENTS |= {word for word in REGION_BOUNDARY_WORDS | EXTERNAL_ORG_WORDS | EXTERNAL_POSITION_WORDS if len(word) >= 2}
OBVIOUS_NON_NAME_CANDIDATES |= {word for word in REGION_BOUNDARY_WORDS | EXTERNAL_ORG_WORDS | EXTERNAL_POSITION_WORDS if 2 <= len(word) <= 8}
BOUNDARY_WORD_SET = set(INSTITUTION_WORDS + POSITION_WORDS) | ORG_PREFIX_WORDS
MAX_BOUNDARY_WORD_LEN = max((len(word) for word in BOUNDARY_WORD_SET), default=0)
BOUNDARY_WORDS_BY_FIRST: dict[str, list[str]] = defaultdict(list)
for boundary_word in BOUNDARY_WORD_SET:
    if boundary_word and len(boundary_word) >= 2:
        BOUNDARY_WORDS_BY_FIRST[boundary_word[0]].append(boundary_word)
for boundary_words in BOUNDARY_WORDS_BY_FIRST.values():
    boundary_words.sort(key=len, reverse=True)
BOUNDARY_PREFIX_FRAGMENTS = {
    word[:length]
    for word in BOUNDARY_WORD_SET
    for length in range(2, min(4, len(word) - 1) + 1)
}
REGION_PREFIX_FRAGMENTS = {
    word[:length]
    for word in REGION_BOUNDARY_WORDS
    for length in range(2, min(4, len(word) - 1) + 1)
}
EXTRA_LEADING_BLOCKS = {"升格", "更名", "设立", "筹建"}
CONNECTOR_WORDS = {"和", "及", "与"}
NAME_FUNCTION_WORDS = [word for word in FUNCTION_WORDS if word not in {"和", "之", "许可", "的", "人", "名"}]
PERSON_EVENT_MARKERS = [
    "任职资格", "任职资", "职资格", "拟任资格", "任职资格申请", "任职", "资格核准",
    "高管任职", "董事任职", "行长任职", "经理任职",
]
CORE_END_MARKERS = [
    "任职资格申请", "任职资格", "任职资", "职资格", "拟任资格", "任职", "资格核准",
    "行政许可", "的批复", "的通知", "通知", "批复",
]
INSTITUTION_EVENT_MARKERS = [
    "公开征求意见", "征求意见", "征求意见稿", "管理规定", "暂行办法", "实施细则",
    "开业", "升格", "筹建", "终止审查", "终止营业", "修改章程", "公司章程", "章程",
    "设立", "更名", "变更机构名称", "变更组织形式", "变更住所", "变更营业场所", "营业场所", "迁址",
    "变更首席代表", "变更代表处", "变更总代表", "变更董事", "变更营业地址",
    "行政许可决定书", "准予行政许可决定书", "审查通知书", "终止审查通知书",
    "保险兼业代理业务资格", "业务资格申请", "金融服务点", "营销服务部",
]
ORG_DESIGNATORS_AFTER_PREFIX = [
    "农村商业银行", "农村合作银行", "农村信用合作联社", "信用合作联社",
    "人寿保险股份有限公司", "人寿保险有限公司", "人寿保险", "人寿",
    "财产保险股份有限公司", "财产保险有限公司", "财产保险", "财险",
    "健康保险股份有限公司", "健康保险有限公司", "健康保险",
    "养老保险股份有限公司", "养老保险有限公司", "养老保险",
    "保险代理有限公司", "保险经纪有限公司", "保险销售有限公司",
    "保险股份有限公司", "保险有限公司", "保险公司", "保险",
    "商业银行股份有限公司", "银行股份有限公司", "村镇银行", "农商银行",
    "商业银行", "银行",
    "金融租赁有限公司", "消费金融有限公司", "汽车金融有限公司",
    "信托有限责任公司", "信托有限公司", "证券股份有限公司", "基金管理有限公司",
]
HAN_DOT_RE = re.compile(r"^[\u3400-\u9fff]+(?:·[\u3400-\u9fff]+)*$")
LATIN_CHARS = "A-Za-zÀ-ÖØ-öø-ÿ"
ENGLISH_NAME_RE = re.compile(rf"^[{LATIN_CHARS}][{LATIN_CHARS}.'-]{{1,119}}$")
ENGLISH_DISPLAY_BODY = rf"[{LATIN_CHARS}][{LATIN_CHARS}.'、,-]{{1,119}}"
ENGLISH_ALIAS_RE = re.compile(rf"^(?P<english>{ENGLISH_DISPLAY_BODY})\((?P<alias>[\u3400-\u9fff]{{2,4}})\)$")
ENGLISH_WITH_CHINESE_ALIAS_ANY_RE = re.compile(rf"(?P<english>{ENGLISH_DISPLAY_BODY})\((?P<alias>[\u3400-\u9fff]{{2,4}})\)")
CHINESE_WITH_ENGLISH_ALIAS_RE = re.compile(rf"(?P<alias>[\u3400-\u9fff]{{2,4}})\((?P<english>{ENGLISH_DISPLAY_BODY})\)")
MIXED_ENGLISH_RUN_RE = re.compile(rf"[{LATIN_CHARS}][{LATIN_CHARS}.'-]*(?:、[{LATIN_CHARS}][{LATIN_CHARS}.'-]*)*")
PUNCT_SEPARATOR_RE = re.compile(r"[、,，;；]")
SEPARATOR_RE = re.compile(r"[、,，;；]|和|及|与")
DENG_RE = re.compile(r"等\s*([0-9０-９一二两三四五六七八九十]+)?\s*(?:人|名|位|同志)?(?=$|任职|资格|董事|理事|监事|高级|副|行长|经理|主任|、|,|，|;|；|的)")
PAREN_ALIAS_RE = re.compile(rf"^(?:[\u3400-\u9fff]{{2,8}}\({ENGLISH_DISPLAY_BODY}\)|{ENGLISH_DISPLAY_BODY}\([\u3400-\u9fff]{{2,8}}\))$")


@dataclass
class ModuleResult:
    module_name: str
    extracted_names: list[str] = field(default_factory=list)
    confidence_level: str = "none"
    matched_rule: str = ""
    risk_flags: list[str] = field(default_factory=list)
    explanation: str = ""

    def key(self) -> tuple[str, ...]:
        return tuple(self.extracted_names)

    def text(self) -> str:
        return "、".join(self.extracted_names)


@dataclass
class FusionResult:
    final_names: list[str] = field(default_factory=list)
    final_confidence: str = "none"
    conflict_type: str = ""
    risk_flags: list[str] = field(default_factory=list)
    trigger_rules: list[str] = field(default_factory=list)
    explanation: str = ""
    module_agreement_count: int = 0
    single_module_hit: bool = False

    def text(self) -> str:
        return "、".join(self.final_names)


def normalize_title(title: Any) -> str:
    if pd.isna(title):
        return ""
    text = unicodedata.normalize("NFKC", str(title)).strip()
    text = text.replace("，", "、").replace(",", "、").replace("；", "、").replace(";", "、")
    text = text.replace("（", "(").replace("）", ")")
    text = text.replace("．", "·").replace("•", "·").replace("﹒", "·")
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"、{2,}", "、", text)
    return text


def contains_org_word(text: str) -> bool:
    return any(word and word in text for word in INSTITUTION_WORDS)


def contains_position_word(text: str) -> bool:
    return any(word and word in text for word in POSITION_WORDS)


def contains_function_word(text: str) -> bool:
    return any(word and word in text for word in FUNCTION_WORDS)


def has_valid_surname(name: str) -> bool:
    return bool(name) and (
        is_valid_english_name(name)
        or is_english_display_name(name)
        or is_parenthesized_alias_name(name)
        or name[:2] in COMPOUND_SURNAMES
        or name[0] in COMMON_SINGLE_SURNAMES
        or "·" in name
    )


def name_length(name: str) -> int:
    # For names containing "·" or parentheses, separators and brackets are not counted.
    # Chinese-English alias names count Chinese characters plus Latin letters.
    if not name:
        return 0
    chinese_count = len(re.findall(r"[\u3400-\u9fff]", name))
    latin_count = len(re.findall(rf"[{LATIN_CHARS}]", name))
    if latin_count:
        return chinese_count + latin_count
    return len(name.replace("·", ""))


def is_valid_english_name(name: str) -> bool:
    return bool(name) and bool(ENGLISH_NAME_RE.match(name.strip()))


def is_english_display_name(name: str) -> bool:
    if not name:
        return False
    parts = [part for part in re.split(r"[、,，;；]", name.strip()) if part]
    return bool(parts) and all(is_valid_english_name(part) for part in parts)


def normalize_english_display_name(name: str) -> str:
    return re.sub(r"[、,，;；]+", ",", name.strip().strip("、,，;；"))


def normalize_chinese_alias_outer(name: str) -> str:
    cleaned = name.strip()
    order = (3, 2, 4) if cleaned[:1] in {"于", "准", "核", "司", "行"} else (4, 3, 2)
    for length in order:
        if len(cleaned) < length:
            continue
        suffix = cleaned[-length:]
        if (is_valid_name(suffix) or is_simple_chinese_name_shape(suffix)) and not is_obvious_non_name_candidate(suffix):
            return suffix
    return cleaned


def is_parenthesized_alias_name(name: str) -> bool:
    return bool(name) and bool(PAREN_ALIAS_RE.match(name.strip()))


def format_alias_name(outer: str, inner: str) -> str:
    outer_clean = normalize_english_display_name(outer) if re.search(rf"[{LATIN_CHARS}]", outer) else normalize_chinese_alias_outer(outer)
    inner_clean = normalize_english_display_name(inner) if re.search(rf"[{LATIN_CHARS}]", inner) else inner.strip()
    return f"{outer_clean}({inner_clean})"


def is_simple_chinese_name_shape(name: str) -> bool:
    if not name or PUNCT_SEPARATOR_RE.search(name):
        return False
    if re.search(r"[A-Za-z0-9０-９:/\\()\[\]{}《》<>]", name):
        return False
    if not HAN_DOT_RE.match(name):
        return False
    if name in NON_NAME_EXACT or name in ORG_PREFIX_WORDS:
        return False
    if contains_org_word(name) or contains_position_word(name):
        return False
    if any(word and word in name for word in NAME_FUNCTION_WORDS):
        return False
    if any(fragment in name for fragment in NON_NAME_INTERNAL_FRAGMENTS):
        return False
    if any(name.startswith(prefix) and len(prefix) >= 2 for prefix in ORG_PREFIX_WORDS):
        return False
    length = name_length(name)
    return 2 <= length <= 4


def is_simple_person_template_name(name: str, allow_one_char_tongzhi: bool = False) -> bool:
    if not name or PUNCT_SEPARATOR_RE.search(name):
        return False
    if re.search(r"[A-Za-z0-9０-９:/\\()\[\]{}《》<>]", name):
        return False
    if not HAN_DOT_RE.match(name):
        return False
    if contains_org_word(name) or contains_position_word(name):
        return False
    if any(word and word in name for word in NAME_FUNCTION_WORDS):
        return False
    length = name_length(name)
    if allow_one_char_tongzhi and length == 1:
        return name in COMMON_SINGLE_SURNAMES
    return 2 <= length <= 4


def is_valid_name(name: str) -> bool:
    if not name:
        return False
    token = name.strip().strip("的")
    if token != name.strip():
        name = token
    if is_valid_english_name(name) or is_english_display_name(name) or is_parenthesized_alias_name(name):
        return True
    if name in ACCEPTED_SIMPLE_NAMES:
        return True
    if is_region_exact_name_allowed(name):
        return True
    if not name or name in NON_NAME_EXACT:
        return False
    if PUNCT_SEPARATOR_RE.search(name):
        return False
    if re.search(r"[A-Za-z0-9０-９:/\\()\[\]{}《》<>]", name):
        return False
    if not HAN_DOT_RE.match(name):
        return False
    if contains_org_word(name) or contains_position_word(name):
        return False
    if any(word and word in name for word in NAME_FUNCTION_WORDS):
        return False
    if any(fragment in name for fragment in NON_NAME_INTERNAL_FRAGMENTS):
        return False
    if name in ORG_PREFIX_WORDS:
        return False
    if len(name) >= 2 and name[-1] in {"省", "市", "县", "区", "州", "盟", "旗", "行", "社", "司", "局", "部"}:
        return False
    length = name_length(name)
    if "·" in name:
        return 2 <= length <= 12
    if name[:2] in COMPOUND_SURNAMES:
        return 3 <= length <= 6
    return name[0] in COMMON_SINGLE_SURNAMES and 2 <= length <= 4


def is_obvious_non_name_candidate(name: str) -> bool:
    if not name or is_english_display_name(name):
        return False
    if is_region_exact_name_allowed(name):
        return False
    if name not in ACCEPTED_SIMPLE_NAMES and is_fully_explained_by_boundary_blocks(name):
        return True
    if name not in ACCEPTED_SIMPLE_NAMES:
        prefix = longest_boundary_prefix(name)
        if prefix and name[len(prefix):] in {"银", "农", "商", "支", "分", "行", "社", "局", "司"}:
            return True
        for cut in (2, 3, 4):
            if cut >= len(name):
                continue
            prefix = name[:cut]
            suffix = name[cut:]
            if (is_valid_name(prefix) or prefix in ACCEPTED_SIMPLE_NAMES) and starts_with_org_or_position_boundary(suffix):
                return True
    if name in OBVIOUS_NON_NAME_CANDIDATES or name in ORG_PREFIX_WORDS or name in NON_NAME_EXACT:
        return True
    if any(fragment and fragment in name for fragment in NON_NAME_INTERNAL_FRAGMENTS):
        return True
    if len(name) >= 3 and name[1:] in {"海门", "鹿泉", "秦都", "浦口", "长征", "理财", "玉溪"}:
        return True
    return False


def is_region_exact_name_allowed(name: str) -> bool:
    if not name or name in REGION_PROVINCE_WORDS:
        return False
    if name not in REGION_BOUNDARY_WORDS:
        return False
    if len(name) not in (2, 3):
        return False
    return name[0] in COMMON_SINGLE_SURNAMES or name in ACCEPTED_SIMPLE_NAMES


def is_fully_explained_by_boundary_blocks(text: str) -> bool:
    if not text:
        return False
    value = text
    consumed = False
    while value:
        prefix = longest_boundary_prefix(value)
        if not prefix:
            return False
        consumed = True
        value = value[len(prefix):]
    return consumed


def suffix_starts_institution_designator(suffix: str) -> bool:
    value = suffix.lstrip("的")
    if value.startswith(("银行业", "保险业")):
        return False
    for word in ORG_DESIGNATORS_AFTER_PREFIX:
        if not value.startswith(word):
            continue
        tail = value[len(word):]
        if tail and (
            any(tail.startswith(position) for position in POSITION_WORDS)
            or tail.startswith(("高级管理人员", "高管人员", "董事", "监事", "理事", "行长", "经理", "负责人"))
        ):
            continue
        return True
    return False


def suffix_has_short_brand_continuation_to_name(suffix: str) -> bool:
    value = suffix.lstrip("的")
    if value.startswith(("银行业", "保险业")):
        return False
    for leading_len in (1, 2):
        if len(value) <= leading_len + 2:
            continue
        shifted = value[leading_len:]
        for word in ORG_DESIGNATORS_AFTER_PREFIX:
            if not shifted.startswith(word):
                continue
            tail = shifted[len(word):]
            tail_name = strip_non_name_leading_blocks(tail)
            if tail_name and is_usable_name_candidate(tail_name):
                return True
    return False


def candidate_is_leading_org_prefix(name: str, context: str) -> bool:
    if not name or name in ACCEPTED_SIMPLE_NAMES or name[:2] in COMPOUND_SURNAMES or "·" in name:
        return False
    work = clean_candidate_text(remove_leading_action(context))
    contexts = [work]
    value = work
    while value:
        prefix = longest_boundary_prefix(value)
        if not prefix:
            break
        value = value[len(prefix):].strip("的、,，;； ")
        if value and value not in contexts:
            contexts.append(value)
    for value in contexts:
        if not value.startswith(name):
            continue
        suffix = value[len(name):]
        if len(name) > 4 or not suffix:
            continue
        if suffix_starts_institution_designator(suffix) or suffix_has_short_brand_continuation_to_name(suffix):
            return True
    return False


def candidate_is_leading_org_prefix_in_title(name: str, title: str) -> bool:
    core = core_interval(title)
    if not core:
        return False
    return candidate_is_leading_org_prefix(name, core)


def is_possible_long_chinese_name(name: str) -> bool:
    if not name or not HAN_DOT_RE.match(name):
        return False
    if re.search(r"[A-Za-z0-9０-９:/\\()\[\]{}《》<>]", name):
        return False
    if contains_org_word(name) or contains_position_word(name):
        return False
    if any(word and word in name for word in NAME_FUNCTION_WORDS):
        return False
    if any(fragment in name for fragment in NON_NAME_INTERNAL_FRAGMENTS):
        return False
    if name in ORG_PREFIX_WORDS or any(name.startswith(prefix) and len(prefix) >= 2 for prefix in ORG_PREFIX_WORDS):
        return False
    if any(len(prefix) >= 2 and prefix in name[2:] for prefix in ORG_PREFIX_WORDS):
        return False
    return 5 <= name_length(name) <= 8


def extract_english_alias_or_name(text: str) -> tuple[list[str], list[str], str]:
    raw = text.strip()
    alias_match = ENGLISH_ALIAS_RE.match(raw)
    if alias_match:
        combo = format_alias_name(alias_match.group("english"), alias_match.group("alias"))
        return [combo], ["english_name_with_chinese_alias"], "english_alias_keep_parenthesized"
    if is_valid_english_name(raw):
        return [raw], ["english_name"], "english_name"
    return [], [], ""


def extract_english_name_from_mixed_text(text: str) -> tuple[list[str], list[str], str]:
    raw = text.strip()
    whole_names, whole_risks, whole_rule = extract_english_alias_or_name(raw)
    if whole_names:
        return whole_names, whole_risks, whole_rule
    if not re.search(rf"[{LATIN_CHARS}]", raw):
        return [], [], ""
    en_alias_match = ENGLISH_WITH_CHINESE_ALIAS_ANY_RE.search(raw)
    if en_alias_match:
        combo = format_alias_name(en_alias_match.group("english"), en_alias_match.group("alias"))
        return [combo], ["english_name_with_chinese_alias"], "english_alias_keep_parenthesized"
    cn_alias_match = CHINESE_WITH_ENGLISH_ALIAS_RE.search(raw)
    if cn_alias_match:
        combo = format_alias_name(cn_alias_match.group("alias"), cn_alias_match.group("english"))
        return [combo], ["chinese_name_with_english_alias"], "chinese_alias_keep_parenthesized"
    matches: list[tuple[int, int, str]] = []
    for match in MIXED_ENGLISH_RUN_RE.finditer(raw):
        candidate = match.group(0).replace("、", "")
        if is_valid_english_name(candidate):
            matches.append((match.start(), match.end(), candidate))
    if not matches:
        return [], [], ""
    # Prefer the longest Latin run; use leftmost as tie-breaker. This prevents
    # English internal commas from being treated as multiple people.
    matches.sort(key=lambda item: (len(item[2]), -item[0]), reverse=True)
    return [matches[0][2]], ["english_name"], "mixed_text_english_name"


def clean_candidate_text(text: str) -> str:
    cleaned = text
    cleaned = re.sub(r"\((?:主持工作|拟任|临时负责人|负责人)\)", "", cleaned)
    cleaned = cleaned.replace("先生", "").replace("女士", "")
    for word in ACTION_WORDS:
        if cleaned.startswith(word):
            cleaned = cleaned[len(word):]
    if cleaned.startswith("对") and len(cleaned) >= 3:
        cleaned = cleaned[1:]
    if cleaned[:1] in {"及", "与"} and len(cleaned) >= 3:
        rest = cleaned[1:].strip("的、,，;； ")
        if is_valid_name(rest) or is_simple_chinese_name_shape(rest) or best_prefix_name(rest):
            cleaned = rest
    if cleaned.startswith("核") and len(cleaned) >= 4:
        maybe_name = cleaned[1:].strip("的、,，;； ")
        if is_valid_name(maybe_name) or is_simple_chinese_name_shape(maybe_name):
            cleaned = maybe_name
    if cleaned.endswith("拟") and len(cleaned) >= 3:
        cleaned = cleaned[:-1]
    cleaned = cleaned.replace("同志", "")
    deng_match = DENG_RE.search(cleaned)
    if deng_match:
        before = cleaned[: deng_match.start()].strip("的、,，;； ")
        if is_valid_name(before):
            return before
        after = cleaned[deng_match.end():]
        special_after = bool(re.match(r"^[0-9０-９一二三四五六七八九十人名位同志]*$", cleaned[deng_match.start():]))
        boundary_after = not after or after.startswith(("董事", "理事", "监事", "高级", "任职", "资格"))
        if special_after or boundary_after:
            cleaned = cleaned[: deng_match.start()] + after
    cleaned = cleaned.strip("的、,，;； ")
    return cleaned


def is_institution_only_event_title(title: str) -> bool:
    if not title:
        return True
    if "开业" in title and any(term in title for term in ["高管", "高级管理人员", "任职资格", "任职资"]):
        core = core_interval(title)
        structured_names = [
            name for name in scan_structured_name_candidates(core)
            if name
            and not is_obvious_non_name_candidate(name)
            and (not is_boundary_fragment_candidate(name) or is_contextual_region_person_name(name, title))
        ]
        return not structured_names
    if any(marker in title for marker in INSTITUTION_EVENT_MARKERS):
        if any(marker in title for marker in ["同意", "任职", "任职资格", "任职资", "担任"]):
            return False
        return True
    return False


def is_non_name_title(title: str) -> bool:
    if not title:
        return True
    if is_institution_only_event_title(title):
        return True
    if any(marker in title for marker in PERSON_EVENT_MARKERS):
        return False
    if any(marker in title for marker in INSTITUTION_EVENT_MARKERS):
        return True
    if re.match(r"^关于(?:核准|准予|同意)?[\u3400-\u9fff·]{2,8}的批复$", title):
        return False
    if "批复" in title and "关于" in title:
        return False
    return True


def is_generic_personnel_title(title: str) -> bool:
    core = core_interval(title)
    if not core:
        return False
    work = clean_candidate_text(remove_leading_action(core))
    generic_terms = ["高管人员", "高级管理人员", "董事、监事和高级管理人员", "银行业金融机构高级管理人员"]
    if "开业" in work and any(term in work for term in ["高管", "高级管理人员"]):
        structured_names = [
            name for name in scan_structured_name_candidates(work)
            if not is_obvious_non_name_candidate(name)
        ]
        if not structured_names:
            return True
    if any(term in work for term in generic_terms) and not any(
        name for name in scan_structured_name_candidates(work) if not is_obvious_non_name_candidate(name)
    ):
        return True
    return False


def strip_non_name_leading_blocks(text: str) -> str:
    value = clean_candidate_text(remove_leading_action(text))
    changed = True
    while changed and value:
        changed = False
        value = value.strip("的、,，;； ")
        prefix = longest_boundary_prefix(value)
        if prefix:
            value = value[len(prefix):]
            changed = True
            continue
        for word in EXTRA_LEADING_BLOCKS:
            if value.startswith(word):
                value = value[len(word):]
                changed = True
                break
    return value.strip("的、,，;； ")


def extract_name_before_deng(text: str) -> str:
    match = DENG_RE.search(text)
    if not match:
        return ""
    before = text[: match.start()].strip("的、,，;； ")
    if not before:
        return ""
    parts = [part for part in re.split(r"[、,，;；]|及|与|和", before) if part]
    for part in reversed(parts):
        cleaned = strip_non_name_leading_blocks(part)
        if is_valid_name(cleaned) or is_possible_long_chinese_name(cleaned) or is_simple_chinese_name_shape(cleaned):
            return cleaned
        prefix = best_prefix_name(cleaned)
        if prefix:
            return prefix
        suffix = best_suffix_after_org(cleaned)
        if suffix:
            return suffix
    cleaned_before = strip_non_name_leading_blocks(before)
    if is_valid_name(cleaned_before) or is_possible_long_chinese_name(cleaned_before) or is_simple_chinese_name_shape(cleaned_before):
        return cleaned_before
    return best_prefix_name(cleaned_before) or best_suffix_after_org(cleaned_before)


def core_interval(title: str) -> str:
    end = find_core_end(title)
    if end < 0:
        return ""
    left = title[:end]
    about = left.rfind("关于")
    if about >= 0:
        left = left[about + len("关于"):]
    return left.strip("的、")


def find_core_end(title: str) -> int:
    positions = [title.find(marker) for marker in CORE_END_MARKERS if title.find(marker) >= 0]
    return min(positions) if positions else -1


def remove_leading_action(text: str) -> str:
    changed = True
    value = text
    while changed:
        changed = False
        for word in ACTION_WORDS:
            if value.startswith(word):
                value = value[len(word):]
                changed = True
    return value


def split_multi_names(text: str) -> list[str]:
    clean = clean_candidate_text(remove_leading_action(text))
    parts: list[str] = []
    for punct_part in [part for part in PUNCT_SEPARATOR_RE.split(clean) if part]:
        parts.extend(split_connector_part(punct_part))
    names: list[str] = []
    for part in parts:
        cleaned_part = strip_non_name_leading_blocks(part)
        if (is_valid_name(cleaned_part) or is_possible_long_chinese_name(cleaned_part) or is_simple_chinese_name_shape(cleaned_part)) and not is_obvious_non_name_candidate(cleaned_part):
            names.append(cleaned_part)
            continue
        suffix = best_suffix_after_org(cleaned_part)
        if suffix:
            names.extend([name for name in (suffix.split("、") if "、" in suffix else [suffix]) if not is_obvious_non_name_candidate(name)])
            continue
        after_position = best_name_after_position(cleaned_part)
        if after_position:
            names.extend([name for name in (after_position.split("、") if "、" in after_position else [after_position]) if not is_obvious_non_name_candidate(name)])
            continue
        prefix = best_prefix_name(cleaned_part)
        if prefix and not is_obvious_non_name_candidate(prefix):
            names.append(prefix)
    return names


def split_connector_part(text: str) -> list[str]:
    for connector in ("和", "及", "与"):
        if connector not in text:
            continue
        left, right = text.split(connector, 1)
        left = clean_candidate_text(left)
        right = clean_candidate_text(right)
        left_name = left if is_valid_name(left) else best_prefix_name(left)
        right_name = right if is_valid_name(right) else best_prefix_name(right)
        if left_name and right_name:
            return [left, right]
    return [text]


def has_clear_multi_separator(text: str) -> bool:
    if PUNCT_SEPARATOR_RE.search(text):
        return True
    for connector in ("和", "及", "与"):
        if connector in text and len(split_connector_part(text)) >= 2:
            return True
    return False


def best_prefix_name(text: str) -> str:
    cleaned = clean_candidate_text(remove_leading_action(text))
    candidates: list[tuple[int, int, str]] = []
    if "·" in cleaned[:12]:
        dot_index = cleaned.find("·")
        for end in range(dot_index + 2, min(len(cleaned), dot_index + 9) + 1):
            token = cleaned[:end]
            suffix = cleaned[end:]
            if not is_valid_name(token):
                continue
            if is_obvious_non_name_candidate(token):
                continue
            if token not in ACCEPTED_SIMPLE_NAMES and candidate_absorbs_boundary(token, suffix):
                continue
            score = 70
            if not suffix:
                score += 50
            elif starts_with_org_or_position_boundary(suffix):
                return token
                score += 45
            elif first_org_position_index(suffix) <= 18:
                score += 25
            else:
                continue
            candidates.append((score, end, token))
    for length in (4, 3, 2, 5, 6):
        if len(cleaned) < length:
            continue
        token = cleaned[:length]
        suffix = cleaned[length:]
        if "·" in token:
            continue
        if token.endswith("担") and suffix.startswith("任"):
            continue
        if not is_valid_name(token):
            continue
        if is_obvious_non_name_candidate(token):
            continue
        if token.endswith("云") and suffix.startswith("和农商"):
            continue
        if candidate_is_leading_org_prefix(token, cleaned):
            continue
        if token not in ACCEPTED_SIMPLE_NAMES and candidate_absorbs_boundary(token, suffix):
            continue
        if suffix.startswith(("分行", "支行", "中心支公司", "支公司")) and token[:2] not in COMPOUND_SURNAMES:
            continue
        score = 30
        if name_length(token) == 3:
            score += 18
        elif name_length(token) == 2:
            score += 12
        if token[:2] in COMPOUND_SURNAMES or "·" in token:
            score += 20
        if token in ACCEPTED_SIMPLE_NAMES:
            score += 35
        if not suffix:
            score += 50
        elif starts_with_org_or_position_boundary(suffix):
            score += 45
        elif first_org_position_index(suffix) <= 8:
            score += 30
        elif name_length(token) == 3 and first_org_position_index(suffix) <= 18:
            score += 18
        else:
            continue
        candidates.append((score, length, token))
    if not candidates:
        return ""
    candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return candidates[0][2]


def best_name_before_marker(text: str, marker: str) -> str:
    cleaned = clean_candidate_text(remove_leading_action(text))
    if marker not in cleaned:
        return ""
    before, _, after = cleaned.partition(marker)
    before = clean_candidate_text(before)
    if not before or not after:
        return ""
    if is_usable_name_candidate(before):
        return before
    prefix = best_prefix_name(before)
    if prefix and prefix == before:
        return prefix
    return ""


def best_name_before_ren_action(text: str) -> str:
    cleaned = clean_candidate_text(remove_leading_action(text))
    match = re.match(r"^(?P<name>[\u3400-\u9fff·]{2,8})任(?P<rest>.+)$", cleaned)
    if not match:
        return ""
    rest = match.group("rest")
    if not (starts_with_org_or_position_boundary(rest) or contains_org_word(rest) or contains_position_word(rest)):
        return ""
    raw_name = match.group("name")
    if is_usable_name_candidate(raw_name):
        return raw_name
    prefix = best_prefix_name(raw_name)
    return prefix if prefix and prefix == raw_name else ""


def split_adjacent_simple_names(text: str) -> list[str]:
    cleaned = clean_candidate_text(remove_leading_action(text))
    if not cleaned or PUNCT_SEPARATOR_RE.search(cleaned) or re.search(rf"[{LATIN_CHARS}0-9０-９·()]", cleaned):
        return []
    if contains_org_word(cleaned) or contains_position_word(cleaned) or any(word and word in cleaned for word in NAME_FUNCTION_WORDS):
        return []
    if not (4 <= len(cleaned) <= 8):
        return []
    split_orders = {
        4: [(2, 2)],
        5: [(3, 2), (2, 3)],
        6: [(3, 3), (2, 4), (4, 2)],
        7: [(3, 4), (4, 3)],
        8: [(4, 4), (3, 5), (5, 3)],
    }
    options: list[tuple[int, list[str]]] = []
    for left_len, right_len in split_orders.get(len(cleaned), []):
        left = cleaned[:left_len]
        right = cleaned[left_len:left_len + right_len]
        if left + right != cleaned:
            continue
        if not (is_usable_name_candidate(left) and is_usable_name_candidate(right)):
            continue
        score = 0
        if name_length(left) == 3:
            score += 5
        if name_length(right) == 3:
            score += 5
        if has_valid_surname(left):
            score += 3
        if has_valid_surname(right):
            score += 3
        options.append((score, [left, right]))
    if not options:
        return []
    options.sort(key=lambda item: item[0], reverse=True)
    return options[0][1]


def starts_with_org_or_position_boundary(text: str) -> bool:
    return bool(longest_boundary_prefix(text))


def longest_boundary_prefix(text: str) -> str:
    text = text.lstrip("的")
    if not text:
        return ""
    max_len = min(MAX_BOUNDARY_WORD_LEN, len(text))
    for length in range(max_len, 1, -1):
        if text[:length] in BOUNDARY_WORD_SET:
            return text[:length]
    return ""


def non_name_block_spans(text: str) -> list[tuple[int, int, str]]:
    spans: list[tuple[int, int, str]] = []
    for idx, char in enumerate(text):
        for word in BOUNDARY_WORDS_BY_FIRST.get(char, []):
            end = idx + len(word)
            if end > len(text) or text[idx:end] != word:
                continue
            if not any(existing_start <= idx and end <= existing_end for existing_start, existing_end, _ in spans):
                spans.append((idx, end, word))
    return spans


def token_inside_non_name_block(text: str, start: int, end: int, spans: list[tuple[int, int, str]] | None = None) -> bool:
    spans = spans if spans is not None else non_name_block_spans(text)
    return any(span_start <= start and end <= span_end for span_start, span_end, _ in spans)


def candidate_absorbs_boundary(token: str, suffix: str) -> bool:
    if len(token) <= 2 or not suffix:
        return False
    if token in ACCEPTED_SIMPLE_NAMES or token[:2] in COMPOUND_SURNAMES or "·" in token:
        return False
    for cut in range(1, min(3, len(token) - 1) + 1):
        shorter = token[:-cut]
        shifted_suffix = token[-cut:] + suffix
        if is_valid_name(shorter) and starts_with_org_or_position_boundary(shifted_suffix):
            return True
        if len(token) >= 4 and is_valid_name(shorter) and first_org_position_index(shifted_suffix) <= 4:
            return True
    return False


def first_org_position_index(text: str) -> int:
    text = text.lstrip("的")
    positions = [text.find(word) for word in INSTITUTION_WORDS + POSITION_WORDS if text.find(word) >= 0]
    return min(positions) if positions else 10_000


def find_first_position(text: str) -> int:
    positions = [text.find(word) for word in POSITION_WORDS if text.find(word) >= 0]
    return min(positions) if positions else len(text)


def best_suffix_after_org(text: str) -> str:
    position_start = find_first_position(text)
    before_position = text[:position_start]
    matches: list[tuple[int, int, str]] = []
    for org in INSTITUTION_WORDS:
        start = 0
        while True:
            idx = before_position.find(org, start)
            if idx < 0:
                break
            matches.append((idx, idx + len(org), org))
            start = idx + 1
    if not matches:
        return ""
    matches.sort(key=lambda item: item[1], reverse=True)
    for _, end, _ in matches:
        raw_tail = clean_candidate_text(before_position[end:])
        tail_options = [raw_tail, strip_non_name_leading_blocks(raw_tail)]
        seen_tails: set[str] = set()
        for tail in tail_options:
            if not tail or tail in seen_tails:
                continue
            seen_tails.add(tail)
            if has_clear_multi_separator(tail):
                names = split_multi_names(tail)
                if len(names) >= 2:
                    return "、".join(names)
            if (is_valid_name(tail) or is_simple_chinese_name_shape(tail)) and not is_obvious_non_name_candidate(tail):
                return tail
            if is_possible_long_chinese_name(tail) and not is_obvious_non_name_candidate(tail):
                return tail
            prefix = best_prefix_name(tail)
            if prefix:
                return prefix
    return ""


def best_name_after_position(text: str) -> str:
    matches: list[tuple[int, int, str]] = []
    for word in POSITION_WORDS:
        start = 0
        while True:
            idx = text.find(word, start)
            if idx < 0:
                break
            matches.append((idx, idx + len(word), word))
            start = idx + 1
    matches.sort(key=lambda item: item[1], reverse=True)
    for _, end, _ in matches:
        tail = clean_candidate_text(text[end:])
        if has_clear_multi_separator(tail):
            names = split_multi_names(tail)
            if len(names) >= 2:
                return "、".join(names)
        if (is_valid_name(tail) or is_simple_chinese_name_shape(tail)) and not is_obvious_non_name_candidate(tail):
            return tail
        if is_possible_long_chinese_name(tail) and not is_obvious_non_name_candidate(tail):
            return tail
        prefix = best_prefix_name(tail)
        if prefix:
            return prefix
    return ""


def is_usable_name_candidate(name: str) -> bool:
    return bool(name) and (is_valid_name(name) or is_possible_long_chinese_name(name) or is_simple_chinese_name_shape(name)) and not is_obvious_non_name_candidate(name)


def add_candidate(candidates: list[tuple[int, str, str]], score: int, name: str, rule: str) -> None:
    if not name:
        return
    for token in name.split("、") if "、" in name else [name]:
        cleaned = clean_candidate_text(token)
        if is_usable_name_candidate(cleaned):
            candidates.append((score, cleaned, rule))


def best_explained_prefix_name(text: str) -> str:
    cleaned = clean_candidate_text(remove_leading_action(text))
    if not cleaned or re.search(rf"[{LATIN_CHARS}]", cleaned):
        return ""
    candidates: list[tuple[int, int, str]] = []
    for length in range(min(8, len(cleaned)), 1, -1):
        token = cleaned[:length]
        suffix = cleaned[length:]
        if not suffix:
            continue
        if token.endswith("担") and suffix.startswith("任"):
            continue
        if token_inside_non_name_block(cleaned, 0, length):
            continue
        token_is_name_like = (
            is_valid_name(token)
            or is_simple_chinese_name_shape(token)
            or token in ACCEPTED_SIMPLE_NAMES
            or ("·" in token and is_possible_long_chinese_name(token))
        )
        if not token_is_name_like:
            continue
        if is_obvious_non_name_candidate(token):
            continue
        if candidate_is_leading_org_prefix(token, cleaned):
            continue
        if token not in ACCEPTED_SIMPLE_NAMES and candidate_absorbs_boundary(token, suffix):
            continue
        if not starts_with_org_or_position_boundary(suffix):
            continue
        score = 80
        if token in ACCEPTED_SIMPLE_NAMES:
            score += 80
        if has_valid_surname(token):
            score += 15
        if name_length(token) in (2, 3):
            score += 20
        if name_length(token) == 4 and token not in ACCEPTED_SIMPLE_NAMES and "·" not in token:
            score -= 20
        if name_length(token) >= 5 and token not in ACCEPTED_SIMPLE_NAMES and "·" not in token:
            score -= 80
        candidates.append((score, length, token))
    if not candidates:
        return ""
    candidates.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return candidates[0][2]


def prune_shadowed_candidates(names: list[str]) -> list[str]:
    pruned: list[str] = []
    for name in names:
        if not name or is_obvious_non_name_candidate(name):
            continue
        if any(
            shorter
            and name != shorter
            and name.startswith(shorter)
            and starts_with_org_or_position_boundary(name[len(shorter):])
            for shorter in names
        ):
            continue
        if any(
            name != other
            and other.startswith(name)
            and name_length(other) > name_length(name)
            and not starts_with_org_or_position_boundary(other[len(name):])
            for other in names
        ):
            continue
        if name not in pruned:
            pruned.append(name)
    return prefer_non_boundary_candidates(pruned)


def is_boundary_fragment_candidate(name: str) -> bool:
    if not name or name in ACCEPTED_SIMPLE_NAMES:
        return False
    if name in BOUNDARY_PREFIX_FRAGMENTS:
        return True
    if name in REGION_BOUNDARY_WORDS or name in EXTERNAL_ORG_WORDS or name in ORG_PREFIX_WORDS:
        return True
    if is_fully_explained_by_boundary_blocks(name):
        return True
    prefix = longest_boundary_prefix(name)
    return bool(prefix and name[len(prefix):] in {"银", "农", "商", "支", "分", "行", "社", "局", "司"})


def is_contextual_region_person_name(name: str, title: str) -> bool:
    region_like = is_region_exact_name_allowed(name) or name in REGION_PREFIX_FRAGMENTS
    if not region_like:
        return False
    if name in EXTERNAL_ORG_WORDS or name in INSTITUTION_WORDS or name in ORG_PREFIX_WORDS - REGION_BOUNDARY_WORDS:
        return False
    core = clean_candidate_text(remove_leading_action(core_interval(title)))
    if not core:
        return False
    if core == name:
        return True
    if core.startswith(name):
        suffix = core[len(name):]
        return bool(suffix and (starts_with_org_or_position_boundary(suffix) or contains_org_word(suffix) or contains_position_word(suffix)))
    if core.endswith(name):
        prefix = core[: -len(name)]
        return bool(prefix and (contains_org_word(prefix) or starts_with_org_or_position_boundary(prefix) or first_org_position_index(prefix) < len(prefix)))
    return False


def prefer_non_boundary_candidates(names: list[str]) -> list[str]:
    non_boundary = [name for name in names if not is_boundary_fragment_candidate(name)]
    return non_boundary or names


def final_name_candidate_score(name: str, title: str) -> int:
    if not name:
        return -10_000
    if candidate_is_leading_org_prefix_in_title(name, title):
        return -5_500
    if is_boundary_fragment_candidate(name) or is_fully_explained_by_boundary_blocks(name):
        return -5_000
    if contains_org_word(name) or contains_position_word(name):
        return -4_000
    score = 0
    if name in ACCEPTED_SIMPLE_NAMES:
        score += 120
    if is_valid_english_name(name) or is_english_display_name(name) or is_parenthesized_alias_name(name):
        score += 100
    if is_valid_name(name):
        score += 80
    elif is_simple_chinese_name_shape(name):
        score += 45
    else:
        score -= 40
    length = name_length(name)
    if length == 3:
        score += 18
    elif length == 2:
        score += 14
    elif length == 4:
        score += 4
    elif length >= 5:
        score -= 8
    if "·" in name or name[:2] in COMPOUND_SURNAMES:
        score += 22
    core = core_interval(title)
    idx = core.find(name) if core else title.find(name)
    if idx == 0:
        score += 20
    if idx >= 0:
        suffix = core[idx + len(name):] if core else title[idx + len(name):]
        prefix = core[:idx] if core else title[:idx]
        if starts_with_org_or_position_boundary(suffix):
            score += 18
        if contains_org_word(prefix):
            score += 10
    return score


def title_allows_multiple_names(title: str, module_results: list[ModuleResult]) -> bool:
    core = core_interval(title)
    multi_result = next((res for res in module_results if res.module_name == "multi_person_special"), None)
    if any("adjacent_two_names" in res.matched_rule and len(res.extracted_names) >= 2 for res in module_results):
        return True
    return bool(
        multi_result
        and len(multi_result.extracted_names) >= 2
        and (PUNCT_SEPARATOR_RE.search(core) or DENG_RE.search(title))
    )


def sanitize_candidate_names(names: list[str], title: str, allow_multiple: bool) -> tuple[list[str], list[str]]:
    if not names:
        return [], []
    cleaned: list[str] = []
    removed: list[str] = []
    for name in names:
        if not name:
            continue
        if name in ACCEPTED_SIMPLE_NAMES:
            cleaned.append(name)
            continue
        if is_contextual_region_person_name(name, title):
            cleaned.append(name)
            continue
        if candidate_is_leading_org_prefix_in_title(name, title):
            removed.append(name)
            continue
        if is_boundary_fragment_candidate(name) or is_fully_explained_by_boundary_blocks(name):
            removed.append(name)
            continue
        if contains_org_word(name) or contains_position_word(name):
            removed.append(name)
            continue
        if name not in cleaned:
            cleaned.append(name)
    if not cleaned:
        return [], removed
    if allow_multiple:
        return cleaned, removed
    if len(cleaned) == 1:
        return cleaned, removed
    ranked = sorted(cleaned, key=lambda item: final_name_candidate_score(item, title), reverse=True)
    removed.extend([name for name in ranked[1:] if name not in removed])
    return ranked[:1], removed


def sanitize_module_results(title: str, module_results: list[ModuleResult]) -> None:
    allow_multiple = title_allows_multiple_names(title, module_results)
    for res in module_results:
        module_allow_multiple = True
        sanitized, removed = sanitize_candidate_names(res.extracted_names, title, module_allow_multiple)
        if removed:
            res.risk_flags.append("org_or_region_candidate_removed")
            res.explanation = (res.explanation + f" 已剔除机构/地名候选: {'、'.join(removed)}。").strip()
        res.extracted_names = sanitized
    if not allow_multiple:
        all_names: list[str] = []
        for res in module_results:
            all_names.extend(res.extracted_names)
        if len(set(all_names)) <= 1:
            return
        ranked = sorted(
            set(all_names),
            key=lambda item: final_name_candidate_score(item, title)
            + max(
                (
                    150 if res.module_name == "strict_template" else
                    140 if res.module_name == "strip_org_position" else
                    30 if res.module_name == "multi_person_special" else
                    -25
                )
                for res in module_results
                if item in res.extracted_names
            ),
            reverse=True,
        )
        keep = ranked[0] if ranked else ""
        for res in module_results:
            if len(res.extracted_names) > 1 or (res.extracted_names and res.extracted_names[0] != keep):
                removed = [name for name in res.extracted_names if name != keep]
                if removed:
                    res.risk_flags.append("single_name_prior_applied")
                    res.explanation = (res.explanation + f" 非明确多人标题，仅保留最高姓名候选: {keep}。").strip()
                res.extracted_names = [keep] if keep in res.extracted_names else []


def split_event_segments(text: str) -> list[str]:
    work = clean_candidate_text(remove_leading_action(text))
    pieces = re.split(r"开业及|开业和|升格、更名及|升格及|更名及", work)
    return [piece for piece in pieces if piece]


def scan_structured_name_candidates(text: str) -> list[str]:
    work = clean_candidate_text(remove_leading_action(text))
    if not work:
        return []
    before_danren = best_name_before_marker(work, "担任")
    if before_danren:
        return [before_danren]
    candidates: list[tuple[int, str, str]] = []
    english_names, _, _ = extract_english_name_from_mixed_text(work)
    for name in english_names:
        add_candidate(candidates, 120, name, "structured_english_alias")

    before_deng = extract_name_before_deng(work)
    add_candidate(candidates, 112, before_deng, "structured_before_deng")

    for segment in [work] + split_event_segments(work):
        add_candidate(candidates, 130, best_name_before_marker(segment, "担任"), "structured_before_danren")
        add_candidate(candidates, 128, best_name_before_ren_action(segment), "structured_before_ren_action")
        add_candidate(candidates, 119, best_suffix_after_org(segment), "structured_after_org")
        add_candidate(candidates, 116, best_explained_prefix_name(segment), "structured_explained_prefix")
        add_candidate(candidates, 105, best_name_after_position(segment), "structured_after_position")
        prefix_name = best_prefix_name(segment)
        add_candidate(candidates, 124 if "·" in prefix_name else 96, prefix_name, "structured_prefix")

        stripped = strip_non_name_leading_blocks(segment)
        add_candidate(candidates, 92, best_prefix_name(stripped), "structured_prefix_after_strip")
        if is_usable_name_candidate(stripped):
            add_candidate(candidates, 90, stripped, "structured_stripped_is_name")

    if not candidates:
        return []
    best_by_name: dict[str, tuple[int, str]] = {}
    for score, name, rule in candidates:
        idx = work.find(name)
        if idx >= 0 and name not in ACCEPTED_SIMPLE_NAMES and candidate_absorbs_boundary(name, work[idx + len(name):]):
            continue
        if name not in best_by_name or score > best_by_name[name][0]:
            best_by_name[name] = (score, rule)
    ranked = sorted(((score, name, rule) for name, (score, rule) in best_by_name.items()), key=lambda item: (-item[0], item[1]))
    best_score = ranked[0][0]
    return prune_shadowed_candidates([name for score, name, _ in ranked if score >= best_score - 10])[:4]


def extract_by_strict_template(title: str) -> ModuleResult:
    result = ModuleResult(module_name="strict_template")
    if "开业" in title and not any(marker in title for marker in PERSON_EVENT_MARKERS):
        result.explanation = "开业批复不属于人事任职姓名抽取场景。"
        return result
    if not title or ("批复" not in title and "通知" not in title):
        result.explanation = "标题缺少批复或通知，严格模板不处理。"
        return result

    patterns = [
        ("about_cancel_license_notice", r"^关于注销(?P<x>.+?)任职资格行政许可的?通知$"),
        ("about_cancel_license", r"^关于注销(?P<x>.+?)任职资格的?通知$"),
        ("about_not_approve_name", r"^关于不予核准(?P<x>.+?)任职资格(?:核准|审核|审查)?的?批复$"),
        ("about_approve_name", r"^关于核准(?P<x>.+?)(?:任职资格申请|任职资格|任职资|职资格|拟任资格|任职)(?:核准|审核|审查|申请)?的?批复$"),
        ("about_revoke_name", r"^关于撤销(?P<x>.+?)任职资格的?批复$"),
        ("about_cancel_name", r"^关于取消(?P<x>.+?)任职资格的?批复$"),
        ("about_name_qualification", r"^关于(?P<x>.+?)(?:任职资格申请|任职资格|任职资|职资格|拟任资格|任职)(?:核准|审核|审查|申请)?的?批复$"),
        ("about_approve_simple", r"^关于核准(?P<x>[\u3400-\u9fff·]{2,8})的?批复$"),
    ]
    for rule_name, pattern in patterns:
        matched = re.match(pattern, title)
        if not matched:
            continue
        raw_before_clean = matched.group("x")
        if "等" in raw_before_clean:
            result.risk_flags.append("strict_template_rejected_non_name_context")
            result.explanation = f"严格模板命中 {rule_name}，但候选含等字结构。"
            continue
        raw = clean_candidate_text(raw_before_clean)
        if not raw:
            continue
        english_names, english_risks, english_rule = extract_english_name_from_mixed_text(raw)
        if english_names:
            result.extracted_names = english_names
            result.confidence_level = "medium"
            result.matched_rule = f"{rule_name}:{english_rule}"
            result.risk_flags.extend(english_risks)
            result.explanation = "严格模板中识别到英文名或英文名括号中文别名。"
            return result
        if "同志" in raw_before_clean and is_simple_person_template_name(raw, allow_one_char_tongzhi=True):
            result.extracted_names = [raw]
            result.confidence_level = "medium" if name_length(raw) == 1 else "high"
            result.matched_rule = f"{rule_name}:tongzhi_simple_name"
            if name_length(raw) == 1:
                result.risk_flags.append("one_char_name")
            result.explanation = "严格模板同志结构中识别到简单姓名。"
            return result
        if is_simple_person_template_name(raw):
            result.extracted_names = [raw]
            result.confidence_level = "high"
            result.matched_rule = f"{rule_name}:simple_person_template"
            if raw in REGION_BOUNDARY_WORDS or raw in REGION_PROVINCE_WORDS or raw in ORG_PREFIX_WORDS:
                result.risk_flags.append("region_name_overlap")
            result.explanation = "严格模板核心区间为简单人事标题姓名；地名同形只标记风险，不否决。"
            return result
        if contains_org_word(raw) or contains_position_word(raw):
            structured = scan_structured_name_candidates(raw)
            if len(structured) == 1:
                result.extracted_names = structured
                result.confidence_level = "medium"
                result.matched_rule = f"{rule_name}:structured_core"
                result.risk_flags.append("strict_template_structured_non_name_context")
                result.explanation = "严格模板核心区间含机构/职位词，按词块解释得到单一姓名。"
                return result
            result.risk_flags.append("strict_template_rejected_non_name_context")
            result.explanation = f"严格模板命中 {rule_name}，但候选含机构/职位/功能词。"
            continue
        adjacent_names = split_adjacent_simple_names(raw)
        if len(adjacent_names) >= 2:
            result.extracted_names = adjacent_names
            result.confidence_level = "medium"
            result.matched_rule = f"{rule_name}:adjacent_two_names"
            result.risk_flags.append("adjacent_names_without_separator")
            result.explanation = "严格模板核心区间疑似两个无分隔符连续姓名，按 2 人结构拆分。"
            return result
        names = split_multi_names(raw) if SEPARATOR_RE.search(raw) else ([raw] if is_valid_name(raw) else [])
        if names and all(is_valid_name(name) for name in names):
            result.extracted_names = names
            result.confidence_level = "high"
            result.matched_rule = rule_name
            result.explanation = "严格模板中 X 片段全部通过姓名校验。"
            return result
        if is_simple_chinese_name_shape(raw):
            result.extracted_names = [raw]
            result.confidence_level = "medium"
            result.matched_rule = f"{rule_name}:simple_core_uncommon_surname"
            result.risk_flags.append("simple_title_uncommon_surname")
            result.explanation = "严格模板核心区间是简单 2-4 字中文片段，虽未命中常见姓氏仍按简单标题候选输出。"
            return result
        result.risk_flags.append("strict_template_candidate_invalid")
        result.explanation = f"严格模板命中 {rule_name}，但候选未通过姓名校验: {raw}"

    if not result.explanation:
        result.explanation = "未命中严格模板。"
    return result


def get_key_intervals(title: str) -> list[tuple[str, str]]:
    end = find_core_end(title)
    if end < 0:
        return []
    intervals: list[tuple[str, str]] = []
    starts = ["不予核准", "注销", "核准", "准予", "撤销", "取消", "关于"]
    for start_word in starts:
        idx = title.rfind(start_word, 0, end)
        if idx >= 0:
            intervals.append((f"{start_word}_to_core_end", title[idx + len(start_word):end].strip("的、")))
    if not intervals:
        intervals.append(("title_start_to_core_end", title[:end].strip("的、")))
    seen: set[str] = set()
    deduped: list[tuple[str, str]] = []
    for label, interval in intervals:
        if interval and interval not in seen:
            deduped.append((label, interval))
            seen.add(interval)
    return deduped


def score_scan_candidate(name: str, interval: str, start: int, end: int) -> int:
    suffix = interval[end:]
    prefix = interval[:start]
    score = 0
    if "·" in name or name[:2] in COMPOUND_SURNAMES:
        score += 60
    if name in ACCEPTED_SIMPLE_NAMES:
        score += 55
    if name_length(name) == 3:
        score += 45
    elif name_length(name) == 2:
        score += 35
    elif name_length(name) == 4:
        score += 20
    else:
        score += 10
    if start == 0:
        score += 25
    if contains_org_word(prefix) and start >= 2:
        score += 25
    if starts_with_org_or_position_boundary(suffix):
        score += 20
    if first_org_position_index(suffix) <= 6:
        score += 12
    if prefix and not contains_org_word(prefix) and start > 0:
        score -= 20
    return score


def extract_by_surname_scan(title: str) -> ModuleResult:
    result = ModuleResult(module_name="surname_scan")
    intervals = get_key_intervals(title)
    if not intervals:
        result.explanation = "标题无任职资格关键区间，姓氏扫描不处理。"
        return result

    scored: list[tuple[int, int, str, str]] = []
    for label, interval in intervals:
        interval = clean_candidate_text(remove_leading_action(interval))
        if not interval:
            continue
        locked_spans = non_name_block_spans(interval)
        english_names, english_risks, english_rule = extract_english_name_from_mixed_text(interval)
        if english_names:
            result.extracted_names = english_names
            result.confidence_level = "medium"
            result.matched_rule = f"key_interval_{english_rule}"
            result.risk_flags.extend(english_risks)
            result.explanation = "关键区间整体为英文名或英文名括号中文别名，跳过滑动窗口。"
            return result
        if re.search(rf"[{LATIN_CHARS}]", interval):
            continue
        lengths = [2, 3, 4, 5, 6]
        for start in range(len(interval)):
            for length in lengths:
                end = start + length
                if end > len(interval):
                    continue
                token = interval[start:end]
                if token[:1] in CONNECTOR_WORDS:
                    continue
                if token_inside_non_name_block(interval, start, end, locked_spans):
                    continue
                if "·" in interval[start : min(len(interval), start + 12)]:
                    dot_match = re.match(r"[\u3400-\u9fff]{1,5}·[\u3400-\u9fff]{1,6}", interval[start:])
                    if dot_match:
                        token = dot_match.group(0)
                        end = start + len(token)
                        if token_inside_non_name_block(interval, start, end, locked_spans):
                            continue
                if not is_valid_name(token):
                    continue
                if is_obvious_non_name_candidate(token):
                    continue
                if start > 0 and interval[start - 1] == "公" and token.startswith("司"):
                    continue
                if start == 0 and candidate_is_leading_org_prefix(token, interval):
                    continue
                if token not in ACCEPTED_SIMPLE_NAMES and candidate_absorbs_boundary(token, interval[end:]):
                    continue
                score = score_scan_candidate(token, interval, start, end)
                if score >= 50:
                    scored.append((score, start, token, label))

    if not scored:
        result.explanation = "关键区间扫描未产生有效姓名候选。"
        return result

    best_score = max(item[0] for item in scored)
    top = [item for item in scored if item[0] >= best_score - 6]
    top.sort(key=lambda item: (-item[0], item[1], -name_length(item[2])))
    names: list[str] = []
    for _, _, token, _ in top:
        if token not in names:
            names.append(token)
    names = prefer_non_boundary_candidates(names)
    if len(names) > 4:
        names = names[:4]
    result.extracted_names = names
    result.confidence_level = "medium" if len(names) == 1 else "low"
    result.matched_rule = "sliding_window_surname_scan"
    if len(names) > 1:
        result.risk_flags.append("multiple_candidates")
    result.explanation = f"在关键区间滑动窗口扫描，最高分 {best_score}。"
    return result


def extract_by_strip_org_position(title: str) -> ModuleResult:
    result = ModuleResult(module_name="strip_org_position")
    core = core_interval(title)
    if not core:
        result.explanation = "标题无关于至任职资格核心区间。"
        return result
    work = clean_candidate_text(remove_leading_action(core))
    if not work:
        result.explanation = "核心区间清理后为空。"
        return result

    candidates: list[tuple[int, str, str]] = []
    english_names, english_risks, english_rule = extract_english_name_from_mixed_text(work)
    if english_names:
        result.extracted_names = english_names
        result.confidence_level = "medium"
        result.matched_rule = english_rule
        result.risk_flags.extend(english_risks)
        result.explanation = "核心区间整体为英文名或英文名括号中文别名。"
        return result

    structured_names = scan_structured_name_candidates(work)
    for structured_name in structured_names:
        candidates.append((110, structured_name, "structured_subject_block_scan"))

    if is_valid_name(work):
        candidates.append((95, work, "core_is_name"))

    prefix = best_prefix_name(work)
    if prefix:
        suffix = work[len(prefix):]
        score = 70
        if starts_with_org_or_position_boundary(suffix):
            score += 20
        if first_org_position_index(suffix) <= 8:
            score += 10
        if name_length(prefix) == 3:
            score += 6
        candidates.append((score, prefix, "name_before_org_position"))

    suffix_name = best_suffix_after_org(work)
    if suffix_name:
        score = 88 + (6 if name_length(suffix_name) == 3 else 0)
        candidates.append((score, suffix_name, "name_after_org_before_position"))

    after_position_name = best_name_after_position(work)
    if after_position_name:
        score = 92 + (6 if name_length(after_position_name) == 3 else 0)
        candidates.append((score, after_position_name, "name_after_position"))

    before_position = work[:find_first_position(work)]
    if is_valid_name(before_position):
        candidates.append((82, before_position, "before_position_is_name"))

    if not candidates:
        result.explanation = "机构/职位剥离未找到通过校验的姓名。"
        return result

    candidates.sort(key=lambda item: (item[0], name_length(item[1])), reverse=True)
    best_score = candidates[0][0]
    top = [item for item in candidates if item[0] >= best_score - 8]
    names: list[str] = []
    rules: list[str] = []
    for _, name, rule in top:
        expanded_names = name.split("、") if "、" in name else [name]
        for expanded_name in expanded_names:
            if not is_obvious_non_name_candidate(expanded_name) and expanded_name not in names:
                names.append(expanded_name)
                rules.append(rule)
    names = prefer_non_boundary_candidates(names)

    result.extracted_names = names[:2]
    result.confidence_level = "medium" if len(result.extracted_names) == 1 else "low"
    result.matched_rule = "|".join(rules[:2])
    if len(result.extracted_names) > 1:
        result.risk_flags.append("boundary_uncertain")
        result.risk_flags.append("multiple_candidates")
    if contains_org_word(work) and len(result.extracted_names) == 1:
        result.risk_flags.append("org_name_concatenated")
    if contains_position_word(work) and len(result.extracted_names) == 1:
        result.risk_flags.append("position_name_concatenated")
    result.explanation = "在核心区间内依据机构词、职位词及边界剥离姓名。"
    return result


def extract_by_multi_person_special(title: str) -> ModuleResult:
    result = ModuleResult(module_name="multi_person_special")
    core = core_interval(title)
    if not core:
        result.explanation = "标题无多人专用关键区间。"
        return result
    work = clean_candidate_text(remove_leading_action(core))
    english_names, english_risks, english_rule = extract_english_name_from_mixed_text(work)
    if english_names:
        result.extracted_names = english_names
        result.confidence_level = "medium"
        result.matched_rule = english_rule
        result.risk_flags.extend(english_risks)
        result.explanation = "含英文名结构，按英文姓名专用规则处理，不按多人分隔符拆分。"
        return result
    has_multi = has_clear_multi_separator(work)
    has_special = bool(has_multi or DENG_RE.search(core) or "同志" in core)
    if not has_special:
        result.explanation = "不含多人连接符、等或同志。"
        return result

    risk_flags: list[str] = []
    if "同志" in core:
        risk_flags.append("contains_tongzhi")
    deng_match = DENG_RE.search(core)
    explicit_count: int | None = None
    if deng_match:
        risk_flags.append("contains_deng")
        if deng_match.group(1):
            explicit_count = chinese_number_to_int(deng_match.group(1))

    before_deng_name = extract_name_before_deng(work) if deng_match else ""
    if before_deng_name:
        names = [before_deng_name]
    elif has_multi:
        names = split_multi_names(work)
    else:
        org_suffix_name = best_suffix_after_org(work) if deng_match else ""
        name = org_suffix_name or best_prefix_name(work) or (work if is_valid_name(work) else "")
        names = [name] if name else []

    if explicit_count and names and len(names) < explicit_count:
        risk_flags.append("possible_unlisted_persons")
    if has_multi and len(names) <= 1:
        risk_flags.append("multi_separator_but_single_name")
    if not names:
        result.risk_flags = risk_flags + ["special_structure_unresolved"]
        result.explanation = "含特殊结构但无法稳定识别并列姓名边界。"
        return result

    result.extracted_names = names
    result.confidence_level = "medium" if len(names) >= 1 else "none"
    result.matched_rule = "multi_person_deng_tongzhi"
    result.risk_flags = risk_flags
    result.explanation = "按多人、等字或同志专用规则清理功能词后提取。"
    return result


def chinese_number_to_int(text: str) -> int | None:
    if not text:
        return None
    normalized = unicodedata.normalize("NFKC", text)
    if normalized.isdigit():
        return int(normalized)
    values = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    if normalized in values:
        return values[normalized]
    if "十" in normalized:
        left, _, right = normalized.partition("十")
        tens = values.get(left, 1) if left else 1
        ones = values.get(right, 0) if right else 0
        return tens * 10 + ones
    return None


def all_names_valid(names: list[str]) -> bool:
    return bool(names) and all(is_valid_name(name) for name in names)


def choose_highest_confidence(module_results: list[ModuleResult]) -> ModuleResult | None:
    ranking = {"high": 4, "medium_high": 3, "medium": 2, "low": 1, "none": 0}
    non_empty = [res for res in module_results if res.extracted_names]
    if not non_empty:
        return None
    non_empty.sort(key=lambda res: (ranking.get(res.confidence_level, 0), res.module_name == "strip_org_position", res.module_name == "strict_template"), reverse=True)
    return non_empty[0]


def fuse_module_results(module_results: list[ModuleResult], title: str) -> FusionResult:
    fusion = FusionResult()
    non_empty = [res for res in module_results if res.extracted_names]
    if not non_empty:
        if not any(marker in title for marker in PERSON_EVENT_MARKERS):
            fusion.final_names = []
            fusion.final_confidence = "none"
            fusion.explanation = "所有模块为空，标题疑似为机构事项或无明确姓名。"
        else:
            fusion.final_confidence = "none"
            fusion.risk_flags.append("empty_but_suspicious")
            fusion.explanation = "所有模块为空，但标题包含人事任职线索，需人工核查。"
        return fusion

    key_counter = Counter(res.key() for res in non_empty)
    best_key, agreement = key_counter.most_common(1)[0]
    fusion.module_agreement_count = agreement
    unique_keys = set(key_counter)
    core_text_for_superset = core_interval(title)

    multi_result = next((res for res in module_results if res.module_name == "multi_person_special" and len(res.extracted_names) >= 2), None)
    if multi_result and has_clear_multi_separator(core_text_for_superset):
        fusion.final_names = list(multi_result.extracted_names)
        fusion.final_confidence = "medium"
        fusion.trigger_rules.append("explicit_punctuation_multi_person")
        fusion.explanation = "标题含明确顿号/逗号多人结构，多人专用模块解析出两个及以上姓名，优先按多人结果输出。"
        if len(unique_keys) > 1:
            fusion.conflict_type = "module_conflict_resolved_by_multi_person"
            fusion.risk_flags.append("module_conflict")
        return fusion

    adjacent_result = next(
        (
            res for res in module_results
            if res.module_name == "strict_template"
            and "adjacent_two_names" in res.matched_rule
            and len(res.extracted_names) >= 2
        ),
        None,
    )
    if adjacent_result:
        fusion.final_names = list(adjacent_result.extracted_names)
        fusion.final_confidence = "medium"
        fusion.trigger_rules.append("strict_template_adjacent_two_names")
        fusion.risk_flags.append("adjacent_names_without_separator")
        fusion.explanation = "严格模板识别到无分隔符连续双姓名，优先输出拆分结果并进入复核。"
        if len(unique_keys) > 1:
            fusion.conflict_type = "module_conflict_resolved_by_adjacent_names"
            fusion.risk_flags.append("module_conflict")
        return fusion

    containment_choice = choose_confirmed_containing_name(non_empty)
    if containment_choice:
        fusion.final_names = [containment_choice]
        fusion.final_confidence = "medium"
        fusion.conflict_type = "module_conflict_resolved_by_confirmed_containment"
        fusion.risk_flags.append("module_conflict")
        fusion.trigger_rules.append("confirmed_name_contains_short_candidate")
        fusion.explanation = "模块结果存在长短候选冲突，已确认长姓名包含短候选，按长姓名输出并进入人工核查。"
        return fusion

    if agreement >= 2:
        fusion.final_names = list(best_key)
        fusion.final_confidence = "high"
        fusion.trigger_rules.append("two_or_more_modules_agree")
        fusion.explanation = f"{agreement} 个模块结果完全一致。"
        if len(unique_keys) > 1:
            fusion.conflict_type = "module_conflict_resolved_by_vote"
            fusion.risk_flags.append("module_conflict")
        return fusion

    if len(non_empty) == 1:
        only = non_empty[0]
        fusion.final_names = list(only.extracted_names)
        fusion.single_module_hit = True
        fusion.trigger_rules.append(f"single_module_hit:{only.module_name}")
        if only.module_name == "strict_template" and all_names_valid(only.extracted_names):
            simple_lengths = all(name_length(name) in (2, 3) for name in only.extracted_names)
            if simple_lengths:
                fusion.final_confidence = "medium_high"
                fusion.explanation = "仅严格模板命中，候选通过简单姓名校验。"
            else:
                fusion.final_confidence = "medium"
                fusion.risk_flags.append("strict_template_complex_name")
                fusion.explanation = "仅严格模板命中，但姓名长度或结构复杂。"
        elif only.module_name == "strict_template" and "simple_title_uncommon_surname" in only.risk_flags:
            fusion.final_confidence = "medium"
            fusion.risk_flags.append("simple_title_uncommon_surname")
            fusion.explanation = "仅严格模板简单标题命中，但姓氏不在常见姓表，进入人工核查。"
        elif only.module_name in {"surname_scan", "strip_org_position"}:
            fusion.final_confidence = only.confidence_level if only.confidence_level != "none" else "low"
            fusion.risk_flags.append("single_low_reliability_module")
            fusion.explanation = "仅姓氏扫描或机构职位剥离模块命中，测试阶段进入人工核查。"
        else:
            fusion.final_confidence = only.confidence_level if only.confidence_level != "none" else "low"
            fusion.risk_flags.append("single_special_module")
            fusion.explanation = "仅多人/等/同志专用模块命中，进入人工核查。"
        return fusion

    chosen = choose_highest_confidence(module_results)
    if chosen:
        fusion.final_names = list(chosen.extracted_names)
        fusion.final_confidence = chosen.confidence_level if chosen.confidence_level != "none" else "low"
        fusion.conflict_type = "module_conflict_unresolved"
        fusion.risk_flags.append("module_conflict")
        fusion.trigger_rules.append(f"fallback_highest_confidence:{chosen.module_name}")
        fusion.explanation = "多个模块结果不一致，暂按最高置信模块候选输出并进入人工核查。"
    return fusion


def choose_confirmed_containing_name(module_results: list[ModuleResult]) -> str:
    single_names = [
        res.extracted_names[0]
        for res in module_results
        if len(res.extracted_names) == 1 and res.extracted_names[0]
    ]
    if len(set(single_names)) <= 1:
        return ""
    confirmed = [
        name for name in set(single_names)
        if name in ACCEPTED_SIMPLE_NAMES and name_length(name) >= 4
    ]
    confirmed.sort(key=name_length, reverse=True)
    for candidate in confirmed:
        if any(other != candidate and other in candidate for other in single_names):
            return candidate
    return ""


def calculate_name_lengths(names: list[str]) -> str:
    if not names:
        return "0"
    # 含“·”姓名按去掉“·”后的汉字数量计算。
    return "、".join(str(name_length(name)) for name in names if name)


def detect_risk(title: str, final_names: list[str], module_results: list[ModuleResult], fusion_result: FusionResult) -> dict[str, Any]:
    risks: list[str] = list(fusion_result.risk_flags)
    notes: list[str] = []
    trigger_rules: list[str] = list(fusion_result.trigger_rules)

    module_risks = []
    for res in module_results:
        module_risks.extend(res.risk_flags)
    risks.extend(module_risks)

    normalized_names = final_names
    title_classified_without_name = "title_type_without_explicit_name" in trigger_rules
    if (
        not normalized_names
        and any(marker in title for marker in PERSON_EVENT_MARKERS)
        and not title_classified_without_name
    ):
        risks.append("empty_but_suspicious")
        notes.append("标题包含人事任职线索但最终姓名为空。")
    if fusion_result.single_module_hit:
        risks.append("single_module_hit")
    if fusion_result.conflict_type:
        risks.append(fusion_result.conflict_type)
    if DENG_RE.search(title):
        risks.append("contains_deng")
    if "同志" in title and fusion_result.module_agreement_count < 2:
        risks.append("contains_tongzhi_without_agreement")
    if has_clear_multi_separator(core_interval(title)):
        risks.append("contains_multi_separator")

    for name in normalized_names:
        length = name_length(name)
        if is_valid_english_name(name) or is_english_display_name(name) or is_parenthesized_alias_name(name):
            risks.append("english_name")
            continue
        if length == 1:
            risks.append("one_char_name")
        if length == 4:
            risks.append("four_char_name")
        if length >= 5:
            risks.append("five_or_more_char_name")
        if "·" in name:
            risks.append("middle_dot_name")
        if contains_position_word(name):
            risks.append("final_contains_position_word")
        if contains_org_word(name):
            risks.append("final_contains_org_word")
        if not has_valid_surname(name):
            risks.append("invalid_surname")

    core = core_interval(title)
    if core and contains_org_word(core) and normalized_names:
        risks.append("org_name_concatenated")
    if any("multiple_candidates" in res.risk_flags for res in module_results):
        risks.append("multiple_candidates")

    if normalized_names and not re.match(r"^关于.+(?:任职资格|任职资|任职|资格核准).*(?:批复|通知)$", title):
        risks.append("non_standard_title_structure")

    unique_risks = sorted(set(risks))
    if "module_conflict" in unique_risks:
        notes.append("模块结果存在不一致，需要人工确认最终候选。")
    if "org_name_concatenated" in unique_risks:
        notes.append("标题中机构名与姓名连写，重点核查姓名边界。")
    if "contains_deng" in unique_risks:
        notes.append("标题含“等”，可能存在未列明人员。")
    if "single_low_reliability_module" in unique_risks:
        notes.append("只有扫描/剥离类模块命中，不应自动确认。")
    if not notes and unique_risks:
        notes.append("触发测试阶段高风险规则，建议人工复核。")

    return {
        "is_high_risk": bool(unique_risks),
        "risk_types": unique_risks,
        "risk_explanation": "；".join(notes),
        "trigger_rules": sorted(set(trigger_rules + [res.matched_rule for res in module_results if res.matched_rule])),
        "review_focus": suggest_review_focus(unique_risks),
    }


def suggest_review_focus(risk_types: list[str]) -> str:
    if not risk_types:
        return ""
    focus: list[str] = []
    if any(item in risk_types for item in ["module_conflict", "module_conflict_unresolved", "module_conflict_resolved_by_vote"]):
        focus.append("核对四个模块候选差异")
    if "org_name_concatenated" in risk_types:
        focus.append("核对机构名与姓名边界")
    if "contains_deng" in risk_types:
        focus.append("核对等字后是否存在未列明人员")
    if "multiple_candidates" in risk_types:
        focus.append("核对多个候选中哪个是真实姓名")
    if any(item in risk_types for item in ["four_char_name", "five_or_more_char_name", "middle_dot_name"]):
        focus.append("核对姓名字数和少数民族/复姓情况")
    if any(item in risk_types for item in ["final_contains_position_word", "final_contains_org_word"]):
        focus.append("核对最终结果是否残留机构或职位词")
    if not focus:
        focus.append("人工确认标题语义与最终姓名一致")
    return "；".join(focus)


def process_row(title_value: Any) -> tuple[str, list[ModuleResult], FusionResult, dict[str, Any]]:
    title = normalize_title(title_value)
    if is_non_name_title(title) or is_generic_personnel_title(title):
        module_results = [
            ModuleResult(module_name="strict_template", explanation="标题类型判定为不含明确姓名。"),
            ModuleResult(module_name="surname_scan", explanation="标题类型判定为不含明确姓名。"),
            ModuleResult(module_name="strip_org_position", explanation="标题类型判定为不含明确姓名。"),
            ModuleResult(module_name="multi_person_special", explanation="标题类型判定为不含明确姓名。"),
        ]
        fusion = FusionResult(
            final_names=[],
            final_confidence="none",
            trigger_rules=["title_type_without_explicit_name"],
            explanation="标题类型为非任职资格姓名抽取场景，或仅含泛称人员而无明确姓名。",
        )
        risk = detect_risk(title, fusion.final_names, module_results, fusion)
        return title, module_results, fusion, risk
    module_results = [
        extract_by_strict_template(title),
        extract_by_surname_scan(title),
        extract_by_strip_org_position(title),
        extract_by_multi_person_special(title),
    ]
    sanitize_module_results(title, module_results)
    fusion = fuse_module_results(module_results, title)
    risk = detect_risk(title, fusion.final_names, module_results, fusion)
    return title, module_results, fusion, risk


def build_detail_row(original_index: int, raw_title: Any, normalized_title: str, module_results: list[ModuleResult], fusion: FusionResult, risk: dict[str, Any]) -> dict[str, Any]:
    by_name = {res.module_name: res for res in module_results}
    return {
        "原始行号": original_index + 2,
        "标题": raw_title,
        "标准化标题": normalized_title,
        "模块A提取结果": by_name["strict_template"].text(),
        "模块B提取结果": by_name["surname_scan"].text(),
        "模块C提取结果": by_name["strip_org_position"].text(),
        "模块D提取结果": by_name["multi_person_special"].text(),
        "模块A置信度": by_name["strict_template"].confidence_level,
        "模块B置信度": by_name["surname_scan"].confidence_level,
        "模块C置信度": by_name["strip_org_position"].confidence_level,
        "模块D置信度": by_name["multi_person_special"].confidence_level,
        "模块A规则": by_name["strict_template"].matched_rule,
        "模块B规则": by_name["surname_scan"].matched_rule,
        "模块C规则": by_name["strip_org_position"].matched_rule,
        "模块D规则": by_name["multi_person_special"].matched_rule,
        "模块A风险": "、".join(by_name["strict_template"].risk_flags),
        "模块B风险": "、".join(by_name["surname_scan"].risk_flags),
        "模块C风险": "、".join(by_name["strip_org_position"].risk_flags),
        "模块D风险": "、".join(by_name["multi_person_special"].risk_flags),
        "模块A说明": by_name["strict_template"].explanation,
        "模块B说明": by_name["surname_scan"].explanation,
        "模块C说明": by_name["strip_org_position"].explanation,
        "模块D说明": by_name["multi_person_special"].explanation,
        "最终融合结果": fusion.text(),
        "姓名字数": calculate_name_lengths(fusion.final_names),
        "最终置信度": fusion.final_confidence,
        "冲突类型": fusion.conflict_type,
        "风险类型": "、".join(risk["risk_types"]),
        "风险说明": risk["risk_explanation"],
        "触发规则": "、".join(risk["trigger_rules"]),
        "建议人工核查重点": risk["review_focus"],
    }


def needs_codex_review(detail_row: dict[str, Any]) -> bool:
    confidence = str(detail_row.get("最终置信度", "") or "")
    return confidence in {"none", "low", "medium"}


def codex_review_reason(row: pd.Series) -> str:
    reasons: list[str] = []
    confidence = str(row.get("最终置信度", "") or "")
    risk_text = str(row.get("风险类型", "") or "")
    final_name = str(row.get("最终融合结果", "") or "")
    title = str(row.get("标准化标题", "") or "")
    if confidence in {"none", "low", "medium"}:
        reasons.append(f"脚本置信度为 {confidence}")
    if not final_name and any(marker in title for marker in PERSON_EVENT_MARKERS):
        reasons.append("任职类标题但脚本为空")
    if "org_or_region_candidate_removed" in risk_text:
        reasons.append("存在地名/机构同形候选被保护层处理")
    if "module_conflict" in risk_text:
        reasons.append("模块冲突")
    if "multiple_candidates" in risk_text:
        reasons.append("多候选")
    if "four_char_name" in risk_text or "five_or_more_char_name" in risk_text:
        reasons.append("姓名长度复杂")
    if "contains_deng" in risk_text:
        reasons.append("含等字")
    if not reasons:
        reasons.append("触发人工智能复核保护规则")
    return "；".join(dict.fromkeys(reasons))


def build_codex_review_df(detail_df: pd.DataFrame, output_prefix: str) -> pd.DataFrame:
    if detail_df.empty:
        return pd.DataFrame()
    mask = detail_df.apply(lambda row: needs_codex_review(row.to_dict()), axis=1)
    selected = detail_df[mask].copy()
    if selected.empty:
        return pd.DataFrame()
    selected["Codex复核原因"] = selected.apply(codex_review_reason, axis=1)
    selected["Codex判断姓名"] = ""
    selected["Codex姓名字数"] = ""
    selected["Codex判断"] = ""
    selected["Codex理由"] = ""
    selected["Codex是否覆盖脚本"] = ""
    selected["规则版本"] = output_prefix
    columns = [
        "原始行号",
        "标题",
        "标准化标题",
        "最终融合结果",
        "姓名字数",
        "最终置信度",
        "风险类型",
        "冲突类型",
        "模块A提取结果",
        "模块B提取结果",
        "模块C提取结果",
        "模块D提取结果",
        "模块A说明",
        "模块B说明",
        "模块C说明",
        "模块D说明",
        "建议人工核查重点",
        "Codex复核原因",
        "Codex判断姓名",
        "Codex姓名字数",
        "Codex判断",
        "Codex理由",
        "Codex是否覆盖脚本",
        "规则版本",
    ]
    return selected[columns]


def save_result_workbook(input_path: Path, output_path: Path, extracted_names: list[str], name_lengths: list[str]) -> None:
    shutil.copy2(input_path, output_path)
    wb = load_workbook(output_path)
    ws = wb.worksheets[0]
    max_col = ws.max_column
    ws.cell(row=1, column=max_col + 1, value=EXTRACTED_NAME_COL)
    ws.cell(row=1, column=max_col + 2, value=NAME_LENGTH_COL)
    for idx, (name, length) in enumerate(zip(extracted_names, name_lengths), start=2):
        ws.cell(row=idx, column=max_col + 1, value=name)
        ws.cell(row=idx, column=max_col + 2, value=length)
    wb.save(output_path)


def validate_output(
    df_original: pd.DataFrame,
    df_result: pd.DataFrame,
    detail_df: pd.DataFrame,
    risk_df: pd.DataFrame,
    output_path: Path,
    risk_output_path: Path,
    report_output_path: Path,
) -> dict[str, Any]:
    if len(df_original) != len(df_result):
        raise ValueError(f"输出行数不一致: original={len(df_original)}, output={len(df_result)}")
    expected_cols = list(df_original.columns) + [EXTRACTED_NAME_COL, NAME_LENGTH_COL]
    if list(df_result.columns) != expected_cols:
        raise ValueError("输出列结构不符合要求：必须只在末尾新增“提取姓名”“姓名字数”两列。")

    name_series = df_result[EXTRACTED_NAME_COL].fillna("").astype(str)
    length_values = []
    for text in name_series:
        if not text:
            continue
        for name in text.split("、"):
            if name:
                length_values.append(name_length(name))

    stats: dict[str, Any] = {
        "原始行数": len(df_original),
        "输出行数": len(df_result),
        "输出行数是否与原始行数一致": len(df_original) == len(df_result),
        "标题列是否存在": TITLE_COL in df_result.columns,
        "新增列是否存在": EXTRACTED_NAME_COL in df_result.columns and NAME_LENGTH_COL in df_result.columns,
        "是否只新增了“提取姓名”“姓名字数”两列": list(df_result.columns) == expected_cols,
        "提取为空数量": int((name_series == "").sum()),
        "提取非空数量": int((name_series != "").sum()),
        "标题不含姓名数量": int(detail_df["触发规则"].fillna("").astype(str).str.contains("title_type_without_explicit_name").sum()),
        "高风险样本数量": int(len(risk_df)),
        "模块冲突样本数量": int(detail_df["冲突类型"].fillna("").astype(str).str.contains("module_conflict").sum()),
        "只有单模块命中的样本数量": int(detail_df["风险类型"].fillna("").astype(str).str.contains("single_module_hit").sum()),
        "含“等”的样本数量": int(detail_df["标准化标题"].fillna("").astype(str).str.contains("等").sum()),
        "含“同志”的样本数量": int(detail_df["标准化标题"].fillna("").astype(str).str.contains("同志").sum()),
        "多人姓名样本数量": int(name_series.apply(lambda value: bool(value and "、" in value)).sum()),
        "1 字姓名数量": int(sum(1 for value in length_values if value == 1)),
        "2 字姓名数量": int(sum(1 for value in length_values if value == 2)),
        "3 字姓名数量": int(sum(1 for value in length_values if value == 3)),
        "4 字姓名数量": int(sum(1 for value in length_values if value == 4)),
        "5 字及以上姓名数量": int(sum(1 for value in length_values if value >= 5)),
        "含“·”姓名数量": int(name_series.str.contains("·", regex=False).sum()),
        "提取结果疑似包含职位词的数量": int(name_series.apply(contains_position_word).sum()),
        "提取结果疑似包含机构词的数量": int(name_series.apply(contains_org_word).sum()),
        "模块 A 命中数量": int((detail_df["模块A提取结果"].fillna("").astype(str) != "").sum()),
        "模块 B 命中数量": int((detail_df["模块B提取结果"].fillna("").astype(str) != "").sum()),
        "模块 C 命中数量": int((detail_df["模块C提取结果"].fillna("").astype(str) != "").sum()),
        "模块 D 命中数量": int((detail_df["模块D提取结果"].fillna("").astype(str) != "").sum()),
        "多模块一致数量": int(detail_df.apply(lambda row: module_agreement_count_from_row(row) >= 2, axis=1).sum()),
        "输出文件路径": str(output_path),
        "高风险清单路径": str(risk_output_path),
        "质量报告路径": str(report_output_path),
    }
    return stats


def module_agreement_count_from_row(row: pd.Series) -> int:
    values = [
        str(row.get("模块A提取结果", "") or ""),
        str(row.get("模块B提取结果", "") or ""),
        str(row.get("模块C提取结果", "") or ""),
        str(row.get("模块D提取结果", "") or ""),
    ]
    non_empty = [value for value in values if value]
    if not non_empty:
        return 0
    return Counter(non_empty).most_common(1)[0][1]


def generate_quality_report(stats: dict[str, Any], detail_df: pd.DataFrame, path: Path, output_prefix: str) -> None:
    lines: list[str] = []
    lines.append(f"# {output_prefix}姓名提取质量报告")
    lines.append("")
    lines.append("## 汇总指标")
    lines.append("")
    for key, value in stats.items():
        lines.append(f"- {key}: {value}")
    lines.append("")
    lines.append("## 前 20 条样例")
    lines.append("")
    sample_cols = [
        "原始行号", "标题", "模块A提取结果", "模块B提取结果", "模块C提取结果", "模块D提取结果",
        "最终融合结果", "姓名字数", "最终置信度", "风险类型",
    ]
    lines.append(markdown_table(detail_df.head(20)[sample_cols]))
    lines.append("")
    lines.append("## 规则覆盖说明")
    lines.append("")
    lines.append("- 严格模板覆盖“关于核准X任职资格/任职资/任职的批复”“关于核准X的批复”“注销X任职资格行政许可的通知”等结构，并支持简单标题罕见姓、英文名和英文名括号中文别名。")
    lines.append("- 姓氏扫描覆盖人事核心区间内 2-6 字候选；核心区间支持任职资格、任职资、任职、资格核准、行政许可、批复/通知终点。")
    lines.append("- 机构职位剥离覆盖“机构+姓名”“姓名+机构+职位”“姓名+职位”“分行/支行后紧接姓名”等连写结构。")
    lines.append("- 多人专用模块覆盖顿号/逗号、“等X人”、“同志”，并仅在连接词两侧均像姓名时才把“和/及/与”作为多人分隔。")
    lines.append("- 输出结果中无姓名或未识别时“提取姓名”留空，“姓名字数”为 0；开业、章程、营业场所、征求意见、行政许可决定书等机构事项默认不抽姓名。")
    lines.append("")
    lines.append("## 高风险进入原则")
    lines.append("")
    lines.append("测试阶段宁可多列出：模块冲突、单模块命中、含等/同志、多连接符、机构姓名连写、英文名、罕见姓、复杂字数、多个候选均进入人工核查。")
    path.write_text("\n".join(lines), encoding="utf-8")


def markdown_table(df: pd.DataFrame) -> str:
    headers = [str(col) for col in df.columns]

    def cell(value: Any) -> str:
        text = "" if pd.isna(value) else str(value)
        return text.replace("|", "\\|").replace("\n", " ")

    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for _, row in df.iterrows():
        lines.append("| " + " | ".join(cell(row[col]) for col in df.columns) + " |")
    return "\n".join(lines)


def process_excel(input_path: Path, output_dir: Path, output_prefix: str = "测试文件") -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{output_prefix}_姓名提取结果.xlsx"
    risk_output_path = output_dir / f"{output_prefix}_高风险人工核查清单.xlsx"
    report_output_path = output_dir / f"{output_prefix}_姓名提取质量报告.md"
    detail_output_path = output_dir / f"{output_prefix}_模块输出明细.xlsx"
    codex_review_output_path = output_dir / f"{output_prefix}_Codex待复核清单.xlsx"

    LOGGER.info("读取文件: %s", input_path)
    df_original = pd.read_excel(input_path)
    if TITLE_COL not in df_original.columns:
        raise ValueError(f"输入文件缺少标题列: {TITLE_COL}")

    detail_rows: list[dict[str, Any]] = []
    final_names_text: list[str] = []
    final_lengths: list[str] = []

    for idx, raw_title in enumerate(df_original[TITLE_COL].tolist()):
        normalized_title, module_results, fusion, risk = process_row(raw_title)
        detail_row = build_detail_row(idx, raw_title, normalized_title, module_results, fusion, risk)
        detail_rows.append(detail_row)
        final_names_text.append(fusion.text())
        final_lengths.append(calculate_name_lengths(fusion.final_names))

    detail_df = pd.DataFrame(detail_rows)
    risk_df = detail_df[detail_df["风险类型"].fillna("").astype(str) != ""].copy() if EXPORT_RISK_REPORT else pd.DataFrame()
    codex_review_df = build_codex_review_df(detail_df, output_prefix)

    save_result_workbook(input_path, output_path, final_names_text, final_lengths)
    detail_df.to_excel(detail_output_path, index=False)
    codex_review_df.to_excel(codex_review_output_path, index=False)
    if EXPORT_RISK_REPORT:
        risk_df.to_excel(risk_output_path, index=False)

    df_result = pd.read_excel(output_path)
    stats = validate_output(df_original, df_result, detail_df, risk_df, output_path, risk_output_path, report_output_path)
    stats["Codex待复核样本数量"] = int(len(codex_review_df))
    stats["Codex待复核清单路径"] = str(codex_review_output_path)
    generate_quality_report(stats, detail_df, report_output_path, output_prefix)

    print_required_console_summary(stats, detail_df)
    LOGGER.info("输出文件: %s", output_path)
    LOGGER.info("高风险清单: %s", risk_output_path)
    LOGGER.info("Codex待复核清单: %s", codex_review_output_path)
    LOGGER.info("质量报告: %s", report_output_path)
    LOGGER.info("模块明细: %s", detail_output_path)
    return {
        "stats": stats,
        "output_path": output_path,
        "risk_output_path": risk_output_path,
        "report_output_path": report_output_path,
        "detail_output_path": detail_output_path,
        "codex_review_output_path": codex_review_output_path,
        "detail_df": detail_df,
        "risk_df": risk_df,
        "codex_review_df": codex_review_df,
    }


def print_required_console_summary(stats: dict[str, Any], detail_df: pd.DataFrame) -> None:
    pd.set_option("display.max_columns", 20)
    pd.set_option("display.width", 240)
    cols = [
        "原始行号", "标题", "模块A提取结果", "模块B提取结果", "模块C提取结果", "模块D提取结果",
        "最终融合结果", "姓名字数", "风险类型",
    ]
    print("\n=== 前 20 条标题、模块结果、最终姓名、姓名字数、风险类型 ===")
    print(detail_df.head(20)[cols].to_string(index=False))
    print("\n=== 测试阶段必检指标 ===")
    for key in [
        "高风险样本数量", "模块冲突样本数量", "提取为空数量", "含“等”的样本数量", "含“同志”的样本数量",
        "4 字姓名数量", "5 字及以上姓名数量", "提取结果疑似包含职位词的数量", "提取结果疑似包含机构词的数量",
        "多模块一致数量", "只有单模块命中的样本数量", "输出行数是否与原始行数一致", "是否只新增了“提取姓名”“姓名字数”两列",
    ]:
        print(f"{key}: {stats[key]}")
    print(f"输出 Excel 是否可以正常保存: {Path(stats['输出文件路径']).exists()}")
    print(f"原始行数: {stats['原始行数']}，输出行数: {stats['输出行数']}")

    for label, mask in [
        ("含“等”的样本", detail_df["标准化标题"].fillna("").astype(str).str.contains("等")),
        ("含“同志”的样本", detail_df["标准化标题"].fillna("").astype(str).str.contains("同志")),
        ("4 字姓名样本", detail_df["姓名字数"].fillna("").astype(str).str.contains(r"(?:^|、)4(?:$|、)", regex=True)),
        ("5 字及以上姓名样本", detail_df["姓名字数"].fillna("").astype(str).str.contains(r"(?:^|、)(?:[5-9]|[1-9][0-9]+)(?:$|、)", regex=True)),
        ("提取结果中包含机构词或职位词的样本", detail_df["最终融合结果"].fillna("").astype(str).apply(lambda value: contains_org_word(value) or contains_position_word(value))),
    ]:
        subset = detail_df[mask][["原始行号", "标题", "最终融合结果", "风险类型"]]
        print(f"\n=== {label}（{len(subset)}）===")
        if len(subset):
            display_subset = subset.head(50)
            print(display_subset.to_string(index=False))
            if len(subset) > len(display_subset):
                print(f"... 仅展示前 {len(display_subset)} 条，完整内容见模块明细/高风险清单。")
        else:
            print("无")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Round 3 multi-module title name extraction")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR)
    parser.add_argument("--output-prefix", default="测试文件")
    return parser.parse_args()


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    args = parse_args()
    process_excel(args.input, args.output_dir, args.output_prefix)


if __name__ == "__main__":
    main()
