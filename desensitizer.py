#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地隐私脱敏工具 v4
新增：
  1. DefinitionExtractor  — 定义段落解析，提取全称+简称组
  2. SuffixScanner        — 后缀强匹配（公司/有限公司/LP/Inc等）
  3. AliasGroupManager    — 全称与所有简称/代词共享同一脱敏别名
  4. /api/prescan         — 预扫描阶段，向前端返回待确认的关联组
  5. /api/alias_groups    — 代词关联确认接口
"""

import os, re, json, argparse, threading, webbrowser
from pathlib import Path
from http.server import HTTPServer, BaseHTTPRequestHandler
from typing import Dict, List, Tuple, Optional, Set
from urllib.parse import urlparse

try:
    from docx import Document as DocxDocument
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import openpyxl
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

try:
    import fitz
    HAS_PDF = True
except ImportError:
    HAS_PDF = False


# ─────────────────────────────────────────────
# 默认配置
# ─────────────────────────────────────────────
DEFAULT_CONFIG = {
    "output_dir": "desensitized_output",
    "report": True,
    "patterns": {
        "phone_cn":   r"(?<!\d)(1[3-9]\d{9})(?!\d)",
        "tel_cn":     r"(?<!\d)(\d{3,4}[-\s]?\d{7,8})(?!\d)",
        "id_card":    r"(?<!\d)([1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx])(?!\d)",
        "email":      r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}",
        "ip":         r"(?<!\d)(\d{1,3}\.){3}\d{1,3}(?!\d)",
        "url":        r"https?://[^\s\u4e00-\u9fa5]{5,}",
        "bank_card":  r"(?<!\d)([3-6]\d{15,18})(?!\d)",
        "uscc":       r"[0-9A-HJ-NP-RT-Y]{18}",
        "amount_num": (
            r"(?:[￥\$€£¥]\s?\d{1,3}(?:[,，]\d{3})*(?:\.\d{1,2})?"
            r"|(?:人民币|港币|台币|美元|欧元|英镑|日元|韩元)\s?\d{1,3}(?:[,，]\d{3})*(?:\.\d{1,2})?"
            r"|(?:USD|CNY|RMB|EUR|GBP|HKD|JPY|KRW)\s\d{1,3}(?:[,，]\d{3})*(?:\.\d{1,2})?"
            r"|\d{1,3}(?:[,，]\d{3})*(?:\.\d{1,2})?\s?(?:万亿|亿|百万|万|千|百)?(?:元整|元|圆))"
        ),
        "amount_cn": (
            r"[零壹贰叁肆伍陆柒捌玖]+"
            r"(?:[拾佰仟万亿])*[零壹贰叁肆伍陆柒捌玖]*(?:[拾佰仟万亿])+"
            r"[零壹贰叁肆伍陆柒捌玖]*(?:元|圆)"
            r"(?:[零壹贰叁肆伍陆柒捌玖]+角)?(?:[零壹贰叁肆伍陆柒捌玖]+分)?(?:整|正)?"
        ),
    },
    "replacements": {
        "phone_cn":   "1**********",
        "tel_cn":     "×××-×××××××",
        "id_card":    "×××××××××××××××××",
        "email":      "***@***.***",
        "ip":         "*.*.*.*",
        "url":        "http://***",
        "bank_card":  "****-****-****-****",
        "uscc":       "×××××××××××××××××",
        "amount_num": "¥***.**",
        "amount_cn":  "***元整",
    },
    "entity_types": {
        "company": {
            "patterns": [
                r"[\u4e00-\u9fa5A-Za-z0-9\(\)（）·•]{2,30}"
                r"(?:有限责任公司|股份有限公司|集团股份有限公司|集团有限公司|控股有限公司"
                r"|投资管理有限公司|基金管理有限公司|科技有限公司|有限公司|集团公司"
                r"|合伙企业|有限合伙|集团|企业"
                r"|Limited|Ltd\.?|Inc\.?|Corp\.?|LLC|LLP|LP|PLC|GmbH)"
            ],
            "alias_format": "{alpha}公司"
        },
        "person": {
            "patterns": [
                r"[\u4e00-\u9fa5]{2,4}(?=\s*(?:先生|女士|总裁|总|经理|主任|董事长|董事|监事|书记|律师|法官|检察官|代理人|委托人|签字人))"
            ],
            "alias_format": "某{alpha}"
        },
        "address": {
            "patterns": [
                r"[\u4e00-\u9fa5A-Za-z0-9]+(?:省|市|区|县|街道|路|号|楼|室|弄|巷|园|幢)[^\s，。,；;]{0,25}"
            ],
            "alias_format": "某地{n}"
        },
    },
    "custom_rules": []
}

ALPHA_UPPER = list("ABCDEFGHIJKLMNOPQRSTUVWXYZ")
CHINESE_NUM = list("甲乙丙丁戊己庚辛壬癸")

RULE_LABELS = {
    "phone_cn":   "手机号",
    "tel_cn":     "座机号",
    "id_card":    "身份证号",
    "email":      "电子邮件",
    "ip":         "IP 地址",
    "url":        "网址 URL",
    "bank_card":  "银行卡号",
    "uscc":       "统一社会信用代码",
    "amount_num": "金额（数字）",
    "amount_cn":  "金额（中文大写）",
    "company":    "公司/机构名称",
    "person":     "人名",
    "address":    "地址",
}

RULE_GROUPS = {
    "contact":  {"label": "联系方式", "types": ["phone_cn", "tel_cn", "email"]},
    "identity": {"label": "证件信息", "types": ["id_card", "bank_card", "uscc"]},
    "amount":   {"label": "金额信息", "types": ["amount_num", "amount_cn"]},
    "network":  {"label": "网络信息", "types": ["ip", "url"]},
    "entity":   {"label": "实体信息", "types": ["company", "person", "address"]},
}

# 代词候选（可能指代某个实体）
PRONOUN_CANDIDATES = [
    "该公司", "本公司", "甲方", "乙方", "丙方", "丁方",
    "甲", "乙", "丙", "丁",
    "卖方", "买方", "出让方", "受让方", "转让方",
    "借款方", "贷款方", "担保方", "受托方", "委托方",
    "发行人", "申请人", "被申请人",
    "出租方", "承租方", "发包方", "承包方",
    "该主体", "该实体", "该企业", "该机构", "该基金",
    "上述公司", "上述机构", "上述主体",
    "the Company", "the Borrower", "the Lender", "the Issuer",
]

NON_SENSITIVE_TERMS = {
    "董事会", "监事会", "股东大会", "公司章程", "本协议", "本合同",
    "交易文件", "募集说明书", "招股说明书", "审计报告", "法律意见书",
    "答辩状", "付款义务", "业务合同", "买卖合同", "本案", "基准日",
    "软件著作权", "本票据条款", "纽约州法律", "本次发行方案",
}

FIELD_LABEL_TERMS = {
    "手机号", "座机号", "身份证号", "银行卡号", "银行卡号/账户",
    "统一社会信用代码", "金额", "邮箱", "电子邮箱", "联系电话",
    "注册地址", "住所地", "应识别内容", "类型", "置信度", "期望处理",
}

HIGH_CONFIDENCE_TYPES = {"id_card", "email", "phone_cn", "uscc"}

CONFIDENCE_REASON = {
    "id_card": "固定格式证件号，误判风险较低",
    "email": "固定邮箱格式，误判风险较低",
    "phone_cn": "中国大陆手机号格式，误判风险较低",
    "uscc": "统一社会信用代码格式，误判风险较低",
    "company": "主体、简称、甲乙方可能依赖定义段，需人工确认",
    "person": "中文姓名容易与职务、标题、机构短语混淆，需人工确认",
    "address": "地址边界可能跨句或包含非敏感描述，需人工确认",
}

ENTITY_PREFIXES = (
    "原文：", "原文:", "应识别内容：", "应识别内容:",
    "保荐机构", "审计机构为", "法律顾问为", "执业机构为",
    "甲方：", "乙方：", "丙方：", "丁方：",
    "申请人：", "被申请人：", "原告：", "被告：",
)

ENTITY_CUE_SPLITS = (
    "人工关联到", "拟收购", "均指", "其中“本公司”指", "本公司”指",
    "指", "其持有的", "持有的",
)


def _norm_space(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def _is_mobile(value: str) -> bool:
    return bool(re.fullmatch(r"1[3-9]\d{9}", value or ""))


def _is_id_card(value: str) -> bool:
    return bool(re.fullmatch(
        r"[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]",
        value or ""
    ))


def _is_bank_card(value: str) -> bool:
    return bool(re.fullmatch(r"[3-6]\d{15,18}", value or ""))


def _skip_regex_candidate(ptype: str, original: str) -> bool:
    value = _norm_space(original)
    if not value or value in NON_SENSITIVE_TERMS or value in FIELD_LABEL_TERMS:
        return True
    if ptype == "tel_cn" and _is_mobile(value):
        return True
    if ptype == "uscc" and (_is_id_card(value) or _is_bank_card(value) or value.isdigit()):
        return True
    return False


def _confidence_meta(ptype: str, original: str = "", group_id: str = None) -> dict:
    high = ptype in HIGH_CONFIDENCE_TYPES
    if high:
        return {
            "confidence": "high",
            "confidence_label": "高置信度",
            "default_enabled": True,
            "review_required": False,
            "confidence_reason": CONFIDENCE_REASON.get(ptype, "规则格式稳定，默认勾选"),
        }
    return {
        "confidence": "review",
        "confidence_label": "需人工确认",
        "default_enabled": False,
        "review_required": True,
        "confidence_reason": CONFIDENCE_REASON.get(ptype, "存在语境误判风险，需人工确认"),
    }


def _clean_entity_candidate(value: str) -> str:
    name = (value or "").strip().strip("，。；;：:、|｜\"'“”‘’[]【】")
    if not name:
        return ""

    parts = [p.strip() for p in re.split(r"[\r\n\t]+", name) if p.strip()]
    if parts:
        name = parts[-1]

    name = re.sub(r"^(?:[A-Z]{2,}-\d{2}|\d{1,2}|IPO|BOND|MA|LIT|债券|并购|诉讼)\s*", "", name).strip()
    for cue in ENTITY_CUE_SPLITS:
        if cue in name:
            name = name.split(cue)[-1].strip()
    for prefix in ENTITY_PREFIXES:
        if name.startswith(prefix):
            name = name[len(prefix):].strip()

    name = name.strip("，。；;：:、|｜\"'“”‘’[]【】")
    while name.startswith((")", "）")):
        name = name[1:].strip()
    while name.endswith(("(", "（")):
        name = name[:-1].strip()
    if name in NON_SENSITIVE_TERMS or name in FIELD_LABEL_TERMS:
        return ""
    if len(name) < 2:
        return ""
    return name


def _entity_key(value: str) -> str:
    name = _clean_entity_candidate(value)
    return re.sub(r"[\s，。；;：:、|｜\"'“”‘’\(\)（）\[\]【】\.,\-&·•]+", "", name).lower()


def _same_entity_name(left: str, right: str) -> bool:
    left_key, right_key = _entity_key(left), _entity_key(right)
    if not left_key or not right_key:
        return False
    if left_key == right_key:
        return True
    shorter, longer = sorted((left_key, right_key), key=len)
    return len(shorter) >= 6 and shorter in longer


def _clean_person_candidate(value: str, suffix: str = "") -> str:
    name = _norm_space(value)
    if not name:
        return ""
    if suffix.startswith("律师事务所"):
        return ""
    for prefix in ("董事长", "事长", "财务负责人", "负责人", "责人",
                   "项目联系人", "联系人", "委托代理人", "代理人",
                   "原告委托", "人为", "问为", "顾问为"):
        if name.startswith(prefix):
            name = name[len(prefix):]
    name = name.strip("，。；;：:、|｜\"'“”‘’（）()[]【】")
    if name in NON_SENSITIVE_TERMS or name in FIELD_LABEL_TERMS:
        return ""
    if any(token in name for token in ("起诉状", "答辩状", "本案")) or name.endswith("与"):
        return ""
    if not re.fullmatch(r"[\u4e00-\u9fa5]{2,4}|[A-Z][A-Za-z]+\s+[A-Z][A-Za-z]+", name):
        return ""
    return name


def _clean_address_candidate(value: str) -> str:
    addr = _norm_space(value).strip("，。；;：:、|｜\"'“”‘’（）()[]【】")
    for prefix in ("注册地址为", "住所地", "地址为"):
        if addr.startswith(prefix):
            addr = addr[len(prefix):]
    if addr in NON_SENSITIVE_TERMS or addr in FIELD_LABEL_TERMS:
        return ""
    if any(term in addr for term in FIELD_LABEL_TERMS):
        return ""
    if addr.startswith(("拟申请", "并提交", "提交", "申请")) or addr.endswith("上市"):
        return ""
    if not re.search(r"(省|市|区|县|街道|路|号|楼|室|弄|巷|园|幢)", addr):
        return ""
    return addr


# ═══════════════════════════════════════════════
# 1. 定义解析器
# ═══════════════════════════════════════════════
class DefinitionExtractor:
    """
    从合同文本中提取"全称 + 简称"定义对。
    支持：
      - 江南科技股份有限公司（以下简称"公司"或"发行人"）
      - 甲方：北京某某有限公司
      - John Smith Ltd. (hereinafter referred to as "the Company")
    """

    # 中文：（以下简称/简称/以下称）"X" 或 "X"/"Y"
    _CN_DEF = re.compile(
        r'([^。；;\n]{3,100}?)'
        r'[\(（]\s*(?:以下)?(?:简称|称为|统称)[为]?\s*'
        r'["“”『「\']?'
        r'([^”"\'』」\)）\s]{1,20})'
        r'(?:\s*(?:或者?|或|and|及|/)\s*["“”『「\']?'
        r'([^”"\'』」\)）\s]{1,20}))?',
        re.IGNORECASE
    )

    # 甲方/乙方直接指向全称
    _ROLE_DEF = re.compile(
        r'(甲方|乙方|丙方|丁方|卖方|买方|出让方|受让方|借款方|贷款方'
        r'|委托方|受托方|发行人|申请人|被申请人|出租方|承租方|发包方|承包方)'
        r'\s*[：:]\s*'
        r'([\u4e00-\u9fa5A-Za-z0-9\(\)（）·•\s\.,\-&]{4,80}'
        r'(?:有限责任公司|股份有限公司|有限公司|集团|企业|合伙企业|有限合伙'
        r'|Limited|Ltd\.?|Inc\.?|Corp\.?|LLC|LP))'
    )

    # 英文 hereinafter
    _EN_DEF = re.compile(
        r'([A-Za-z0-9][A-Za-z0-9\s\.,\-&\']{4,59}?)'
        r'\s*[\(\[]\s*hereinafter\s+(?:referred\s+to\s+as|called)\s+'
        r'[""""]([^""""\)\]]{1,40})[""""\)\]]',
        re.IGNORECASE
    )

    @classmethod
    def extract(cls, text: str) -> List[dict]:
        groups: List[dict] = []
        seen: Set[str] = set()

        def _add(fullname: str, aliases: List[str]):
            fullname = _clean_entity_candidate(fullname)
            if len(fullname) < 3:
                return
            # 清理别名
            clean_aliases = []
            for a in aliases:
                a = a.strip().strip('"\'"""『「』」（）()')
                if a and len(a) >= 1 and a != fullname and a not in NON_SENSITIVE_TERMS:
                    clean_aliases.append(a)

            existing = next((g for g in groups if _same_entity_name(g["fullname"], fullname)), None)
            if existing:
                if len(_entity_key(fullname)) > len(_entity_key(existing["fullname"])):
                    existing["fullname"] = fullname
                for a in clean_aliases:
                    if a not in existing["aliases"]:
                        existing["aliases"].append(a)
            elif fullname not in seen:
                seen.add(fullname)
                groups.append({"fullname": fullname, "aliases": clean_aliases})

        for m in cls._CN_DEF.finditer(text):
            fullname = m.group(1)
            aliases  = [m.group(2)] if m.group(2) else []
            if m.lastindex >= 3 and m.group(3):
                aliases.append(m.group(3))
            _add(fullname, aliases)

        for m in cls._ROLE_DEF.finditer(text):
            role, fullname = m.group(1).strip(), m.group(2).strip()
            _add(fullname, [role])

        for m in cls._EN_DEF.finditer(text):
            fullname = m.group(1)
            aliases  = [m.group(2)] if m.group(2) else []
            _add(fullname, aliases)

        return groups


# ═══════════════════════════════════════════════
# 2. 后缀强匹配扫描器
# ═══════════════════════════════════════════════
class SuffixScanner:
    """
    专门以公司后缀为锚点，向前抓取机构全名。
    比通用正则精准得多，不依赖 jieba。
    """

    CN_SUFFIXES = [
        "合伙企业（有限合伙）", "有限责任公司", "股份有限公司", "集团股份有限公司", "集团有限公司",
        "控股有限公司", "投资管理有限公司", "基金管理有限公司", "科技有限公司",
        "有限公司", "合伙企业", "有限合伙", "集团公司", "集团", "企业",
    ]
    EN_SUFFIXES_RE = re.compile(
        r'([A-Za-z0-9][A-Za-z0-9\s\.\-&,\']{3,50}?)\s+'
        r'(Limited|Ltd\.|Ltd|Inc\.|Inc|Corp\.|Corp|LLC|LLP|LP|PLC|GmbH|B\.V\.|N\.V\.)',
        re.IGNORECASE
    )

    # 中文后缀正则（长后缀优先）
    _CN_PAT = re.compile(
        r'([\u4e00-\u9fa5A-Za-z0-9\(\)（）·•\s]{2,28}?)'
        r'(合伙企业（有限合伙）|有限责任公司|股份有限公司|集团股份有限公司|集团有限公司|控股有限公司'
        r'|投资管理有限公司|基金管理有限公司|科技有限公司|有限公司|合伙企业'
        r'|有限合伙|集团公司|集团|企业)'
    )

    @classmethod
    def scan(cls, text: str) -> List[str]:
        found = []
        for m in cls._CN_PAT.finditer(text):
            prefix = m.group(1).strip()
            if len(prefix) < 2:
                continue
            name = _clean_entity_candidate(prefix + m.group(2))
            if len(name) >= 5:
                found.append(name)
        for m in cls.EN_SUFFIXES_RE.finditer(text):
            name = _clean_entity_candidate(m.group(0))
            if len(name) >= 5:
                found.append(name)
        # 保序去重
        seen: Set[str] = set()
        result = []
        for n in found:
            if n not in seen:
                seen.add(n)
                result.append(n)
        return result


# ═══════════════════════════════════════════════
# 3. 别名组管理器
# ═══════════════════════════════════════════════
class AliasGroupManager:
    """
    管理"全称 ↔ 所有简称/代词"的映射关系。
    同一个组内的所有词共享同一个脱敏别名（如 A公司）。
    """

    def __init__(self):
        self.groups: List[dict] = []
        self._word2grp: Dict[str, str] = {}
        self._counter = 0

    def _next_company_alias(self) -> str:
        n = self._counter
        self._counter += 1
        return ALPHA_UPPER[n % 26] + "公司"

    def _find_related_group(self, fullname: str) -> dict:
        return next((g for g in self.groups if _same_entity_name(g["fullname"], fullname)), None)

    def add_group(self, fullname: str, aliases: List[str],
                  source: str = "definition",
                  entity_type: str = "company",
                  custom_alias: str = "") -> dict:
        fullname = _clean_entity_candidate(fullname)
        aliases = [
            a.strip().strip('"\'"""『「』」（）()')
            for a in aliases
            if a and a.strip() and a.strip() not in NON_SENSITIVE_TERMS
        ]
        if not fullname:
            return {}

        # 已存在时合并
        existing_id = self._word2grp.get(fullname)
        grp = next((g for g in self.groups if g["id"] == existing_id), None) if existing_id else None
        if not grp:
            grp = self._find_related_group(fullname)
        if grp:
            if len(_entity_key(fullname)) > len(_entity_key(grp["fullname"])):
                previous_fullname = grp["fullname"]
                if previous_fullname not in grp["aliases"]:
                    grp["aliases"].append(previous_fullname)
                self._word2grp[previous_fullname] = grp["id"]
                grp["fullname"] = fullname
                self._word2grp[fullname] = grp["id"]
            for a in aliases:
                if a and a not in grp["aliases"]:
                    grp["aliases"].append(a)
                    self._word2grp[a] = grp["id"]
            return grp

        grp_id = f"grp_{len(self.groups)}"
        alias  = custom_alias or self._next_company_alias()
        grp = {
            "id":          grp_id,
            "fullname":    fullname,
            "aliases":     [a for a in aliases if a and a != fullname],
            "pronouns":    [],
            "alias":       alias,
            "enabled":     True,
            "entity_type": entity_type,
            "source":      source,
        }
        self.groups.append(grp)
        self._word2grp[fullname] = grp_id
        for a in aliases:
            if a:
                self._word2grp[a] = grp_id
        return grp

    def link_pronoun(self, pronoun: str, grp_id: str):
        grp = next((g for g in self.groups if g["id"] == grp_id), None)
        if grp and pronoun not in grp["pronouns"]:
            grp["pronouns"].append(pronoun)
        self._word2grp[pronoun] = grp_id

    def unlink_pronoun(self, pronoun: str, grp_id: str):
        grp = next((g for g in self.groups if g["id"] == grp_id), None)
        if grp and pronoun in grp["pronouns"]:
            grp["pronouns"].remove(pronoun)
        if self._word2grp.get(pronoun) == grp_id:
            del self._word2grp[pronoun]

    def all_pairs(self) -> List[Tuple[str, str]]:
        """返回所有 (原词, 别名)，按词长降序防止短词被先替换"""
        pairs = []
        for grp in self.groups:
            if not grp.get("enabled"):
                continue
            alias = grp["alias"]
            words = [grp["fullname"]] + grp["aliases"] + grp["pronouns"]
            for w in words:
                if w and w.strip():
                    pairs.append((w, alias))
        pairs.sort(key=lambda x: len(x[0]), reverse=True)
        return pairs

    def to_json(self) -> List[dict]:
        return self.groups


# ═══════════════════════════════════════════════
# 4. 脱敏引擎
# ═══════════════════════════════════════════════
class DesensitizeEngine:
    def __init__(self, config: dict = None):
        self.cfg = {**DEFAULT_CONFIG, **(config or {})}
        self.entity_map: Dict[str, str]      = {}
        self.entity_counters: Dict[str, int] = {}
        self.alias_mgr = AliasGroupManager()

    def _get_alias_legacy(self, entity_type: str, original: str) -> str:
        key = f"{entity_type}::{original}"
        if key in self.entity_map:
            return self.entity_map[key]
        n = self.entity_counters.get(entity_type, 0)
        fmt = self.cfg["entity_types"][entity_type]["alias_format"]
        alpha = ALPHA_UPPER[n % 26] if entity_type == "company" else CHINESE_NUM[n % 10]
        alias = fmt.replace("{alpha}", alpha).replace("{n}", str(n + 1))
        self.entity_counters[entity_type] = n + 1
        self.entity_map[key] = alias
        return alias

    def scan_text(self, text: str, source: str = "") -> List[dict]:
        if not text or not text.strip():
            return []
        findings = []

        # 正则规则
        for ptype, pattern in self.cfg["patterns"].items():
            try:
                for m in re.finditer(pattern, text):
                    orig = m.group()
                    if orig.strip() and not _skip_regex_candidate(ptype, orig):
                        findings.append({
                            "type": ptype, "label": RULE_LABELS.get(ptype, ptype),
                            "original": orig,
                            "replacement": self.cfg["replacements"].get(ptype, "***"),
                            "context": self._ctx(text, m.start(), m.end()),
                            "source": source, "group_id": None,
                        })
            except re.error:
                pass

        # person / address（company 走 alias_mgr）
        for etype in ("person", "address"):
            ecfg = self.cfg["entity_types"].get(etype, {})
            for pattern in ecfg.get("patterns", []):
                try:
                    for m in re.finditer(pattern, text):
                        raw = m.group().strip()
                        if etype == "person":
                            original = _clean_person_candidate(raw, text[m.end():m.end() + 12])
                        else:
                            original = _clean_address_candidate(raw)
                        if len(original) < 2:
                            continue
                        alias = self._get_alias_legacy(etype, original)
                        findings.append({
                            "type": etype, "label": RULE_LABELS.get(etype, etype),
                            "original": original, "replacement": alias,
                            "context": self._ctx(text, m.start(), m.start() + len(original)),
                            "source": source, "group_id": None,
                        })
                except re.error:
                    pass

        # AliasGroup 全词表匹配
        for word, alias in self.alias_mgr.all_pairs():
            if not _clean_entity_candidate(word):
                continue
            try:
                for m in re.finditer(re.escape(word), text):
                    grp_id = self.alias_mgr._word2grp.get(word)
                    findings.append({
                        "type": "company", "label": RULE_LABELS["company"],
                        "original": word, "replacement": alias,
                        "context": self._ctx(text, m.start(), m.end()),
                        "source": source, "group_id": grp_id,
                    })
            except re.error:
                pass

        # 自定义规则
        for rule in self.cfg.get("custom_rules", []):
            try:
                for m in re.finditer(rule["pattern"], text):
                    orig = m.group()
                    if orig.strip():
                        findings.append({
                            "type": f"custom_{rule['name']}",
                            "label": f"自定义：{rule['name']}",
                            "original": orig,
                            "replacement": rule.get("replacement", "***"),
                            "context": self._ctx(text, m.start(), m.end()),
                            "source": source, "group_id": None,
                        })
            except re.error:
                pass

        return findings

    def _ctx(self, text: str, s: int, e: int, w: int = 25) -> dict:
        cs, ce = max(0, s - w), min(len(text), e + w)
        return {
            "prefix":  ("…" if cs > 0 else "") + text[cs:s],
            "matched": text[s:e],
            "suffix":  text[e:ce] + ("…" if ce < len(text) else ""),
        }

    def desensitize_text(self, text: str, enabled_types: set = None,
                          disabled_originals: set = None) -> Tuple[str, List[dict]]:
        if not text or not text.strip():
            return text, []
        findings = self.scan_text(text)
        if not findings:
            return text, []
        if enabled_types is not None:
            findings = [f for f in findings if f["type"] in enabled_types]
        if disabled_originals:
            findings = [f for f in findings if f["original"] not in disabled_originals]
        seen, unique = set(), []
        for f in findings:
            k = (f["original"], f["type"])
            if k not in seen:
                seen.add(k); unique.append(f)
        result = text
        for f in sorted(unique, key=lambda x: len(x["original"]), reverse=True):
            result = result.replace(f["original"], f["replacement"])
        return result, unique


# ═══════════════════════════════════════════════
# 5. 文件扫描器
# ═══════════════════════════════════════════════
class FileScanner:
    SUPPORTED = {".docx", ".xlsx", ".xls", ".pdf"}

    def __init__(self, engine: DesensitizeEngine):
        self.engine = engine

    def _read_text(self, path: Path, first_only: bool = False) -> str:
        s = path.suffix.lower()
        try:
            if s == ".docx" and HAS_DOCX:
                doc = DocxDocument(str(path))
                paras = [p.text for p in doc.paragraphs if p.text.strip()]
                if first_only:
                    paras = paras[:80]
                return "\n".join(paras)
            elif s in (".xlsx", ".xls") and HAS_XLSX:
                wb = openpyxl.load_workbook(str(path))
                lines = []
                for ws in wb.worksheets:
                    for row in ws.iter_rows(max_row=30 if first_only else None):
                        for cell in row:
                            if cell.value and isinstance(cell.value, str):
                                lines.append(cell.value)
                return "\n".join(lines)
            elif s == ".pdf" and HAS_PDF:
                doc = fitz.open(str(path))
                pages = list(doc)[:3] if first_only else list(doc)
                text = "".join(p.get_text() for p in pages)
                doc.close()
                return text
        except Exception:
            pass
        return ""

    def prescan(self, path: Path) -> dict:
        first = self._read_text(path, first_only=True)
        full  = self._read_text(path, first_only=False) or first

        def_groups   = DefinitionExtractor.extract(first)
        suffix_names = SuffixScanner.scan(full)
        pronouns     = [p for p in PRONOUN_CANDIDATES if p in full]

        return {
            "definition_groups":  def_groups,
            "suffix_names":       suffix_names,
            "pronoun_candidates": pronouns,
        }

    def scan_file(self, path: Path) -> List[dict]:
        s = path.suffix.lower()
        if s == ".docx":           return self._scan_docx(path)
        if s in (".xlsx", ".xls"): return self._scan_xlsx(path)
        if s == ".pdf":            return self._scan_pdf(path)
        return []

    def _scan_docx(self, path):
        if not HAS_DOCX: return []
        doc = DocxDocument(str(path))
        out = []
        for para in doc.paragraphs:
            if para.text.strip():
                out.extend(self.engine.scan_text(para.text, str(path)))
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        if para.text.strip():
                            out.extend(self.engine.scan_text(para.text, str(path)))
        return out

    def _scan_xlsx(self, path):
        if not HAS_XLSX: return []
        wb = openpyxl.load_workbook(str(path))
        out = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.strip():
                        out.extend(self.engine.scan_text(cell.value, str(path)))
        return out

    def _scan_pdf(self, path):
        if not HAS_PDF: return []
        doc = fitz.open(str(path))
        out = []
        for page in doc:
            t = page.get_text()
            if t.strip():
                out.extend(self.engine.scan_text(t, str(path)))
        doc.close()
        return out


# ═══════════════════════════════════════════════
# 6. 文件处理器
# ═══════════════════════════════════════════════
class FileProcessor:
    def __init__(self, engine: DesensitizeEngine):
        self.engine = engine

    def process_file(self, src: Path, dst: Path,
                     enabled_types: set = None, disabled_originals: set = None) -> dict:
        try:
            s = src.suffix.lower()
            if s == ".docx":           log = self._proc_docx(src, dst, enabled_types, disabled_originals)
            elif s in (".xlsx", ".xls"): log = self._proc_xlsx(src, dst, enabled_types, disabled_originals)
            elif s == ".pdf":          log = self._proc_pdf(src, dst, enabled_types, disabled_originals)
            else: return {"file": str(src), "status": "skipped"}
            return {"file": str(src), "output": str(dst), "status": "ok", "replacements": len(log)}
        except Exception as e:
            return {"file": str(src), "status": "error", "reason": str(e)}

    def _proc_docx(self, src, dst, et, do_):
        doc = DocxDocument(str(src)); log = []
        def _p(para):
            new, entries = self.engine.desensitize_text(para.text, et, do_)
            if new != para.text:
                for i, run in enumerate(para.runs):
                    run.text = new if i == 0 else ""
                log.extend(entries)
        for p in doc.paragraphs: _p(p)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for p in cell.paragraphs: _p(p)
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dst)); return log

    def _proc_xlsx(self, src, dst, et, do_):
        wb = openpyxl.load_workbook(str(src)); log = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        new, entries = self.engine.desensitize_text(cell.value, et, do_)
                        if new != cell.value:
                            cell.value = new; log.extend(entries)
        dst.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(dst)); return log

    def _proc_pdf(self, src, dst, et, do_):
        doc = fitz.open(str(src)); log = []
        for page in doc:
            for block in page.get_text("dict")["blocks"]:
                if block.get("type") != 0: continue
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        orig = span.get("text", "")
                        new, entries = self.engine.desensitize_text(orig, et, do_)
                        if new != orig and entries:
                            log.extend(entries)
                            bbox = fitz.Rect(span["bbox"])
                            page.draw_rect(bbox, color=(1,1,1), fill=(1,1,1))
                            page.insert_text((bbox.x0, bbox.y1-1), new,
                                             fontsize=span.get("size", 10), color=(0,0,0))
        dst.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dst), deflate=True); doc.close(); return log


# ═══════════════════════════════════════════════
# 7. 全局状态
# ═══════════════════════════════════════════════
class AppState:
    def __init__(self):
        self.config = json.loads(json.dumps(DEFAULT_CONFIG))
        self.input_path: Optional[str]  = None
        self.output_path: Optional[str] = None
        self.scan_results: List[dict]   = []
        self.process_result: List[dict] = []
        self.processing_done: bool      = False
        self.prescan_data: dict = {
            "definition_groups": [], "suffix_names": [], "pronoun_candidates": []
        }
        self._rebuild()

    def _rebuild(self):
        self.engine    = DesensitizeEngine(self.config)
        self.scanner   = FileScanner(self.engine)
        self.processor = FileProcessor(self.engine)

    def _rebuild_keep_mgr(self):
        """重建但保留 alias_mgr 中的配置"""
        saved_mgr = self.engine.alias_mgr
        self._rebuild()
        self.engine.alias_mgr = saved_mgr

APP_NAME = "Legal-Deid-Tool"
APP_VERSION = "4.1"

STATE = AppState()
SUPPORTED_EXT = {".docx", ".xlsx", ".xls", ".pdf"}


def dependency_status() -> dict:
    return {
        "docx": {"ready": HAS_DOCX, "label": "Word 文档"},
        "xlsx": {"ready": HAS_XLSX, "label": "Excel 表格"},
        "pdf": {"ready": HAS_PDF, "label": "PDF 文件"},
    }


def app_status() -> dict:
    deps = dependency_status()
    return {
        "name": APP_NAME,
        "version": APP_VERSION,
        "supported_ext": sorted(SUPPORTED_EXT),
        "dependencies": deps,
        "ready": any(item["ready"] for item in deps.values()),
        "privacy": "local_only",
        "input_path": STATE.input_path,
        "output_path": STATE.output_path,
        "scan_count": len(STATE.scan_results),
        "processing_done": STATE.processing_done,
    }


# ═══════════════════════════════════════════════
# 8. HTTP 处理器
# ═══════════════════════════════════════════════
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a): pass

    def _send(self, data, status=200, ctype="application/json"):
        body = (json.dumps(data, ensure_ascii=False).encode("utf-8")
                if isinstance(data, (dict, list)) else
                data.encode("utf-8") if isinstance(data, str) else data)
        self.send_response(status)
        self.send_header("Content-Type", f"{ctype}; charset=utf-8")
        self.send_header("Content-Length", len(body))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        for h, v in [("Access-Control-Allow-Origin","*"),
                     ("Access-Control-Allow-Methods","GET,POST,OPTIONS"),
                     ("Access-Control-Allow-Headers","Content-Type")]:
            self.send_header(h, v)
        self.end_headers()

    def do_GET(self):
        p = urlparse(self.path).path
        if p in ("/", "/index.html"):
            f = Path(__file__).parent / "ui.html"
            self._send(f.read_text("utf-8") if f.exists() else "<h1>ui.html missing</h1>",
                       ctype="text/html")
        elif p == "/api/health":
            self._send(app_status())
        elif p == "/api/state":
            self._send({"input_path": STATE.input_path, "output_path": STATE.output_path,
                        "scan_count": len(STATE.scan_results),
                        "custom_rules": STATE.config.get("custom_rules", []),
                        "rule_labels": RULE_LABELS, "rule_groups": RULE_GROUPS,
                        "processing_done": STATE.processing_done})
        elif p == "/api/scan_results":
            grouped, seen = {}, {}
            for item in STATE.scan_results:
                t, orig = item["type"], item["original"]
                key = f"{t}::{orig}"
                if key not in seen:
                    seen[key] = True
                    meta = _confidence_meta(t, orig, item.get("group_id"))
                    grouped.setdefault(t, {"type": t, "label": RULE_LABELS.get(t, t), "items": []})["items"].append({
                        "original": orig, "replacement": item["replacement"],
                        "context": item["context"], "group_id": item.get("group_id"),
                        "count": sum(1 for s in STATE.scan_results if s["original"] == orig and s["type"] == t),
                        **meta,
                    })
            self._send({"groups": list(grouped.values()), "total": len(seen)})
        elif p == "/api/alias_groups":
            self._send({
                "groups":            STATE.engine.alias_mgr.to_json(),
                "pronoun_candidates": STATE.prescan_data.get("pronoun_candidates", []),
                "prescan":           STATE.prescan_data,
            })
        elif p == "/api/process_result":
            self._send({"results": STATE.process_result, "done": STATE.processing_done})
        else:
            self.send_response(404); self.end_headers()

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        try:
            data = json.loads(self.rfile.read(length).decode("utf-8")) if length else {}
        except Exception:
            data = {}
        p = urlparse(self.path).path

        if p == "/api/set_paths":
            STATE.input_path  = data.get("input_path", "").strip() or None
            STATE.output_path = data.get("output_path", "").strip() or None
            STATE.scan_results = []; STATE.process_result = []
            STATE.processing_done = False
            STATE.prescan_data = {"definition_groups": [], "suffix_names": [], "pronoun_candidates": []}
            self._send({"ok": True})

        elif p == "/api/prescan":
            inp = Path(STATE.input_path) if STATE.input_path else None
            if not inp or not inp.exists():
                self._send({"ok": False, "error": "输入路径不存在"}); return
            STATE._rebuild()
            files = [inp] if inp.is_file() else [f for f in inp.rglob("*") if f.is_file()]
            files = [f for f in files if f.suffix.lower() in SUPPORTED_EXT]

            all_dg, all_sf, all_pr = [], [], []
            seen_fn: Set[str] = set()
            for f in files:
                pdata = STATE.scanner.prescan(f)
                for dg in pdata["definition_groups"]:
                    if dg["fullname"] not in seen_fn:
                        seen_fn.add(dg["fullname"])
                        all_dg.append(dg)
                    else:
                        ex = next(g for g in all_dg if g["fullname"] == dg["fullname"])
                        for a in dg["aliases"]:
                            if a not in ex["aliases"]: ex["aliases"].append(a)
                all_sf.extend(pdata["suffix_names"])
                all_pr.extend(pdata["pronoun_candidates"])

            all_sf = list(dict.fromkeys(all_sf))
            all_pr = list(dict.fromkeys(all_pr))
            STATE.prescan_data = {"definition_groups": all_dg, "suffix_names": all_sf, "pronoun_candidates": all_pr}

            # 自动导入 alias_mgr
            for dg in all_dg:
                STATE.engine.alias_mgr.add_group(dg["fullname"], dg["aliases"], source="definition")
            def_fns = {g["fullname"] for g in all_dg}
            for name in all_sf:
                if name not in def_fns:
                    STATE.engine.alias_mgr.add_group(name, [], source="suffix")

            self._send({"ok": True,
                        "definition_groups": all_dg, "suffix_names": all_sf,
                        "pronoun_candidates": all_pr,
                        "alias_groups": STATE.engine.alias_mgr.to_json()})

        elif p == "/api/confirm_alias_groups":
            confirmed = data.get("groups", [])
            STATE.engine.alias_mgr = AliasGroupManager()
            for grp in confirmed:
                new_grp = STATE.engine.alias_mgr.add_group(
                    grp["fullname"], grp.get("aliases", []),
                    source=grp.get("source", "definition"),
                    entity_type=grp.get("entity_type", "company"),
                    custom_alias=grp.get("alias", ""),
                )
                new_grp["alias"]   = grp.get("alias", new_grp["alias"])
                new_grp["enabled"] = grp.get("enabled", True)
                for pw in grp.get("pronouns", []):
                    STATE.engine.alias_mgr.link_pronoun(pw, new_grp["id"])
            self._send({"ok": True, "groups": STATE.engine.alias_mgr.to_json()})

        elif p == "/api/link_pronoun":
            STATE.engine.alias_mgr.link_pronoun(data.get("pronoun", ""), data.get("group_id", ""))
            self._send({"ok": True})

        elif p == "/api/unlink_pronoun":
            STATE.engine.alias_mgr.unlink_pronoun(data.get("pronoun", ""), data.get("group_id", ""))
            self._send({"ok": True})

        elif p == "/api/scan":
            inp = Path(STATE.input_path) if STATE.input_path else None
            if not inp or not inp.exists():
                self._send({"ok": False, "error": "输入路径不存在"}); return
            # 保留 alias_mgr，重建其余
            STATE._rebuild_keep_mgr()
            files = [inp] if inp.is_file() else [f for f in inp.rglob("*") if f.is_file()]
            files = [f for f in files if f.suffix.lower() in SUPPORTED_EXT]
            STATE.scan_results = []; STATE.processing_done = False
            for f in files:
                STATE.scan_results.extend(STATE.scanner.scan_file(f))
            self._send({"ok": True, "found": len(STATE.scan_results)})

        elif p == "/api/add_custom_rule":
            rule = {k: data.get(k, "").strip() for k in ("name", "pattern", "replacement")}
            if not rule["name"] or not rule["pattern"]:
                self._send({"ok": False, "error": "规则名和正则不能为空"}); return
            try: re.compile(rule["pattern"])
            except re.error as e:
                self._send({"ok": False, "error": f"正则无效：{e}"}); return
            if rule["name"] in [r["name"] for r in STATE.config.get("custom_rules", [])]:
                self._send({"ok": False, "error": "规则名已存在"}); return
            STATE.config.setdefault("custom_rules", []).append(rule)
            RULE_LABELS[f"custom_{rule['name']}"] = f"自定义：{rule['name']}"
            self._send({"ok": True, "rule": rule})

        elif p == "/api/delete_custom_rule":
            STATE.config["custom_rules"] = [r for r in STATE.config.get("custom_rules", [])
                                             if r["name"] != data.get("name", "")]
            self._send({"ok": True})

        elif p == "/api/process":
            all_types = (list(STATE.config["patterns"].keys()) +
                         ["person", "address", "company"] +
                         [f"custom_{r['name']}" for r in STATE.config.get("custom_rules", [])])
            enabled_types      = set(data.get("enabled_types", all_types))
            disabled_originals = set(data.get("disabled_originals", []))

            inp = Path(STATE.input_path)
            out = (Path(STATE.output_path) if STATE.output_path
                   else inp.parent / STATE.config["output_dir"])
            out.mkdir(parents=True, exist_ok=True)
            STATE.processor = FileProcessor(STATE.engine)

            files = [inp] if inp.is_file() else [f for f in inp.rglob("*") if f.is_file()]
            files = [f for f in files if f.suffix.lower() in SUPPORTED_EXT]
            results = []
            for f in files:
                rel = f.relative_to(inp) if inp.is_dir() else Path(f.name)
                results.append(STATE.processor.process_file(f, out / rel, enabled_types, disabled_originals))

            # 生成报告
            entity_map = {}
            for grp in STATE.engine.alias_mgr.groups:
                for w in [grp["fullname"]] + grp["aliases"] + grp["pronouns"]:
                    if w: entity_map[w] = grp["alias"]

            report = {
                "entity_map": entity_map,
                "alias_groups": STATE.engine.alias_mgr.to_json(),
                "files": results,
                "summary": {
                    "total": len(results), "ok": sum(1 for r in results if r["status"] == "ok"),
                    "error": sum(1 for r in results if r["status"] == "error"),
                    "total_replacements": sum(r.get("replacements", 0) for r in results),
                }
            }
            with open(out / "desensitize_report.json", "w", encoding="utf-8") as fp:
                json.dump(report, fp, ensure_ascii=False, indent=2)
            STATE.process_result = results; STATE.processing_done = True
            self._send({"ok": True, "summary": report["summary"], "output_dir": str(out)})

        else:
            self.send_response(404); self.end_headers()


# ─────────────────────────────────────────────
# 启动
# ─────────────────────────────────────────────
def start_server(port=7890, open_browser=True):
    server = HTTPServer(("127.0.0.1", port), Handler)
    url    = f"http://127.0.0.1:{port}"
    deps = dependency_status()
    ready = " / ".join(f"{v['label']}:{'OK' if v['ready'] else 'missing'}" for v in deps.values())
    print(f"\n{'─'*62}")
    print(f"  {APP_NAME} v{APP_VERSION}")
    print(f"  Local URL: {url}")
    print(f"  Privacy: local-only processing, original files are not overwritten")
    print(f"  Readers: {ready}")
    print(f"  Stop: Ctrl+C")
    print(f"{'─'*62}\n")
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=7890)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    start_server(args.port, not args.no_browser)
