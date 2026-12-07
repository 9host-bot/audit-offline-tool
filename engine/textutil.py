"""通用文本 / 日期 / 金额解析工具。

所有解析都不依赖外部库，保证离线、可预测。
"""
from __future__ import annotations

import datetime as _dt
import re
import unicodedata
from decimal import Decimal, InvalidOperation

# ---------------------------------------------------------------- 文本清洗

_PUNCT_RE = re.compile(r"[\s\u3000·、,，.。;；:：!！?？\"'“”‘’()（）\[\]【】<>《》/\\|\-_—~`]+")


def to_halfwidth(text: str) -> str:
    """全角转半角，顺带把常见的全角空格统一掉。"""
    if not text:
        return ""
    out = []
    for ch in text:
        code = ord(ch)
        if code == 0x3000:
            out.append(" ")
        elif 0xFF01 <= code <= 0xFF5E:
            out.append(chr(code - 0xFEE0))
        else:
            out.append(ch)
    return "".join(out)


def clean_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, Decimal):
        return format(value.normalize(), "f")
    text = unicodedata.normalize("NFKC", str(value))
    return to_halfwidth(text).strip()


def header_key(text: str) -> str:
    """表头比对用的键：去空格去标点、全角转半角、小写。"""
    return _PUNCT_RE.sub("", to_halfwidth(str(text or "")).lower())


# ---------------------------------------------------------------- 金额解析

_AMOUNT_CLEAN = str.maketrans({"¥": "", "￥": "", "元": "", " ": "", "\u3000": "", "\xa0": ""})
_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$")


def parse_amount(value):
    """返回 (Decimal | None, 错误说明)。

    支持：数字、千分位、货币符号、括号负数、尾部负号、空值。
    空 / 0 视为 None（由调用方决定是否算异常）。
    """
    if value is None:
        return None, "空"
    if isinstance(value, Decimal):
        return (value if value != 0 else None), ("零" if value == 0 else "")
    if isinstance(value, bool):
        return None, "布尔值"
    if isinstance(value, (int, float)):
        dec = Decimal(str(value))
        return (dec if dec != 0 else None), ("零" if dec == 0 else "")
    text = to_halfwidth(str(value)).translate(_AMOUNT_CLEAN).strip()
    if not text:
        return None, "空"
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative, text = True, text[1:-1].strip()
    if text.endswith("-"):
        negative, text = True, text[:-1].strip()
    if text.endswith("负"):
        negative, text = True, text[:-1].strip()
    if text.startswith("负"):
        negative, text = True, text[1:].strip()
    if text.startswith("+"):
        text = text[1:]
    if text.startswith("-"):
        negative, text = not negative, text[1:].strip()
    if _THOUSANDS_RE.match(text):
        text = text.replace(",", "")
    if not re.fullmatch(r"\d+(\.\d*)?|\.\d+", text):
        return None, "非数字"
    try:
        dec = Decimal(text)
    except InvalidOperation:
        return None, "非数字"
    if dec == 0:
        return None, "零"
    return (-dec if negative else dec), ""


# ---------------------------------------------------------------- 日期解析

_FULL_DATE_PATTERNS = [
    re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$"),
    re.compile(r"^(\d{4})(\d{2})(\d{2})$"),
    re.compile(r"^(\d{4})\s*年\s*(\d{1,2})\s*月\s*$"),
]
_MONTH_DAY_RE = re.compile(r"^(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?$")
_YEAR_MONTH_RE = re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?$")
_TIME_TAIL_RE = re.compile(r"[ T]\d{1,2}:\d{2}(:\d{2})?(\.\d+)?$")


def _safe_date(y, m, d):
    try:
        return _dt.date(int(y), int(m), int(d))
    except (ValueError, TypeError):
        return None


def parse_date(value, year_hint: int | None = None):
    """尽量把各种写法解析成 date；失败返回 None。"""
    if value is None or value == "":
        return None
    if isinstance(value, _dt.datetime):
        return value.date()
    if isinstance(value, _dt.date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel 序列日期：1900 起算，合理范围 1990-2100
        if 25000 <= value <= 80000:
            base = _dt.date(1899, 12, 30)
            try:
                return base + _dt.timedelta(days=int(value))
            except OverflowError:
                return None
        text = str(int(value)) if float(value).is_integer() else str(value)
    else:
        text = clean_text(value)

    text = text.strip().replace("年", "-").replace("月", "-").replace("日", "")
    text = _TIME_TAIL_RE.sub("", text).strip()
    text = text.replace("号", "").strip(" -/.")

    for pattern in _FULL_DATE_PATTERNS:
        m = pattern.match(text)
        if m:
            groups = m.groups()
            if len(groups) == 3:
                return _safe_date(*groups)
            if len(groups) == 2:
                return _safe_date(groups[0], groups[1], 1)

    m = _MONTH_DAY_RE.match(text)
    if m and year_hint:
        return _safe_date(year_hint, m.group(1), m.group(2))

    m = _YEAR_MONTH_RE.match(text)
    if m:
        return _safe_date(m.group(1), m.group(2), 1)

    if re.fullmatch(r"\d{1,2}", text) and year_hint:
        return _safe_date(year_hint, 1, text)

    return None


# ---------------------------------------------------------------- 方向解析

_IN_WORDS = {"收", "收入", "流入", "进", "进账", "存入", "贷", "贷方", "c", "cr", "credit", "+"}
_OUT_WORDS = {"付", "支出", "流出", "出", "付出", "支取", "借", "借方", "d", "dr", "debit", "-"}

# 序时账里"借/贷"是记账方向；银行流水里"借/贷"是银行视角，语义相反。
# 这里统一解析成记账方向 debit / credit，由具体业务再翻译成资金流向。
_DIRECTION_MAP = {}
for _w in ("借", "借方", "d", "dr", "debit"):
    _DIRECTION_MAP[_w] = "debit"
for _w in ("贷", "贷方", "c", "cr", "credit"):
    _DIRECTION_MAP[_w] = "credit"


def parse_direction(value, allow_cash_words: bool = False):
    """返回 'debit' / 'credit' / None。"""
    if value is None:
        return None
    text = to_halfwidth(str(value)).strip().lower().replace(" ", "")
    if not text:
        return None
    direct = _DIRECTION_MAP.get(text)
    if direct:
        return direct
    if allow_cash_words:
        if text in _IN_WORDS:
            return "debit"       # 收 = 流入 = 银行借方
        if text in _OUT_WORDS:
            return "credit"      # 付 = 流出 = 银行贷方
    if text in {"1", "1.0"}:
        return "debit"
    if text in {"-1", "-1.0"}:
        return "credit"
    return None


# ---------------------------------------------------------------- 摘要比对

_STOP_TOKENS = {
    "转账", "转帐", "付款", "收款", "支付", "收到", "银行", "公司", "业务", "款项", "往来",
    "有限", "限公", "公司", "费用", "报销", "结算", "汇入", "汇出", "电汇", "网银", "摘要",
    "合计", "本月", "上月", "余额", "发生", "凭证", "记账", "凭证号", "对方", "本行",
}
_DIGIT_RE = re.compile(r"\d+")
_LATIN_RE = re.compile(r"[a-z]{2,}")


def _tokens(text: str) -> set[str]:
    """摘要分词：中文二元组 + 数字串 + 英文词。"""
    text = header_key(text)
    if not text:
        return set()
    tokens: set[str] = set()
    tokens.update(m.group() for m in _DIGIT_RE.finditer(text) if len(m.group()) >= 3)
    tokens.update(m.group() for m in _LATIN_RE.finditer(text))
    cjk = "".join(ch for ch in text if "\u4e00" <= ch <= "\u9fff")
    for i in range(len(cjk) - 1):
        gram = cjk[i:i + 2]
        if gram not in _STOP_TOKENS:
            tokens.add(gram)
    return tokens


def summary_evidence(a: str, b: str):
    """返回 (等级, 共同证据列表)。等级：STRONG / NORMAL / NONE。"""
    ta, tb = _tokens(a), _tokens(b)
    if not ta or not tb:
        return "NONE", []
    common = ta & tb
    if not common:
        return "NONE", []
    digits = sorted(t for t in common if t.isdigit() and len(t) >= 4)
    words = sorted(t for t in common if not t.isdigit())
    if digits:
        return "STRONG", digits + words
    if len(words) >= 3:
        return "STRONG", words
    if len(words) >= 1:
        # 单个二元组命中，视作弱证据
        return "NORMAL" if any(len(w) >= 2 for w in words) else "NONE", words
    return "NONE", []


def common_phrase(a: str, b: str, min_len: int = 2, max_len: int = 14) -> str:
    """取两段文字的最长公共子串，用于在结果里展示"命中了什么"。"""
    sa, sb = header_key(a), header_key(b)
    if not sa or not sb:
        return ""
    best = ""
    for i in range(len(sa)):
        for j in range(len(sa), i + min_len - 1, -1):
            if j - i <= len(best):
                break
            frag = sa[i:j]
            if frag in sb:
                best = frag
                break
    return best[:max_len]


# ---------------------------------------------------------------- 期次 / 序号

_CN_DIGITS = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4,
              "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CN_UNITS = {"十": 10, "百": 100, "千": 1000}

_SERIES_PATTERNS = [
    re.compile(r"第\s*(\d{1,4})\s*[期次笔批]"),
    re.compile(r"第\s*([零一二两三四五六七八九十百千]{1,6})\s*[期次笔批]"),
    re.compile(r"(?<![0-9])(\d{1,4})\s*(?:#|号(?!凭证))"),
    re.compile(r"\bno\.?\s*(\d{1,4})", re.I),
    re.compile(r"(\d{1,4})\s*期(?!间)"),
]


def cn_to_int(text: str):
    """中文数字转整数：三 → 3，十二 → 12，一百零五 → 105。"""
    if not text:
        return None
    total, current = 0, 0
    for ch in text:
        if ch in _CN_DIGITS:
            current = _CN_DIGITS[ch]
        elif ch in _CN_UNITS:
            unit = _CN_UNITS[ch]
            total += (current or 1) * unit
            current = 0
        else:
            return None
    return total + current


def extract_series(text: str):
    """从摘要里提取期次/笔次/序号，用于重复金额消歧。"""
    if not text:
        return None
    flat = to_halfwidth(str(text))
    for pattern in _SERIES_PATTERNS:
        match = pattern.search(flat)
        if not match:
            continue
        raw = match.group(1)
        if raw.isdigit():
            return int(raw)
        value = cn_to_int(raw)
        if value is not None:
            return value
    return None


# ---------------------------------------------------------------- 摘要内日期

_TEXT_DATE_PATTERNS = [
    re.compile(r"((?:19|20)\d{2})\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})\s*[日号]?"),
    re.compile(r"(?<!\d)(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]"),
]


def date_in_text(text: str, year_hint: int | None = None):
    """摘要里写的业务日期，如「3月5日收款」「2026-03-05 货款」。"""
    if not text:
        return None
    flat = to_halfwidth(str(text))
    for pattern in _TEXT_DATE_PATTERNS:
        match = pattern.search(flat)
        if not match:
            continue
        groups = match.groups()
        if len(groups) == 3:
            return _safe_date(groups[0], groups[1], groups[2])
        if year_hint:
            return _safe_date(year_hint, groups[0], groups[1])
    return None


_COMPANY_SUFFIX_RE = re.compile(
    r"(股份有限公司|有限责任公司|有限公司|集团有限公司|集团|公司|分公司|厂|店|中心|事务所|银行)$"
)
_REGION_PREFIX_RE = re.compile(r"^(中国)?(北京|上海|天津|重庆|河北|山西|辽宁|吉林|黑龙江|江苏|浙江|安徽|福建|江西|山东|河南|湖北|湖南|广东|海南|四川|贵州|云南|陕西|甘肃|青海|内蒙古|广西|西藏|宁夏|新疆|香港|澳门|台湾)")


def company_core(name: str) -> str:
    """公司名归一：去地区、去组织形式后缀，便于模糊比对。"""
    text = header_key(name)
    text = _COMPANY_SUFFIX_RE.sub("", text)
    text = _REGION_PREFIX_RE.sub("", text)
    return text


def company_match(a: str, b: str) -> bool:
    ca, cb = company_core(a), company_core(b)
    if len(ca) < 2 or len(cb) < 2:
        return False
    if ca == cb:
        return True
    if len(ca) >= 4 and ca in cb:
        return True
    if len(cb) >= 4 and cb in ca:
        return True
    return False


def fmt_money(dec) -> str:
    if dec is None:
        return ""
    return format(Decimal(dec).quantize(Decimal("0.01")), "f")
