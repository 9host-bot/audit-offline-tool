"""银行询证函自动生成（14 项版，参考银协 2019 格式）。

按银行分组，每家银行一份 Word 函证：
  第 1 项 银行存款 —— 从录入的账户清单自动填（账号、币种、余额等）
  第 2–14 项 —— 没有数据来源，按策略统一填「无」或留空，由使用者核对后改
  抬头、年度、基准日、事务所回函信息、编号 —— 从配置读取

生成用 python-docx，不依赖 Office；输出 .docx 可直接打印盖章。
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ZERO = Decimal("0")

# 第 1 项（银行存款）列头，对齐银协 2019 版 11 列
DEPOSIT_HEADERS = ["账户名称", "银行账号", "币种", "利率", "账户类型", "账户余额",
                   "是否属于资金归集账户", "起始日期", "终止日期",
                   "是否存在冻结、担保或其他使用限制", "备注"]
DEPOSIT_WIDTHS = [1.8, 3.3, 0.9, 1.0, 1.2, 2.0, 1.2, 0.9, 0.9, 1.5, 1.5]

# 2–13 项列头（来自银协 2019 版格式）
BLOCK_HEADERS: dict[int, tuple[list[str], list[float]]] = {
    2: (["借款人名称", "借款账号", "币种", "余额", "借款日期", "到期日期", "利率",
         "抵（质）押品/担保人", "备注"],
        [1.8, 2.0, 0.9, 1.3, 1.3, 1.3, 0.9, 1.8, 1.6]),
    3: (["账户名称", "银行账号", "币种", "注销账户日"], [3.4, 4.0, 1.6, 2.6]),
    4: (["账户名称", "银行结算账号/借据编号/贷款账号", "资金借入方", "币种", "利率",
         "余额", "贷款起止日期", "备注"],
        [1.8, 2.8, 1.7, 0.9, 0.9, 1.3, 1.9, 1.5]),
    5: (["账户名称", "银行结算账号/借据编号/贷款账号", "资金借出方", "币种", "利率",
         "余额", "贷款起止日期", "备注"],
        [1.8, 2.8, 1.7, 0.9, 0.9, 1.3, 1.9, 1.5]),
    6: (["被担保人", "担保方式", "币种", "担保余额", "担保到期日", "担保合同编号", "备注"],
        [2.4, 1.8, 1.1, 2.0, 2.0, 2.6, 2.5]),
    7: (["银行承兑汇票号码", "结算账户账号", "币种", "票面金额", "出票日", "到期日",
         "抵（质）押品"],
        [2.8, 2.8, 1.2, 2.3, 1.8, 1.8, 2.5]),
    8: (["商业汇票号码", "承兑人名称", "币种", "票面金额", "出票日", "到期日", "贴现日",
         "贴现率", "贴现净额"],
        [2.2, 2.2, 1.1, 1.8, 1.5, 1.5, 1.5, 1.4, 1.9]),
    9: (["商业汇票号码", "承兑人名称", "币种", "票面金额", "出票日", "到期日"],
        [3.0, 3.0, 1.5, 2.5, 2.0, 2.5]),
    10: (["信用证号码", "受益人", "币种", "信用证金额", "到期日", "未使用金额"],
         [2.6, 2.6, 1.5, 2.6, 2.2, 2.6]),
    11: (["类别", "合约号码", "贵行卖出币种", "贵行买入币种", "未履行的合约买卖金额",
          "汇率", "交收日期"],
         [1.8, 2.4, 2.2, 2.2, 2.9, 1.8, 2.3]),
    12: (["证券或其他产权文件名称", "证券代码或产权文件编号", "数量", "币种", "金额"],
         [3.8, 4.4, 1.8, 1.6, 2.6]),
    13: (["产品名称", "产品类型（封闭式/开放式）", "币种", "持有份额", "产品净值",
          "购买日", "到期日", "是否被用于担保或存在其他使用限制"],
         [2.2, 2.0, 1.2, 1.8, 1.6, 1.6, 1.6, 2.6]),
}

BLOCK_TITLES: dict[int, str] = {
    2: "2. 银行借款",
    3: "3. 自{}至{}期间内注销的银行存款账户",
    4: "4. 本公司作为委托人的委托贷款",
    5: "5. 本公司作为借款人的委托贷款",
    6: "6. 担保",
    7: "7. 本公司为出票人且由贵行承兑而尚未支付的银行承兑汇票",
    8: "8. 本公司向贵行已贴现而尚未到期的商业汇票",
    9: "9. 本公司为持票人且由贵行托收（或由本公司提示付款）的商业汇票",
    10: "10. 本公司为申请人、由贵行开具的、未履行完毕的不可撤销信用证",
    11: "11. 本公司与贵行之间未履行完毕的外汇买卖合约",
    12: "12. 本公司存放于贵行托管的证券或其他产权文件",
    13: "13. 本公司购买的由贵行发行的未到期银行理财产品",
}

BLOCK_CLOSINGS: dict[int, str] = {
    2: "除上述列示的银行借款外，本公司并无自贵行的其他借款。",
    3: "除上述列示的注销账户外，本公司在此期间并未在贵行注销其他账户。",
    4: "除上述列示的委托贷款外，本公司并无通过贵行办理的其他以本公司作为委托人的委托贷款。",
    5: "除上述列示的委托贷款外，本公司并无通过贵行办理的其他以本公司作为借款人的委托贷款。",
    6: "除上述列示的担保外，本公司并无其他以贵行为担保受益人的担保，亦无贵行提供的其他担保。",
    7: "除上述列示的银行承兑汇票外，本公司并无由贵行承兑而尚未支付的其他银行承兑汇票。",
    8: "除上述列示的商业汇票外，本公司并无向贵行已贴现而尚未到期的其他商业汇票。",
    9: "除上述列示的商业汇票外，本公司并无由贵行托收（或由本公司提示付款）的其他商业汇票。",
    10: "除上述列示的不可撤销信用证外，本公司并无由贵行开具的、未履行完毕的其他不可撤销信用证。",
    11: "除上述列示的外汇买卖合约外，本公司并无与贵行之间未履行完毕的其他外汇买卖合约。",
    12: "除上述列示的证券或其他产权文件外，本公司并无存放于贵行托管的其他证券或其他产权文件。",
    13: "除上述列示的银行理财产品外，本公司并无购买其他由贵行发行的理财产品。",
}


@dataclass
class Account:
    bank: str                      # 银行名称（同一银行的多个账号归到一份函证）
    account_no: str
    currency: str = "CNY"
    account_type: str = "基本户"
    balance: Decimal = ZERO
    rate: str = ""
    remark: str = ""


@dataclass
class Config:
    company: str
    firm: str
    year: int
    base_date: _dt.date
    reply_address: str = ""
    contact: str = ""
    phone: str = ""
    postcode: str = ""
    email: str = ""
    prefix: str = ""               # 编号前缀，如 2025-YH-
    blank_policy: str = "none"     # none：其余项统一填「无」；leave：留空


@dataclass
class Result:
    output_dir: Path | None = None
    files: list[Path] = field(default_factory=list)
    messages: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    stats: dict = field(default_factory=dict)


# ---------------------------------------------------------------- 排版小工具

def _cn(run, name: str = "宋体", size: float = 10.5, bold: bool = False) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rfonts.set(qn(attr), name)


def _para(doc, text: str = "", size: float = 10.5, bold: bool = False,
          align=None, indent: bool = False, space_after: float = 2.0,
          space_before: float = 0.0, font: str = "宋体"):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = 1.15
    if indent:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    if align is not None:
        p.alignment = align
    if text:
        _cn(p.add_run(text), font, size, bold)
    return p


def _cell(cell, text: str, size: float = 7.5, bold: bool = False,
          align=WD_ALIGN_PARAGRAPH.CENTER) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    _cn(p.add_run(str(text)), "宋体", size, bold)


def _table(doc, headers: list[str], widths: list[float], data: list[list[str]]):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, head in enumerate(headers):
        _cell(table.rows[0].cells[i], head, size=7.5, bold=True)
    for row in data:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            _cell(cells[i], value, size=7.5)
    total = sum(widths) or 1.0
    for i, weight in enumerate(widths):
        width = Cm(weight / total * 16.4)
        for cell in table.columns[i].cells:
            cell.width = width
    return table


# ---------------------------------------------------------------- 生成

def _money(value: Decimal) -> str:
    return f"{value:,.2f}"


def _cn_date(d: _dt.date) -> str:
    return f"{d.year}年{d.month}月{d.day}日"


def _build_one(cfg: Config, bank: str, accounts: list[Account], number: str) -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    _para(doc, "银行询证函", size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
          space_after=6, font="宋体")
    _para(doc, f"编号：{number}", size=10.5, space_after=8)

    _para(doc, f"{bank}：", size=10.5, bold=True, space_after=2)
    _para(doc, f"本公司聘请的{cfg.firm}正在对本公司{cfg.year}年度财务报表进行审计，"
               f"按照中国注册会计师审计准则的要求，应当询证本公司与贵行相关的信息。"
               f"下列第1-14项信息出自本公司的记录：", indent=True, space_after=2)
    _para(doc, "（1）如与贵行记录相符，请在本函“结论”部分签章或签发电子签名；",
          indent=True, space_after=2)
    _para(doc, "（2）如有不符，请在本函“结论”部分列明不符项目及具体内容，并签章或签发电子签名。",
          indent=True, space_after=2)

    _para(doc, f"本公司谨授权贵行将回函直接寄至{cfg.firm}，地址及联系方式如下：",
          indent=True, space_after=2)
    _para(doc, f"回函地址：{cfg.reply_address}", space_after=1)
    _para(doc, f"联系人：{cfg.contact}　　电话：{cfg.phone}　　邮编：{cfg.postcode}",
          space_after=1)
    _para(doc, f"电子邮箱：{cfg.email}", space_after=8)

    base = _cn_date(cfg.base_date)
    _para(doc, f"截至 {base}（即“函证基准日”），本公司与贵行相关的信息列示如下：",
          indent=True, space_after=4)

    blank = "无" if cfg.blank_policy == "none" else ""

    # ---- 1 银行存款
    _para(doc, "1. 银行存款", bold=True, space_before=4, space_after=2)
    deposit_rows: list[list[str]] = []
    for acc in accounts:
        deposit_rows.append([
            cfg.company, acc.account_no, acc.currency, acc.rate or blank,
            acc.account_type, _money(acc.balance), "否", "无", "无", "否",
            acc.remark or blank,
        ])
    if not deposit_rows:
        deposit_rows.append([""] * len(DEPOSIT_HEADERS))
    _table(doc, DEPOSIT_HEADERS, DEPOSIT_WIDTHS, deposit_rows)
    _para(doc, "除上述列示的银行存款（包括余额为零的存款账户）外，本公司并无在贵行的其他存款。",
          size=9, space_before=2, space_after=8)

    # ---- 2–13
    year_start = _cn_date(_dt.date(cfg.year, 1, 1))
    for idx in range(2, 14):
        title = BLOCK_TITLES[idx]
        if idx == 3:
            title = title.format(year_start, base)
        _para(doc, title, bold=True, space_before=4, space_after=2)
        headers, widths = BLOCK_HEADERS[idx]
        if blank:
            rows = [["无"] * len(headers)]
        else:
            rows = [[""] * len(headers)]
        _table(doc, headers, widths, rows)
        _para(doc, BLOCK_CLOSINGS[idx], size=9, space_before=2, space_after=8)

    # ---- 14 其他
    _para(doc, "14. 其他", bold=True, space_before=4, space_after=2)
    _para(doc, blank or "（请列明其他需询证事项）", size=10.5, space_after=10)

    # ---- 签章区
    _para(doc, "（本函仅为复核账目之用，并非催款结算。若款项在上述日期之后已经付清，仍请及时函复为盼。）",
          size=9, space_after=10)
    _para(doc, f"{cfg.company}（签章）", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=2)
    _para(doc, "年　　月　　日", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=14)

    # ---- 银行填列区
    _para(doc, "以下由被询证银行填列", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _para(doc, "结论：", bold=True, space_after=2)
    _para(doc, "经贵行核对，所函证项目与本公司记载信息相符。特此函复。",
          size=10, space_after=2)
    _para(doc, "（银行签章）　　　　　　经办人：　　　　　　时间：　　　年　　月　　日",
          size=10, space_after=8)
    _para(doc, "如有不符，请在此列明不符项目及具体内容：", size=10, space_after=2)
    _para(doc, "＿" * 46, size=9, space_after=2)
    _para(doc, "＿" * 46, size=9, space_after=2)
    _para(doc, "＿" * 46, size=9, space_after=12)
    _para(doc, "（银行签章）　　　　　　经办人：　　　　　　时间：　　　年　　月　　日",
          size=10, space_after=0)
    return doc


def run(cfg: Config, accounts: list[Account], output_dir: str | Path) -> Result:
    result = Result(output_dir=Path(output_dir))
    result.output_dir.mkdir(parents=True, exist_ok=True)

    groups: dict[str, list[Account]] = {}
    for acc in accounts:
        bank = (acc.bank or "").strip()
        if not bank:
            continue
        groups.setdefault(bank, []).append(acc)

    if not groups:
        result.warnings.append("没有可用的银行账户，未生成任何函证。")
        return result

    used: set[str] = set()
    for i, (bank, accs) in enumerate(groups.items(), start=1):
        number = f"{cfg.prefix}{i:03d}" if cfg.prefix else str(i)
        doc = _build_one(cfg, bank, accs, number)
        safe = bank.replace("/", "_").replace("\\", "_").replace(":", "_").strip()
        name = f"{safe}-银行询证函.docx"
        target = result.output_dir / name
        k = 2
        while target.exists() or target.name in used:
            target = result.output_dir / f"{safe}-银行询证函_{k}.docx"
            k += 1
        used.add(target.name)
        doc.save(target)
        result.files.append(target)

    result.stats = {
        "banks": len(groups),
        "accounts": sum(len(v) for v in groups.values()),
        "files": len(result.files),
    }
    result.messages.append(f"已生成 {len(result.files)} 份银行询证函，覆盖 {result.stats['accounts']} 个账户。")
    return result
