"""账龄自动划分。

把往来明细账里「还没结算的发生额」还原出来：按先欠先还（FIFO）假设，
用收款（或付款）逐笔冲掉最早的发生额，剩下的就是期末余额的构成，
再按基准日算每笔的账龄，落入区间。

方向约定：每个往来科目先判断是借方余额还是贷方余额。
  应收类（应收/预付/其他应收）：借方 = 发生，贷方 = 收回
  应付类（应付/预收/其他应付）：贷方 = 发生，借方 = 支付
两者相反，所以统一折算成一个「净增减」的有符号金额，正数为增加。
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

from . import tableio
from .tableio import TableError
from .textutil import clean_text, company_match, fmt_money, parse_amount, parse_date

ZERO = Decimal("0")
TOL = Decimal("0.005")

OPENING_WORDS = ("期初", "年初", "上年结转", "上期结转", "期初余额", "结转上年")


@dataclass(frozen=True)
class Bucket:
    """一个账龄区间。upper 是相对基准日的天数上限，None 表示无上限。"""
    name: str
    upper: int | None


YEAR_BUCKETS: tuple[Bucket, ...] = (
    Bucket("1年以内", 365),
    Bucket("1-2年", 730),
    Bucket("2-3年", 1095),
    Bucket("3年以上", None),
)

MONTH_BUCKETS: tuple[Bucket, ...] = (
    Bucket("1个月以内", 30),
    Bucket("1-3个月", 90),
    Bucket("3-6个月", 180),
    Bucket("6-12个月", 365),
    Bucket("1-2年", 730),
    Bucket("2年以上", None),
)

SCHEMES = {"year": YEAR_BUCKETS, "month": MONTH_BUCKETS}


@dataclass
class Options:
    base_date: _dt.date
    scheme: str = "year"                 # year / month
    side: str = "auto"                   # auto / debit / credit
    opening: str = "oldest"              # oldest（无上期表）/ carry（用上期表结转）
    prev_base: _dt.date | None = None    # 上期账龄表的基准日

    @property
    def buckets(self) -> tuple[Bucket, ...]:
        return SCHEMES.get(self.scheme, YEAR_BUCKETS)


@dataclass
class Line:
    row: int
    date: _dt.date | None
    voucher: str
    party: str
    account: str
    summary: str
    signed: Decimal = ZERO
    opening: bool = False
    note: str = ""


@dataclass
class Result:
    output_path: Path | None = None
    stats: dict = None
    messages: list = None
    warnings: list = None

    def __post_init__(self):
        self.stats = self.stats or {}
        self.messages = self.messages or []
        self.warnings = self.warnings or []


# ---------------------------------------------------------------- 读入

def _pick(row, index):
    if index is None or index < 0 or index >= len(row):
        return None
    return row[index]


def _resolve_side(account: str, forced: str) -> str:
    """判断科目是借方余额还是贷方余额。"""
    if forced in ("debit", "credit"):
        return forced
    name = account or ""
    if "其他应付" in name or "应付" in name or "预收" in name:
        return "credit"
    if "其他应收" in name or "应收" in name or "预付" in name:
        return "debit"
    return "debit"          # 判断不出来时按资产类处理，并在提示里说明


def _build_lines(table, mapping: dict, options: Options) -> tuple[list[Line], list[tuple]]:
    lines: list[Line] = []
    notes: list[tuple] = []
    year_hint = options.base_date.year

    for i, raw in enumerate(table.rows):
        excel_row = table.first_data_row + i
        party = clean_text(_pick(raw, mapping.get("party")))
        account = clean_text(_pick(raw, mapping.get("account")))
        summary = clean_text(_pick(raw, mapping.get("summary")))
        voucher = clean_text(_pick(raw, mapping.get("voucher")))
        date_value = _pick(raw, mapping.get("date"))

        debit, derr = parse_amount(_pick(raw, mapping.get("debit")))
        credit, cerr = parse_amount(_pick(raw, mapping.get("credit")))
        debit = debit or ZERO
        credit = credit or ZERO

        # 整行空白
        if not party and not account and not summary and not debit and not credit:
            continue

        line = Line(row=excel_row, date=None, voucher=voucher, party=party,
                    account=account, summary=summary)

        if not party:
            line.party = "（未填往来单位）"
            line.note = "缺少往来单位，已单独归集"

        # 期初：摘要里带「期初」字样
        is_opening = any(word in summary for word in OPENING_WORDS)
        date = parse_date(date_value, year_hint)
        line.date = date
        line.opening = is_opening

        if date is None and not is_opening:
            line.note = "日期缺失或无法识别，已归入最老一档"
            notes.append(("日期缺失", line.party, excel_row,
                          f"「{summary or '（无摘要）'}」金额 {fmt_money(debit - credit)} 没有可用日期"))

        side = _resolve_side(account, options.side)
        line.signed = (debit - credit) if side == "debit" else (credit - debit)

        if derr == "非数字" or cerr == "非数字":
            line.note = (line.note + "；" if line.note else "") + "金额列无法识别为数字，按 0 处理"
            notes.append(("金额异常", line.party, excel_row,
                          f"金额无法识别：借 {_pick(raw, mapping.get('debit'))!r} / "
                          f"贷 {_pick(raw, mapping.get('credit'))!r}"))
        lines.append(line)

    return lines, notes


def _group(lines: list[Line]) -> dict[tuple[str, str], list[Line]]:
    groups: dict[tuple[str, str], list[Line]] = {}
    for line in lines:
        groups.setdefault((line.account, line.party), []).append(line)
    return groups


# ---------------------------------------------------------------- 核销

def _settle(items: list[Line]) -> tuple[list[tuple], Decimal, list[Line]]:
    """FIFO 核销。

    返回 (remaining, overflow, opening_used)
      remaining   : [(date, amount, line)]，未核销的增加额
      overflow    : 减少额冲完之后仍多出的部分，即余额为负
      opening_used: 参与核销的期初行
    """
    inc: list[tuple] = []      # (date 或 None, 剩余金额, line)
    dec: list[tuple] = []      # (date 或 None, 冲减金额, line)

    for line in items:
        if abs(line.signed) <= TOL:
            continue
        if line.signed > 0:
            inc.append([line.date, line.signed, line])
        else:
            dec.append([line.date, -line.signed, line])

    # 期初排在最前（先欠先还，最早被冲掉）
    def sort_key(item):
        date = item[0]
        return (date is not None, date or _dt.date(1900, 1, 1))

    inc.sort(key=sort_key)
    dec.sort(key=sort_key)

    overflow = ZERO
    for d_item in dec:
        need = d_item[1]
        for item in inc:
            if need <= TOL:
                break
            if item[1] <= TOL:
                continue
            take = min(item[1], need)
            item[1] -= take
            need -= take
        if need > TOL:
            overflow += need

    remaining = [(item[0], item[1], item[2]) for item in inc if item[1] > TOL]
    return remaining, overflow, [item[2] for item in inc if item[2].opening]


def _bucket_of(days: int | None, buckets: tuple[Bucket, ...]) -> str:
    """账龄天数 → 区间名。天数未知（期初无来源）时归最老一档。"""
    if days is None:
        return buckets[-1].name
    for bucket in buckets:
        if bucket.upper is None or days <= bucket.upper:
            return bucket.name
    return buckets[-1].name


# ---------------------------------------------------------------- 上期表

def load_previous(path: str, sheet: str, header_row: int,
                  buckets: tuple[Bucket, ...]) -> tuple[dict, list[str]]:
    """读上期账龄表（矩阵式：往来单位 + 各区间金额列）。

    返回 ({单位: {区间名: 金额}}, 警告)。识别不出区间列时返回空字典。
    """
    table = tableio.read_table(path, sheet, header_row)
    headers = [clean_text(h) for h in table.headers]

    names = [b.name for b in buckets]
    cols: dict[str, int] = {}
    party_col = None
    for idx, head in enumerate(headers):
        for name in names:
            if head == name or head.replace(" ", "") == name:
                cols.setdefault(name, idx)
        if party_col is None and any(k in head for k in ("往来单位", "客户", "供应商", "单位")):
            party_col = idx

    if party_col is None or not cols:
        return {}, ["上期账龄表无法识别：需要一列往来单位，以及至少一个与当前区间同名的金额列。"]

    data: dict[str, dict[str, Decimal]] = {}
    for row in table.rows:
        party = clean_text(_pick(row, party_col))
        if not party:
            continue
        values = {}
        for name, idx in cols.items():
            amount, _err = parse_amount(_pick(row, idx))
            if amount:
                values[name] = values.get(name, ZERO) + amount
        if values:
            data[party] = values
    warnings = []
    if not data:
        warnings.append("上期账龄表里没有读到有效金额，将按「归入最老一档」处理期初。")
    return data, warnings


def _carry(prev_values: dict, buckets: tuple[Bucket, ...],
           shift_years: int) -> dict[str, Decimal]:
    """把上期各档金额按年数差整体后移。"""
    names = [b.name for b in buckets]
    index = {name: i for i, name in enumerate(names)}
    result = {name: ZERO for name in names}
    for name, amount in prev_values.items():
        if name not in index:
            continue
        target = min(index[name] + max(0, shift_years), len(names) - 1)
        result[names[target]] += amount
    return result


# ---------------------------------------------------------------- 主流程

def run(path: str, sheet: str, header_row: int, mapping: dict, options: Options,
        previous: dict | None = None) -> Result:
    table = tableio.read_table(path, sheet, header_row)
    lines, notes = _build_lines(table, mapping, options)
    if not lines:
        raise TableError("没有读到可用的明细行，请检查表头行和字段映射。")

    buckets = options.buckets
    names = [b.name for b in buckets]
    groups = _group(lines)

    summary_rows: list[list] = []
    detail_rows: list[list] = []
    abnormal_rows: list[list] = []
    review_rows: list[list] = [list(n) for n in notes]

    totals = {name: ZERO for name in names}
    grand_total = ZERO
    shift_years = 0
    if options.prev_base:
        shift_years = max(0, round((options.base_date - options.prev_base).days / 365))

    for (account, party), items in groups.items():
        remaining, overflow, _opening_lines = _settle(items)
        amounts = {name: ZERO for name in names}

        prev_values = (previous or {}).get(party) if previous else None
        carry_mode = options.opening == "carry" and bool(prev_values)

        # 期初部分：carry 模式下按上期档位分摊，其余按 FIFO 结果落档
        opening_left = sum((amount for date, amount, line in remaining
                            if line is not None and line.opening), ZERO)
        opening_total = sum((line.signed for line in items if line.opening), ZERO)

        if carry_mode and opening_total > TOL and opening_left > TOL:
            carried = _carry(prev_values, buckets, shift_years)
            ratio = opening_left / opening_total
            if ratio > Decimal("1.001"):
                ratio = Decimal("1")
            for name, amount in carried.items():
                amounts[name] += amount * ratio
            review_rows.append(["期初结转", party, "",
                                f"期初按上期账龄表结转（基准日相差 {shift_years} 年），"
                                f"剩余期初 {fmt_money(opening_left)}，按比例 {ratio:.2%} 分摊"])

        for date, amount, line in remaining:
            if carry_mode and line is not None and line.opening:
                continue                     # 已按上期表分摊
            days = None if date is None else (options.base_date - date).days
            name = _bucket_of(days, buckets)
            amounts[name] += amount

            note = line.note if line is not None else ""
            if date is None and not note:
                note = "期初或日期缺失，归入最老一档"
            detail_rows.append([
                account, party, line.row if line else "",
                date, line.voucher if line else "", line.summary if line else "",
                amount, days if days is not None else "未知", name, note,
            ])

        opening_lines = [line for line in items if line.opening and line.signed > TOL]
        if opening_lines and not carry_mode:
            opening_sum = sum((line.signed for line in opening_lines), ZERO)
            review_rows.append(["期初无来源", party, opening_lines[0].row,
                                f"期初余额 {fmt_money(opening_sum)} 没有对应日期，"
                                f"已整块归入「{names[-1]}」，需人工确认实际账龄"])

        if overflow > TOL:
            advanced = sum((line.signed for line in items if line.signed > 0), ZERO)
            reduced = sum((-line.signed for line in items if line.signed < 0), ZERO)
            abnormal_rows.append([account, party, fmt_money(-overflow),
                                  fmt_money(advanced), fmt_money(reduced),
                                  "累计收回大于累计发生，余额为负，应重分类（如应收贷方余额转预收）"])
            review_rows.append(["方向异常", party, "", "余额为负，未计入账龄表"])

        row_total = sum(amounts.values(), ZERO)
        if abs(row_total) <= TOL and not any(abs(v) > TOL for v in amounts.values()):
            continue

        summary_rows.append([account, party] + [amounts[name] for name in names] + [row_total])
        grand_total += row_total
        for name in names:
            totals[name] += amounts[name]

    detail_rows.sort(key=lambda r: (r[0], r[1], r[3] is None, r[3] or _dt.date(9999, 1, 1)))
    summary_rows.sort(key=lambda r: (r[0], -float(r[-1])))
    summary_rows.append(["合计", ""] + [totals[name] for name in names] + [grand_total])

    # 疑似重名客户
    parties = sorted({party for _a, party in groups})
    for i, left in enumerate(parties):
        for right in parties[i + 1:]:
            if left != right and company_match(left, right):
                review_rows.append(["名称疑似重复", left, "",
                                    f"与「{right}」可能是同一单位，未自动合并，请确认"])

    stats = {
        "input_rows": len(table.rows),
        "groups": len([(a, p) for (a, p), v in groups.items()
                       if any(abs(x.signed) > TOL for x in v)]),
        "balance": fmt_money(grand_total),
        "abnormal": len(abnormal_rows),
        "review": len(review_rows),
        "detail": len(detail_rows),
    }
    stats.update({f"档_{name}": fmt_money(totals[name]) for name in names})

    output = _write(path, options, names, summary_rows, detail_rows,
                    abnormal_rows, review_rows, totals, grand_total)
    result = Result(output_path=output, stats=stats)

    negative_old = totals[names[-1]]
    if negative_old > TOL:
        result.messages.append(
            f"最老一档「{names[-1]}」合计 {fmt_money(negative_old)}，多为期初或日期缺失的余额，建议优先核对。")
    if abnormal_rows:
        result.messages.append(f"有 {len(abnormal_rows)} 个单位余额方向异常，已单独列出，未计入账龄表。")
    if options.opening == "carry" and previous:
        result.messages.append(f"期初已按上期账龄表结转（基准日相差 {shift_years} 年）。")
    elif options.opening == "carry":
        result.messages.append("选择了「按上期表结转」，但没有提供上期表，期初已归入最老一档。")
    return result


# ---------------------------------------------------------------- 写出

def _write(src_path: str, options: Options, names: list[str], summary_rows, detail_rows,
           abnormal_rows, review_rows, totals, grand_total) -> Path:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)

    bucket_items = [(name, fmt_money(totals[name])) for name in names]
    items = [("#账龄分布", "")] + bucket_items + [
        ("期末余额合计", fmt_money(grand_total)),
        ("#核对情况", ""),
        ("往来单位数", len({r[1] for r in summary_rows if r[0] != "合计"})),
        ("未核销笔数", len(detail_rows)),
        ("方向异常单位", len(abnormal_rows)),
        ("需人工确认", len(review_rows)),
        ("#参数", ""),
        ("基准日", options.base_date.isoformat()),
        ("区间方案", "按年四档" if options.scheme == "year" else "按月六档"),
        ("期初处理", "按上期表结转" if options.opening == "carry" else "归入最老一档"),
    ]
    warnings = []
    if not detail_rows:
        warnings.append("没有可列入账龄的余额，请检查明细账是否包含未核销的发生额。")
    legend = [
        ("1年以内", "账龄 0-365 天"),
        ("1-2年", "366-730 天"),
        ("最老一档", "超过上一档上限，或期初/日期缺失无法判断"),
        ("方向异常", "累计收回大于累计发生，余额为负，未计入账龄表"),
    ]
    tableio.add_summary_sheet(wb, "账龄汇总说明", items, warnings=warnings, legend=legend)

    headers = ["科目", "往来单位"] + names + ["合计"]
    tableio.add_table_sheet(
        wb, "账龄汇总表", headers, summary_rows,
        widths=[18, 26] + [12] * len(names) + [14],
        money_cols=set(range(3, 3 + len(names) + 1)))
    # 合计行加粗
    ws = wb["账龄汇总表"]
    from openpyxl.styles import Font
    for cell in ws[ws.max_row]:
        cell.font = Font(name="微软雅黑", size=10, bold=True)

    detail_headers = ["科目", "往来单位", "原始行", "发生日期", "凭证号", "摘要",
                      "未核销金额", "账龄天数", "账龄区间", "备注"]
    tableio.add_table_sheet(
        wb, "账龄明细", detail_headers, detail_rows,
        widths=[18, 24, 8, 12, 12, 34, 14, 10, 12, 30],
        money_cols={7})

    tableio.add_table_sheet(
        wb, "方向异常", ["科目", "往来单位", "期末余额", "累计发生", "累计收回", "说明"],
        abnormal_rows, widths=[18, 26, 14, 14, 14, 46],
        money_cols={3, 4, 5}, fills=[tableio.WARN_FILL] * len(abnormal_rows))

    tableio.add_table_sheet(
        wb, "需人工确认", ["类型", "往来单位", "原始行", "说明"], review_rows,
        widths=[14, 24, 8, 60], fills=[tableio.GROUP_FILL] * len(review_rows))

    stem = Path(src_path).stem
    target = tableio.unique_path(Path(src_path).parent, f"{stem}_账龄分析结果")
    return tableio.safe_save(wb, target)
