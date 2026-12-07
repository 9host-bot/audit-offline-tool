"""对方科目自动生成引擎。

按凭证编号把序时账切成 Block（同一张凭证），在 Block 内把借贷两方按出现顺序
两两配对（FIFO）。一对多时按配对结果拆行，保证每一行都跟自己的对方科目金额相等，
输出行数可能多于输入行数，但借贷仍然平衡——与原版工具箱的口径一致。

不修改原始文件，结果另存为 "<原名>_对方科目结果.xlsx"。
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from . import tableio
from .tableio import TableError
from .textutil import clean_text, fmt_money, parse_amount, parse_date, parse_direction

ZERO = Decimal("0")
TOL = Decimal("0.005")

ERR_NO_DATE = "日期无法识别"
ERR_NO_VOUCHER = "缺少凭证编号"
ERR_NO_ACCOUNT = "缺少科目名称"
ERR_ZERO = "金额为空或为零"
ERR_BOTH = "借方金额和贷方金额同时存在"
ERR_BAD_AMOUNT = "金额不是有效数字"
ERR_BAD_DIRECTION = "方向无法识别"
ERR_UNBALANCED = "该凭证借贷金额不相等"
ERR_NO_OPPOSITE = "该凭证没有可用的对方分录"


@dataclass
class Line:
    seq: int                 # 原始顺序（数据行序号，1 基）
    excel_row: int
    raw: list
    date: _dt.date | None = None
    voucher: str = ""
    summary: str = ""
    account: str = ""
    debit: Decimal | None = None
    credit: Decimal | None = None
    error: str = ""
    hint: str = ""

    @property
    def amount(self) -> Decimal:
        return self.debit or self.credit or ZERO

    @property
    def is_debit(self) -> bool:
        return bool(self.debit)


@dataclass
class OutRow:
    source: Line
    amount: Decimal
    is_debit: bool
    opposite: str = ""
    hint: str = ""
    error: str = ""


@dataclass
class Result:
    output_path: Path | None = None
    stats: dict = field(default_factory=dict)
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    messages: list = field(default_factory=list)


@dataclass
class Options:
    mode: str = "split"          # split=借贷分列, single=方向+金额
    check_date: bool = True
    split_rows: bool = True      # True=一对多拆行（与原版一致）；False=多科目并列一行
    balance_tolerance: Decimal = TOL


def _pick(row, index):
    if index is None:
        return None
    return row[index] if index < len(row) else None


def _build_lines(table: tableio.Table, mapping: dict, options: Options) -> list[Line]:
    lines: list[Line] = []
    year_hint = None
    for i, raw in enumerate(table.rows, start=1):
        line = Line(seq=i, excel_row=table.first_data_row + i - 1, raw=list(raw))
        line.voucher = clean_text(_pick(raw, mapping.get("voucher"))) if "voucher" in mapping else ""
        line.summary = clean_text(_pick(raw, mapping.get("summary"))) if "summary" in mapping else ""
        line.account = clean_text(_pick(raw, mapping.get("account"))) if "account" in mapping else ""

        date_value = _pick(raw, mapping.get("date"))
        line.date = parse_date(date_value) if "date" in mapping else None
        if line.date and not year_hint:
            year_hint = line.date.year
        elif line.date is None and year_hint:
            line.date = parse_date(date_value, year_hint)

        if options.mode == "split":
            debit, derr = parse_amount(_pick(raw, mapping.get("debit")))
            credit, cerr = parse_amount(_pick(raw, mapping.get("credit")))
            if derr == "非数字" or cerr == "非数字":
                bad_col = mapping.get("debit") if derr == "非数字" else mapping.get("credit")
                line.error = ERR_BAD_AMOUNT
                line.hint = f"金额列「{clean_text(_pick(raw, bad_col))}」无法识别为数字"
                lines.append(line)
                continue
            # 红字分录：借方为负等于贷方，反之亦然
            if debit is not None and debit < 0:
                credit = (credit or ZERO) + (-debit)
                debit = None
                line.hint = "原金额为负数，已按相反方向处理"
            if credit is not None and credit < 0:
                debit = (debit or ZERO) + (-credit)
                credit = None
                line.hint = "原金额为负数，已按相反方向处理"
            if debit and credit:
                line.error = ERR_BOTH
                line.hint = f"借方 {fmt_money(debit)}，贷方 {fmt_money(credit)}"
                lines.append(line)
                continue
            line.debit, line.credit = debit, credit
        else:
            direction = parse_direction(_pick(raw, mapping.get("direction")), allow_cash_words=True)
            amount, aerr = parse_amount(_pick(raw, mapping.get("amount")))
            if direction is None:
                line.error = ERR_BAD_DIRECTION
                line.hint = f"方向列取值「{clean_text(_pick(raw, mapping.get('direction')))}」无法识别"
                lines.append(line)
                continue
            if aerr == "非数字":
                line.error = ERR_BAD_AMOUNT
                lines.append(line)
                continue
            if amount is None:
                line.error = ERR_ZERO
                lines.append(line)
                continue
            if amount < 0:
                amount = -amount
                direction = "credit" if direction == "debit" else "debit"
                line.hint = "原金额为负数，已按相反方向处理"
            if direction == "debit":
                line.debit = amount
            else:
                line.credit = amount

        if not line.debit and not line.credit:
            line.error = ERR_ZERO
        if not line.account:
            line.error = line.error or ERR_NO_ACCOUNT
        if options.check_date and line.date is None:
            line.error = line.error or ERR_NO_DATE
        if not line.voucher:
            line.error = line.error or ERR_NO_VOUCHER
        lines.append(line)
    return lines


def _split_blocks(lines: list[Line]):
    """按凭证号连续段切 Block。返回 [(voucher, [lines])], 以及重复凭证号提醒。"""
    blocks = []
    warnings = []
    current_key = None
    current = []
    segments: dict[str, int] = {}
    for line in lines:
        key = line.voucher
        if not key:
            if current:
                blocks.append((current_key, current))
                current, current_key = [], None
            line.error = line.error or ERR_NO_VOUCHER
            blocks.append((None, [line]))
            continue
        if current and key != current_key:
            blocks.append((current_key, current))
            current = []
            segments[key] = segments.get(key, 0) + 1
        elif current_key != key:
            segments[key] = segments.get(key, 0) + 1
        current_key = key
        current.append(line)
    if current:
        blocks.append((current_key, current))
    repeated = [k for k, n in segments.items() if n > 1]
    if repeated:
        preview = "、".join(repeated[:5]) + ("等" if len(repeated) > 5 else "")
        warnings.append(f"凭证号 {preview} 在数据中不连续出现多次，已按出现顺序分别作为独立凭证块处理，"
                        "请确认是否存在跨页拆分的凭证。")
    return blocks, warnings


def _unbalanced_cause(diff: Decimal, block: list[Line]) -> str:
    """差额定位提示：差额法 / 除2法 / 除9法。只做提示，不自动改数。"""
    target = abs(diff)
    amounts = [ln.amount for ln in block if ln.amount]
    for amount in amounts:
        if abs(amount - target) <= TOL:
            return "差额等于某笔分录金额，疑似漏记分录或单边入账"
    for amount in amounts:
        if abs(amount * 2 - target) <= TOL:
            return "差额为某行金额的 2 倍，疑似借贷方向记反"
    if target >= 9:
        try:
            if (diff % Decimal(9)) == 0 or (target % Decimal(9)) == 0:
                return "差额可被 9 整除，疑似数字错位或邻位颠倒"
        except Exception:  # noqa: BLE001
            pass
    return "未能按金额特征定位，建议按凭证号回到原始凭证与账簿核对"


def _unbalanced_rows(blocks) -> list[list]:
    rows = []
    for voucher, block in blocks:
        if not voucher:
            continue
        debits = [ln for ln in block if ln.debit]
        credits = [ln for ln in block if ln.credit]
        debit_total = sum((ln.debit for ln in debits), ZERO)
        credit_total = sum((ln.credit for ln in credits), ZERO)
        diff = debit_total - credit_total
        if abs(diff) <= TOL:
            continue
        rows.append([
            voucher,
            f"{block[0].excel_row}–{block[-1].excel_row}",
            len(block),
            fmt_money(debit_total),
            fmt_money(credit_total),
            fmt_money(diff),
            _unbalanced_cause(diff, block),
        ])
    return rows


def _fail_block(block: list[Line], reason: str, detail: str = "") -> list[OutRow]:
    text = reason + (f"（{detail}）" if detail else "")
    return [OutRow(source=line, amount=line.amount, is_debit=line.is_debit,
                   opposite="错误", error=text) for line in block]


def _pair_block(block: list[Line], options: Options) -> list[OutRow]:
    # 任何一行有硬错误，整张凭证都不生成对方科目（与原版一致）
    bad = next((ln for ln in block if ln.error), None)
    if bad is not None:
        return _fail_block(block, bad.error, bad.hint)

    debits = [ln for ln in block if ln.debit]
    credits = [ln for ln in block if ln.credit]
    if not debits or not credits:
        return _fail_block(block, ERR_NO_OPPOSITE)

    debit_total = sum((ln.debit for ln in debits), ZERO)
    credit_total = sum((ln.credit for ln in credits), ZERO)
    if abs(debit_total - credit_total) > options.balance_tolerance:
        diff = debit_total - credit_total
        return _fail_block(block, ERR_UNBALANCED,
                           f"借方合计 {fmt_money(debit_total)}，贷方合计 {fmt_money(credit_total)}，"
                           f"差额 {fmt_money(diff)}；{_unbalanced_cause(diff, block)}")

    if not options.split_rows:
        return _pair_flat(debits, credits)

    rows: list[OutRow] = []
    di = ci = 0
    rem_d = debits[0].debit
    rem_c = credits[0].credit
    parts: dict[int, list[Decimal]] = {}

    while di < len(debits) and ci < len(credits):
        d, c = debits[di], credits[ci]
        portion = min(rem_d, rem_c)
        if portion <= TOL:
            break
        parts.setdefault(d.seq, []).append(portion)
        parts.setdefault(c.seq, []).append(portion)
        rows.append(OutRow(source=d, amount=portion, is_debit=True, opposite=c.account))
        rows.append(OutRow(source=c, amount=portion, is_debit=False, opposite=d.account))
        rem_d -= portion
        rem_c -= portion
        if rem_d <= TOL:
            di += 1
            rem_d = debits[di].debit if di < len(debits) else ZERO
        if rem_c <= TOL:
            ci += 1
            rem_c = credits[ci].credit if ci < len(credits) else ZERO

    for line in block:
        portions = parts.get(line.seq, [])
        if len(portions) > 1:
            detail = " + ".join(fmt_money(x) for x in portions)
            hint = (f"原第 {line.excel_row} 行金额 {fmt_money(line.amount)} 对应 {len(portions)} 个对方分录，"
                    f"已按对方顺序 FIFO 拆为 {detail}")
            for row in rows:
                if row.source is line:
                    row.hint = hint
    return rows


def _pair_flat(debits: list[Line], credits: list[Line]) -> list[OutRow]:
    """不拆行的写法：多对方科目并列在一行，用「；」分隔，金额写在提示里。"""
    rows = []
    for line in debits + credits:
        opposites = credits if line.debit else debits
        names, amts = [], []
        remaining = line.amount
        for opp in opposites:
            if remaining <= TOL:
                break
            take = min(remaining, opp.amount)
            names.append(opp.account)
            amts.append(fmt_money(take))
            remaining -= take
        hint = ("对方金额：" + "；".join(amts)) if len(names) > 1 else ""
        rows.append(OutRow(source=line, amount=line.amount, is_debit=line.is_debit,
                           opposite="；".join(names), hint=hint))
    return rows


def _voucher_quality_warnings(lines: list[Line]) -> list[str]:
    """凭证编号质量检查：整列为空、或只选了凭证字。"""
    warnings = []
    vouchers = [ln.voucher for ln in lines if ln.voucher]
    if lines and not vouchers:
        warnings.append("凭证编号整列为空：无法按凭证分组，所有行都会因缺少凭证编号而标错，"
                        "请确认是否漏选了凭证编号字段。")
        return warnings
    values = set(vouchers)
    if len(values) >= 3:
        no_digit = sum(1 for v in values if not any(ch.isdigit() for ch in v))
        rows_per_voucher = len(vouchers) / max(1, len(values))
        if no_digit / len(values) > 0.6 and rows_per_voucher > 2:
            warnings.append(f"凭证编号可能不完整：{no_digit}/{len(values)} 个取值不含数字，"
                            f"平均每张凭证 {rows_per_voucher:.1f} 行，可能只选了凭证字（如「记」），"
                            "建议改选完整编号（如「记-001」）。")
    return warnings


def run(path: str, sheet: str, header_row: int, mapping: dict,
        options: Options | None = None, output_dir: str | None = None,
        output_name: str | None = None) -> Result:
    options = options or Options()
    result = Result()
    table = tableio.read_table(path, sheet, header_row)

    missing = [tableio.field_label(f) for f in tableio.REQUIRED["journal"] if f not in mapping]
    if options.mode == "split":
        if "debit" not in mapping and "credit" not in mapping:
            raise TableError("请至少映射「借方金额」或「贷方金额」中的一列。")
    else:
        if "direction" not in mapping or "amount" not in mapping:
            raise TableError("方向+金额格式需要映射「借贷方向」和「金额」两列。")
    if missing:
        raise TableError("缺少必要字段：" + "、".join(missing))

    lines = _build_lines(table, mapping, options)
    blocks, warnings = _split_blocks(lines)
    result.warnings.extend(warnings)
    result.warnings.extend(_voucher_quality_warnings(lines))

    out_rows: list[OutRow] = []
    for _voucher, block in blocks:
        out_rows.extend(_pair_block(block, options))

    normal = [r for r in out_rows if not r.error]
    bad_rows = [r for r in out_rows if r.error]
    result.errors = bad_rows

    headers = list(table.headers) + ["对方科目", "处理提示",
                                     "原始顺序（如果打乱顺序了，可以用这个找回顺序）"]
    money_cols = {i + 1 for i, h in enumerate(table.headers) if _is_money_header(h)}
    debit_col = mapping.get("debit")
    credit_col = mapping.get("credit")
    amount_col = mapping.get("amount")

    rows = []
    fills = []
    for order, row in enumerate(out_rows, start=1):
        values = [("" if cell is None else cell) for cell in row.source.raw]
        if not row.error:
            try:
                if options.mode == "split":
                    if row.is_debit:
                        if debit_col is not None:
                            values[debit_col] = float(row.amount)
                        if credit_col is not None:
                            values[credit_col] = None
                    else:
                        if credit_col is not None:
                            values[credit_col] = float(row.amount)
                        if debit_col is not None:
                            values[debit_col] = None
                elif amount_col is not None:
                    values[amount_col] = float(row.amount)
            except IndexError:
                pass
        values += [row.opposite, row.error or row.hint, order]
        rows.append(values)
        fills.append(tableio.WARN_FILL if row.error else (tableio.DEBIT_FILL if row.is_debit else None))

    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)

    bad_line_count = len({id(r.source) for r in bad_rows})
    bad_voucher_count = len({r.source.voucher for r in bad_rows if r.source.voucher})
    items = [
        ("原始数据行数", len(lines)),
        ("输出结果行数", len(rows)),
        ("正常结果行数", len(normal)),
        ("数据错误行数", bad_line_count),
        ("#补充信息", ""),
        ("凭证块数", len([b for v, b in blocks if v])),
        ("正常结果合计金额", fmt_money(sum((r.amount for r in normal), ZERO))),
        ("识别格式", "借方金额 + 贷方金额" if options.mode == "split" else "方向 + 金额"),
        ("输出方式", "一对多按 FIFO 拆行" if options.split_rows else "一对多并列在一行"),
        ("借贷不平凭证数", len(_unbalanced_rows(blocks)))
    ]
    warn_texts = []
    if bad_rows:
        warn_texts.append(f"本次共 {bad_line_count} 行数据错误（涉及 {bad_voucher_count} 张凭证），"
                          "错误凭证不生成对方科目，请结合「数据错误清单」人工核查。")
    warn_texts.extend(result.warnings)
    legend = [
        ("正常结果（浅蓝色 / 白色）", "已生成对方科目；浅蓝色为借方行，白色为贷方行"),
        ("数据错误（浅红色）", "原始数据存在异常，对方科目列显示「错误」，建议人工核查"),
    ]
    notes = [
        "同一凭证内借贷两方按分录出现顺序两两配对；一对多时金额按配对拆行，"
        "所以输出行数可能多于原始行数，但每行都跟自己的对方科目金额相等。",
        "「原始顺序」列用于筛选或排序后恢复原表顺序。",
        "原始文件不会被修改，结果另存为新文件。",
    ]
    tableio.add_summary_sheet(wb, "核对汇总", items, warnings=warn_texts, legend=legend, notes=notes)
    tableio.add_table_sheet(wb, "对方科目结果", headers, rows, fills=fills, money_cols=money_cols)

    unbalanced = _unbalanced_rows(blocks)
    if unbalanced:
        tableio.add_table_sheet(wb, "借贷不平凭证",
                                ["凭证编号", "原始行范围", "分录行数", "借方合计", "贷方合计",
                                 "差额（借−贷）", "疑似原因"],
                                unbalanced, fills=[tableio.WARN_FILL] * len(unbalanced),
                                widths=[16, 14, 10, 15, 15, 16, 60])

    if bad_rows:
        seen = set()
        err_rows = []
        for r in bad_rows:
            key = (r.source.excel_row, r.error)
            if key in seen:
                continue
            seen.add(key)
            err_rows.append([r.source.excel_row, r.source.voucher, r.source.account,
                             r.source.summary, r.error])
        tableio.add_table_sheet(wb, "数据错误清单",
                                ["原始行号", "凭证编号", "科目名称", "摘要", "错误原因"],
                                err_rows, fills=[tableio.WARN_FILL] * len(err_rows))

    base = Path(path)
    out_dir = Path(output_dir) if output_dir else base.parent
    stem = output_name or f"{base.stem}_对方科目结果"
    out_path = tableio.unique_path(out_dir, stem)
    tableio.safe_save(wb, out_path)

    result.output_path = out_path
    result.stats = {
        "input_rows": len(lines),
        "output_rows": len(rows),
        "normal_rows": len(normal),
        "error_rows": bad_line_count,
        "blocks": len([b for v, b in blocks if v]),
        "amount": fmt_money(sum((r.amount for r in normal), ZERO)),
    }
    result.messages = [f"原始数据 {len(lines)} 行，输出 {len(rows)} 行，"
                       f"正常 {len(normal)} 行，数据错误 {bad_line_count} 行。"]
    if bad_rows:
        result.messages.append(f"检测到 {bad_line_count} 行数据错误，可能存在账簿不全或原始数据异常。")
    return result


_MONEY_KEYS = ("金额", "借方", "贷方", "发生额", "余额", "价格", "amount", "debit", "credit")


def _is_money_header(text: str) -> bool:
    lowered = str(text or "").lower()
    return any(key in lowered for key in _MONEY_KEYS)
