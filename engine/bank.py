"""银行流水自动核对引擎。

序时账里的某一个银行账户记录 与 银行流水 双向核对：
  * 金额 + 资金方向一致，序时账日期落在银行交易日 -15 / +31 天以内
  * 摘要、对方户名、流水号/凭证号加权打分，决定能否逐笔确认
  * 等额重复交易两周内整体对应时标「组级一致」，不硬凑逐笔
  * 识别银行内退款/冲销、账内红字冲销、汇兑损益（无需核对）
  * 其余标「未核对」，即未达账项候选；输入异常的行也归入未核对，并在提示里写明原因

输出与工具箱一致：一张表把序时账与银行流水并排放在同一行，逐笔可以对着看。
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from . import tableio
from .tableio import TableError
from .textutil import (clean_text, common_phrase, company_match, date_in_text, extract_series,
                       fmt_money, parse_amount, parse_date, parse_direction, summary_evidence)

ZERO = Decimal("0")
TOL = Decimal("0.005")

ST_OK = "已核对"
ST_GROUP = "组级一致"
ST_BANK_OFFSET = "银行内冲销"
ST_BOOK_OFFSET = "账内冲销"
ST_SKIP = "无需核对"
ST_OPEN = "未核对"

OFFSET_WORDS = ("退款", "退回", "退汇", "退票", "失败", "冲正", "撤销", "作废", "冲销", "红字", "更正")
FX_WORDS = ("汇兑", "汇率", "折算差额", "外币折算")

JOURNAL_HEADERS = ["日期", "凭证号数", "科目编码", "科目名称", "序时账辅助信息", "借方金额", "贷方金额",
                   "序时账原始行", "银行流水原始行", "银行账户", "来源工作表", "交易日期", "交易类型",
                   "资金流出/支出金额", "资金流入/收入金额", "对方户名", "银行辅助信息", "流水号",
                   "核对状态", "处理提示"]

BANK_HEADERS = ["银行账户", "来源工作表", "交易日期", "交易类型", "资金流出/支出金额", "资金流入/收入金额",
                "对方户名", "银行辅助信息", "流水号", "银行流水原始行", "序时账原始行", "日期", "凭证号数",
                "科目编码", "科目名称", "序时账辅助信息", "借方金额", "贷方金额", "核对状态", "处理提示"]


@dataclass
class Item:
    seq: int
    excel_row: int
    raw: list
    date: _dt.date | None = None
    voucher: str = ""
    summary: str = ""
    account: str = ""
    account_code: str = ""
    party: str = ""
    serial: str = ""
    trade_type: str = ""
    series_no: int | None = None
    biz_date: _dt.date | None = None
    amount: Decimal | None = None
    flow: str = ""                  # in=资金流入, out=资金流出
    status: str = ""
    note: str = ""
    evidence: str = ""
    bad: bool = False
    partner: "Item | None" = None

    @property
    def usable(self) -> bool:
        return (not self.bad) and self.date is not None and self.amount is not None and self.flow != ""


@dataclass
class Options:
    back_days: int = 15
    forward_days: int = 31
    extend_months: int = 7
    extend: bool = True
    foreign_currency: bool = False
    include_children: bool = True
    auto_threshold: int = 55        # 逐笔核对的分数门槛
    group_window_days: int = 7      # 组级一致：同额重复交易允许的最大日期跨度


@dataclass
class Result:
    output_path: Path | None = None
    stats: dict = field(default_factory=dict)
    warnings: list = field(default_factory=list)
    messages: list = field(default_factory=list)


# ---------------------------------------------------------------- 读入

def _pick(row, index):
    return row[index] if index is not None and index < len(row) else None


def _side_amounts(raw, mapping, side_prefix):
    """解析金额与方向，返回 (金额, 流向, 错误)。"""
    if side_prefix == "journal":
        # 期时账的银行存款是资产科目：借方=流入，贷方=流出
        in_idx, out_idx = "debit", "credit"
        amount_idx, dir_idx = "amount", "direction"
    else:
        out_idx, in_idx = "b_outflow", "b_inflow"
        amount_idx, dir_idx = "b_amount", "b_direction"

    if out_idx in mapping or in_idx in mapping:
        out_v, oerr = parse_amount(_pick(raw, mapping.get(out_idx)))
        in_v, ierr = parse_amount(_pick(raw, mapping.get(in_idx)))
        if oerr == "非数字" and in_v:
            return abs(in_v), ("in" if in_v > 0 else "out"), ""
        if ierr == "非数字" and out_v:
            return abs(out_v), ("out" if out_v > 0 else "in"), ""
        if oerr == "非数字" or ierr == "非数字":
            return None, "", "金额列无法识别为数字"
        if out_v and in_v:
            return None, "", "同一行同时存在流入与流出金额，无法判断资金方向"
        if out_v:
            return abs(out_v), ("out" if out_v > 0 else "in"), ""
        if in_v:
            return abs(in_v), ("in" if in_v > 0 else "out"), ""
        return None, "", "金额为空或为零"

    if amount_idx in mapping and dir_idx in mapping:
        amount, aerr = parse_amount(_pick(raw, mapping.get(amount_idx)))
        direction = parse_direction(_pick(raw, mapping.get(dir_idx)), allow_cash_words=True)
        if aerr == "非数字":
            return None, "", "金额列无法识别为数字"
        if direction is None:
            return None, "", "方向无法识别"
        if amount is None:
            return None, "", "金额为空或为零"
        flow = "out" if direction == "credit" else "in"
        if amount < 0:
            amount = -amount
            flow = "in" if flow == "out" else "out"
        return amount, flow, ""
    return None, "", "未映射金额字段"


def _journal_amount(raw, mapping, options: Options):
    if options.foreign_currency and ("fc_debit" in mapping or "fc_credit" in mapping):
        amount, flow, err = _side_amounts(raw, {"debit": mapping.get("fc_debit"),
                                                "credit": mapping.get("fc_credit")}, "journal")
        if amount:
            return amount, flow, ""
        return None, "", err or "原币金额为空或为零"
    if options.foreign_currency and ("fc_amount" in mapping and "fc_direction" in mapping):
        amount, flow, err = _side_amounts(raw, {"amount": mapping.get("fc_amount"),
                                                "direction": mapping.get("fc_direction")}, "journal")
        if amount:
            return amount, flow, ""
        return None, "", err or "原币金额为空或零"
    return _side_amounts(raw, mapping, "journal")


def _build_journal(table, mapping, options: Options, account: str):
    items: list[Item] = []
    year_hint = None
    account_col = mapping.get("account")
    for i, raw in enumerate(table.rows, start=1):
        item = Item(seq=i, excel_row=table.first_data_row + i - 1, raw=list(raw))
        item.account = clean_text(_pick(raw, account_col))
        item.account_code = clean_text(_pick(raw, mapping.get("account_code")))
        item.voucher = clean_text(_pick(raw, mapping.get("voucher")))
        item.summary = clean_text(_pick(raw, mapping.get("summary")))
        item.party = clean_text(_pick(raw, mapping.get("party")))
        item.series_no = extract_series(item.summary)
        date_value = _pick(raw, mapping.get("date"))
        item.date = parse_date(date_value)
        if item.date:
            year_hint = year_hint or item.date.year
        elif year_hint:
            item.date = parse_date(date_value, year_hint)
        item.biz_date = date_in_text(item.summary, item.date.year if item.date else year_hint)

        keep = item.account == account or (options.include_children and item.account.startswith(account))
        if not keep:
            continue

        amount, flow, err = _journal_amount(raw, mapping, options)
        if err:
            item.bad = True
            item.status = ST_OPEN
            item.note = f"输入数据异常：{err}；本行未纳入自动核对，请人工复核"
            items.append(item)
            continue
        if item.date is None:
            item.bad = True
            item.status = ST_OPEN
            item.note = "输入数据异常：交易日期为空或无法识别；本行未纳入自动核对，请人工复核"
            items.append(item)
            continue
        item.amount, item.flow = amount, flow
        if any(word in item.summary for word in FX_WORDS):
            item.status = ST_SKIP
            item.note = "因汇率差异导致的汇兑损益，不产生银行流水，无需核对"
        items.append(item)
    return items


def _build_bank(table, mapping, options: Options):
    items: list[Item] = []
    year_hint = None
    for i, raw in enumerate(table.rows, start=1):
        item = Item(seq=i, excel_row=table.first_data_row + i - 1, raw=list(raw))
        item.summary = clean_text(_pick(raw, mapping.get("b_summary")))
        item.party = clean_text(_pick(raw, mapping.get("b_counterparty")))
        item.serial = clean_text(_pick(raw, mapping.get("b_serial")))
        item.trade_type = clean_text(_pick(raw, mapping.get("b_type")))
        item.series_no = extract_series(item.summary)
        date_value = _pick(raw, mapping.get("b_date"))
        item.date = parse_date(date_value)
        if item.date:
            year_hint = year_hint or item.date.year
        elif year_hint:
            item.date = parse_date(date_value, year_hint)
        item.biz_date = date_in_text(item.summary, item.date.year if item.date else year_hint)

        amount, flow, err = _side_amounts(raw, mapping, "bank")
        if err:
            item.bad = True
            item.status = ST_OPEN
            item.note = f"输入数据异常：{err}；本行未进行自动核对，请人工复核"
            items.append(item)
            continue
        if item.date is None:
            item.bad = True
            item.status = ST_OPEN
            item.note = "输入数据异常：交易日期为空或无法识别；本行未进行自动核对，请人工复核"
            items.append(item)
            continue
        item.amount, item.flow = amount, flow
        items.append(item)
    return items


# ---------------------------------------------------------------- 打分

def _unique_maps(journal, bank):
    j_counter: dict[tuple, int] = {}
    b_counter: dict[tuple, int] = {}
    for it in journal:
        if it.usable and not it.status:
            j_counter[(it.amount, it.flow)] = j_counter.get((it.amount, it.flow), 0) + 1
    for it in bank:
        if it.usable and not it.status:
            b_counter[(it.amount, it.flow)] = b_counter.get((it.amount, it.flow), 0) + 1
    return j_counter, b_counter


def _score(j: Item, b: Item, j_uniq: bool, b_uniq: bool):
    score = 40
    evidence: list[str] = []
    if j_uniq and b_uniq:
        score += 22
        evidence.append("全期间金额唯一")

    diff = abs((j.date - b.date).days)
    if diff == 0:
        score += 18
        evidence.append("日期同日")
    elif diff <= 1:
        score += 12
        evidence.append("日期相差1天")
    elif diff <= 3:
        score += 8
        evidence.append("日期相近")
    elif diff <= 7:
        score += 5
    else:
        score += 2

    level, _shared = summary_evidence(j.summary, b.summary)
    phrase = common_phrase(j.summary, b.summary)
    if level == "STRONG":
        score += 25
        evidence.append("摘要强匹配" + (f"（{phrase}）" if phrase else ""))
    elif level == "NORMAL":
        score += 10
        evidence.append("摘要弱匹配" + (f"（{phrase}）" if phrase else ""))

    if j.party and b.party and company_match(j.party, b.party):
        score += 18
        evidence.append(f"对方户名一致（{j.party}）")
    elif j.summary and b.party and company_match(j.summary, b.party):
        score += 16
        evidence.append(f"摘要含对方户名（{b.party}）")

    if b.serial and (b.serial in j.summary or (j.voucher and b.serial == j.voucher)):
        score += 10
        evidence.append("流水号/凭证号一致")
    if j.voucher and j.voucher in b.summary:
        score += 8
        evidence.append("摘要含凭证号")

    # 摘要里写了业务日期，且与对方日期吻合：高置信证据
    if j.biz_date and j.biz_date == b.date:
        score += 30
        evidence.append(f"摘要业务日期={b.date}")
    elif b.biz_date and b.biz_date == j.date:
        score += 20
        evidence.append(f"摘要业务日期={j.date}")

    # 期次/笔次一致，是重复金额消歧的硬证据
    if j.series_no is not None and b.series_no is not None:
        if j.series_no == b.series_no:
            score += 12
            evidence.append(f"期次/序号一致（{j.series_no}）")
        else:
            score -= 8

    return score, evidence


def _candidates(journal, bank, options: Options):
    j_counter, b_counter = _unique_maps(journal, bank)
    pairs = []
    buckets: dict[tuple, tuple[list, list]] = {}
    for j in journal:
        if not j.usable or j.status:
            continue
        buckets.setdefault((j.amount, j.flow), ([], []))[0].append(j)
    for b in bank:
        if not b.usable or b.status:
            continue
        key = (b.amount, b.flow)
        if key in buckets:
            buckets[key][1].append(b)

    for (amount, flow), (js, bs) in buckets.items():
        if not js or not bs:
            continue
        j_uniq = j_counter.get((amount, flow), 0) == 1
        b_uniq = b_counter.get((amount, flow), 0) == 1
        if len(js) * len(bs) > 2500:
            for j in js:
                for b in sorted(bs, key=lambda x: abs((j.date - x.date).days))[:5]:
                    pairs.append((*_score(j, b, j_uniq, b_uniq), j, b))
            continue
        for j in js:
            for b in bs:
                sign = (j.date - b.date).days
                in_window = -options.forward_days <= sign <= options.back_days
                explicit_date = bool(j.biz_date and j.biz_date == b.date)
                if not in_window and not explicit_date:
                    continue
                pairs.append((*_score(j, b, j_uniq, b_uniq), j, b))
    pairs.sort(key=lambda x: (-x[0], abs((x[2].date - x[3].date).days), x[2].seq, x[3].seq))
    return pairs


def _assign(pairs, options: Options):
    used_j, used_b = set(), set()
    count = 0
    for score, evidence, j, b in pairs:
        if score < options.auto_threshold:
            break
        if id(j) in used_j or id(b) in used_b:
            continue
        used_j.add(id(j))
        used_b.add(id(b))
        j.status = b.status = ST_OK
        j.partner, b.partner = b, j
        text = " + ".join(evidence) if evidence else "金额与方向一致"
        j.evidence = b.evidence = text
        weak = "；证据偏弱，建议抽查" if score < 78 else ""
        j.note = b.note = f"自动核对：{text}{weak}"
        count += 1
    return count


def _within_window(j: Item, b: Item, options: Options, extra_days: int = 0) -> bool:
    sign = (j.date - b.date).days
    if -options.forward_days - extra_days <= sign <= options.back_days + extra_days:
        return True
    return bool(j.biz_date and j.biz_date == b.date)


def _evidence_between(j: Item, b: Item) -> bool:
    if j.date == b.date or (j.biz_date and j.biz_date == b.date):
        return True
    level, _ = summary_evidence(j.summary, b.summary)
    if level != "NONE":
        return True
    return bool(j.party and b.party and company_match(j.party, b.party))


def _combination_pass(journal, bank, options: Options,
                      max_pool: int = 8, max_candidates: int = 2000) -> int:
    """一笔银行流水对应多笔序时账，或反向，按合计金额核对。

    原版把这套叫「组合核对」：只在同一资金方向、日期相近、且有文本或同日证据时组合，
    并限制候选规模，避免穷举。
    """
    from itertools import combinations

    matched = 0

    # 1 笔银行流水 ← N 笔序时账
    for b in bank:
        if b.status or not b.usable:
            continue
        pool = [j for j in journal
                if j.usable and not j.status and j.flow == b.flow and _within_window(j, b, options)]
        if len(pool) < 2:
            continue
        pool.sort(key=lambda x: (abs((x.date - b.date).days), x.seq))
        pool = pool[:max_pool]
        hits, tried = [], 0
        for size in (2, 3, 4):
            for combo in combinations(pool, size):
                tried += 1
                if tried > max_candidates:
                    break
                if abs(sum((j.amount for j in combo), ZERO) - b.amount) > TOL:
                    continue
                if any(_evidence_between(j, b) for j in combo):
                    hits.append(combo)
                    if len(hits) > 1:
                        break
            if len(hits) > 1 or tried > max_candidates:
                break
        found = hits[0] if len(hits) == 1 else None
        if len(hits) > 1:
            b.note = b.note or "存在多种组合都能凑出该金额，已放弃自动组合，建议人工核对"
            for j in pool[:3]:
                j.note = j.note or b.note
        if found:
            note = f"1 笔银行流水对应 {len(found)} 笔序时账，合计金额一致（组合核对），建议抽查"
            b.status = ST_OK
            b.evidence = "组合核对"
            b.note = note
            for j in found:
                j.status = ST_OK
                j.partner = b
                j.evidence = "组合核对"
                j.note = note
            matched += 1
        elif tried > max_candidates:
            for j in pool[:3]:
                j.note = j.note or "组合候选过多，已停止任意组合自动搜索"

    # 1 笔序时账 ← N 笔银行流水
    for j in journal:
        if j.status or not j.usable:
            continue
        pool = [b for b in bank
                if b.usable and not b.status and b.flow == j.flow and _within_window(j, b, options)]
        if len(pool) < 2:
            continue
        pool.sort(key=lambda x: (abs((x.date - j.date).days), x.seq))
        pool = pool[:max_pool]
        hits, tried = [], 0
        for size in (2, 3, 4):
            for combo in combinations(pool, size):
                tried += 1
                if tried > max_candidates:
                    break
                if abs(sum((b.amount for b in combo), ZERO) - j.amount) > TOL:
                    continue
                if any(_evidence_between(j, b) for b in combo):
                    hits.append(combo)
                    if len(hits) > 1:
                        break
            if len(hits) > 1 or tried > max_candidates:
                break
        found = hits[0] if len(hits) == 1 else None
        if len(hits) > 1:
            j.note = j.note or "存在多种组合都能凑出该金额，已放弃自动组合，建议人工核对"
        if found:
            note = f"1 笔序时账对应 {len(found)} 笔银行流水，合计金额一致（组合核对），建议抽查"
            j.status = ST_OK
            j.evidence = "组合核对"
            j.note = note
            for b in found:
                b.status = ST_OK
                b.partner = j
                b.evidence = "组合核对"
                b.note = note
            matched += 1
    return matched


def _nn_combination_pass(journal, bank, options: Options, max_side: int = 6) -> int:
    """同日 N 笔银行流水 ↔ M 笔序时账：只在「组合唯一」时采纳。

    低误配的四个前提：
      1) 同一天、同一资金方向；
      2) 两侧笔数都不超过 max_side，避免组合爆炸；
      3) 合计金额在两侧各自只有唯一一种拆法；
      4) 至少有一条跨侧文本证据（同日、户名、摘要共同词）。
    任何一条不满足就不动，宁可留成未核对。
    """
    from itertools import combinations

    left_j = [x for x in journal if x.usable and not x.status]
    left_b = [x for x in bank if x.usable and not x.status]
    if len(left_j) < 2 or len(left_b) < 2:
        return 0

    buckets: dict[tuple, list] = {}
    for j in left_j:
        buckets.setdefault((j.date, j.flow), [[], []])[0].append(j)
    for b in left_b:
        key = (b.date, b.flow)
        if key in buckets:
            buckets[key][1].append(b)

    matched = 0
    for (day, flow), (js, bs) in buckets.items():
        if not (2 <= len(js) <= max_side and 2 <= len(bs) <= max_side):
            continue

        def subset_sums(items):
            table: dict[object, list] = {}
            for size in range(2, min(4, len(items)) + 1):
                for combo in combinations(items, size):
                    total = sum((x.amount for x in combo), ZERO)
                    table.setdefault(total, []).append(combo)
            return table

        j_sums = subset_sums(js)
        b_sums = subset_sums(bs)

        candidates = []
        for total, j_list in j_sums.items():
            b_list = b_sums.get(total)
            if not b_list:
                continue
            if len(j_list) != 1 or len(b_list) != 1:
                continue            # 有歧义，直接放弃
            j_combo, b_combo = j_list[0], b_list[0]
            if not any(_evidence_between(j, b) for j in j_combo for b in b_combo):
                continue
            candidates.append((total, j_combo, b_combo))

        if len(candidates) != 1:
            continue                # 没有候选，或多种合计都对得上 → 都不认

        total, j_combo, b_combo = candidates[0]
        note = (f"{len(b_combo)} 笔银行流水对 {len(j_combo)} 笔序时账，同日、同方向，"
                f"合计 {fmt_money(total)} 一致且组合唯一（同日组合核对），逐笔对应关系需人工复核")
        for j in j_combo:
            j.status = ST_GROUP
            j.evidence = "同日组合核对"
            j.note = note
        for b in b_combo:
            b.status = ST_GROUP
            b.evidence = "同日组合核对"
            b.note = note
        matched += 1
    return matched


def _group_level(journal, bank, window_days: int):
    """同额重复交易：两边笔数相等、日期跨度不大时整组对应。"""
    left_j = [x for x in journal if x.usable and not x.status]
    left_b = [x for x in bank if x.usable and not x.status]
    b_map: dict[tuple, list[Item]] = {}
    for b in left_b:
        b_map.setdefault((b.amount, b.flow), []).append(b)
    j_map: dict[tuple, list[Item]] = {}
    for j in left_j:
        j_map.setdefault((j.amount, j.flow), []).append(j)

    groups = 0
    for key, js in j_map.items():
        bs = b_map.get(key, [])
        if len(js) < 2 or len(js) != len(bs):
            continue
        js_sorted = sorted(js, key=lambda x: (x.date, x.seq))
        bs_sorted = sorted(bs, key=lambda x: (x.date, x.seq))
        gaps = [abs((a.date - b.date).days) for a, b in zip(js_sorted, bs_sorted)]
        if max(gaps) > window_days:
            # 日期太散，不做组级对应，留作未核对
            for j in js:
                j.note = f"存在 {len(js)} 笔同额交易，但日期相距 {max(gaps)} 天，未能确认对应关系"
            for b in bs:
                b.note = f"存在 {len(bs)} 笔同额交易，但日期相距 {max(gaps)} 天，未能确认对应关系"
            continue
        for j, b in zip(js_sorted, bs_sorted):
            j.status = b.status = ST_GROUP
            j.partner, b.partner = b, j
            note = (f"{len(js)} 笔等额重复交易整组核对一致，无法唯一确定逐笔对应关系；"
                    f"按日期先后顺序对应，建议人工复核")
            j.note = b.note = note
            j.evidence = b.evidence = "组级一致"
        groups += 1
    return groups


def _extend_pass(journal, bank, options: Options):
    left_j = [x for x in journal if x.usable and not x.status]
    left_b = [x for x in bank if x.usable and not x.status]
    if not left_j or not left_b:
        return 0
    horizon = 31 * max(1, options.extend_months)
    buckets: dict[tuple, tuple[list, list]] = {}
    for j in left_j:
        buckets.setdefault((j.amount, j.flow), ([], []))[0].append(j)
    for b in left_b:
        key = (b.amount, b.flow)
        if key in buckets:
            buckets[key][1].append(b)

    candidates = []
    for key, (js, bs) in buckets.items():
        if len(js) != 1 or len(bs) != 1:
            continue
        j, b = js[0], bs[0]
        diff = abs((j.date - b.date).days)
        if diff > horizon:
            continue
        score, evidence = _score(j, b, True, True)
        joined = "".join(evidence)
        if "摘要强匹配" not in joined and "对方户名一致" not in joined:
            continue
        candidates.append((score, evidence, j, b, diff))

    candidates.sort(key=lambda x: (-x[0], x[4]))
    count = 0
    for score, evidence, j, b, diff in candidates:
        if j.status or b.status:
            continue
        j.status = b.status = ST_OK
        j.partner, b.partner = b, j
        text = " + ".join([f"扩展日期范围（相差{diff}天）"] + evidence)
        j.evidence = b.evidence = text
        j.note = b.note = f"扩展核对：{text}；已超出常规日期范围，建议关注跨期原因"
        count += 1
    return count


def _bank_offsets(bank):
    left = [x for x in bank if x.usable and not x.status]
    done = 0
    for i, a in enumerate(left):
        if a.status:
            continue
        for b in left[i + 1:]:
            if b.status or b.flow == a.flow or b.amount != a.amount:
                continue
            diff = abs((a.date - b.date).days)
            if diff > 90:
                continue
            keywords = any(w in a.summary or w in b.summary for w in OFFSET_WORDS)
            if not keywords and diff > 3:
                continue
            a.status, b.status = ST_BANK_OFFSET, ST_BANK_OFFSET
            a.partner, b.partner = b, a
            note = ("银行内部付款失败、退款、冲正等已解释流水，一收一付相互抵消，无需与序时账核对"
                    if keywords else "同一账户内同额反向流水，可能是退回或冲正，无需与序时账核对")
            a.note = b.note = note
            a.evidence = b.evidence = "银行内冲销"
            done += 1
            break
    return done


def _book_offsets(journal):
    left = [x for x in journal if x.usable and not x.status]
    done = 0
    for i, a in enumerate(left):
        if a.status:
            continue
        for b in left[i + 1:]:
            if b.status or b.flow == a.flow or b.amount != a.amount:
                continue
            same_voucher = a.voucher and a.voucher == b.voucher
            same_day = a.date == b.date
            keywords = any(w in a.summary or w in b.summary for w in OFFSET_WORDS)
            if not (same_voucher or (same_day and keywords)):
                continue
            a.status, b.status = ST_BOOK_OFFSET, ST_BOOK_OFFSET
            a.partner, b.partner = b, a
            a.note = b.note = "账内冲销／红字调整，与另一条反向分录相互抵消，未找到对应银行流水"
            a.evidence = b.evidence = "账内冲销"
            done += 1
            break
    return done


# ---------------------------------------------------------------- 主流程

_BANK_HINTS = ("银行存款", "银行", "账户", "户名")
_DEMOTE_HINTS = ("财务费用", "手续费", "利息", "收入", "成本", "费用", "税", "应收", "应付",
                 "预付", "预收", "借款", "利润", "公积")


def _account_rank(name: str) -> int:
    """银行类科目优先，费用/往来类降权，避免选错账户。"""
    score = 0
    if "银行存款" in name:
        score += 6
    elif any(word in name for word in _BANK_HINTS):
        score += 3
    if any(word in name for word in _DEMOTE_HINTS):
        score -= 5
    return score


def list_accounts(path: str, sheet: str, header_row: int, account_col: int) -> list[str]:
    table = tableio.read_table(path, sheet, header_row, limit=20000)
    values, seen = [], set()
    for row in table.rows:
        value = clean_text(_pick(row, account_col))
        if value and value not in seen:
            seen.add(value)
            values.append(value)
    return sorted(values, key=lambda name: (-_account_rank(name), name))


def run(journal_path: str, journal_sheet: str, journal_header: int, journal_map: dict,
        bank_path: str, bank_sheet: str, bank_header: int, bank_map: dict,
        account: str, options: Options | None = None,
        output_dir: str | None = None, output_name: str | None = None) -> Result:
    options = options or Options()
    result = Result()

    j_table = tableio.read_table(journal_path, journal_sheet, journal_header)
    b_table = tableio.read_table(bank_path, bank_sheet, bank_header)

    for fid in ("date", "summary", "account"):
        if fid not in journal_map:
            raise TableError(f"序时账缺少必要字段：{tableio.field_label(fid)}")
    for fid in ("b_date", "b_summary"):
        if fid not in bank_map:
            raise TableError(f"银行流水缺少必要字段：{tableio.field_label(fid)}")
    if not ({"b_outflow", "b_inflow"} & set(bank_map)) and not ({"b_amount", "b_direction"} <= set(bank_map)):
        raise TableError("银行流水需映射「资金流出/支出金额 + 资金流入/收入金额」或「收支方向 + 交易金额」。")

    journal = _build_journal(j_table, journal_map, options, account)
    bank = _build_bank(b_table, bank_map, options)

    if not journal:
        raise TableError(f"所选银行账户「{account}」在当前序时账中没有筛选出记录，"
                         "请检查账户名称、表头所在行与字段映射。")
    if not bank:
        raise TableError("银行流水没有读取到任何数据行，请确认工作表和表头所在行。")

    _assign(_candidates(journal, bank, options), options)
    combo_hits = _combination_pass(journal, bank, options)
    combo_hits += _nn_combination_pass(journal, bank, options)
    if options.extend:
        _extend_pass(journal, bank, options)
    _group_level(journal, bank, options.group_window_days)
    _bank_offsets(bank)
    _book_offsets(journal)

    bank_ids = {id(x) for x in bank}
    for item in journal + bank:
        if not item.status:
            item.status = ST_OPEN
            if item.usable:
                side = "银行流水" if id(item) in bank_ids else "序时账"
                item.note = item.note or f"未找到匹配的{side}，属于未达账项候选，建议人工复核"
            else:
                item.note = item.note or "本行未纳入自动核对，请人工复核"

    # ---------------- 统计
    def summarize(items):
        stat = {k: [0, ZERO] for k in (ST_OK, ST_GROUP, ST_BANK_OFFSET, ST_BOOK_OFFSET, ST_SKIP, ST_OPEN)}
        for it in items:
            stat[it.status][0] += 1
            if it.amount:
                stat[it.status][1] += it.amount
        return stat

    j_stat = summarize(journal)
    b_stat = summarize(bank)
    j_bad = [x for x in journal if x.bad]
    b_bad = [x for x in bank if x.bad]

    j_dates = [x.date for x in journal if x.date]
    b_dates = [x.date for x in bank if x.date]
    j_period = (min(j_dates), max(j_dates)) if j_dates else (None, None)
    b_period = (min(b_dates), max(b_dates)) if b_dates else (None, None)

    warnings = []
    if j_period[0] and b_period[0] and (j_period[0] > b_period[0] or j_period[1] < b_period[1]):
        warnings.append(
            f"资料期间不一致：序时账为 {j_period[0]} 至 {j_period[1]}；银行流水为 "
            f"{b_period[0]} 至 {b_period[1]}。缺失期间内的「未核对」记录可能仅由资料范围不同造成，"
            "建议补充对应月份资料后再判断。")
    if j_bad or b_bad:
        parts = []
        if b_bad:
            parts.append(f"银行流水 {len(b_bad)} 条（原始行 {'、'.join(str(x.excel_row) for x in b_bad[:8])}）")
        if j_bad:
            parts.append(f"序时账 {len(j_bad)} 条（原始行 {'、'.join(str(x.excel_row) for x in j_bad[:8])}）")
        warnings.append("输入数据异常提醒：本次核对发现 " + "；".join(parts) +
                        " 存在日期、金额或方向无法识别的情况，已按「未核对」处理并写明原因，"
                        "请结合「处理提示」与原始资料人工复核。")

    # ---------------- 写出
    def j_aux(it: Item) -> str:
        return " | ".join(x for x in (it.summary, it.party) if x)

    def b_aux(it: Item) -> str:
        return it.summary

    def amount_cells(it: Item, side: str):
        if it.amount is None:
            return None, None
        if side == "journal":
            return (float(it.amount), None) if it.flow == "in" else (None, float(it.amount))
        return (float(it.amount), None) if it.flow == "out" else (None, float(it.amount))

    j_rows, j_fills = [], []
    for it in journal:
        partner = it.partner
        debit, credit = amount_cells(it, "journal")
        p_out, p_in = amount_cells(partner, "bank") if partner else (None, None)
        j_rows.append([
            it.date, it.voucher, it.account_code, it.account, j_aux(it), debit, credit,
            it.excel_row, partner.excel_row if partner else None,
            account if partner else None, bank_sheet if partner else None,
            partner.date if partner else None, partner.trade_type if partner else None,
            p_out, p_in,
            partner.party if partner else None, partner.summary if partner else None,
            partner.serial if partner else None,
            it.status, it.note])
        j_fills.append(_fill_for(it.status))

    b_rows, b_fills = [], []
    for it in bank:
        partner = it.partner
        out_v, in_v = amount_cells(it, "bank")
        debit, credit = amount_cells(partner, "journal") if partner else (None, None)
        b_rows.append([
            account, bank_sheet, it.date, it.trade_type, out_v, in_v, it.party, b_aux(it), it.serial,
            it.excel_row, partner.excel_row if partner else None,
            partner.date if partner else None, partner.voucher if partner else None,
            partner.account_code if partner else None, partner.account if partner else None,
            j_aux(partner) if partner else None, debit, credit,
            it.status, it.note])
        b_fills.append(_fill_for(it.status))

    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)

    items = [
        ("银行流水-已核对", b_stat[ST_OK][0]),
        ("银行流水-组级一致", b_stat[ST_GROUP][0]),
        ("银行流水-银行内冲销", b_stat[ST_BANK_OFFSET][0]),
        ("银行流水-未核对", b_stat[ST_OPEN][0]),
        ("序时账-已核对", j_stat[ST_OK][0]),
        ("序时账-组级一致", j_stat[ST_GROUP][0]),
        ("序时账-账内冲销", j_stat[ST_BOOK_OFFSET][0]),
        ("序时账-无需核对", j_stat[ST_SKIP][0]),
        ("序时账-未核对", j_stat[ST_OPEN][0]),
        ("组合核对（1对N / N对N）", combo_hits),
        ("#核对范围", ""),
        ("银行账户", account),
        ("序时账文件", f"{Path(journal_path).name} / {journal_sheet}（表头第 {journal_header} 行）"),
        ("银行流水文件", f"{Path(bank_path).name} / {bank_sheet}（表头第 {bank_header} 行）"),
        ("银行流水期间", f"{b_period[0]} 至 {b_period[1]}" if b_period[0] else "无法识别"),
        ("序时账期间", f"{j_period[0]} 至 {j_period[1]}" if j_period[0] else "无法识别"),
        ("日期窗口", f"序时账日期 ∈ 银行交易日 -{options.back_days} / +{options.forward_days} 天"
                     + (f"；残余项扩展 ±{options.extend_months} 个月" if options.extend else "")),
        ("#金额", ""),
        ("流水-已核对金额", fmt_money(b_stat[ST_OK][1])),
        ("流水-未核对金额", fmt_money(b_stat[ST_OPEN][1])),
        ("账-未核对金额", fmt_money(j_stat[ST_OPEN][1])),
    ]
    legend = [
        ("已核对（浅蓝色）", "证据充分，可自动确认具体对应关系"),
        ("组级一致（浅黄色）", "已找到较明确的组级对应关系，但无法唯一确认逐笔对应，建议人工复核"),
        ("银行内冲销（浅灰色）", "银行内部付款失败、退款等已解释流水，无需再与序时账核对"),
        ("账内冲销（浅灰色）", "账内红字或同凭证反向分录相互抵消，未找到对应银行流水"),
        ("无需核对（浅蓝灰）", "汇兑损益等不产生银行流水的记录"),
        ("未核对（浅红色）", "尚未找到足够可靠的对应关系，属于未达账项候选，强烈建议人工复核"),
    ]
    notes = [
        "结果把序时账与对应银行流水并排放在同一行：左边是序时账字段，右边是银行流水字段，"
        "未核对时对应侧为空。",
        "「核对状态」「处理提示」在最后两列；已核对行会写明匹配依据，未核对行会写明原因。",
        "原始文件不会被修改；两个方向的表内容一致，只是列的顺序相反。",
    ]
    tableio.add_summary_sheet(wb, "核对汇总", items, warnings=warnings, legend=legend, notes=notes)
    tableio.add_table_sheet(wb, "结果-从序时账到银行流水", JOURNAL_HEADERS, j_rows, fills=j_fills,
                            money_cols={6, 7, 14, 15},
                            widths=[12, 12, 12, 24, 40, 14, 14, 14, 14, 20, 12, 14, 12, 15, 15, 18, 40, 12, 12, 60])
    tableio.add_table_sheet(wb, "结果-从银行流水到序时账", BANK_HEADERS, b_rows, fills=b_fills,
                            money_cols={5, 6, 17, 18},
                            widths=[12, 12, 14, 12, 15, 15, 18, 40, 12, 14, 14, 12, 12, 12, 24, 40, 14, 14, 12, 60])

    if j_bad or b_bad:
        rows = [["序时账", x.excel_row, x.summary, x.account, x.note] for x in j_bad]
        rows += [["银行流水", x.excel_row, x.summary, x.party, x.note] for x in b_bad]
        tableio.add_table_sheet(wb, "数据错误清单", ["来源", "原始行号", "摘要", "科目/对方", "异常原因"],
                                rows, fills=[tableio.WARN_FILL] * len(rows))

    base = Path(journal_path)
    out_dir = Path(output_dir) if output_dir else base.parent
    stem = output_name or f"{base.stem}_银行流水核对结果"
    out_path = tableio.unique_path(out_dir, stem)
    tableio.safe_save(wb, out_path)

    result.output_path = out_path
    result.stats = {
        "bank_rows": len(bank),
        "journal_rows": len(journal),
        "matched": b_stat[ST_OK][0],
        "group": b_stat[ST_GROUP][0],
        "bank_offset": b_stat[ST_BANK_OFFSET][0],
        "open": b_stat[ST_OPEN][0],
        "bad": len(j_bad) + len(b_bad),
        "matched_amount": fmt_money(b_stat[ST_OK][1]),
        "open_amount": fmt_money(b_stat[ST_OPEN][1]),
    }
    result.warnings = warnings
    result.messages = [
        f"银行流水：已核对 {b_stat[ST_OK][0]} 笔，组级一致 {b_stat[ST_GROUP][0]} 笔，"
        f"银行内冲销 {b_stat[ST_BANK_OFFSET][0]} 笔，未核对 {b_stat[ST_OPEN][0]} 笔。",
        f"序时账：已核对 {j_stat[ST_OK][0]} 笔，组级一致 {j_stat[ST_GROUP][0]} 笔，"
        f"账内冲销 {j_stat[ST_BOOK_OFFSET][0]} 笔，无需核对 {j_stat[ST_SKIP][0]} 笔，"
        f"未核对 {j_stat[ST_OPEN][0]} 笔。",
    ]
    return result


def _fill_for(status: str) -> str | None:
    return {
        ST_OK: tableio.OK_FILL,
        ST_GROUP: tableio.GROUP_FILL,
        ST_BANK_OFFSET: tableio.OFFSET_FILL,
        ST_BOOK_OFFSET: tableio.OFFSET_FILL,
        ST_SKIP: tableio.SKIP_FILL,
        ST_OPEN: tableio.WARN_FILL,
    }.get(status)
