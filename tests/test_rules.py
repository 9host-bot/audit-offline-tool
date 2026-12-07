"""针对本轮补齐的规则做定向测试：期次消歧、组合核对、摘要业务日期。

python tests/test_rules.py
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook

from engine import bank, counterparty, tableio

OUT = Path(__file__).resolve().parents[1] / "样例数据" / "规则样例"
ACC = "银行存款-工行"


def make_journal(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "序时账"
    ws.append(["日期", "凭证号", "摘要", "科目名称", "借方金额", "贷方金额", "往来单位"])
    rows = [
        # 期次消歧：同日期同金额两笔，靠「第3期 / 第4期」区分
        ("2026-03-10", "记-01", "收A公司货款 第4期", ACC, 10000, None, "A公司"),
        ("2026-03-10", "记-01", "收A公司货款 第4期", "应收账款-A", None, 10000, "A公司"),
        ("2026-03-10", "记-02", "收A公司货款 第3期", ACC, 10000, None, "A公司"),
        ("2026-03-10", "记-02", "收A公司货款 第3期", "应收账款-A", None, 10000, "A公司"),
        # 组合核对：两笔序时账合计 = 一笔银行流水
        ("2026-03-15", "记-03", "收B公司货款", ACC, 3000, None, "B公司"),
        ("2026-03-15", "记-03", "收B公司货款", "应收账款-B", None, 3000, "B公司"),
        ("2026-03-15", "记-04", "收B公司货款", ACC, 7000, None, "B公司"),
        ("2026-03-15", "记-04", "收B公司货款", "应收账款-B", None, 7000, "B公司"),
        # 摘要业务日期：记账日 5/20，摘要写 3月5日，银行 3/5
        ("2026-05-20", "记-05", "3月5日收C公司货款", ACC, 5000, None, "C公司"),
        ("2026-05-20", "记-05", "3月5日收C公司货款", "应收账款-C", None, 5000, "C公司"),
    ]
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def make_bank(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "流水"
    ws.append(["交易日期", "摘要", "支出金额", "收入金额", "对方户名", "流水号"])
    rows = [
        ("2026-03-10", "收A公司货款 第3期", None, 10000, "A公司", "S01"),
        ("2026-03-10", "收A公司货款 第4期", None, 10000, "A公司", "S02"),
        ("2026-03-15", "收B公司货款", None, 10000, "B公司", "S03"),
        ("2026-03-05", "收C公司货款", None, 5000, "C公司", "S04"),
    ]
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    jp, bp = OUT / "规则_序时账.xlsx", OUT / "规则_银行流水.xlsx"
    make_journal(jp)
    make_bank(bp)

    table = tableio.read_table(str(jp), "序时账", 1)
    jm = tableio.guess_mapping(table.headers, "journal")
    btable = tableio.read_table(str(bp), "流水", 1)
    bm = tableio.guess_mapping(btable.headers, "bank")

    print("账户排序:", bank.list_accounts(str(jp), "序时账", 1, jm["account"])[:3])
    res = bank.run(str(jp), "序时账", 1, jm, str(bp), "流水", 1, bm, ACC, bank.Options())
    print("结果:", res.stats)

    import openpyxl
    wb = openpyxl.load_workbook(res.output_path)
    ws = wb["结果-从序时账到银行流水"]
    hdr = [c.value for c in ws[1]]
    ok = True
    for row in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(hdr, row))
        print(f"  账行{d['序时账原始行']} → 流水行{d['银行流水原始行'] or '-'}  {d['核对状态']:6} "
              f"{d['处理提示'][:52] if d['处理提示'] else ''}")
    pairs = {(d["序时账原始行"], d["银行流水原始行"]) for d in
             (dict(zip(hdr, r)) for r in ws.iter_rows(min_row=2, values_only=True))}

    # 期次：第4期（账行2）应配 S02（流水行3，因为表头占 1 行）
    if (2, 3) not in pairs:
        ok = False
        print("  ✗ 期次消歧未按预期配对：期望 账行2→流水行3")
    if (4, 2) not in pairs:
        ok = False
        print("  ✗ 期次消歧未按预期配对：期望 账行4→流水行2")
    # 组合：账行6、8 合计 10000 应对流水行4
    combo_rows = {d["序时账原始行"] for d in
                  (dict(zip(hdr, r)) for r in ws.iter_rows(min_row=2, values_only=True))
                  if d["银行流水原始行"] == 4}
    if combo_rows != {6, 8}:
        ok = False
        print("  ✗ 组合核对未把账行6、8 合并到流水行4，实际:", combo_rows)
    # 业务日期：账行10（5/20）应配流水行5（3/5）
    if (10, 5) not in pairs:
        ok = False
        print("  ✗ 摘要业务日期规则未生效：期望 账行10→流水行5")
    print("\n定向测试：", "全部通过" if ok else "有失败项")


if __name__ == "__main__":
    main()
