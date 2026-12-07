"""N:N 同日组合（唯一性约束）与借贷不平诊断的定向测试。

python tests/test_nn.py
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook, load_workbook

from engine import bank, counterparty, tableio

OUT = Path(__file__).resolve().parents[1] / "样例数据" / "规则样例"
ACC = "银行存款-建行"


def _write(path: Path, sheet: str, headers: list, rows: list):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(headers)
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def build_unique_case():
    """3 笔账（5,000/3,000/2,000）对 2 笔流水（6,000/4,000），合计 10,000 且组合唯一。"""
    journal = [
        ("2026-06-01", "记-01", "收E公司货款", ACC, 5000, None, "E公司"),
        ("2026-06-01", "记-01", "收E公司货款", "应收账款-E", None, 5000, "E公司"),
        ("2026-06-01", "记-02", "收E公司货款", ACC, 3000, None, "E公司"),
        ("2026-06-01", "记-02", "收E公司货款", "应收账款-E", None, 3000, "E公司"),
        ("2026-06-01", "记-03", "收E公司货款", ACC, 2000, None, "E公司"),
        ("2026-06-01", "记-03", "收E公司货款", "应收账款-E", None, 2000, "E公司"),
    ]
    banks = [
        ("2026-06-01", "批量入账 收E公司货款", None, 6000, "E公司", "N01"),
        ("2026-06-01", "批量入账 收E公司货款", None, 4000, "E公司", "N02"),
    ]
    return journal, banks


def build_ambiguous_case():
    """流水一笔 10,000，账上 6,000+4,000 与 7,000+3,000 都能凑出：必须放弃。"""
    journal = []
    for vno, amount in (("记-11", 6000), ("记-12", 4000), ("记-13", 7000), ("记-14", 3000)):
        journal.append(("2026-07-01", vno, "收F公司货款", ACC, amount, None, "F公司"))
        journal.append(("2026-07-01", vno, "收F公司货款", "应收账款-F", None, amount, "F公司"))
    banks = [
        ("2026-07-01", "收F公司货款", None, 10000, "F公司", "M01"),
    ]
    return journal, banks


def run_bank_case(name, journal, banks, expect_group):
    jp = OUT / f"{name}_账.xlsx"
    bp = OUT / f"{name}_流水.xlsx"
    _write(jp, "序时账", ["日期", "凭证号", "摘要", "科目名称", "借方金额", "贷方金额", "往来单位"], journal)
    _write(bp, "流水", ["交易日期", "摘要", "支出金额", "收入金额", "对方户名", "流水号"], banks)
    jm = tableio.guess_mapping(tableio.read_table(str(jp), "序时账", 1).headers, "journal")
    bm = tableio.guess_mapping(tableio.read_table(str(bp), "流水", 1).headers, "bank")
    res = bank.run(str(jp), "序时账", 1, jm, str(bp), "流水", 1, bm, ACC, bank.Options())
    wb = load_workbook(res.output_path)
    ws = wb["结果-从序时账到银行流水"]
    hdr = [c.value for c in ws[1]]
    statuses = [dict(zip(hdr, r))["核对状态"] for r in ws.iter_rows(min_row=2, values_only=True)]
    print(f"  {name}: {res.stats['matched']} 已核对 / {res.stats['group']} 组级一致 / "
          f"{res.stats['open']} 未核对 → 期望组级 {expect_group}")
    return res, statuses


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    ok = True

    print("N:N 唯一组合：")
    res, statuses = run_bank_case("NN唯一", *build_unique_case(), expect_group=5)
    if statuses.count("组级一致") != 3 or res.stats["group"] != 2:
        ok = False
        print("  ✗ 期望账侧 3 行、流水侧 2 笔组级一致，实际:", statuses, res.stats)
    if res.stats["open"] != 0:
        ok = False
        print("  ✗ 不应有未核对，实际:", res.stats["open"])

    print("N:N 有歧义：")
    res2, statuses2 = run_bank_case("NN歧义", *build_ambiguous_case(), expect_group=0)
    if "组级一致" in statuses2 or "已核对" in statuses2:
        ok = False
        print("  ✗ 存在歧义时不应配对，实际:", statuses2)
    else:
        print("  ✓ 两种组合都能凑出 10,000，已放弃，留作未核对")

    print("借贷不平诊断：")
    jp = OUT / "不平_账.xlsx"
    rows = [
        ("2026-08-01", "记-A", "运费", ACC, 5000, None, ""),
        ("2026-08-01", "记-A", "运费", "管理费用", None, 4900, ""),
        ("2026-08-02", "记-B", "货款", ACC, 8000, None, ""),
        ("2026-08-02", "记-B", "货款", "应付账款", None, 4000, ""),
        ("2026-08-03", "记-C", "收款", ACC, 1000, None, ""),
        ("2026-08-03", "记-C", "收款", "应收账款", None, 300, ""),
        ("2026-08-03", "记-C", "收款", "应收账款", None, 100, ""),
        ("2026-08-04", "记-D", "调整", ACC, 1000, None, ""),
        ("2026-08-04", "记-D", "调整", "应收账款", None, 901, ""),
    ]
    _write(jp, "序时账", ["日期", "凭证号", "摘要", "科目名称", "借方金额", "贷方金额", "往来单位"], rows)
    jm = tableio.guess_mapping(tableio.read_table(str(jp), "序时账", 1).headers, "journal")
    res3 = counterparty.run(str(jp), "序时账", 1, jm, counterparty.Options())
    wb = load_workbook(res3.output_path)
    if "借贷不平凭证" not in wb.sheetnames:
        ok = False
        print("  ✗ 缺少「借贷不平凭证」工作表")
    else:
        ws = wb["借贷不平凭证"]
        for r in ws.iter_rows(min_row=2, values_only=True):
            print(f"    {r[0]}  差 {r[5]}  {r[6]}")
        causes = [r[6] for r in ws.iter_rows(min_row=2, values_only=True)]
        expect = ["未能", "漏记", "2 倍", "9 整除"]
        for cause, want in zip(causes, expect):
            if want not in cause:
                ok = False
                print(f"  ✗ 疑似原因不符，期望含「{want}」，实际「{cause}」")

    print("\n定向测试：", "全部通过" if ok else "有失败项")


if __name__ == "__main__":
    main()
