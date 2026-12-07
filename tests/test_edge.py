"""边角情况测试：表头不在第一行、日期/金额是文本、非连续凭证号、负数金额、多借对多贷。

python tests/test_edge.py
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook

from engine import bank, counterparty, tableio

OUT = Path(__file__).resolve().parents[1] / "样例数据" / "边角样例"


def make_messy_journal(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "账簿"
    ws["A1"] = "某某公司 2026 年 7 月 序时账"
    ws["A2"] = "制表：财务部"
    headers = ["记账日期", "凭证字号", "摘要", "会计科目", "借方发生额", "贷方发生额"]
    ws.append([])
    ws.append(headers)          # 表头在第 4 行
    rows = [
        ("2026/7/2", "银付-01", "支付房租", "管理费用-房租", "12,000.00", ""),
        ("2026/7/2", "银付-01", "支付房租", "银行存款-建设银行", "", "12,000.00"),
        ("2026/7/3", "银收-02", "收甲公司货款", "银行存款-建设银行", "50,000.00", ""),
        ("2026/7/3", "银收-02", "收甲公司货款", "应收账款-甲公司", "", "45,000.00"),
        ("2026/7/3", "银收-02", "收甲公司货款", "应交税费-销项税额", "", "5,000.00"),
        ("2026/7/5", "银付-03", "支付货款", "应付账款-乙公司", "8000", ""),
        ("2026/7/5", "银付-03", "支付货款", "银行存款-建设银行", "", "¥8,000"),
        ("2026/7/8", "银收-04", "红字冲回", "银行存款-建设银行", "-3,000", ""),
        ("2026/7/8", "银收-04", "红字冲回", "应收账款-丙公司", "", "-3,000"),
        ("2026/7/9", "银付-01", "重复凭证号", "银行存款-建设银行", "", "1,000"),
        ("2026/7/9", "银付-01", "重复凭证号", "其他应付款-丁", "1,000", ""),
        ("2026/7/10", "银收-06", "金额异常", "银行存款-建设银行", "abc", ""),
        ("2026/7/10", "银收-06", "金额异常", "应收账款-戊", "", "200"),
        ("", "", "没有凭证号", "银行存款-建设银行", "999", ""),
        ("", "", "没有凭证号", "应收账款-己", "", "999"),
    ]
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def make_messy_bank(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["账号：1234 5678 9012"])
    ws.append(["交易日期", "摘要", "借方发生额", "贷方发生额", "对方名称", "凭证号"])
    rows = [
        ("2026-07-02", "房租转账", "12000.00", "", "某某物业", "P001"),
        ("2026-07-03", "甲公司货款", "", "50000.00", "甲公司", "P002"),
        ("2026-07-05", "货款支付", "8000.00", "", "乙公司", "P003"),
        ("2026-07-08", "退款冲回", "", "3000.00", "丙公司", "P004"),
        ("2026-07-09", "转出", "1000.00", "", "丁", "P005"),
        ("2026-07-12", "利息收入", "", "88.88", "", "P006"),
        ("", "缺少日期", "", "50.00", "", "P007"),
    ]
    for row in rows:
        ws.append(list(row))
    wb.save(path)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    jpath = OUT / "边角_序时账.xlsx"
    bpath = OUT / "边角_银行流水.xlsx"
    make_messy_journal(jpath)
    make_messy_bank(bpath)

    table = tableio.read_table(str(jpath), "账簿", 4)
    print("表头：", table.headers)
    mapping = tableio.guess_mapping(table.headers, "journal")
    print("识别：", {tableio.field_label(k): table.headers[v] for k, v in mapping.items()})
    res = counterparty.run(str(jpath), "账簿", 4, mapping, counterparty.Options())
    print("对方科目：", res.stats)
    for warn in res.warnings:
        print("  !", warn)

    import openpyxl
    wb = openpyxl.load_workbook(res.output_path)
    ws = wb["对方科目结果"]
    hdr = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2, values_only=True):
        d = dict(zip(hdr, row))
        print(f"  {d['凭证字号'] or '—':8} {str(d['会计科目'])[:16]:18} {str(d['借方发生额'] or ''):>10}"
              f" {str(d['贷方发生额'] or ''):>10} → {str(d['对方科目'])[:24]}")

    btable = tableio.read_table(str(bpath), "明细", 2)
    bmap = tableio.guess_mapping(btable.headers, "bank")
    print("流水识别：", {tableio.field_label(k): btable.headers[v] for k, v in bmap.items()})
    res2 = bank.run(str(jpath), "账簿", 4, mapping, str(bpath), "明细", 2, bmap,
                    "银行存款-建设银行", bank.Options())
    print("核对：", res2.stats)
    for msg in res2.messages:
        print("  ", msg)
    for warn in res2.warnings:
        print("  !", warn)


if __name__ == "__main__":
    main()
