"""生成样例数据：借贷分列/方向+金额两种序时账，以及两种银行流水写法。

python tests/make_samples.py
"""
from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

OUT = Path(__file__).resolve().parents[1] / "样例数据"

ACC = "银行存款-工商银行"

# (日期, 凭证号, 摘要, 科目名称, 借方, 贷方, 往来单位)
JOURNAL = [
    (dt.date(2026, 3, 5), "记-001", "收A公司货款", ACC, 100000, None, "A公司"),
    (dt.date(2026, 3, 5), "记-001", "收A公司货款", "应收账款-A公司", None, 100000, "A公司"),
    (dt.date(2026, 3, 8), "记-002", "付B公司货款", "应付账款-B公司", 50000, None, "B公司"),
    (dt.date(2026, 3, 8), "记-002", "付B公司货款", ACC, None, 50000, "B公司"),
    (dt.date(2026, 3, 12), "记-003", "收C公司货款", ACC, 20000, None, "C公司"),
    (dt.date(2026, 3, 12), "记-003", "收C公司货款", "应收账款-C公司", None, 20000, "C公司"),
    (dt.date(2026, 3, 20), "记-004", "收C公司货款", ACC, 20000, None, "C公司"),
    (dt.date(2026, 3, 20), "记-004", "收C公司货款", "应收账款-C公司", None, 20000, "C公司"),
    (dt.date(2026, 3, 28), "记-005", "收D公司货款", ACC, 8000, None, "D公司"),
    (dt.date(2026, 3, 28), "记-005", "收D公司货款", "应收账款-D公司", None, 8000, "D公司"),
    (dt.date(2026, 4, 5), "记-006", "收E公司货款", ACC, 12000, None, "E公司"),
    (dt.date(2026, 4, 5), "记-006", "收E公司货款", "应收账款-E公司", None, 12000, "E公司"),
    (dt.date(2026, 4, 6), "记-007", "账户管理手续费", "财务费用-手续费", 25, None, ""),
    (dt.date(2026, 4, 6), "记-007", "账户管理手续费", ACC, None, 25, ""),
    (dt.date(2026, 4, 10), "记-008", "销售商品收款", ACC, 30000, None, "客户乙"),
    (dt.date(2026, 4, 10), "记-008", "销售商品收款", "主营业务收入", None, 20000, "客户乙"),
    (dt.date(2026, 4, 10), "记-008", "销售商品收款", "应交税费-销项税额", None, 10000, "客户乙"),
    (dt.date(2026, 4, 15), "记-009", "期末外币折算差额", "财务费用-汇兑损益", 500, None, ""),
    (dt.date(2026, 4, 15), "记-009", "期末外币折算差额", ACC, None, 500, ""),
    (dt.date(2026, 3, 1), "记-010", "收款未取得金额", ACC, None, None, "F公司"),
    (dt.date(2026, 3, 1), "记-010", "收款未取得金额", "应收账款-F公司", None, 5000, "F公司"),
    (dt.date(2026, 4, 20), "记-011", "收G公司货款", ACC, 6000, None, "G公司"),
    (dt.date(2026, 4, 20), "记-011", "收G公司货款", "应收账款-G公司", None, 6000, "G公司"),
    (dt.date(2026, 5, 8), "记-012", "收H公司货款", ACC, 4000, None, "H公司"),
    (dt.date(2026, 5, 8), "记-012", "收H公司货款", "应收账款-H公司", None, 4000, "H公司"),
    (dt.date(2026, 5, 9), "记-013", "收H公司货款", ACC, 4000, None, "H公司"),
    (dt.date(2026, 5, 9), "记-013", "收H公司货款", "应收账款-H公司", None, 4000, "H公司"),
    (dt.date(2026, 6, 1), "记-014", "收I公司货款", ACC, 1500, None, "I公司"),
    (dt.date(2026, 6, 1), "记-014", "收I公司货款", "应收账款-I公司", None, 1500, "I公司"),
    (dt.date(2026, 6, 1), "记-015", "冲销收I公司货款 红字", "应收账款-I公司", 1500, None, "I公司"),
    (dt.date(2026, 6, 1), "记-015", "冲销收I公司货款 红字", ACC, None, 1500, "I公司"),
]

# (交易日期, 摘要, 支出, 收入, 对方户名, 流水号)
BANK = [
    (dt.date(2026, 3, 5), "转账 收A公司货款", None, 100000, "A公司", "S0001"),
    (dt.date(2026, 3, 8), "付B公司货款", 50000, None, "B公司", "S0002"),
    (dt.date(2026, 3, 12), "收C公司货款", None, 20000, "C公司", "S0003"),
    (dt.date(2026, 3, 20), "收C公司货款", None, 20000, "C公司", "S0004"),
    (dt.date(2026, 3, 25), "收D公司货款", None, 8000, "D公司", "S0005"),
    (dt.date(2026, 4, 1), "付款失败 原路退回前置", 30000, None, "X公司", "S0006"),
    (dt.date(2026, 4, 2), "退款", None, 30000, "X公司", "S0007"),
    (dt.date(2026, 4, 6), "账户管理手续费", 25, None, "", "S0008"),
    (dt.date(2026, 4, 10), "销售货款 记-008", None, 30000, "客户乙", "S0009"),
    (dt.date(2026, 4, 6), "收E公司货款", None, 7000, "E公司", "S0010"),
    (dt.date(2026, 4, 20), "收G公司货款", None, 6000, "G公司", "S0011"),
    (dt.date(2026, 5, 21), "转账收入", None, 4000, "", "S0012"),
    (dt.date(2026, 5, 20), "转账收入", None, 4000, "", "S0013"),
    (None, "日期缺失的交易", None, 100, "", "S0014"),
]

HEAD_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")


def _style(ws, widths):
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = width
    for cell in ws[1]:
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def make_journal_split(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "序时账"
    ws.append(["日期", "凭证号", "摘要", "科目名称", "借方金额", "贷方金额", "往来单位"])
    for row in JOURNAL:
        ws.append([row[0], row[1], row[2], row[3], row[4], row[5], row[6]])
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        for c in (5, 6):
            ws.cell(row=r, column=c).number_format = "#,##0.00"
    _style(ws, [12, 10, 24, 26, 14, 14, 14])
    wb.save(path)


def make_journal_direction(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "序时账"
    ws.append(["日期", "凭证号", "摘要", "科目名称", "方向", "金额", "往来单位"])
    for row in JOURNAL:
        if row[4]:
            ws.append([row[0], row[1], row[2], row[3], "借", row[4], row[6]])
        elif row[5]:
            ws.append([row[0], row[1], row[2], row[3], "贷", row[5], row[6]])
        else:
            ws.append([row[0], row[1], row[2], row[3], "", None, row[6]])
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6).number_format = "#,##0.00"
    _style(ws, [12, 10, 24, 26, 8, 14, 14])
    wb.save(path)


def make_bank_two_cols(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "流水"
    ws.append(["交易日期", "摘要", "支出金额", "收入金额", "对方户名", "流水号"])
    for row in BANK:
        ws.append([row[0], row[1], row[2], row[3], row[4], row[5]])
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        for c in (3, 4):
            ws.cell(row=r, column=c).number_format = "#,##0.00"
    _style(ws, [12, 26, 14, 14, 16, 10])
    wb.save(path)


def make_bank_single(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "流水"
    ws.append(["交易日期", "摘要", "收支方向", "交易金额", "对方户名", "流水号"])
    for row in BANK:
        if row[2]:
            ws.append([row[0], row[1], "支出", row[2], row[4], row[5]])
        elif row[3]:
            ws.append([row[0], row[1], "收入", row[3], row[4], row[5]])
        else:
            ws.append([row[0], row[1], "", None, row[4], row[5]])
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=4).number_format = "#,##0.00"
    _style(ws, [12, 26, 10, 14, 16, 10])
    wb.save(path)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    make_journal_split(OUT / "样例_序时账.xlsx")
    make_journal_direction(OUT / "样例_序时账_方向金额.xlsx")
    make_bank_two_cols(OUT / "样例_银行流水.xlsx")
    make_bank_single(OUT / "样例_银行流水_单列金额.xlsx")
    print("样例已生成：", OUT)
    for file in sorted(OUT.glob("*.xlsx")):
        print("  ", file.name, file.stat().st_size, "bytes")


if __name__ == "__main__":
    main()
