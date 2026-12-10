"""生成账龄功能的样例往来明细账。

覆盖：跨年多笔、部分收款、红字退货、方向异常、期初无来源、日期缺失、
客户名多写法、应付科目（贷方余额）。
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

HEADERS = ["日期", "凭证号", "摘要", "科目名称", "往来单位", "借方金额", "贷方金额"]

AR = "应收账款"

# (日期, 凭证号, 摘要, 科目, 往来单位, 借方, 贷方)
ROWS = [
    # 客户A：跨年，两笔旧账 + 一笔部分收款 + 一笔新账
    (dt.date(2024, 2, 10), "记-001", "销售商品", AR, "客户A", 100000, None),
    (dt.date(2024, 8, 15), "记-045", "销售商品", AR, "客户A", 80000, None),
    (dt.date(2025, 3, 20), "记-012", "收到货款", AR, "客户A", None, 50000),
    (dt.date(2025, 9, 10), "记-088", "销售商品", AR, "客户A", 60000, None),

    # 客户B：红字退货 + 收款
    (dt.date(2025, 1, 20), "记-003", "销售商品", AR, "客户B", 70000, None),
    (dt.date(2025, 6, 10), "记-031", "退货冲红", AR, "客户B", -10000, None),
    (dt.date(2025, 11, 5), "记-102", "收到货款", AR, "客户B", None, 30000),

    # 客户C：收款超过发生额，余额为负
    (dt.date(2025, 5, 1), "记-020", "销售商品", AR, "客户C", 20000, None),
    (dt.date(2025, 8, 1), "记-060", "收到货款", AR, "客户C", None, 35000),

    # 客户D：只有期初，没有日期来源
    (None, "", "期初余额", AR, "客户D", 80000, None),
    (dt.date(2025, 4, 10), "记-015", "收到货款", AR, "客户D", None, 20000),

    # 客户E：一笔正常，一笔日期缺失
    (dt.date(2025, 7, 15), "记-050", "销售商品", AR, "客户E", 45000, None),
    (None, "记-099", "调整分录", AR, "客户E", 25000, None),

    # 客户F：同一单位两种写法
    (dt.date(2025, 10, 1), "记-095", "销售商品", AR, "北京华兴科技有限公司", 30000, None),
    (dt.date(2025, 11, 1), "记-100", "销售商品", AR, "华兴科技", 12000, None),

    # 供应商G：应付账款，贷方余额
    (dt.date(2025, 6, 1), "记-028", "采购原材料", "应付账款", "供应商G", None, 50000),
    (dt.date(2025, 10, 1), "记-096", "支付货款", "应付账款", "供应商G", 20000, None),
]


def build(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "往来明细账"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1F3864")
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    for row in ROWS:
        ws.append(list(row))
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "yyyy-mm-dd"
        row[5].number_format = "#,##0.00"
        row[6].number_format = "#,##0.00"
    for idx, width in enumerate([12, 10, 16, 14, 24, 14, 14], start=1):
        ws.column_dimensions[chr(64 + idx)].width = width
    ws.freeze_panes = "A2"
    wb.save(path)
    print(f"写出 {path} · {len(ROWS)} 行")


if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "样例数据" / "样例_往来明细账.xlsx"
    target.parent.mkdir(parents=True, exist_ok=True)
    build(target)
