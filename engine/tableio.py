"""Excel 读写层：工作表枚举、表头行定位、字段别名识别、结果写出与配色。"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from .textutil import header_key

# ---------------------------------------------------------------- 字段字典

# scope: journal=序时账, bank=银行流水
FIELDS = {
    # ---- 序时账
    "date": (
        "日期", "journal",
        ["日期", "凭证日期", "制单日期", "记账日期", "业务日期", "会计日期", "发生日期", "入账日期"],
        True,
    ),
    "voucher": (
        "凭证编号", "journal",
        ["凭证编号", "凭证号", "凭证字号", "凭证号码", "凭证号数", "记账凭证号", "凭证"],
        False,
    ),
    "summary": (
        "摘要", "journal",
        ["摘要", "凭证摘要", "业务摘要", "事项", "摘要说明", "内容"],
        True,
    ),
    "account": (
        "科目名称", "journal",
        ["科目名称", "会计科目", "科目", "科目全称", "明细科目", "一级科目"],
        True,
    ),
    "account_code": (
        "科目编码", "journal",
        ["科目编码", "科目代码", "科目编号", "会计科目编码", "科目号"],
        False,
    ),
    "debit": (
        "借方金额", "journal",
        ["借方金额", "借方发生额", "借方", "借方本币", "借方金额本位币", "借方本位币"],
        False,
    ),
    "credit": (
        "贷方金额", "journal",
        ["贷方金额", "贷方发生额", "贷方", "贷方本币", "贷方金额本位币", "贷方本位币"],
        False,
    ),
    "direction": (
        "借贷方向", "journal",
        ["方向", "借贷方向", "借贷", "借贷标志", "收支方向", "收付方向"],
        False,
    ),
    "amount": (
        "金额", "journal",
        ["金额", "发生额", "本币金额", "本位币金额", "原币金额", "交易金额"],
        False,
    ),
    "fc_debit": (
        "原币借方", "journal",
        ["原币借方", "外币借方金额", "外币借方", "原币借方金额"],
        False,
    ),
    "fc_credit": (
        "原币贷方", "journal",
        ["原币贷方", "外币贷方金额", "外币贷方", "原币贷方金额"],
        False,
    ),
    "fc_direction": (
        "原币方向", "journal",
        ["原币方向", "外币方向"],
        False,
    ),
    "fc_amount": (
        "原币金额", "journal",
        ["原币金额", "外币金额", "交易原币金额", "原币发生额"],
        False,
    ),
    "party": (
        "往来单位", "journal",
        ["往来单位", "对方单位", "单位名称", "客户名称", "供应商名称", "对方名称", "往来客户",
         "客户", "供应商", "客商名称", "客商", "往来户", "核算单位", "往来单位名称"],
        False,
    ),
    # ---- 银行流水
    "b_date": (
        "交易日期", "bank",
        ["交易日期", "日期", "交易日", "记账日期", "入账日期", "发生日期"],
        True,
    ),
    "b_summary": (
        "摘要", "bank",
        ["摘要", "交易摘要", "附言", "备注", "用途", "业务摘要", "摘要说明", "交易说明"],
        True,
    ),
    "b_outflow": (
        "资金流出/支出金额", "bank",
        ["资金流出", "支出金额", "付款金额", "支出", "流出金额", "借方发生额", "付款额", "付方金额"],
        False,
    ),
    "b_inflow": (
        "资金流入/收入金额", "bank",
        ["资金流入", "收入金额", "收款金额", "收入", "流入金额", "贷方发生额", "收款额", "收方金额"],
        False,
    ),
    "b_direction": (
        "收支方向", "bank",
        ["收支方向", "方向", "借贷标志", "借贷方向", "收付标志", "资金方向"],
        False,
    ),
    "b_amount": (
        "交易金额", "bank",
        ["交易金额", "金额", "发生额", "交易额"],
        False,
    ),
    "b_counterparty": (
        "对方户名", "bank",
        ["对方户名", "对方账户名称", "对方名称", "对方单位", "收付方名称", "收/付方名称",
         "付款人", "收款人", "对方账户名"],
        False,
    ),
    "b_serial": (
        "流水号", "bank",
        ["流水号", "交易流水号", "业务参考号", "凭证号", "序号", "交易序号", "回单号"],
        False,
    ),
    "b_time": (
        "交易时间", "bank",
        ["交易时间", "时间", "记账时间"],
        False,
    ),
    "b_type": (
        "交易类型", "bank",
        ["交易类型", "业务类型", "交易种类", "业务种类", "交易名称"],
        False,
    ),
}

FIELD_ORDER = {
    "journal": ["date", "voucher", "summary", "account", "account_code", "debit", "credit",
                "direction", "amount", "fc_debit", "fc_credit", "fc_direction", "fc_amount", "party"],
    "bank": ["b_date", "b_summary", "b_outflow", "b_inflow", "b_direction", "b_amount",
             "b_counterparty", "b_serial", "b_time", "b_type"],
    # 账龄复用序时账的字段，只是顺序和必需项不同
    "aging": ["date", "voucher", "party", "account", "summary", "debit", "credit"],
}

REQUIRED = {
    "journal": ["date", "summary", "account"],
    "bank": ["b_date", "b_summary"],
    # 账龄：日期用于算账龄，往来单位用于分组，科目用于判断余额方向
    "aging": ["date", "party", "account"],
}


def field_label(fid: str) -> str:
    return FIELDS[fid][0]


def field_scope(fid: str) -> str:
    return FIELDS[fid][1]


def candidates(scope: str):
    return [fid for fid in FIELD_ORDER[scope]]


def guess_mapping(headers, scope: str):
    """按表头文字猜测字段对应的列号（0 基）。"""
    keys = [header_key(h) for h in headers]
    mapping = {}
    for fid in FIELD_ORDER[scope]:
        _, _, aliases, _ = FIELDS[fid]
        best = None
        for alias in aliases:
            akey = header_key(alias)
            if not akey:
                continue
            for idx, hk in enumerate(keys):
                if idx in mapping.values() or not hk:
                    continue
                if hk == akey:
                    best = idx
                    break
            if best is not None:
                break
        if best is None:
            # 退一步：表头里包含别名（"借方金额（本位币）" 之类）。
            # 注意只允许"表头包含别名"，反向包含会把「金额」错认成「借方金额」。
            for alias in aliases:
                akey = header_key(alias)
                if len(akey) < 3:
                    continue
                for idx, hk in enumerate(keys):
                    if idx in mapping.values() or not hk:
                        continue
                    if akey in hk:
                        best = idx
                        break
                if best is not None:
                    break
        if best is not None:
            mapping[fid] = best
    return mapping


# ---------------------------------------------------------------- 读取

class TableError(Exception):
    """带中文说明的读取异常。"""


@dataclass
class Table:
    path: str
    sheet: str
    header_row: int              # 1 基，Excel 行号
    headers: list[str]
    rows: list[list]             # 数据行，不含表头
    first_data_row: int          # 1 基，Excel 行号

    def column(self, index: int):
        return [row[index] if index < len(row) else None for row in self.rows]

    def cell(self, row_no: int, index: int):
        if index is None:
            return None
        row = self.rows[row_no]
        return row[index] if index < len(row) else None


def list_sheets(path: str) -> list[str]:
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
        except Exception as exc:  # noqa: BLE001
            raise TableError(f"无法读取文件：{exc}") from exc
        try:
            return [ws.title for ws in wb.worksheets]
        finally:
            wb.close()
    if ext == ".xls":
        import xlrd
        try:
            book = xlrd.open_workbook(path, on_demand=True)
        except Exception as exc:  # noqa: BLE001
            raise TableError(f"无法读取文件：{exc}") from exc
        try:
            return list(book.sheet_names())
        finally:
            book.release_resources()
    raise TableError("目前只支持 .xls 和 .xlsx 文件，请先在 Excel/WPS 中另存为标准格式。")


def _iter_rows_xlsx(path: str, sheet: str):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise TableError(f"工作簿中没有工作表「{sheet}」。")
        ws = wb[sheet]
        for row in ws.iter_rows(values_only=True):
            yield list(row)
    finally:
        wb.close()


def _iter_rows_xls(path: str, sheet: str):
    import xlrd
    book = xlrd.open_workbook(path, on_demand=True)
    try:
        if sheet not in book.sheet_names():
            raise TableError(f"工作簿中没有工作表「{sheet}」。")
        ws = book.sheet_by_name(sheet)
        datemode = book.datemode
        for r in range(ws.nrows):
            row = []
            for c in range(ws.ncols):
                cell = ws.cell(r, c)
                value = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        value = xlrd.xldate.xldate_as_datetime(value, datemode)
                    except Exception:  # noqa: BLE001
                        pass
                elif cell.ctype == xlrd.XL_CELL_EMPTY:
                    value = None
                row.append(value)
            yield row
    finally:
        book.release_resources()


def read_table(path: str, sheet: str, header_row: int = 1, limit: int | None = None) -> Table:
    if not os.path.exists(path):
        raise TableError("文件不存在或已被移动。")
    if header_row < 1:
        raise TableError("表头所在行必须是大于 0 的整数。")
    ext = Path(path).suffix.lower()
    iterator = _iter_rows_xlsx if ext in (".xlsx", ".xlsm") else _iter_rows_xls

    headers: list[str] = []
    rows: list[list] = []
    for row_no, row in enumerate(iterator(path, sheet), start=1):
        if row_no < header_row:
            continue
        if row_no == header_row:
            headers = ["" if cell is None else str(cell).strip() for cell in row]
            while headers and not headers[-1]:
                headers.pop()
            if not any(headers):
                raise TableError(f"第 {header_row} 行没有表头文字，请重新确认表头所在行。")
            continue
        if not any(cell not in (None, "") for cell in row):
            continue
        if limit is not None and len(rows) >= limit:
            break
        rows.append(list(row))

    if not headers:
        raise TableError("表头行超出范围，请重新确认表头所在行。")
    if not rows:
        raise TableError("所选工作表没有数据行。")
    return Table(path, sheet, header_row, headers, rows, header_row + 1)


# ---------------------------------------------------------------- 写出

HEADER_FILL = "1F4E78"
HEADER_FONT = "FFFFFF"
WARN_FILL = "FCE4D6"      # 未核对 / 数据错误
DEBIT_FILL = "BFE3F2"     # 借方行
CREDIT_FILL = None        # 贷方行 = 白
GROUP_FILL = "FFF2CC"     # 组级一致
OFFSET_FILL = "EDEDED"    # 冲销
OK_FILL = "DDEBF7"        # 已核对
SKIP_FILL = "DEEAF6"      # 无需核对

MONEY_FORMAT = "#,##0.00;[Red]-#,##0.00"


def _thin_border():
    from openpyxl.styles import Border, Side
    side = Side(style="thin", color="BFBFBF")
    return Border(left=side, right=side, top=side, bottom=side)


def add_table_sheet(wb, title, headers, rows, fills=None, widths=None, money_cols=(), freeze=True):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    ws = wb.create_sheet(title=title[:31])
    header_fill = PatternFill("solid", fgColor=HEADER_FILL)
    header_font = Font(name="微软雅黑", size=10, bold=True, color=HEADER_FONT)
    body_font = Font(name="微软雅黑", size=10)
    border = _thin_border()
    ws.append(list(headers))
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, row in enumerate(rows):
        ws.append(list(row))
        excel_row = i + 2
        fill = None
        if fills and i < len(fills) and fills[i]:
            fill = PatternFill("solid", fgColor=fills[i])
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=excel_row, column=col)
            cell.font = body_font
            cell.border = border
            if fill is not None:
                cell.fill = fill
            value = cell.value
            if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col in money_cols:
                cell.number_format = MONEY_FORMAT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif isinstance(value, str) and len(value) > 40:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    if freeze:
        ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"
    ws.row_dimensions[1].height = 28

    if widths:
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width
    else:
        for idx, head in enumerate(headers, start=1):
            longest = max([len(str(head))] + [len(str(r[idx - 1])) for r in rows[:200] if len(r) >= idx and r[idx - 1] is not None])
            ws.column_dimensions[get_column_letter(idx)].width = min(max(10, longest * 1.4 + 2), 46)
    return ws


def add_summary_sheet(wb, title, items, warnings=(), legend=(), notes=()):
    """汇总页：标题 + 项目/数量两列 + ⚠ 提醒 + 图例说明。

    items   : [(项目, 数量), ...]
    warnings: [文字, ...]，以醒目的红字整行显示
    legend  : [(状态, 说明), ...]
    """
    from openpyxl.styles import Alignment, Font, PatternFill

    ws = wb.create_sheet(title=title[:31], index=0)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 62

    head = ws.cell(row=1, column=1, value=title)
    head.font = Font(name="微软雅黑", size=14, bold=True, color=HEADER_FILL)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
    ws.row_dimensions[1].height = 30

    row = 3
    c1 = ws.cell(row=row, column=1, value="项目")
    c2 = ws.cell(row=row, column=2, value="数量")
    for cell in (c1, c2):
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=HEADER_FILL)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _thin_border()
    row += 1

    for label, value in items:
        if label.startswith("#"):
            cell = ws.cell(row=row, column=1, value=label[1:])
            cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="8EA9DB")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
            row += 1
            continue
        lcell = ws.cell(row=row, column=1, value=label)
        vcell = ws.cell(row=row, column=2, value=value)
        lcell.font = Font(name="微软雅黑", size=10)
        vcell.font = Font(name="微软雅黑", size=10)
        lcell.alignment = Alignment(vertical="center")
        vcell.alignment = Alignment(horizontal="center", vertical="center")
        lcell.border = _thin_border()
        vcell.border = _thin_border()
        row += 1

    for text in warnings:
        row += 1
        cell = ws.cell(row=row, column=1, value="⚠ " + text)
        cell.font = Font(name="微软雅黑", size=9, bold=True, color="C00000")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        ws.row_dimensions[row].height = max(18, 14 * (len(text) // 60 + 1))

    if legend:
        row += 2
        cell = ws.cell(row=row, column=1, value="说明")
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="8EA9DB")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        row += 1
        for label, desc in legend:
            lcell = ws.cell(row=row, column=1, value=label)
            dcell = ws.cell(row=row, column=2, value=desc)
            lcell.font = Font(name="微软雅黑", size=9, bold=True)
            dcell.font = Font(name="微软雅黑", size=9, color="404040")
            lcell.alignment = Alignment(vertical="top")
            dcell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
            row += 1

    if notes:
        row += 1
        for note in notes:
            ncell = ws.cell(row=row, column=1, value=note)
            ncell.font = Font(name="微软雅黑", size=9, color="595959")
            ncell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
            ws.row_dimensions[row].height = max(16, 13 * (len(note) // 70 + 1))
            row += 1

    ws.sheet_view.showGridLines = False
    return ws


def unique_path(directory, stem: str, suffix: str = ".xlsx") -> Path:
    """生成不覆盖已有文件的结果路径：xxx_2.xlsx、xxx_3.xlsx ..."""
    directory = Path(directory)
    candidate = directory / f"{stem}{suffix}"
    index = 2
    while candidate.exists():
        candidate = directory / f"{stem}_{index}{suffix}"
        index += 1
        if index > 500:
            raise TableError("同名结果文件过多，请清理后再试。")
    return candidate


def safe_save(wb, path) -> Path:
    path = Path(path)
    if len(str(path)) > 218:
        raise TableError("结果文件路径过长，无法安全保存。请把原 Excel 移到更短的目录，例如桌面或 D:////审计资料，再重新生成。")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
    except PermissionError as exc:
        raise TableError("结果文件无法保存：可能正被 Excel/WPS 占用，请关闭同名文件后重试。") from exc
    except OSError as exc:
        raise TableError(f"结果文件无法保存：{exc}") from exc
    return path
