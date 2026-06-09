from __future__ import annotations

import random
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


PROJECT_DIR = Path(__file__).resolve().parents[1]
OUTPUT_FILE = PROJECT_DIR / "test_assets" / "sample_invoices.xlsx"


def main() -> None:
    random.seed(20260609)
    workbook = Workbook()
    build_column_sheet(workbook.active)
    build_row_sheet(workbook.create_sheet("按行测试"))
    workbook.save(OUTPUT_FILE)
    print(OUTPUT_FILE)


def build_column_sheet(sheet) -> None:
    sheet.title = "按列测试"
    headers = ["发票号", "订单号", "客户名称", "金额", "物流编号", "备注"]
    sheet.append(headers)

    customers = ["林丰服饰", "星河百货", "云栖贸易", "启航电商", "南桥仓储", "锦程供应链"]
    for index in range(1, 81):
        invoice_no = f"FP20260609{index:04d}"
        order_no = f"ORDER-{random.randint(100000, 999999)}"
        customer = random.choice(customers)
        amount = round(random.uniform(80, 2800), 2)
        remark = random.choice(["普通件", "加急", "待核对地址", "仓库直发", ""])
        sheet.append([invoice_no, order_no, customer, amount, "", remark])

    format_sheet(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:F{sheet.max_row}"


def build_row_sheet(sheet) -> None:
    sheet["A1"] = "发票号"
    sheet["A2"] = "物流编号"
    sheet["A3"] = "说明"
    sheet["B3"] = "按行测试时：发票号行填 1，物流编号行填 2，开始列选 B。"

    for index in range(1, 31):
        col = index + 1
        sheet.cell(1, col).value = f"FP-H-20260609-{index:03d}"
        sheet.cell(2, col).value = ""

    format_sheet(sheet)
    sheet.merge_cells(start_row=3, start_column=2, end_row=3, end_column=10)


def format_sheet(sheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for row in sheet.iter_rows(min_row=1, max_row=1):
        for cell in row:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center")

    for col in range(1, sheet.max_column + 1):
        letter = get_column_letter(col)
        if col == 1:
            sheet.column_dimensions[letter].width = 18
        else:
            sheet.column_dimensions[letter].width = 20

    for row in range(1, sheet.max_row + 1):
        sheet.row_dimensions[row].height = 22


if __name__ == "__main__":
    main()
