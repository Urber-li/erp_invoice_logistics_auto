from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from shutil import copy2
from typing import Iterator

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

from .settings import ExcelSettings


@dataclass
class InvoiceRow:
    row_number: int
    invoice_number: str
    existing_logistics_number: str


class ExcelInvoiceBook:
    def __init__(self, settings: ExcelSettings) -> None:
        self.settings = settings
        if not settings.file_path.exists():
            raise FileNotFoundError(f"找不到 Excel 文件: {settings.file_path}")

        self.workbook = load_workbook(settings.file_path)
        self.sheet = self._get_sheet(settings.sheet_name)
        self.invoice_col = self._require_column(settings.invoice_column)
        self.logistics_col = self._get_or_create_column(settings.logistics_column)
        self.status_col = self._get_or_create_column(settings.status_column)

    def _get_sheet(self, sheet_name: str) -> Worksheet:
        if sheet_name:
            if sheet_name not in self.workbook.sheetnames:
                raise ValueError(f"Excel 中找不到工作表: {sheet_name}")
            return self.workbook[sheet_name]
        return self.workbook.active

    def _header_text(self, cell: Cell) -> str:
        return str(cell.value or "").strip()

    def _require_column(self, header_name: str) -> int:
        column = self._find_column(header_name)
        if column is None:
            headers = [
                self._header_text(self.sheet.cell(self.settings.header_row, col))
                for col in range(1, self.sheet.max_column + 1)
            ]
            raise ValueError(f"Excel 表头中找不到列“{header_name}”。当前表头: {headers}")
        return column

    def _get_or_create_column(self, header_name: str) -> int:
        column = self._find_column(header_name)
        if column is not None:
            return column

        column = self.sheet.max_column + 1
        self.sheet.cell(self.settings.header_row, column).value = header_name
        return column

    def _find_column(self, header_name: str) -> int | None:
        for col in range(1, self.sheet.max_column + 1):
            if self._header_text(self.sheet.cell(self.settings.header_row, col)) == header_name:
                return col
        return None

    def iter_invoice_rows(self) -> Iterator[InvoiceRow]:
        for row in range(self.settings.first_data_row, self.sheet.max_row + 1):
            invoice_number = cell_to_text(self.sheet.cell(row, self.invoice_col))
            if not invoice_number:
                continue

            existing_logistics_number = cell_to_text(self.sheet.cell(row, self.logistics_col))
            if self.settings.skip_existing_logistics and existing_logistics_number:
                self.write_status(row, "跳过：已有物流编号")
                continue

            yield InvoiceRow(
                row_number=row,
                invoice_number=invoice_number,
                existing_logistics_number=existing_logistics_number,
            )

    def write_success(self, row_number: int, logistics_number: str) -> None:
        self.sheet.cell(row_number, self.logistics_col).value = logistics_number
        self.write_status(row_number, f"成功 {datetime.now():%Y-%m-%d %H:%M:%S}")

    def write_failure(self, row_number: int, message: str) -> None:
        safe_message = message.replace("\r", " ").replace("\n", " ").strip()
        self.write_status(row_number, f"失败：{safe_message[:180]}")

    def write_status(self, row_number: int, status: str) -> None:
        self.sheet.cell(row_number, self.status_col).value = status

    def backup(self) -> Path | None:
        if not self.settings.backup_before_write:
            return None

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = self.settings.file_path.with_name(
            f"{self.settings.file_path.stem}.backup_{timestamp}{self.settings.file_path.suffix}"
        )
        copy2(self.settings.file_path, backup_path)
        return backup_path

    def save(self) -> Path:
        output_path = self.settings.save_as or self.settings.file_path
        try:
            self.workbook.save(output_path)
        except PermissionError as exc:
            raise PermissionError(f"Excel 文件可能正被打开，请关闭后重试: {output_path}") from exc
        return output_path


def cell_to_text(cell: Cell) -> str:
    value = cell.value
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()
