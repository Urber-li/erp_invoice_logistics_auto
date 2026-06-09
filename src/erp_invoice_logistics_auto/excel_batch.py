from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from shutil import copy2
from typing import Iterator

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class WorkbookInfo:
    file_path: Path
    sheet_names: list[str]
    active_sheet: str
    max_row: int
    max_column: int
    columns: list[str]


@dataclass(frozen=True)
class ExcelBatchSelection:
    file_path: Path
    sheet_name: str
    mode: str
    invoice_column: int
    output_column: int
    start_row: int
    end_row: int
    invoice_row: int
    output_row: int
    start_column: int
    end_column: int
    skip_existing: bool
    backup_before_write: bool
    save_as: Path | None = None


@dataclass(frozen=True)
class ExcelBatchItem:
    index: int
    invoice_number: str
    invoice_row: int
    invoice_column: int
    output_row: int
    output_column: int

    @property
    def invoice_cell(self) -> str:
        return f"{get_column_letter(self.invoice_column)}{self.invoice_row}"

    @property
    def output_cell(self) -> str:
        return f"{get_column_letter(self.output_column)}{self.output_row}"


def inspect_workbook(file_path: str | Path, sheet_name: str = "", header_row: int = 1) -> WorkbookInfo:
    path = Path(file_path)
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        sheet = workbook[sheet_name] if sheet_name else workbook.active
        columns: list[str] = []
        for col in range(1, sheet.max_column + 1):
            letter = get_column_letter(col)
            header = cell_to_text(sheet.cell(header_row, col))
            columns.append(f"{letter}  {header}" if header else letter)

        return WorkbookInfo(
            file_path=path,
            sheet_names=list(workbook.sheetnames),
            active_sheet=sheet.title,
            max_row=sheet.max_row,
            max_column=sheet.max_column,
            columns=columns,
        )
    finally:
        workbook.close()


class ExcelBatchBook:
    def __init__(self, selection: ExcelBatchSelection) -> None:
        self.selection = selection
        if not selection.file_path.exists():
            raise FileNotFoundError(f"找不到 Excel 文件: {selection.file_path}")
        self.workbook = load_workbook(selection.file_path)
        self.sheet = self.workbook[selection.sheet_name] if selection.sheet_name else self.workbook.active

    def backup(self) -> Path | None:
        if not self.selection.backup_before_write:
            return None
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = self.selection.file_path.with_name(
            f"{self.selection.file_path.stem}.backup_{timestamp}{self.selection.file_path.suffix}"
        )
        copy2(self.selection.file_path, backup_path)
        return backup_path

    def iter_items(self) -> Iterator[ExcelBatchItem]:
        if self.selection.mode == "column":
            yield from self._iter_column_items()
        elif self.selection.mode == "row":
            yield from self._iter_row_items()
        else:
            raise ValueError("处理方向只能是 column 或 row")

    def _iter_column_items(self) -> Iterator[ExcelBatchItem]:
        start_row = max(1, self.selection.start_row)
        end_row = self.selection.end_row or self.sheet.max_row
        index = 0

        for row in range(start_row, min(end_row, self.sheet.max_row) + 1):
            invoice_number = cell_to_text(self.sheet.cell(row, self.selection.invoice_column))
            if not invoice_number:
                continue

            existing = cell_to_text(self.sheet.cell(row, self.selection.output_column))
            if self.selection.skip_existing and existing:
                continue

            index += 1
            yield ExcelBatchItem(
                index=index,
                invoice_number=invoice_number,
                invoice_row=row,
                invoice_column=self.selection.invoice_column,
                output_row=row,
                output_column=self.selection.output_column,
            )

    def _iter_row_items(self) -> Iterator[ExcelBatchItem]:
        start_column = max(1, self.selection.start_column)
        end_column = self.selection.end_column or self.sheet.max_column
        index = 0

        for column in range(start_column, min(end_column, self.sheet.max_column) + 1):
            invoice_number = cell_to_text(self.sheet.cell(self.selection.invoice_row, column))
            if not invoice_number:
                continue

            existing = cell_to_text(self.sheet.cell(self.selection.output_row, column))
            if self.selection.skip_existing and existing:
                continue

            index += 1
            yield ExcelBatchItem(
                index=index,
                invoice_number=invoice_number,
                invoice_row=self.selection.invoice_row,
                invoice_column=column,
                output_row=self.selection.output_row,
                output_column=column,
            )

    def write_success(self, item: ExcelBatchItem, logistics_number: str) -> None:
        self.sheet.cell(item.output_row, item.output_column).value = logistics_number

    def write_failure(self, item: ExcelBatchItem, message: str) -> None:
        safe_message = message.replace("\r", " ").replace("\n", " ").strip()
        self.sheet.cell(item.output_row, item.output_column).value = f"失败：{safe_message[:180]}"

    def save(self) -> Path:
        output_path = self.selection.save_as or self.selection.file_path
        try:
            self.workbook.save(output_path)
        except PermissionError as exc:
            raise PermissionError(f"Excel 文件可能正被打开，请关闭后重试: {output_path}") from exc
        return output_path

    def close(self) -> None:
        self.workbook.close()


def cell_to_text(cell: Cell) -> str:
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()
