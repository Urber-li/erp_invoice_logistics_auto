from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml


PROJECT_DIR = Path(__file__).resolve().parents[2]


def _as_path(value: str | None) -> Path | None:
    if not value:
        return None
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = PROJECT_DIR / path
    return path


@dataclass(frozen=True)
class SelectorSettings:
    invoice_input: str
    search_button: str = ""
    logistics_number: str = ""
    no_result: str = ""
    clear_button: str = ""
    invoice_echo: str = ""


@dataclass(frozen=True)
class BrowserSettings:
    url: str
    headless: bool
    user_data_dir: Path
    login_wait_seconds: int
    operation_timeout_ms: int
    selectors: SelectorSettings
    result_read_method: str
    result_attribute: str
    result_regex: str
    clear_input_before_type: bool
    press_enter_after_input: bool
    wait_after_search_ms: int
    wait_for_network_idle: bool
    slow_mo_ms: int


@dataclass(frozen=True)
class ExcelSettings:
    file_path: Path
    sheet_name: str
    header_row: int
    first_data_row: int
    invoice_column: str
    logistics_column: str
    status_column: str
    save_as: Path | None
    skip_existing_logistics: bool
    backup_before_write: bool


@dataclass(frozen=True)
class RunSettings:
    max_rows: int
    retry_times: int
    interval_seconds: float
    stop_on_error: bool


@dataclass(frozen=True)
class Settings:
    excel: ExcelSettings
    browser: BrowserSettings
    run: RunSettings


def load_settings(config_path: str | Path) -> Settings:
    config_path = Path(config_path)
    if not config_path.is_absolute():
        config_path = PROJECT_DIR / config_path

    if not config_path.exists():
        raise FileNotFoundError(f"找不到配置文件: {config_path}")

    raw = yaml.safe_load(config_path.read_text(encoding="utf-8")) or {}

    excel_raw = raw.get("excel", {})
    erp_raw = raw.get("erp", {})
    selector_raw = erp_raw.get("selectors", {})
    behavior_raw = erp_raw.get("behavior", {})
    run_raw = raw.get("run", {})

    excel_file = _as_path(excel_raw.get("file_path"))
    if excel_file is None:
        raise ValueError("请先在 config.yaml 里填写 excel.file_path")

    selectors = SelectorSettings(
        invoice_input=str(selector_raw.get("invoice_input", "")).strip(),
        search_button=str(selector_raw.get("search_button", "")).strip(),
        logistics_number=str(selector_raw.get("logistics_number", "")).strip(),
        no_result=str(selector_raw.get("no_result", "")).strip(),
        clear_button=str(selector_raw.get("clear_button", "")).strip(),
        invoice_echo=str(selector_raw.get("invoice_echo", "")).strip(),
    )
    if not selectors.invoice_input:
        raise ValueError("请先在 config.yaml 里填写 erp.selectors.invoice_input")
    if not selectors.logistics_number:
        raise ValueError("请先在 config.yaml 里填写 erp.selectors.logistics_number")

    user_data_dir = _as_path(erp_raw.get("user_data_dir")) or PROJECT_DIR / ".browser-profile"

    return Settings(
        excel=ExcelSettings(
            file_path=excel_file,
            sheet_name=str(excel_raw.get("sheet_name", "") or "").strip(),
            header_row=int(excel_raw.get("header_row", 1)),
            first_data_row=int(excel_raw.get("first_data_row", 2)),
            invoice_column=str(excel_raw.get("invoice_column", "发票号")).strip(),
            logistics_column=str(excel_raw.get("logistics_column", "物流编号")).strip(),
            status_column=str(excel_raw.get("status_column", "处理状态")).strip(),
            save_as=_as_path(excel_raw.get("save_as")),
            skip_existing_logistics=bool(excel_raw.get("skip_existing_logistics", True)),
            backup_before_write=bool(excel_raw.get("backup_before_write", True)),
        ),
        browser=BrowserSettings(
            url=str(erp_raw.get("url", "") or "").strip(),
            headless=bool(erp_raw.get("headless", False)),
            user_data_dir=user_data_dir,
            login_wait_seconds=int(erp_raw.get("login_wait_seconds", 180)),
            operation_timeout_ms=int(erp_raw.get("operation_timeout_ms", 15000)),
            selectors=selectors,
            result_read_method=str(erp_raw.get("result_read_method", "text")).strip(),
            result_attribute=str(erp_raw.get("result_attribute", "") or "").strip(),
            result_regex=str(erp_raw.get("result_regex", "") or "").strip(),
            clear_input_before_type=bool(behavior_raw.get("clear_input_before_type", True)),
            press_enter_after_input=bool(behavior_raw.get("press_enter_after_input", False)),
            wait_after_search_ms=int(behavior_raw.get("wait_after_search_ms", 800)),
            wait_for_network_idle=bool(behavior_raw.get("wait_for_network_idle", True)),
            slow_mo_ms=int(erp_raw.get("slow_mo_ms", 50)),
        ),
        run=RunSettings(
            max_rows=int(run_raw.get("max_rows", 0)),
            retry_times=int(run_raw.get("retry_times", 2)),
            interval_seconds=float(run_raw.get("interval_seconds", 0.5)),
            stop_on_error=bool(run_raw.get("stop_on_error", False)),
        ),
    )
