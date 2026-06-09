from __future__ import annotations

import re
from contextlib import AbstractContextManager

from playwright.sync_api import BrowserContext, Locator, Page, sync_playwright
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

from .settings import BrowserSettings


class ErpClient(AbstractContextManager["ErpClient"]):
    def __init__(self, settings: BrowserSettings) -> None:
        self.settings = settings
        self._playwright = None
        self.context: BrowserContext | None = None
        self.page: Page | None = None

    def __enter__(self) -> "ErpClient":
        self._playwright = sync_playwright().start()
        self.settings.user_data_dir.mkdir(parents=True, exist_ok=True)
        self.context = self._playwright.chromium.launch_persistent_context(
            user_data_dir=str(self.settings.user_data_dir),
            headless=self.settings.headless,
            slow_mo=self.settings.slow_mo_ms,
            viewport={"width": 1440, "height": 900},
        )
        self.context.set_default_timeout(self.settings.operation_timeout_ms)
        self.page = self.context.pages[0] if self.context.pages else self.context.new_page()
        if self.settings.url:
            self.page.goto(self.settings.url, wait_until="domcontentloaded")
        return self

    def __exit__(self, exc_type, exc, traceback) -> None:
        if self.context is not None:
            self.context.close()
        if self._playwright is not None:
            self._playwright.stop()

    def wait_for_manual_login(self) -> None:
        page = self._require_page()
        print()
        print("浏览器已打开。请先登录 ERP，并进入可以按发票号查询物流编号的页面。")
        print("确认页面已经准备好后，回到这个窗口按 Enter 继续。")
        input("按 Enter 开始自动处理...")
        page.wait_for_timeout(300)

    def query_logistics_number(self, invoice_number: str) -> str:
        page = self._require_page()
        selectors = self.settings.selectors

        if selectors.clear_button:
            self._optional_click(selectors.clear_button)

        invoice_input = page.locator(selectors.invoice_input).first
        invoice_input.wait_for(state="visible")
        if self.settings.clear_input_before_type:
            invoice_input.fill("")
        invoice_input.fill(invoice_number)

        if self.settings.press_enter_after_input:
            invoice_input.press("Enter")
        elif selectors.search_button:
            search_button = page.locator(selectors.search_button).first
            search_button.wait_for(state="visible")
            search_button.click()

        if self.settings.wait_for_network_idle:
            try:
                page.wait_for_load_state("networkidle", timeout=self.settings.operation_timeout_ms)
            except PlaywrightTimeoutError:
                pass

        if self.settings.wait_after_search_ms > 0:
            page.wait_for_timeout(self.settings.wait_after_search_ms)

        if selectors.no_result and self._is_visible(selectors.no_result):
            raise LookupError(f"ERP 未查询到发票号 {invoice_number} 的物流编号")

        if selectors.invoice_echo:
            self._wait_invoice_echo(selectors.invoice_echo, invoice_number)

        logistics_text = self._read_result(page.locator(selectors.logistics_number).first)
        logistics_number = self._extract_result(logistics_text)
        if not logistics_number:
            raise LookupError(f"ERP 返回的物流编号为空，发票号: {invoice_number}")
        return logistics_number

    def _read_result(self, locator: Locator) -> str:
        locator.wait_for(state="visible")
        method = self.settings.result_read_method.lower()

        if method == "input_value":
            return locator.input_value().strip()
        if method == "attribute":
            if not self.settings.result_attribute:
                raise ValueError("result_read_method 为 attribute 时，必须填写 result_attribute")
            return (locator.get_attribute(self.settings.result_attribute) or "").strip()
        if method == "text":
            return locator.inner_text().strip()

        raise ValueError("result_read_method 只能是 text、input_value 或 attribute")

    def _extract_result(self, text: str) -> str:
        cleaned = " ".join(text.split())
        if not self.settings.result_regex:
            return cleaned

        match = re.search(self.settings.result_regex, cleaned)
        if not match:
            raise LookupError(f"结果文本不匹配 result_regex。页面文本: {cleaned}")
        if match.groups():
            return match.group(1).strip()
        return match.group(0).strip()

    def _wait_invoice_echo(self, selector: str, invoice_number: str) -> None:
        page = self._require_page()
        try:
            page.locator(selector).filter(has_text=invoice_number).first.wait_for(state="visible")
        except PlaywrightError as exc:
            raise LookupError(f"查询结果中没有看到当前发票号: {invoice_number}") from exc

    def _optional_click(self, selector: str) -> None:
        page = self._require_page()
        locator = page.locator(selector).first
        if locator.count() == 0:
            return
        try:
            if locator.is_visible():
                locator.click()
        except PlaywrightError:
            return

    def _is_visible(self, selector: str) -> bool:
        page = self._require_page()
        locator = page.locator(selector).first
        try:
            return locator.count() > 0 and locator.is_visible()
        except PlaywrightError:
            return False

    def _require_page(self) -> Page:
        if self.page is None:
            raise RuntimeError("浏览器页面尚未初始化")
        return self.page
