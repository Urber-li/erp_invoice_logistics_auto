from __future__ import annotations

import os
import queue
import re
import threading
import time
from concurrent.futures import Future
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from playwright.sync_api import BrowserContext, Locator, Page, sync_playwright
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError


@dataclass(frozen=True)
class QueryOptions:
    invoice_selector: str
    result_selector: str
    search_selector: str = ""
    press_enter_after_input: bool = True
    wait_after_search_ms: int = 1000
    timeout_ms: int = 15000
    result_regex: str = ""
    result_read_method: str = "auto"


class BrowserWorker:
    def __init__(self, user_data_dir: Path | None = None, headless: bool = False) -> None:
        self.user_data_dir = user_data_dir or default_user_data_dir()
        self.headless = headless
        self._tasks: queue.Queue[tuple[str, tuple[Any, ...], dict[str, Any], Future] | None] = queue.Queue()
        self._thread = threading.Thread(target=self._run, name="erp-browser-worker", daemon=True)
        self._started = False

    def start(self) -> None:
        if not self._started:
            self._thread.start()
            self._started = True

    def submit(self, method: str, *args: Any, **kwargs: Any) -> Future:
        self.start()
        future: Future = Future()
        self._tasks.put((method, args, kwargs, future))
        return future

    def stop(self) -> None:
        if self._started:
            self._tasks.put(None)
            self._thread.join(timeout=10)

    def _run(self) -> None:
        playwright = None
        context: BrowserContext | None = None
        page: Page | None = None
        try:
            playwright = sync_playwright().start()
            while True:
                task = self._tasks.get()
                if task is None:
                    break

                method, args, kwargs, future = task
                if future.set_running_or_notify_cancel() is False:
                    continue

                try:
                    if context is None or page is None:
                        self.user_data_dir.mkdir(parents=True, exist_ok=True)
                        context = playwright.chromium.launch_persistent_context(
                            user_data_dir=str(self.user_data_dir),
                            headless=self.headless,
                            slow_mo=40,
                            viewport={"width": 1440, "height": 900},
                        )
                        page = context.pages[0] if context.pages else context.new_page()

                    if method == "open_url":
                        result = self._open_url(page, *args, **kwargs)
                    elif method == "pick_selector":
                        result = self._pick_selector(page, *args, **kwargs)
                    elif method == "query_logistics_number":
                        result = self._query_logistics_number(page, *args, **kwargs)
                    else:
                        raise AttributeError(f"未知浏览器任务: {method}")
                    future.set_result(result)
                except Exception as exc:
                    future.set_exception(exc)
        finally:
            if context is not None:
                context.close()
            if playwright is not None:
                playwright.stop()

    def _open_url(self, page: Page, url: str) -> str:
        normalized = normalize_url(url)
        page.goto(normalized, wait_until="domcontentloaded")
        return normalized

    def _pick_selector(self, page: Page, label: str, timeout_ms: int = 120000) -> dict[str, str]:
        script = PICK_SELECTOR_SCRIPT
        page.evaluate(script, label)
        result = page.wait_for_function(
            "() => window.__erpPickerResult || null",
            timeout=timeout_ms,
        ).json_value()
        page.evaluate("() => { window.__erpPickerResult = null; }")
        if not isinstance(result, dict) or not result.get("selector"):
            raise RuntimeError("没有获取到页面元素选择器")
        return {
            "selector": str(result.get("selector", "")),
            "tag": str(result.get("tag", "")),
            "text": str(result.get("text", "")),
        }

    def _query_logistics_number(self, page: Page, invoice_number: str, options: QueryOptions) -> str:
        page.set_default_timeout(options.timeout_ms)

        invoice_input = page.locator(options.invoice_selector).first
        invoice_input.wait_for(state="visible")
        old_result = self._try_read_result(page, options)

        invoice_input.fill("")
        invoice_input.fill(invoice_number)

        if options.search_selector:
            search_button = page.locator(options.search_selector).first
            search_button.wait_for(state="visible")
            search_button.click()
        elif options.press_enter_after_input:
            invoice_input.press("Enter")

        try:
            page.wait_for_load_state("networkidle", timeout=options.timeout_ms)
        except PlaywrightTimeoutError:
            pass

        if options.wait_after_search_ms > 0:
            page.wait_for_timeout(options.wait_after_search_ms)

        deadline = time.monotonic() + max(2, options.timeout_ms / 1000)
        last_text = ""
        while time.monotonic() < deadline:
            text = self._try_read_result(page, options)
            logistics_number = extract_result(text, options.result_regex)
            if logistics_number and (not old_result or text != old_result or options.wait_after_search_ms <= 0):
                return logistics_number
            if logistics_number:
                last_text = logistics_number
            page.wait_for_timeout(200)

        if last_text:
            return last_text
        raise LookupError(f"ERP 返回的物流编号为空，发票号: {invoice_number}")

    def _try_read_result(self, page: Page, options: QueryOptions) -> str:
        try:
            locator = page.locator(options.result_selector).first
            return read_locator_text(locator, options.result_read_method)
        except PlaywrightError:
            return ""


def read_locator_text(locator: Locator, method: str) -> str:
    locator.wait_for(state="visible")
    normalized_method = method.lower().strip()

    if normalized_method == "input_value":
        return locator.input_value().strip()
    if normalized_method == "text":
        return locator.inner_text().strip()
    if normalized_method != "auto":
        raise ValueError("读取方式只能是 auto、text 或 input_value")

    tag_name = str(locator.evaluate("el => el.tagName")).lower()
    if tag_name in {"input", "textarea", "select"}:
        return locator.input_value().strip()

    text = locator.inner_text().strip()
    if text:
        return text
    return str(locator.evaluate("el => el.textContent || el.value || ''")).strip()


def extract_result(text: str, result_regex: str = "") -> str:
    cleaned = " ".join(text.split())
    if not cleaned:
        return ""
    if not result_regex:
        return cleaned

    match = re.search(result_regex, cleaned)
    if not match:
        raise LookupError(f"结果文本不匹配提取规则。页面文本: {cleaned}")
    if match.groups():
        return match.group(1).strip()
    return match.group(0).strip()


def normalize_url(url: str) -> str:
    value = url.strip()
    if not value:
        raise ValueError("请先输入 ERP 系统网址")
    if not re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", value):
        value = "http://" + value
    return value


def default_user_data_dir() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "ERPInvoiceLogisticsAuto" / "browser-profile"
    return Path.home() / ".erp_invoice_logistics_auto" / "browser-profile"


PICK_SELECTOR_SCRIPT = r"""
(label) => {
  if (window.__erpPickerCleanup) {
    window.__erpPickerCleanup();
  }

  window.__erpPickerResult = null;

  const style = document.createElement("style");
  style.id = "__erp_picker_style";
  style.textContent = `
    [data-erp-picker-hover="1"] {
      outline: 3px solid #2563eb !important;
      outline-offset: 2px !important;
      cursor: crosshair !important;
    }
    #__erp_picker_tip {
      position: fixed;
      left: 16px;
      top: 16px;
      z-index: 2147483647;
      background: #111827;
      color: #fff;
      font-size: 14px;
      line-height: 1.5;
      padding: 10px 12px;
      border-radius: 6px;
      box-shadow: 0 10px 24px rgba(0,0,0,.22);
      font-family: Arial, "Microsoft YaHei", sans-serif;
      pointer-events: none;
    }
  `;
  document.documentElement.appendChild(style);

  const tip = document.createElement("div");
  tip.id = "__erp_picker_tip";
  tip.textContent = `请选择：${label}。在页面上点击目标位置。`;
  document.documentElement.appendChild(tip);

  let hovered = null;

  function cssEscape(value) {
    if (window.CSS && CSS.escape) {
      return CSS.escape(value);
    }
    return String(value).replace(/[^a-zA-Z0-9_-]/g, "\\$&");
  }

  function quoteAttr(value) {
    return String(value).replace(/\\/g, "\\\\").replace(/"/g, '\\"');
  }

  function isUnique(selector) {
    try {
      return document.querySelectorAll(selector).length === 1;
    } catch (error) {
      return false;
    }
  }

  function selectorFor(el) {
    const tag = el.tagName.toLowerCase();

    if (el.id) {
      const selector = `#${cssEscape(el.id)}`;
      if (isUnique(selector)) {
        return selector;
      }
    }

    const attrs = ["data-testid", "data-test", "data-field", "data-index", "name", "placeholder", "aria-label", "title", "type"];
    for (const attr of attrs) {
      const value = el.getAttribute(attr);
      if (!value) {
        continue;
      }
      const selector = `${tag}[${attr}="${quoteAttr(value)}"]`;
      if (isUnique(selector)) {
        return selector;
      }
    }

    if (el.classList && el.classList.length > 0) {
      const classSelector = `${tag}.${Array.from(el.classList).slice(0, 3).map(cssEscape).join(".")}`;
      if (isUnique(classSelector)) {
        return classSelector;
      }
    }

    const parts = [];
    let current = el;
    while (current && current.nodeType === Node.ELEMENT_NODE && current !== document.documentElement) {
      const currentTag = current.tagName.toLowerCase();
      let index = 1;
      let sibling = current;
      while ((sibling = sibling.previousElementSibling)) {
        if (sibling.tagName.toLowerCase() === currentTag) {
          index += 1;
        }
      }
      parts.unshift(`${currentTag}:nth-of-type(${index})`);
      const selector = parts.join(" > ");
      if (isUnique(selector)) {
        return selector;
      }
      current = current.parentElement;
    }
    return parts.join(" > ");
  }

  function cleanup() {
    document.removeEventListener("mouseover", onMouseOver, true);
    document.removeEventListener("mouseout", onMouseOut, true);
    document.removeEventListener("click", onClick, true);
    if (hovered) {
      hovered.removeAttribute("data-erp-picker-hover");
      hovered = null;
    }
    style.remove();
    tip.remove();
    window.__erpPickerCleanup = null;
  }

  function onMouseOver(event) {
    if (hovered) {
      hovered.removeAttribute("data-erp-picker-hover");
    }
    hovered = event.target;
    hovered.setAttribute("data-erp-picker-hover", "1");
  }

  function onMouseOut(event) {
    if (event.target) {
      event.target.removeAttribute("data-erp-picker-hover");
    }
  }

  function onClick(event) {
    event.preventDefault();
    event.stopPropagation();
    const el = event.target;
    window.__erpPickerResult = {
      selector: selectorFor(el),
      tag: el.tagName.toLowerCase(),
      text: (el.innerText || el.value || el.getAttribute("placeholder") || "").trim().slice(0, 100)
    };
    cleanup();
    return false;
  }

  window.__erpPickerCleanup = cleanup;
  document.addEventListener("mouseover", onMouseOver, true);
  document.addEventListener("mouseout", onMouseOut, true);
  document.addEventListener("click", onClick, true);
}
"""
