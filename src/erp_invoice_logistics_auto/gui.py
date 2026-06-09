from __future__ import annotations

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from openpyxl.utils import column_index_from_string, get_column_letter

from .browser_worker import BrowserWorker, QueryOptions
from .excel_batch import ExcelBatchBook, ExcelBatchSelection, inspect_workbook


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("ERP 发票物流编号自动回写")
        self.geometry("1120x760")
        self.minsize(980, 680)

        self.browser = BrowserWorker()
        self.ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.stop_event = threading.Event()
        self.worker_thread: threading.Thread | None = None
        self.workbook_info = None

        self.excel_path_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.mode_var = tk.StringVar(value="column")
        self.invoice_column_var = tk.StringVar()
        self.output_column_var = tk.StringVar()
        self.start_row_var = tk.StringVar(value="2")
        self.end_row_var = tk.StringVar()
        self.invoice_row_var = tk.StringVar(value="1")
        self.output_row_var = tk.StringVar(value="2")
        self.start_column_var = tk.StringVar(value="A")
        self.end_column_var = tk.StringVar()
        self.skip_existing_var = tk.BooleanVar(value=True)
        self.backup_var = tk.BooleanVar(value=True)

        self.url_var = tk.StringVar()
        self.invoice_selector_var = tk.StringVar()
        self.search_selector_var = tk.StringVar()
        self.result_selector_var = tk.StringVar()
        self.press_enter_var = tk.BooleanVar(value=True)
        self.wait_ms_var = tk.StringVar(value="1000")
        self.regex_var = tk.StringVar()
        self.read_method_var = tk.StringVar(value="auto")

        self.status_var = tk.StringVar(value="请选择 Excel 文件并打开 ERP 网址")
        self.progress_var = tk.DoubleVar(value=0)

        self._build_ui()
        self._toggle_mode()
        self.after(150, self._poll_ui_queue)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        root = ttk.Frame(self, padding=12)
        root.grid(row=0, column=0, sticky="nsew")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(3, weight=1)

        self._build_excel_frame(root)
        self._build_erp_frame(root)
        self._build_run_frame(root)
        self._build_log_frame(root)

    def _build_excel_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="1. Excel 表格", padding=10)
        frame.grid(row=0, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(4, weight=1)

        ttk.Label(frame, text="Excel 文件").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.excel_path_var).grid(row=0, column=1, columnspan=3, sticky="ew", padx=8)
        ttk.Button(frame, text="导入 Excel", command=self._browse_excel).grid(row=0, column=4, sticky="ew")

        ttk.Label(frame, text="工作表").grid(row=1, column=0, sticky="w", pady=(8, 0))
        self.sheet_combo = ttk.Combobox(frame, textvariable=self.sheet_var, state="readonly", width=28)
        self.sheet_combo.grid(row=1, column=1, sticky="w", padx=8, pady=(8, 0))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _event: self._reload_sheet())

        ttk.Radiobutton(frame, text="按列处理：一行一张发票", variable=self.mode_var, value="column", command=self._toggle_mode).grid(
            row=1, column=2, sticky="w", pady=(8, 0)
        )
        ttk.Radiobutton(frame, text="按行处理：一列一张发票", variable=self.mode_var, value="row", command=self._toggle_mode).grid(
            row=1, column=3, sticky="w", pady=(8, 0)
        )

        self.column_frame = ttk.Frame(frame)
        self.column_frame.grid(row=2, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        for col in range(8):
            self.column_frame.columnconfigure(col, weight=1 if col in {1, 3, 5, 7} else 0)

        ttk.Label(self.column_frame, text="发票号列").grid(row=0, column=0, sticky="w")
        self.invoice_column_combo = ttk.Combobox(self.column_frame, textvariable=self.invoice_column_var, state="readonly", width=20)
        self.invoice_column_combo.grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Label(self.column_frame, text="写入物流编号列").grid(row=0, column=2, sticky="w")
        self.output_column_combo = ttk.Combobox(self.column_frame, textvariable=self.output_column_var, state="readonly", width=20)
        self.output_column_combo.grid(row=0, column=3, sticky="ew", padx=6)
        ttk.Label(self.column_frame, text="开始行").grid(row=0, column=4, sticky="w")
        ttk.Entry(self.column_frame, textvariable=self.start_row_var, width=8).grid(row=0, column=5, sticky="w", padx=6)
        ttk.Label(self.column_frame, text="结束行").grid(row=0, column=6, sticky="w")
        ttk.Entry(self.column_frame, textvariable=self.end_row_var, width=8).grid(row=0, column=7, sticky="w", padx=6)

        self.row_frame = ttk.Frame(frame)
        self.row_frame.grid(row=3, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        for col in range(8):
            self.row_frame.columnconfigure(col, weight=1 if col in {1, 3, 5, 7} else 0)

        ttk.Label(self.row_frame, text="发票号行").grid(row=0, column=0, sticky="w")
        ttk.Entry(self.row_frame, textvariable=self.invoice_row_var, width=8).grid(row=0, column=1, sticky="w", padx=6)
        ttk.Label(self.row_frame, text="写入物流编号行").grid(row=0, column=2, sticky="w")
        ttk.Entry(self.row_frame, textvariable=self.output_row_var, width=8).grid(row=0, column=3, sticky="w", padx=6)
        ttk.Label(self.row_frame, text="开始列").grid(row=0, column=4, sticky="w")
        self.start_column_combo = ttk.Combobox(self.row_frame, textvariable=self.start_column_var, state="readonly", width=16)
        self.start_column_combo.grid(row=0, column=5, sticky="ew", padx=6)
        ttk.Label(self.row_frame, text="结束列").grid(row=0, column=6, sticky="w")
        self.end_column_combo = ttk.Combobox(self.row_frame, textvariable=self.end_column_var, state="readonly", width=16)
        self.end_column_combo.grid(row=0, column=7, sticky="ew", padx=6)

        options = ttk.Frame(frame)
        options.grid(row=4, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        ttk.Checkbutton(options, text="跳过已有物流编号", variable=self.skip_existing_var).pack(side="left")
        ttk.Checkbutton(options, text="运行前备份原 Excel", variable=self.backup_var).pack(side="left", padx=(18, 0))

    def _build_erp_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="2. ERP 网页", padding=10)
        frame.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(3, weight=1)

        ttk.Label(frame, text="ERP 网址").grid(row=0, column=0, sticky="w")
        ttk.Entry(frame, textvariable=self.url_var).grid(row=0, column=1, columnspan=2, sticky="ew", padx=8)
        ttk.Button(frame, text="确认并打开网址", command=self._open_url).grid(row=0, column=3, sticky="ew")

        ttk.Button(frame, text="选择发票号输入框", command=lambda: self._pick_selector("发票号输入框", self.invoice_selector_var)).grid(
            row=1, column=0, sticky="ew", pady=(8, 0)
        )
        ttk.Entry(frame, textvariable=self.invoice_selector_var).grid(row=1, column=1, sticky="ew", padx=8, pady=(8, 0))
        ttk.Button(frame, text="选择查询按钮（可选）", command=lambda: self._pick_selector("查询按钮", self.search_selector_var)).grid(
            row=1, column=2, sticky="ew", pady=(8, 0)
        )
        ttk.Entry(frame, textvariable=self.search_selector_var).grid(row=1, column=3, sticky="ew", padx=(8, 0), pady=(8, 0))

        ttk.Button(frame, text="选择物流编号位置", command=lambda: self._pick_selector("物流编号结果位置", self.result_selector_var)).grid(
            row=2, column=0, sticky="ew", pady=(8, 0)
        )
        ttk.Entry(frame, textvariable=self.result_selector_var).grid(row=2, column=1, columnspan=3, sticky="ew", padx=8, pady=(8, 0))

        advanced = ttk.Frame(frame)
        advanced.grid(row=3, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        for col in range(8):
            advanced.columnconfigure(col, weight=1 if col in {5} else 0)

        ttk.Checkbutton(advanced, text="无查询按钮时按 Enter 查询", variable=self.press_enter_var).grid(row=0, column=0, sticky="w")
        ttk.Label(advanced, text="等待毫秒").grid(row=0, column=1, sticky="w", padx=(18, 4))
        ttk.Entry(advanced, textvariable=self.wait_ms_var, width=8).grid(row=0, column=2, sticky="w")
        ttk.Label(advanced, text="读取方式").grid(row=0, column=3, sticky="w", padx=(18, 4))
        ttk.Combobox(advanced, textvariable=self.read_method_var, state="readonly", values=["auto", "text", "input_value"], width=12).grid(
            row=0, column=4, sticky="w"
        )
        ttk.Label(advanced, text="提取规则").grid(row=0, column=5, sticky="e", padx=(18, 4))
        ttk.Entry(advanced, textvariable=self.regex_var).grid(row=0, column=6, columnspan=2, sticky="ew")

    def _build_run_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="3. 运行", padding=10)
        frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        frame.columnconfigure(1, weight=1)

        ttk.Button(frame, text="开始获取并回写", command=self._start_batch).grid(row=0, column=0, sticky="ew")
        ttk.Button(frame, text="停止", command=self._stop_batch).grid(row=0, column=2, sticky="ew", padx=(8, 0))
        ttk.Progressbar(frame, variable=self.progress_var, maximum=100).grid(row=0, column=1, sticky="ew", padx=10)
        ttk.Label(frame, textvariable=self.status_var).grid(row=1, column=0, columnspan=3, sticky="w", pady=(8, 0))

    def _build_log_frame(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="运行日志", padding=8)
        frame.grid(row=3, column=0, sticky="nsew", pady=(10, 0))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(frame, height=12, wrap="word")
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

    def _browse_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if path:
            self.excel_path_var.set(path)
            self._load_workbook(path)

    def _load_workbook(self, path: str, sheet_name: str = "") -> None:
        try:
            info = inspect_workbook(path, sheet_name=sheet_name)
        except Exception as exc:
            messagebox.showerror("Excel 读取失败", str(exc))
            return

        self.workbook_info = info
        self.sheet_combo.configure(values=info.sheet_names)
        self.sheet_var.set(info.active_sheet)
        self._set_column_values(info.columns)
        self.status_var.set(f"已导入：{info.file_path.name}，{info.active_sheet}，{info.max_row} 行 x {info.max_column} 列")
        self._log(f"已导入 Excel：{info.file_path}")

    def _reload_sheet(self) -> None:
        path = self.excel_path_var.get().strip()
        if path:
            self._load_workbook(path, self.sheet_var.get().strip())

    def _set_column_values(self, columns: list[str]) -> None:
        self.invoice_column_combo.configure(values=columns)
        self.output_column_combo.configure(values=columns)
        self.start_column_combo.configure(values=columns)
        self.end_column_combo.configure(values=columns)

        if columns:
            self.invoice_column_var.set(columns[0])
            self.start_column_var.set(columns[0])
            self.end_column_var.set(columns[-1])
            self.output_column_var.set(columns[1] if len(columns) > 1 else columns[0])

    def _toggle_mode(self) -> None:
        if self.mode_var.get() == "column":
            self.column_frame.grid()
            self.row_frame.grid_remove()
        else:
            self.row_frame.grid()
            self.column_frame.grid_remove()

    def _open_url(self) -> None:
        url = self.url_var.get().strip()
        if not url:
            messagebox.showwarning("缺少网址", "请先输入 ERP 系统网址。")
            return
        self.status_var.set("正在打开 ERP 网址...")
        self._log("正在打开 ERP 网址，请在弹出的浏览器里登录。")
        future = self.browser.submit("open_url", url)
        self._watch_future(future, lambda opened_url: self._after_open_url(str(opened_url)), "打开网址失败")

    def _after_open_url(self, opened_url: str) -> None:
        self.url_var.set(opened_url)
        self.status_var.set("ERP 页面已打开，请登录后选择页面位置")
        self._log(f"ERP 页面已打开：{opened_url}")

    def _pick_selector(self, label: str, target_var: tk.StringVar) -> None:
        self.status_var.set(f"请在浏览器页面点击：{label}")
        self._log(f"开始选择 {label}，请切到浏览器并点击目标位置。")
        future = self.browser.submit("pick_selector", label)

        def on_success(result: object) -> None:
            data = result if isinstance(result, dict) else {}
            selector = str(data.get("selector", ""))
            target_var.set(selector)
            preview = str(data.get("text", ""))
            self.status_var.set(f"已选择：{label}")
            self._log(f"已选择 {label}：{selector}" + (f"；页面文字：{preview}" if preview else ""))

        self._watch_future(future, on_success, f"选择{label}失败")

    def _start_batch(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            messagebox.showinfo("正在运行", "当前任务还在运行。")
            return

        try:
            selection = self._build_excel_selection()
            options = self._build_query_options()
        except Exception as exc:
            messagebox.showwarning("配置不完整", str(exc))
            return

        self.stop_event.clear()
        self.progress_var.set(0)
        self.status_var.set("正在准备批量处理...")
        self._log("开始批量处理。")
        self.worker_thread = threading.Thread(target=self._run_batch, args=(selection, options), daemon=True)
        self.worker_thread.start()

    def _stop_batch(self) -> None:
        self.stop_event.set()
        self.status_var.set("已请求停止，当前发票处理完后会停下")
        self._log("已请求停止。")

    def _run_batch(self, selection: ExcelBatchSelection, options: QueryOptions) -> None:
        book: ExcelBatchBook | None = None
        success_count = 0
        failure_count = 0
        try:
            book = ExcelBatchBook(selection)
            backup_path = book.backup()
            if backup_path:
                self.ui_queue.put(("log", f"已备份原 Excel：{backup_path}"))

            items = list(book.iter_items())
            total = len(items)
            self.ui_queue.put(("total", total))
            if total == 0:
                self.ui_queue.put(("done", "没有需要处理的发票号。"))
                return

            for position, item in enumerate(items, start=1):
                if self.stop_event.is_set():
                    self.ui_queue.put(("log", "任务已停止。"))
                    break

                self.ui_queue.put(("status", f"[{position}/{total}] 查询 {item.invoice_number}，写入 {item.output_cell}"))
                try:
                    future = self.browser.submit("query_logistics_number", item.invoice_number, options)
                    logistics_number = str(future.result())
                    book.write_success(item, logistics_number)
                    book.save()
                    success_count += 1
                    self.ui_queue.put(("log", f"成功：{item.invoice_cell} {item.invoice_number} -> {item.output_cell} {logistics_number}"))
                except Exception as exc:
                    failure_count += 1
                    book.write_failure(item, str(exc))
                    book.save()
                    self.ui_queue.put(("log", f"失败：{item.invoice_cell} {item.invoice_number}，原因：{exc}"))

                self.ui_queue.put(("progress", position / total * 100))

            output_path = book.save()
            self.ui_queue.put(("done", f"完成：成功 {success_count} 条，失败 {failure_count} 条。已保存：{output_path}"))
        except Exception as exc:
            self.ui_queue.put(("error", str(exc)))
        finally:
            if book is not None:
                book.close()

    def _build_excel_selection(self) -> ExcelBatchSelection:
        file_path = Path(self.excel_path_var.get().strip())
        if not file_path.exists():
            raise ValueError("请先导入有效的 Excel 文件。")

        mode = self.mode_var.get()
        return ExcelBatchSelection(
            file_path=file_path,
            sheet_name=self.sheet_var.get().strip(),
            mode=mode,
            invoice_column=parse_column(self.invoice_column_var.get()) if mode == "column" else 1,
            output_column=parse_column(self.output_column_var.get()) if mode == "column" else 1,
            start_row=parse_int(self.start_row_var.get(), "开始行") if mode == "column" else 1,
            end_row=parse_optional_int(self.end_row_var.get(), "结束行") if mode == "column" else 0,
            invoice_row=parse_int(self.invoice_row_var.get(), "发票号行") if mode == "row" else 1,
            output_row=parse_int(self.output_row_var.get(), "写入物流编号行") if mode == "row" else 1,
            start_column=parse_column(self.start_column_var.get()) if mode == "row" else 1,
            end_column=parse_column(self.end_column_var.get()) if mode == "row" and self.end_column_var.get().strip() else 0,
            skip_existing=self.skip_existing_var.get(),
            backup_before_write=self.backup_var.get(),
        )

    def _build_query_options(self) -> QueryOptions:
        invoice_selector = self.invoice_selector_var.get().strip()
        result_selector = self.result_selector_var.get().strip()
        if not invoice_selector:
            raise ValueError("请先选择或填写 ERP 发票号输入框。")
        if not result_selector:
            raise ValueError("请先选择或填写 ERP 物流编号位置。")

        return QueryOptions(
            invoice_selector=invoice_selector,
            result_selector=result_selector,
            search_selector=self.search_selector_var.get().strip(),
            press_enter_after_input=self.press_enter_var.get(),
            wait_after_search_ms=parse_int(self.wait_ms_var.get(), "等待毫秒"),
            result_regex=self.regex_var.get().strip(),
            result_read_method=self.read_method_var.get().strip(),
        )

    def _watch_future(self, future, on_success, error_title: str) -> None:
        if future.done():
            try:
                result = future.result()
            except Exception as exc:
                self.status_var.set(error_title)
                self._log(f"{error_title}：{exc}")
                messagebox.showerror(error_title, str(exc))
            else:
                on_success(result)
            return
        self.after(120, lambda: self._watch_future(future, on_success, error_title))

    def _poll_ui_queue(self) -> None:
        try:
            while True:
                event, payload = self.ui_queue.get_nowait()
                if event == "log":
                    self._log(str(payload))
                elif event == "status":
                    self.status_var.set(str(payload))
                elif event == "progress":
                    self.progress_var.set(float(payload))
                elif event == "total":
                    self._log(f"待处理发票数量：{payload}")
                elif event == "done":
                    self.progress_var.set(100)
                    self.status_var.set(str(payload))
                    self._log(str(payload))
                    messagebox.showinfo("完成", str(payload))
                elif event == "error":
                    self.status_var.set("运行失败")
                    self._log(f"运行失败：{payload}")
                    messagebox.showerror("运行失败", str(payload))
        except queue.Empty:
            pass
        self.after(150, self._poll_ui_queue)

    def _log(self, message: str) -> None:
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")

    def _on_close(self) -> None:
        self.stop_event.set()
        self.browser.stop()
        self.destroy()


def parse_column(value: str) -> int:
    token = value.strip().split()[0] if value.strip() else ""
    if not token:
        raise ValueError("请选择列。")
    return column_index_from_string(token)


def parse_int(value: str, label: str) -> int:
    try:
        number = int(value.strip())
    except Exception as exc:
        raise ValueError(f"{label} 必须是数字。") from exc
    if number < 1:
        raise ValueError(f"{label} 必须大于 0。")
    return number


def parse_optional_int(value: str, label: str) -> int:
    if not value.strip():
        return 0
    return parse_int(value, label)


def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
