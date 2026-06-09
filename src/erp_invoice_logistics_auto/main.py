from __future__ import annotations

import argparse
import logging
import sys
import time
from pathlib import Path

from .erp_client import ErpClient
from .excel_io import ExcelInvoiceBook
from .settings import PROJECT_DIR, load_settings


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="按 Excel 发票号批量查询 ERP 物流编号并回写 Excel")
    parser.add_argument(
        "--config",
        default=str(PROJECT_DIR / "config.yaml"),
        help="配置文件路径，默认使用项目目录下的 config.yaml",
    )
    return parser


def setup_logging() -> None:
    log_dir = PROJECT_DIR / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / time.strftime("run_%Y%m%d_%H%M%S.log")

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )
    logging.info("日志文件: %s", log_file)


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    setup_logging()

    try:
        settings = load_settings(Path(args.config))
        excel_book = ExcelInvoiceBook(settings.excel)
        backup_path = excel_book.backup()
        if backup_path:
            logging.info("已备份原 Excel: %s", backup_path)

        rows = list(excel_book.iter_invoice_rows())
        if settings.run.max_rows > 0:
            rows = rows[: settings.run.max_rows]

        if not rows:
            logging.info("没有需要处理的发票号。")
            excel_book.save()
            return 0

        logging.info("待处理发票数量: %s", len(rows))
        success_count = 0
        failure_count = 0

        with ErpClient(settings.browser) as erp:
            erp.wait_for_manual_login()

            for index, row in enumerate(rows, start=1):
                logging.info("[%s/%s] 处理第 %s 行，发票号: %s", index, len(rows), row.row_number, row.invoice_number)
                try:
                    logistics_number = query_with_retry(
                        erp=erp,
                        invoice_number=row.invoice_number,
                        retry_times=settings.run.retry_times,
                        interval_seconds=settings.run.interval_seconds,
                    )
                    excel_book.write_success(row.row_number, logistics_number)
                    success_count += 1
                    logging.info("成功：%s -> %s", row.invoice_number, logistics_number)
                except Exception as exc:
                    failure_count += 1
                    excel_book.write_failure(row.row_number, str(exc))
                    logging.exception("失败：%s", row.invoice_number)
                    if settings.run.stop_on_error:
                        raise

                excel_book.save()

        output_path = excel_book.save()
        logging.info("完成。成功 %s 条，失败 %s 条。已保存: %s", success_count, failure_count, output_path)
        return 0 if failure_count == 0 else 2

    except KeyboardInterrupt:
        logging.warning("用户中断运行。")
        return 130
    except Exception:
        logging.exception("程序异常退出。")
        return 1


def query_with_retry(erp: ErpClient, invoice_number: str, retry_times: int, interval_seconds: float) -> str:
    last_error: Exception | None = None
    attempts = max(1, retry_times + 1)
    for attempt in range(1, attempts + 1):
        try:
            return erp.query_logistics_number(invoice_number)
        except Exception as exc:
            last_error = exc
            logging.warning("第 %s/%s 次查询失败：%s", attempt, attempts, exc)
            if attempt < attempts and interval_seconds > 0:
                time.sleep(interval_seconds)

    assert last_error is not None
    raise last_error


if __name__ == "__main__":
    raise SystemExit(main())
