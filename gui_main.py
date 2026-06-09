from pathlib import Path
import sys


PROJECT_DIR = Path(__file__).resolve().parent
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))

from erp_invoice_logistics_auto.browser_worker import BrowserWorker
from erp_invoice_logistics_auto.gui import main


def smoke_test() -> int:
    browser = BrowserWorker(headless=True)
    try:
        future = browser.submit("open_url", "data:text/html,<title>smoke</title><body>ok</body>")
        future.result(timeout=60)
        return 0
    finally:
        browser.stop()


if __name__ == "__main__":
    if "--smoke" in sys.argv:
        raise SystemExit(smoke_test())
    main()
