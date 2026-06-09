from pathlib import Path
import sys


PROJECT_DIR = Path(__file__).resolve().parent
SRC_DIR = PROJECT_DIR / "src"
sys.path.insert(0, str(SRC_DIR))

from erp_invoice_logistics_auto.main import main


if __name__ == "__main__":
    raise SystemExit(main())
