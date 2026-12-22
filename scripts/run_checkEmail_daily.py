"""Print the daily email digest as JSON.

Run from the project root: python scripts\\run_checkEmail_daily.py
"""

import json
import sys
from pathlib import Path

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.pipelines.checkEmail_daily import DailyEmailChecker


def main() -> None:
    print(json.dumps(DailyEmailChecker().generate(), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
