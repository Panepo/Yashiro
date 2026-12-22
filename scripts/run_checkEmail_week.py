"""Print the weekly email report as JSON.

Run from the project root: python scripts\\run_checkEmail_week.py
"""

import json
import sys
from pathlib import Path

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.pipelines.checkEmail_week import WeeklyEmailChecker


def main() -> None:
    print(json.dumps(WeeklyEmailChecker().generate(), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
