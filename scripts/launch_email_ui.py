"""PyInstaller entry point for the email report interface."""

import os
import sys
from pathlib import Path

if __package__ in (None, "") and not getattr(sys, "frozen", False):
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


def main() -> None:
    if getattr(sys, "frozen", False):
        os.chdir(Path(sys.executable).resolve().parent)

    from app.email_ui import main as launch

    launch()


if __name__ == "__main__":
    main()
