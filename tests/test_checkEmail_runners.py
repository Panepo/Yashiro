import json
import runpy
from pathlib import Path
from unittest.mock import patch

import pytest

pytest.importorskip("win32com.client")


@pytest.mark.parametrize(
    ("script", "class_path", "result"),
    [
        (
            "run_checkEmail_daily.py",
            "app.pipelines.checkEmail_daily.DailyEmailChecker.generate",
            {"date": "2026-12-21", "emails": [], "todos": []},
        ),
        (
            "run_checkEmail_week.py",
            "app.pipelines.checkEmail_week.WeeklyEmailChecker.generate",
            {"email_count": 1, "report": "每週報告"},
        ),
    ],
)
def test_runner_prints_json(script, class_path, result, capsys):
    path = Path(__file__).resolve().parent.parent / "scripts" / script
    with patch(class_path, return_value=result) as generate:
        runpy.run_path(str(path), run_name="__main__")
    generate.assert_called_once_with()
    assert json.loads(capsys.readouterr().out) == result
