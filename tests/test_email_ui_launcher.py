import os
import runpy
import sys
import types
from pathlib import Path
from unittest.mock import Mock

import pytest


@pytest.mark.parametrize("frozen", [False, True])
def test_launcher_uses_executable_directory_only_when_frozen(tmp_path, monkeypatch, frozen):
    executable_dir = tmp_path / "executable"
    executable_dir.mkdir()
    initial_dir = tmp_path / "initial"
    initial_dir.mkdir()
    monkeypatch.chdir(initial_dir)
    monkeypatch.setattr(sys, "frozen", frozen, raising=False)
    monkeypatch.setattr(sys, "executable", str(executable_dir / "OutlookEmailReports.exe"))

    launch = Mock(side_effect=lambda: Path.cwd())
    fake_ui = types.ModuleType("app.email_ui")
    fake_ui.main = launch
    monkeypatch.setitem(sys.modules, "app.email_ui", fake_ui)
    script = Path(__file__).resolve().parent.parent / "scripts" / "launch_email_ui.py"
    runpy.run_path(str(script), run_name="__main__")

    launch.assert_called_once_with()
    assert Path(os.getcwd()) == (executable_dir if frozen else initial_dir)
