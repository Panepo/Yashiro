import os
import runpy
import subprocess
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
    monkeypatch.syspath_prepend(str(tmp_path))

    launch = Mock(side_effect=lambda: Path.cwd())
    fake_ui = types.ModuleType("app.email_ui")
    fake_ui.main = launch
    monkeypatch.setitem(sys.modules, "app.email_ui", fake_ui)
    script = Path(__file__).resolve().parent.parent / "scripts" / "run_packaged_app.py"
    runpy.run_path(str(script), run_name="__main__")

    launch.assert_called_once_with()
    assert Path(os.getcwd()) == (executable_dir if frozen else initial_dir)


def test_launcher_resolves_app_when_run_as_script_from_another_directory(tmp_path):
    script = Path(__file__).resolve().parent.parent / "scripts" / "run_packaged_app.py"
    code = """
import builtins
import importlib
import runpy
import sys
import types
from pathlib import Path

script = Path(sys.argv[1])
sys.path.insert(0, str(script.parent))
original_import = builtins.__import__

def import_ui(name, *args, **kwargs):
    if name == "app.email_ui":
        app = importlib.import_module("app")
        assert Path(next(iter(app.__path__))).resolve() == script.parent.parent / "app"
        return types.SimpleNamespace(main=lambda: print("launched"))
    return original_import(name, *args, **kwargs)

builtins.__import__ = import_ui
runpy.run_path(str(script), run_name="__main__")
"""
    result = subprocess.run(
        [sys.executable, "-I", "-c", code, str(script)],
        cwd=tmp_path,
        capture_output=True,
        text=True,
        check=True,
    )
    assert result.stdout.strip() == "launched"
