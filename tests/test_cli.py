"""The ``officeagent`` command: arguments and exit codes pass through to the engine's command line."""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

import officeagent
from officeagent import _cli

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _engine_available() -> bool:
    if os.environ.get(officeagent.ENGINE_VARIABLE):
        return True
    try:
        import officeagent_engine  # noqa: F401
    except ImportError:
        return False
    return True


needs_engine = pytest.mark.skipif(not _engine_available(), reason="no officeagent engine installed")


def _hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_a_missing_engine_is_a_json_error_with_the_failed_exit_code(
        monkeypatch: pytest.MonkeyPatch, tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    monkeypatch.setenv(officeagent.ENGINE_VARIABLE, str(tmp_path / "missing-engine"))

    assert _cli.main(["--help"]) == _cli.ENGINE_FAILED
    error = json.loads(capsys.readouterr().err)
    assert error["code"] == "engine-not-found"
    assert error["exitCode"] == _cli.ENGINE_FAILED


@needs_engine
def test_the_command_runs_the_engine_and_returns_its_exit_code(tmp_path: Path) -> None:
    source = tmp_path / "contract.docx"
    shutil.copyfile(FIXTURES / "complex-contract.docx", source)
    before = _hash(source)

    def officeagent_command(*args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run([sys.executable, "-m", "officeagent", *args],
                              capture_output=True, text=True, timeout=120, check=False)

    assert officeagent_command("--help").returncode == 0

    inspected = officeagent_command("inspect", str(source), "--json")
    assert inspected.returncode == 0, inspected.stderr
    assert json.loads(inspected.stdout)

    usage = officeagent_command("replace", str(source), "a", "b")
    assert usage.returncode == 2
    assert json.loads(usage.stderr)["code"] == "usage"

    refused = officeagent_command("replace", str(source), "text that is not there", "b", "--in-place")
    assert refused.returncode == 1
    assert _hash(source) == before
