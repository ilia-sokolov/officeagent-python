"""Starting an engine that cannot speak the library protocol fails fast with a clear error.

Every officeagent-engine before the bridge ignores --bridge and starts its HTTP server: it either
says nothing on stdout or writes log lines there. Neither may hang the caller.
"""
from __future__ import annotations

import sys
import time
from pathlib import Path
from typing import List

import pytest

from officeagent import EngineVersionMismatch
from officeagent._engine import MINIMUM_ENGINE, Engine


def fake_engine(tmp_path: Path, body: str) -> type[Engine]:
    script = tmp_path / "fake_engine.py"
    script.write_text(body, encoding="utf-8")

    class FakeEngine(Engine):
        def _command(self) -> List[str]:
            return [sys.executable, "-u", str(script)]

    return FakeEngine


def test_an_engine_that_never_answers_is_stopped_after_the_startup_timeout(tmp_path: Path) -> None:
    engine = fake_engine(tmp_path, "import time\ntime.sleep(120)\n")
    started = time.monotonic()
    with pytest.raises(EngineVersionMismatch) as refusal:
        engine(Path(sys.executable), startup_timeout=2)
    assert time.monotonic() - started < 30
    assert "within 2 seconds" in str(refusal.value)
    assert MINIMUM_ENGINE in str(refusal.value)


def test_an_engine_that_writes_logs_to_stdout_is_refused_at_once(tmp_path: Path) -> None:
    engine = fake_engine(tmp_path, "import time\nprint('info: Now listening on: http://localhost:3000')\ntime.sleep(120)\n")
    started = time.monotonic()
    with pytest.raises(EngineVersionMismatch) as refusal:
        engine(Path(sys.executable), startup_timeout=60)
    assert time.monotonic() - started < 30
    assert "did not answer the library handshake" in str(refusal.value)
    assert isinstance(refusal.value.__cause__, Exception) and "Now listening" in str(refusal.value.__cause__)


def test_an_engine_with_another_contract_is_refused(tmp_path: Path) -> None:
    engine = fake_engine(tmp_path, (
        "import json, sys\n"
        "request = json.loads(sys.stdin.readline())\n"
        "print(json.dumps({'jsonrpc': '2.0', 'id': request['id'], 'result': "
        "{'engineVersion': '9.0.0', 'contractVersion': '9.0.0', 'contractSha256': 'x'}}))\n"
        "sys.stdin.read()\n"))
    with pytest.raises(EngineVersionMismatch) as refusal:
        engine(Path(sys.executable), startup_timeout=60)
    assert "9.0.0" in str(refusal.value)
