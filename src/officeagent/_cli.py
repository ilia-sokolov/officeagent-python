"""The ``officeagent`` command: the engine's command line, run from the installed engine.

Arguments, stdin, stdout and stderr pass straight through, and the engine's exit code is the
command's: 0 done, 1 refused, 2 usage, 3 unreadable, 4 failed, 5 outcome unknown.
"""
from __future__ import annotations

import json
import subprocess
import sys
from typing import List, Optional

from ._engine import find_executable
from ._errors import EngineError

#: The exit code when the engine itself cannot be found or started.
ENGINE_FAILED = 4


def main(argv: Optional[List[str]] = None) -> int:
    """Run ``officeagent ARGS...`` and return its exit code."""
    args = sys.argv[1:] if argv is None else argv
    try:
        executable = find_executable()
        return subprocess.run([str(executable), "cli", *args], check=False).returncode
    except EngineError as error:
        return _fail(error.code or "engine-not-found", str(error))
    except OSError as error:
        return _fail("engine-not-started", f"The engine could not be started: {error}")
    except KeyboardInterrupt:
        return 130


def _fail(code: str, message: str) -> int:
    print(json.dumps({"code": code, "message": message, "exitCode": ENGINE_FAILED}), file=sys.stderr)
    return ENGINE_FAILED


def run() -> None:
    """Console-script entry point."""
    sys.exit(main())
