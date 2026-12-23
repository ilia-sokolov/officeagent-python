"""The engine process and the line protocol it speaks (docs/library-bridge.md in OfficeAgent.NET)."""
from __future__ import annotations

import collections
import json
import os
import subprocess
import threading
from pathlib import Path
from typing import Any, Deque, Dict, List, Optional

from . import _contract
from ._errors import EngineError, EngineVersionMismatch, WriteOutcomeUnknownError, from_wire

#: Set to an engine executable to use it instead of the installed officeagent-engine package.
ENGINE_VARIABLE = "OFFICEAGENT_ENGINE"

#: The first officeagent-engine release with the library bridge.
MINIMUM_ENGINE = "1.4.0"

#: Seconds an engine has to start and answer the handshake.
STARTUP_TIMEOUT = 60.0


def find_executable() -> Path:
    """The engine executable: ``OFFICEAGENT_ENGINE`` if set, else the installed officeagent-engine."""
    override = os.environ.get(ENGINE_VARIABLE)
    if override:
        path = Path(override)
        if not path.is_file():
            raise EngineError(f"{ENGINE_VARIABLE} names {path}, which does not exist.", code="engine-not-found")
        return path
    try:
        from officeagent_engine import executable
    except ImportError as error:  # pragma: no cover - the dependency is declared
        raise EngineError(
            "The officeagent-engine package is not installed. Install officeagent with pip or uv, "
            f"which brings it, or set {ENGINE_VARIABLE} to an engine executable.",
            code="engine-not-found") from error
    path = executable()
    if not path.is_file():
        raise EngineError(f"The engine executable is missing ({path}). Reinstall officeagent-engine.", code="engine-not-found")
    return path


def accepts(engine_contract: str, own_contract: str = _contract.CONTRACT_VERSION) -> bool:
    """Whether a client built against ``own_contract`` can use an engine speaking ``engine_contract``.

    Same major version, and a minor version at least the client's own: within a major, a
    contract only gains operations and members. In 0.x every minor may break, so it must match.
    """
    try:
        engine = [int(part) for part in engine_contract.split(".")[:2]]
        own = [int(part) for part in own_contract.split(".")[:2]]
    except ValueError:
        return False
    if engine[0] != own[0]:
        return False
    if own[0] == 0:
        return engine[1] == own[1]
    return engine[1] >= own[1]


class Engine:
    """One engine process. Requests are sent one at a time; a lock makes that hold across threads."""

    def __init__(self, executable: Optional[Path] = None, startup_timeout: float = STARTUP_TIMEOUT) -> None:
        self.executable = executable or find_executable()
        self._lock = threading.Lock()
        self._next_id = 0
        self._stderr: Deque[str] = collections.deque(maxlen=50)
        try:
            self._process = subprocess.Popen(
                self._command(),
                stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                bufsize=0)
        except OSError as error:
            raise EngineError(f"The engine at {self.executable} could not be started: {error}", code="engine-not-started") from error
        threading.Thread(target=self._drain_stderr, daemon=True).start()
        self.hello = self._hello(startup_timeout)

    # ── Protocol ──────────────────────────────────────────────────────

    def request(self, method: str, params: Optional[Dict[str, Any]] = None) -> Any:
        """Sends one request and returns its result, raising the matching exception on a refusal."""
        with self._lock:
            if self._process.poll() is not None:
                raise EngineError(f"The engine has stopped (exit code {self._process.returncode}).{self._tail()}", code="engine-stopped")
            self._next_id += 1
            request_id = self._next_id
            message = {"jsonrpc": "2.0", "id": request_id, "method": method, "params": params or {}}
            line = (json.dumps(message, ensure_ascii=False) + "\n").encode("utf-8")
            try:
                self._process.stdin.write(line)
                self._process.stdin.flush()
            except (BrokenPipeError, OSError) as error:
                raise EngineError(f"The engine stopped before {method} was sent; nothing was written.{self._tail()}", code="engine-stopped") from error

            writing: List[Dict[str, Any]] = []
            while True:
                raw = self._process.stdout.readline()
                if not raw:
                    self._process.wait()
                    if writing:
                        notice = writing[-1]
                        raise WriteOutcomeUnknownError(
                            f"The engine stopped while saving {notice['path']}, after it began writing and before "
                            f"it confirmed the write. The file may or may not hold the new content: call "
                            f"officeagent.reconcile() on this error before retrying.{self._tail()}",
                            path=notice["path"], expected_sha256=notice["expectedSha256"],
                            previous_sha256=notice.get("previousSha256"))
                    raise EngineError(
                        f"The engine stopped during {method} (exit code {self._process.returncode}) before it "
                        f"began writing anything, so nothing was written.{self._tail()}", code="engine-stopped")
                try:
                    reply = json.loads(raw.decode("utf-8"))
                except ValueError as error:
                    self._process.kill()
                    self._process.wait()
                    raise EngineError(
                        f"The engine wrote output that is not part of the library protocol during {method}, so it "
                        f"was stopped: {raw[:200].decode('utf-8', 'replace').strip()!r}{self._tail()}",
                        code="engine-protocol") from error
                if "id" not in reply:
                    if reply.get("method") == "writing":
                        writing.append(reply.get("params") or {})
                    continue
                if reply.get("id") != request_id:
                    continue
                if "error" in reply:
                    error = reply["error"]
                    data = error.get("data") or {}
                    raise from_wire(data.get("code") or "internal-error", error.get("message", ""), data.get("details"))
                return reply.get("result")

    def close(self) -> None:
        """Ends the engine. Documents it held are discarded."""
        process = self._process
        if process.poll() is None:
            try:
                process.stdin.close()
            except OSError:
                pass
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait()
        for stream in (process.stdout, process.stderr):
            try:
                stream.close()
            except OSError:
                pass

    @property
    def running(self) -> bool:
        return self._process.poll() is None

    # ── Internals ─────────────────────────────────────────────────────

    def _command(self) -> List[str]:
        return [str(self.executable), "--bridge", "--contract=0.2"]

    def _hello(self, timeout: float) -> Dict[str, Any]:
        from . import __version__

        # An engine older than the bridge ignores --bridge and starts its HTTP server instead, so it
        # never answers. Stop it after the timeout; the read below then ends with EOF.
        timer = threading.Timer(timeout, self._process.kill)
        timer.daemon = True
        timer.start()
        try:
            hello = self.request("hello", {"client": "officeagent-python", "clientVersion": __version__})
        except EngineError as error:
            if isinstance(error, EngineVersionMismatch) or error.code not in ("engine-stopped", "engine-protocol"):
                raise
            self.close()
            waited = "" if timer.is_alive() else f" within {timeout:g} seconds"
            raise EngineVersionMismatch(
                f"The engine at {self.executable} did not answer the library handshake{waited}. It may be older "
                f"than the library bridge, which needs officeagent-engine {MINIMUM_ENGINE} or later."
                f"{self._tail()}") from error
        finally:
            timer.cancel()
        engine_contract = hello.get("contractVersion", "")
        if not (accepts(engine_contract) or accepts(engine_contract, "0.1.0")):
            self.close()
            raise EngineVersionMismatch(
                f"The engine at {self.executable} (version {hello.get('engineVersion')}) speaks library contract "
                f"{engine_contract}, and this officeagent {__version__} needs contract "
                f"{_contract.CONTRACT_VERSION} or 0.1.x. Install an officeagent version that matches the engine, or the "
                f"engine version this officeagent requires.")
        return hello

    def _drain_stderr(self) -> None:
        for raw in iter(self._process.stderr.readline, b""):
            self._stderr.append(raw.decode("utf-8", "replace").rstrip())

    def _tail(self) -> str:
        return ("\nEngine output:\n" + "\n".join(self._stderr)) if self._stderr else ""
