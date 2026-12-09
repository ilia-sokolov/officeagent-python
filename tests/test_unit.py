"""Behaviour that needs no engine: version rules, error mapping, plan building, reconcile."""
from __future__ import annotations

import hashlib
import subprocess
import sys
from pathlib import Path

import pytest

import officeagent
from officeagent import _contract
from officeagent._client import _target
from officeagent._engine import accepts
from officeagent._errors import (
    AlreadyExistsError,
    AmbiguousTargetError,
    EngineError,
    TargetNotFoundError,
    UnsupportedFileError,
    ValidationError,
    VersionConflictError,
    from_wire,
    refused,
)

ROOT = Path(__file__).resolve().parents[1]
in_checkout = pytest.mark.skipif(not (ROOT / "contract" / "library-contract.json").is_file(),
                                 reason="needs the repository's vendored contract")


@in_checkout
def test_the_generated_contract_module_is_current() -> None:
    result = subprocess.run([sys.executable, str(ROOT / "scripts" / "generate_contract.py"), "--check"],
                            capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


@in_checkout
def test_the_contract_hash_is_the_hash_of_the_vendored_file() -> None:
    text = (ROOT / "contract" / "library-contract.json").read_text(encoding="utf-8").replace("\r\n", "\n")
    assert hashlib.sha256(text.encode("utf-8")).hexdigest() == _contract.CONTRACT_SHA256


@pytest.mark.parametrize("engine, own, expected", [
    ("0.1.0", "0.1.0", True),
    ("0.1.5", "0.1.0", True),
    ("0.2.0", "0.1.0", False),   # in 0.x a minor may break
    ("1.3.0", "1.2.0", True),    # within a major, contracts only grow
    ("1.1.0", "1.2.0", False),   # older than the client needs
    ("2.0.0", "1.2.0", False),
    ("garbage", "1.2.0", False),
])
def test_engine_contract_acceptance(engine: str, own: str, expected: bool) -> None:
    assert accepts(engine, own) is expected


def test_wire_codes_become_typed_exceptions() -> None:
    assert isinstance(from_wire("version-conflict", "m"), VersionConflictError)
    assert isinstance(from_wire("already-exists", "m"), AlreadyExistsError)
    assert isinstance(from_wire("encrypted-document", "m"), UnsupportedFileError)
    assert isinstance(from_wire("internal-error", "m"), EngineError)
    other = from_wire("not-found", "missing", {"path": "x"})
    assert other.code == "not-found" and other.details == {"path": "x"}


def test_refusals_are_classified_by_their_first_code() -> None:
    ambiguous = refused({"errors": [{"code": "ambiguous-anchor", "message": "twice"}]}, "The edit")
    assert isinstance(ambiguous, AmbiguousTargetError) and ambiguous.code == "ambiguous-anchor"
    missing = refused({"errors": [{"code": "anchor-not-found", "message": "absent"}]}, "The edit")
    assert isinstance(missing, TargetNotFoundError)
    other = refused({"errors": [{"code": "invalid-operation", "message": "no"}]}, "The edit")
    assert type(other) is ValidationError and other.errors[0]["message"] == "no"


def test_find_targets() -> None:
    assert _target("x", None, False, False) == {"find": "x"}
    assert _target("x", "all", True, True) == {"find": "x", "match": "all", "caseSensitive": True, "wholeWord": True}
    assert _target("x", 2, False, False) == {"find": "x", "match": 2}
    with pytest.raises(ValueError):
        _target("x", "first", False, False)


def test_reconcile_compares_the_destination_with_both_hashes(tmp_path: Path) -> None:
    path = tmp_path / "out.docx"
    new, old = b"new content", b"old content"
    error = officeagent.WriteOutcomeUnknownError(
        "stopped", str(path), hashlib.sha256(new).hexdigest(), hashlib.sha256(old).hexdigest())

    path.write_bytes(new)
    assert officeagent.reconcile(error) == "committed"
    path.write_bytes(old)
    assert officeagent.reconcile(error) == "not_written"
    path.write_bytes(b"someone else")
    assert officeagent.reconcile(error) == "changed"

    absent = officeagent.WriteOutcomeUnknownError("stopped", str(tmp_path / "none.docx"), "abc", None)
    assert officeagent.reconcile(absent) == "not_written"


def test_a_missing_engine_override_is_named(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.setenv(officeagent.ENGINE_VARIABLE, str(tmp_path / "nope.exe"))
    with pytest.raises(EngineError, match="does not exist"):
        officeagent.Client()
