"""Exceptions. Every refusal carries the engine's wire code, unchanged, in ``code``."""
from __future__ import annotations

from typing import Any, Dict, List, Optional


class OfficeAgentError(Exception):
    """Base class of everything this package raises."""

    code: str = "internal-error"

    def __init__(self, message: str, code: Optional[str] = None, details: Any = None) -> None:
        super().__init__(message)
        if code is not None:
            self.code = code
        self.details = details


class ValidationError(OfficeAgentError):
    """The engine refused a plan. Nothing was changed or written.

    ``errors`` lists every problem, each a dict with the wire ``code``, a ``message`` and, where
    the engine knows it, the ``target`` it concerns.
    """

    code = "validation-failed"

    def __init__(self, message: str, errors: List[Dict[str, Any]], report: Optional[Dict[str, Any]] = None) -> None:
        first = errors[0]["code"] if errors else self.code
        super().__init__(message, code=first, details=report)
        self.errors = errors
        self.report = report or {}


class AmbiguousTargetError(ValidationError):
    """The text to change was found more than once. Pass ``match`` with the index you mean, or ``"all"``."""


class TargetNotFoundError(ValidationError):
    """The text or field to change is not in the document."""


class UnsupportedFileError(OfficeAgentError):
    """Not a readable Word, PowerPoint or Excel file, or one the engine refuses (encrypted, macro-enabled)."""


class VersionConflictError(OfficeAgentError):
    """The file changed on disk after it was opened. Nothing was written; open it again and re-apply."""

    code = "version-conflict"


class AlreadyExistsError(OfficeAgentError):
    """The destination exists. Nothing was written; choose another path or pass ``overwrite=True``."""

    code = "already-exists"


class WriteOutcomeUnknownError(OfficeAgentError):
    """The engine stopped after it started writing and before it confirmed the write.

    The file at ``path`` may hold the new content (``expected_sha256``), the old content
    (``previous_sha256``, None when there was no file), or something else written meanwhile.
    Call :func:`officeagent.reconcile` before retrying.
    """

    code = "unknown"

    def __init__(self, message: str, path: str, expected_sha256: str, previous_sha256: Optional[str]) -> None:
        super().__init__(message, details={"path": path, "expectedSha256": expected_sha256, "previousSha256": previous_sha256})
        self.path = path
        self.expected_sha256 = expected_sha256
        self.previous_sha256 = previous_sha256


class EngineError(OfficeAgentError):
    """The engine could not be started, stopped unexpectedly, or failed internally. Nothing was written."""


class EngineVersionMismatch(EngineError):
    """The installed engine speaks a contract this version of the package does not accept."""

    code = "engine-version-mismatch"


_UNSUPPORTED = {"unsupported-file", "encrypted-document", "macro-enabled-document", "malformed-package", "input-too-large"}
_BY_CODE = {
    "version-conflict": VersionConflictError,
    "already-exists": AlreadyExistsError,
}


def from_wire(code: str, message: str, details: Any = None) -> OfficeAgentError:
    """The exception for a JSON-RPC error the engine sent."""
    if code in _BY_CODE:
        return _BY_CODE[code](message, code=code, details=details)
    if code in _UNSUPPORTED:
        return UnsupportedFileError(message, code=code, details=details)
    if code == "internal-error":
        return EngineError(message, code=code, details=details)
    return OfficeAgentError(message, code=code, details=details)


def refused(report: Dict[str, Any], what: str) -> ValidationError:
    """The exception for a plan the engine refused, chosen by its first error."""
    errors = list(report.get("errors") or [])
    codes = {error.get("code") for error in errors}
    summary = "; ".join(f"{error.get('code')}: {error.get('message')}" for error in errors) or "no details"
    message = f"{what} was refused and nothing was changed: {summary}"
    if "ambiguous-anchor" in codes:
        return AmbiguousTargetError(message, errors, report)
    if codes & {"anchor-not-found", "template-anchor-not-found", "template-table-not-found"}:
        return TargetNotFoundError(message, errors, report)
    return ValidationError(message, errors, report)
