"""Edit existing Word, PowerPoint and Excel files from Python with one API: preview every
change, apply a valid batch and save a copy.

    import officeagent

    with officeagent.open("contract.docx", track_changes=True, author="Legal bot") as doc:
        doc.replace("within thirty days", "within forty-five days")
        report = doc.preview()
        if report["isValid"]:
            doc.save_as("contract-edited.docx")

The work is done by the OfficeAgent engine, a self-contained executable from the
officeagent-engine package; no .NET and no Office are needed. See the README for the
operations each format supports.
"""
from __future__ import annotations

import atexit
import threading
from typing import Any, Optional, Union

__version__ = "0.2.0"

from ._client import CalculationReport, Client, Document, PathLike, reconcile  # noqa: E402
from ._contract import CONTRACT_VERSION  # noqa: E402
from ._engine import ENGINE_VARIABLE  # noqa: E402
from ._errors import (  # noqa: E402
    AlreadyExistsError,
    AmbiguousTargetError,
    EngineError,
    EngineVersionMismatch,
    OfficeAgentError,
    TargetNotFoundError,
    UnsupportedFileError,
    ValidationError,
    VersionConflictError,
    WriteOutcomeUnknownError,
)

_default: Optional[Client] = None
_default_lock = threading.Lock()


def default_client() -> Client:
    """The engine shared by the module-level functions, started on first use and stopped at exit."""
    global _default
    with _default_lock:
        if _default is None or not _default._engine.running:
            _default = Client()
            atexit.register(_default.close)
        return _default


def open(source: Union[PathLike, bytes], *, track_changes: bool = False, author: Optional[str] = None,  # noqa: A001
         name: Optional[str] = None) -> Document:
    """Open an existing path or bytes. Word revisions require track_changes=True. Use a context manager and explicitly save edits."""
    return default_client().open(source, track_changes=track_changes, author=author, name=name)


def discover_template(template: Any) -> dict:
    """Inspect slots, media and repeating rows before binding values."""
    return default_client().discover_template(template)


def preview_batch(template: Any, items: Any, **options: Any) -> dict:
    """Validate every item without writing. Check isValid, items and diagnostics before using token."""
    return default_client().preview_batch(template, items, **options)


def populate(template: Any, items: Any, output_folder: PathLike, **options: Any) -> list:
    """Write validated items to an existing folder. Pass token from preview_batch to bind the review."""
    return default_client().populate(template, items, output_folder, **options)


def compare(original: Any, revised: Any, **options: Any) -> dict:
    """Compare Word snapshots. Check isComplete and plan before using operations. See diagnostics on refusal."""
    return default_client().compare(original, revised, **options)


def merge(sources: Any, output: PathLike, **options: Any) -> dict:
    """Preview and join compatible Word sources in order. An existing output requires overwrite=True."""
    return default_client().merge(sources, output, **options)


__all__ = [
    "AlreadyExistsError",
    "AmbiguousTargetError",
    "CONTRACT_VERSION",
    "CalculationReport",
    "Client",
    "Document",
    "ENGINE_VARIABLE",
    "EngineError",
    "EngineVersionMismatch",
    "OfficeAgentError",
    "TargetNotFoundError",
    "UnsupportedFileError",
    "ValidationError",
    "VersionConflictError",
    "WriteOutcomeUnknownError",
    "compare",
    "default_client",
    "discover_template",
    "merge",
    "open",
    "populate",
    "preview_batch",
    "reconcile",
]
