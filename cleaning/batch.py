"""Batch file processing state management."""
from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import Optional, TYPE_CHECKING

from cleaning.analyzer import FileAnalysis
from cleaning.diff import FileDiff
from cleaning.operations import CleaningDecision, CleaningResult
from templates.model import Template

if TYPE_CHECKING:
    from cleaning.transformers.base import FileTransformer, TransformerResult


class FileStatus(str, Enum):
    """Status of a file in the batch."""
    READY = "ready"          # template matches, structure OK → one-click clean
    CHANGED = "changed"      # template matches, but structure differs → user must review
    NEW = "new"              # no template matched → user must review
    DONE = "done"            # user reviewed → ready to execute
    CLEANED = "cleaned"      # execution complete → result available
    ERROR = "error"          # something failed


@dataclass
class BatchFileEntry:
    """A single file in the batch with its processing state."""
    filename: str
    file_bytes: bytes
    analysis: FileAnalysis
    matched_template: Optional[Template] = None
    diff: Optional[FileDiff] = None
    status: FileStatus = FileStatus.NEW
    decisions: dict[str, CleaningDecision] = field(default_factory=dict)
    cleaned_results: Optional[list[CleaningResult]] = None
    error_message: Optional[str] = None
    # When user saves/updates template after review
    updated_template: Optional[Template] = None

    # --- Transformer support (Session 1 additions) ---
    # If a transformer was auto-detected for this file, it's stored here.
    # The user can override it (switch to basic cleanup or a different transformer).
    detected_transformer: Optional["FileTransformer"] = None
    # What the user decided: None = basic cleanup, FileTransformer instance = use that transformer.
    selected_transformer: Optional["FileTransformer"] = None
    # Set when cleaning is done via transformer (instead of basic cleanup)
    transformer_result: Optional["TransformerResult"] = None

    @property
    def is_actionable(self) -> bool:
        """Can be cleaned right now without review."""
        return self.status in (FileStatus.READY, FileStatus.DONE)

    @property
    def needs_review(self) -> bool:
        """User must review before cleaning."""
        return self.status in (FileStatus.NEW, FileStatus.CHANGED)

    @property
    def uses_transformer(self) -> bool:
        """True if this file will be/was cleaned via a transformer (not basic cleanup)."""
        return self.selected_transformer is not None


def initial_status(matched_template: Optional[Template], diff: Optional[FileDiff]) -> FileStatus:
    """Determine initial status based on template match and diff."""
    if matched_template is None:
        return FileStatus.NEW
    if diff is not None and diff.has_changes:
        return FileStatus.CHANGED
    return FileStatus.READY


def batch_summary(entries: list[BatchFileEntry]) -> dict[FileStatus, int]:
    """Count files per status."""
    summary = {s: 0 for s in FileStatus}
    for e in entries:
        summary[e.status] = summary.get(e.status, 0) + 1
    return summary
