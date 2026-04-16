"""Cleaning report for single file + batch."""
from __future__ import annotations

from datetime import datetime
from cleaning.operations import CleaningResult


def build_report_text(
    filename: str,
    user: str,
    results: list[CleaningResult],
    template_name: str | None = None,
) -> str:
    lines = []
    lines.append("=" * 60)
    lines.append("CLEANING REPORT")
    lines.append("=" * 60)
    lines.append(f"File:       {filename}")
    lines.append(f"User:       {user}")
    lines.append(f"Date:       {datetime.utcnow().isoformat(timespec='seconds')}Z")
    if template_name:
        lines.append(f"Template:   {template_name}")
    else:
        lines.append("Template:   (none — first processing)")
    lines.append("")
    for res in results:
        for line in res.log:
            lines.append(line)
        lines.append("")
    lines.append("=" * 60)
    return "\n".join(lines)


def build_batch_report_text(
    user: str,
    file_reports: list[tuple[str, str | None, list[CleaningResult]]],
) -> str:
    """Build a combined report for a batch.

    file_reports: list of (filename, template_name, results)
    """
    lines = []
    lines.append("=" * 70)
    lines.append("BATCH CLEANING REPORT")
    lines.append("=" * 70)
    lines.append(f"User:       {user}")
    lines.append(f"Date:       {datetime.utcnow().isoformat(timespec='seconds')}Z")
    lines.append(f"Files:      {len(file_reports)}")
    lines.append("=" * 70)
    lines.append("")

    for i, (filename, template_name, results) in enumerate(file_reports, 1):
        lines.append(f"[{i}/{len(file_reports)}] {filename}")
        if template_name:
            lines.append(f"    Template: {template_name}")
        else:
            lines.append(f"    Template: (none)")
        lines.append("-" * 70)
        for res in results:
            for line in res.log:
                lines.append(f"    {line}")
        lines.append("")

    lines.append("=" * 70)
    return "\n".join(lines)
