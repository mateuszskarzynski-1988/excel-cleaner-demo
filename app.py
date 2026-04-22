"""
Excel Cleaner — clean Excel files structurally for MDM ingestion.

Run locally:
    pip install -r requirements.txt
    streamlit run app.py

Features:
- Single file flow — simple, result-first
- Batch mode — upload 10+ files, see status dashboard, bulk-clean ready ones
- Templates — remember cleaning rules by filename regex
- Automatic detection of dirty structure (titles, empty rows/cols, merges, footers)
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import datetime

import streamlit as st
import pandas as pd
from openpyxl import Workbook

from cleaning.analyzer import analyze_file, FileAnalysis
from cleaning.operations import (
    clean_sheet,
    decision_from_analysis,
    decision_from_template,
    CleaningDecision,
    CleaningResult,
)
from cleaning.diff import diff_file
from cleaning.batch import (
    BatchFileEntry,
    FileStatus,
    initial_status,
    batch_summary,
)
from cleaning.transformers.registry import detect_transformer, list_transformers, get_transformer_by_name
from cleaning.transformers.base import FileTransformer, TransformerResult
from templates.model import Template, SheetConfig, MergeRules
from templates.regex_suggester import suggest_regex, test_regex
from templates.matcher import match_template
from platform_layer.auth import get_current_user
from platform_layer.storage import get_storage
from platform_layer.config import load_config
from ui.components import sheet_summary, render_sheet_editor
from ui.preview_view import render_before_panel, render_after_panel, render_legend
from ui.diff_view import render_diff
from ui.report_view import build_report_text, build_batch_report_text


st.set_page_config(
    page_title="Excel Cleaner",
    page_icon="🧹",
    layout="wide",
)


# ============================================================================
# SESSION STATE
# ============================================================================

def _init_state() -> None:
    defaults = {
        # "upload" | "single_review" | "single_result" |
        # "batch_dashboard" | "batch_review" | "batch_result"
        "phase": "upload",
        # For single mode:
        "single_entry": None,  # BatchFileEntry
        # For batch mode:
        "batch_entries": [],   # list[BatchFileEntry]
        "review_index": None,  # index of entry currently being reviewed
        "return_phase": None,  # which dashboard phase to return to after review
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _reset() -> None:
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    _init_state()


# ============================================================================
# FILE PROCESSING HELPERS
# ============================================================================

def _process_uploaded_file(
    file_bytes: bytes, filename: str, user: str, storage
) -> BatchFileEntry:
    """Run full analysis + transformer detection + template match + backup for a single file."""
    # Backup
    try:
        storage.backup_original(file_bytes, filename, user)
    except Exception:
        pass

    # Analyze (needed for preview even when using a transformer)
    try:
        analysis = analyze_file(file_bytes, filename)
    except Exception as e:
        entry = BatchFileEntry(
            filename=filename,
            file_bytes=file_bytes,
            analysis=FileAnalysis(filename=filename, sheets=[]),
            status=FileStatus.ERROR,
            error_message=str(e),
        )
        return entry

    # Detect transformer (advanced predefined template)
    detected_transformer = detect_transformer(filename)

    # If a transformer is detected, file is READY for one-click clean —
    # no need to match basic templates.
    if detected_transformer is not None:
        entry = BatchFileEntry(
            filename=filename,
            file_bytes=file_bytes,
            analysis=analysis,
            matched_template=None,
            diff=None,
            status=FileStatus.READY,
            decisions={},
            detected_transformer=detected_transformer,
            selected_transformer=detected_transformer,
        )
        return entry

    # No transformer → fall back to basic cleanup + template matching
    from templates.matcher import match_template  # local import to avoid cycles
    templates = storage.list_templates(owner=user)
    matched = match_template(filename, templates)

    # Diff
    d = None
    if matched:
        d = diff_file(analysis, matched)

    # Initial decisions
    decisions: dict[str, CleaningDecision] = {}
    if matched:
        tmpl_by_name = {s.name: s for s in matched.sheets}
        for sheet in analysis.sheets:
            if sheet.sheet_name in tmpl_by_name:
                decisions[sheet.sheet_name] = decision_from_template(
                    tmpl_by_name[sheet.sheet_name], matched.merge_rules
                )
    else:
        for sheet in analysis.sheets:
            decisions[sheet.sheet_name] = decision_from_analysis(sheet, MergeRules())

    entry = BatchFileEntry(
        filename=filename,
        file_bytes=file_bytes,
        analysis=analysis,
        matched_template=matched,
        diff=d,
        status=initial_status(matched, d),
        decisions=decisions,
    )
    return entry


def _execute_cleaning(entry: BatchFileEntry) -> None:
    """Run the cleaning operations on a single entry, store results.

    Two paths:
    - If a transformer is selected: run the transformer, wrap result as CleaningResult.
    - Otherwise: run the basic structural cleanup on each sheet.
    """
    if entry.selected_transformer is not None:
        # Transformer path
        try:
            tresult = entry.selected_transformer.transform(entry.file_bytes, entry.filename)
            entry.transformer_result = tresult
            # Wrap as CleaningResult for consistent downstream handling
            entry.cleaned_results = [CleaningResult(
                sheet_name=tresult.sheet_name,
                df=tresult.df,
                log=[f"=== Transformer: {entry.selected_transformer.display_name} ==="] + tresult.log,
            )]
            entry.status = FileStatus.CLEANED
        except Exception as e:
            entry.status = FileStatus.ERROR
            entry.error_message = f"Transformer failed: {e}"
        return

    # Basic cleanup path (unchanged)
    results: list[CleaningResult] = []
    for sheet in entry.analysis.sheets:
        if sheet.sheet_name in entry.decisions:
            results.append(clean_sheet(sheet, entry.decisions[sheet.sheet_name]))
    entry.cleaned_results = results
    entry.status = FileStatus.CLEANED


def _build_xlsx_bytes(results: list[CleaningResult]) -> bytes:
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)
    for res in results:
        ws = wb.create_sheet(title=res.sheet_name[:31])
        if len(res.df) == 0 and len(res.df.columns) == 0:
            ws.append(["(empty sheet)"])
            continue
        ws.append(list(res.df.columns))
        for _, row in res.df.iterrows():
            ws.append([
                (v if not (isinstance(v, float) and pd.isna(v)) else None)
                for v in row.values
            ])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


def _build_csv_bytes(result: CleaningResult, delimiter: str) -> bytes:
    """Build CSV bytes for a single cleaning result. UTF-8 with BOM (Excel-friendly)."""
    import csv
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=delimiter or ",", lineterminator="\r\n")
    writer.writerow(list(result.df.columns))
    for _, row in result.df.iterrows():
        writer.writerow([
            "" if (v is None or (isinstance(v, float) and pd.isna(v))) else v
            for v in row.values
        ])
    return buf.getvalue().encode("utf-8-sig")


def _build_output_bytes(entry: BatchFileEntry) -> tuple[bytes, str, str]:
    """Build cleaned output for an entry. Returns (bytes, output_filename, mime_type).

    Output format matches input: CSV in → CSV out, XLSX in → XLSX out.
    """
    results = entry.cleaned_results or []
    base = entry.filename.rsplit(".", 1)[0]

    if entry.analysis.file_format == "csv":
        if results:
            out = _build_csv_bytes(results[0], entry.analysis.csv_delimiter or ",")
        else:
            out = b""
        return out, f"{base}_CLEAN.csv", "text/csv"

    # xlsx / xlsm → xlsx (we don't preserve macros)
    out = _build_xlsx_bytes(results)
    return (
        out,
        f"{base}_CLEAN.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _build_batch_zip(entries: list[BatchFileEntry], user: str) -> bytes:
    """Create a ZIP with all cleaned files + combined report.

    Preserves original format per file (CSV → CSV, XLSX → XLSX).
    """
    buf = io.BytesIO()
    file_reports = []
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for entry in entries:
            if entry.status != FileStatus.CLEANED or not entry.cleaned_results:
                continue
            out_bytes, out_name, _ = _build_output_bytes(entry)
            zf.writestr(f"files/{out_name}", out_bytes)
            file_reports.append((
                entry.filename,
                entry.matched_template.name if entry.matched_template else None,
                entry.cleaned_results,
            ))
        report = build_batch_report_text(user, file_reports)
        zf.writestr("report.txt", report.encode("utf-8"))
    buf.seek(0)
    return buf.read()


def _save_template_from_entry(entry: BatchFileEntry, user: str, name: str, regex_pattern: str) -> Template:
    """Build and save a template based on the entry's current decisions."""
    is_csv = entry.analysis.file_format == "csv"

    sheets_cfg: list[SheetConfig] = []
    for sheet in entry.analysis.sheets:
        if sheet.sheet_name not in entry.decisions:
            continue
        dec = entry.decisions[sheet.sheet_name]
        expected_cols: list[str] = []
        if entry.cleaned_results:
            for r in entry.cleaned_results:
                if r.sheet_name == sheet.sheet_name:
                    expected_cols = list(r.df.columns)
                    break
        if not expected_cols:
            res = clean_sheet(sheet, dec)
            expected_cols = list(res.df.columns)

        sheets_cfg.append(SheetConfig(
            name=sheet.sheet_name,
            # For CSV, sheet name == filename stem and varies across runs.
            # Use wildcard regex so template matches any CSV 'sheet' name.
            name_regex=".*" if is_csv else None,
            header_row=0,
            skip_rows_top=dec.remove_top_rows,
            skip_rows_bottom=dec.remove_bottom_rows,
            skip_columns=dec.remove_columns,
            expected_columns=expected_cols,
        ))

    merge_rules = MergeRules()
    if entry.decisions:
        merge_rules = next(iter(entry.decisions.values())).merge_rules

    now = Template.now_iso()
    existing = entry.matched_template
    if existing:
        template = Template(
            name=name,
            filename_regex=regex_pattern,
            sheets=sheets_cfg,
            owner=user,
            created_at=existing.created_at,
            updated_at=now,
            version=existing.version + 1,
            merge_rules=merge_rules,
        )
    else:
        template = Template(
            name=name,
            filename_regex=regex_pattern,
            sheets=sheets_cfg,
            owner=user,
            created_at=now,
            updated_at=now,
            version=1,
            merge_rules=merge_rules,
        )
    get_storage().save_template(template)
    return template


# ============================================================================
# SIDEBAR
# ============================================================================

def _render_sidebar(user, cfg):
    with st.sidebar:
        st.subheader("Session")
        st.write(f"**User:** {user.username}")
        st.write(f"**Team:** {user.team or '—'}")
        st.caption(f"Environment: `{cfg.env}`")
        st.divider()

        st.subheader("Your templates")
        storage = get_storage()
        templates = storage.list_templates(owner=user.username)
        if templates:
            for t in templates:
                with st.expander(f"📋 {t.name}"):
                    st.code(t.filename_regex, language=None)
                    st.caption(f"Sheets: {', '.join(s.name for s in t.sheets)}")
                    st.caption(f"v{t.version} · {t.updated_at}")
                    if st.button("Delete", key=f"del_{t.name}"):
                        storage.delete_template(t.name, owner=user.username)
                        st.rerun()
        else:
            st.caption("No saved templates yet.")

        st.divider()
        if st.button("🔄 Reset session"):
            _reset()
            st.rerun()


# ============================================================================
# PHASE: UPLOAD
# ============================================================================

def phase_upload() -> None:
    st.title("🧹 Excel Cleaner")
    st.caption(
        "Clean messy Excel files for MDM ingestion — "
        "one row of headers, then data, no blanks or merges."
    )

    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    st.subheader("Upload files")
    uploaded = st.file_uploader(
        "Drop one or more files here",
        type=["xlsx", "xlsm", "csv"],
        accept_multiple_files=True,
        help="Accepts .xlsx, .xlsm, and .csv. Upload 1 file for single-file flow, or multiple for batch mode.",
    )

    if not uploaded:
        st.info(
            "👆 Upload files to start. In local mode, nothing leaves your computer."
        )
        return

    storage = get_storage()

    with st.spinner(f"Analyzing {len(uploaded)} file(s)..."):
        storage.cleanup_old_backups(cfg.backup_retention_days)
        entries: list[BatchFileEntry] = []
        for f in uploaded:
            file_bytes = f.read()
            entry = _process_uploaded_file(file_bytes, f.name, user.username, storage)
            entries.append(entry)

    # Branch: single file or batch
    if len(entries) == 1:
        entry = entries[0]
        st.session_state["single_entry"] = entry
        if entry.status == FileStatus.ERROR:
            st.error(f"Error reading file: {entry.error_message}")
            if st.button("Try another file"):
                _reset()
                st.rerun()
            return
        if entry.status == FileStatus.READY:
            # Auto-clean and go to result
            _execute_cleaning(entry)
            st.session_state["phase"] = "single_result"
        else:
            # Needs review
            st.session_state["phase"] = "single_review"
    else:
        st.session_state["batch_entries"] = entries
        st.session_state["phase"] = "batch_dashboard"

    st.rerun()


# ============================================================================
# PHASE: SINGLE REVIEW
# ============================================================================

def phase_single_review() -> None:
    entry: BatchFileEntry = st.session_state["single_entry"]
    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    st.title(f"📄 {entry.filename}")

    # Transformer banner — takes priority over template banners
    if entry.detected_transformer is not None:
        _render_transformer_banner(entry, prefix="single")
        st.divider()
        if st.button("🧹 Clean file", type="primary", use_container_width=True, key="single_clean_transformer"):
            _execute_cleaning(entry)
            st.session_state["phase"] = "single_result"
            st.rerun()
        if st.button("❌ Cancel", use_container_width=True, key="single_cancel_transformer"):
            _reset()
            st.rerun()
        return

    # Basic cleanup path (no transformer)
    if entry.status == FileStatus.CHANGED:
        st.warning(
            f"⚠️ File matches template **{entry.matched_template.name}**, "
            f"but the structure has changed. Review the differences below."
        )
        render_diff(entry.diff)
        st.divider()
    elif entry.status == FileStatus.NEW:
        st.info(
            "🆕 New file — no matching template. Review the detected structure, "
            "clean it, and optionally save a template for next time."
        )

    # Offer to switch to a transformer (if user's file was misrecognized)
    _render_transformer_switcher(entry, prefix="single")

    st.subheader("What will be cleaned")

    # Summary-first view of each sheet
    for sheet in entry.analysis.sheets:
        if sheet.sheet_name not in entry.decisions:
            st.caption(f"📄 {sheet.sheet_name} — not in template (will be skipped)")
            continue

        decision = entry.decisions[sheet.sheet_name]
        with st.container(border=True):
            top_cols = st.columns([3, 1])
            top_cols[0].markdown(
                f"**📄 {sheet.sheet_name}** · {sheet.n_rows} × {sheet.n_cols}"
            )
            with st.expander("Summary", expanded=True):
                st.markdown(sheet_summary(sheet, decision))

            with st.expander("⚙️ Adjust manually", expanded=False):
                render_sheet_editor(sheet, "single", entry.decisions)

    st.divider()
    col1, col2 = st.columns([1, 1])
    if col1.button("🧹 Clean file", type="primary", use_container_width=True):
        _execute_cleaning(entry)
        st.session_state["phase"] = "single_result"
        st.rerun()
    if col2.button("❌ Cancel", use_container_width=True):
        _reset()
        st.rerun()


def _render_transformer_banner(entry: BatchFileEntry, prefix: str) -> None:
    """Show a prominent banner saying 'this file matched transformer X'."""
    t = entry.detected_transformer
    st.success(
        f"🎯 **Detected: {t.display_name}** (advanced template)\n\n"
        f"_{t.description}_"
    )

    with st.expander("Not the right match? Change template", expanded=False):
        _render_transformer_override(entry, prefix)


def _render_transformer_switcher(entry: BatchFileEntry, prefix: str) -> None:
    """For files without a detected transformer, offer to pick one anyway (edge case)."""
    with st.expander("🔀 Use a predefined template instead?", expanded=False):
        st.caption(
            "If this file looks like one of the predefined types below, you can pick it "
            "instead of the basic cleanup."
        )
        _render_transformer_override(entry, prefix)


def _render_transformer_override(entry: BatchFileEntry, prefix: str) -> None:
    """Shared dropdown for picking/changing transformer."""
    options = ["(Basic cleanup — no template)"] + [t.display_name for t in list_transformers()]
    current_name = entry.selected_transformer.display_name if entry.selected_transformer else options[0]
    try:
        current_idx = options.index(current_name)
    except ValueError:
        current_idx = 0

    choice = st.selectbox(
        "Template to use",
        options=options,
        index=current_idx,
        key=f"{prefix}_transformer_choice",
    )

    if choice == options[0]:
        new_selection = None
    else:
        new_selection = next((t for t in list_transformers() if t.display_name == choice), None)

    # Apply the change if it differs from current
    if (new_selection is None and entry.selected_transformer is not None) or \
       (new_selection is not None and (entry.selected_transformer is None or
                                        new_selection.name != entry.selected_transformer.name)):
        entry.selected_transformer = new_selection
        st.info(f"Switched to: **{choice}**. Click 'Clean file' to apply.")


# ============================================================================
# PHASE: SINGLE RESULT
# ============================================================================

def phase_single_result() -> None:
    entry: BatchFileEntry = st.session_state["single_entry"]
    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    results = entry.cleaned_results
    filename = entry.filename

    st.title("✅ Done")

    # Prominent match banner — clear confirmation of what happened
    if entry.selected_transformer is not None:
        st.success(
            f"🎯 **`{filename}`** was processed with **{entry.selected_transformer.display_name}** "
            f"(advanced template)."
        )
        # Show transformer warnings if any
        if entry.transformer_result and entry.transformer_result.warnings:
            for w in entry.transformer_result.warnings:
                st.warning(w)
    elif entry.matched_template:
        st.success(
            f"✅ **`{filename}`** matched template **{entry.matched_template.name}** "
            f"(v{entry.matched_template.version}) — auto-cleaned using saved rules."
        )
    else:
        st.info(
            f"🆕 **`{filename}`** had no matching template — cleaned using auto-detected rules. "
            f"Save a template below to auto-clean similar files next time."
        )

    total_rows = sum(len(r.df) for r in results)
    col_a, col_b, col_c = st.columns(3)
    col_a.metric("Sheets", len(results))
    col_b.metric("Total rows", total_rows)
    col_c.metric(
        "Template",
        entry.matched_template.name if entry.matched_template else "—",
    )

    # What the template did — clear per-sheet breakdown (item a: user knows what happened)
    if entry.matched_template:
        with st.expander("📋 What the template did", expanded=True):
            for sheet in entry.analysis.sheets:
                if sheet.sheet_name not in entry.decisions:
                    st.caption(f"📄 {sheet.sheet_name} — skipped (not in template)")
                    continue
                decision = entry.decisions[sheet.sheet_name]
                st.markdown(f"**📄 {sheet.sheet_name}**")
                st.markdown(sheet_summary(sheet, decision))
                st.markdown("")

    st.markdown("### Download")
    out_bytes, out_name, mime_type = _build_output_bytes(entry)
    report = build_report_text(
        filename=filename,
        user=user.username,
        results=results,
        template_name=entry.matched_template.name if entry.matched_template else None,
    )

    col1, col2 = st.columns(2)
    col1.download_button(
        "⬇️ Download cleaned file",
        data=out_bytes,
        file_name=out_name,
        mime=mime_type,
        type="primary",
        use_container_width=True,
    )
    col2.download_button(
        "⬇️ Download report (.txt)",
        data=report.encode("utf-8"),
        file_name=filename.rsplit(".", 1)[0] + "_REPORT.txt",
        mime="text/plain",
        use_container_width=True,
    )

    # Nice before/after preview with color coding (item b: same view as in review)
    with st.expander("👁️ Before / after preview", expanded=False):
        render_legend()
        for sheet in entry.analysis.sheets:
            if sheet.sheet_name not in entry.decisions:
                continue
            decision = entry.decisions[sheet.sheet_name]
            st.markdown(f"**📄 {sheet.sheet_name}**")
            p1, p2 = st.columns(2)
            with p1:
                render_before_panel(sheet, decision)
            with p2:
                result_for_sheet = next(
                    (r for r in results if r.sheet_name == sheet.sheet_name), None
                )
                if result_for_sheet is not None:
                    render_after_panel(result_for_sheet.df)
            st.markdown("---")

    with st.expander("📄 Full cleaning log", expanded=False):
        st.code(report, language="text")

    st.divider()
    _template_save_section(entry, user, prefix="single")

    st.divider()
    if st.button("🔄 Process another file", type="secondary"):
        _reset()
        st.rerun()


def _template_save_section(entry: BatchFileEntry, user, prefix: str, expanded: bool | None = None) -> None:
    existing = entry.matched_template
    already_saved = entry.updated_template is not None
    filename = entry.filename

    # Auto-expand when there's no template yet (new file) — important call to action
    if expanded is None:
        expanded = existing is None and not already_saved

    if already_saved and not existing:
        st.success(f"✅ Template saved: `{entry.updated_template.name}` (v{entry.updated_template.version}). "
                   f"Next file matching `{entry.updated_template.filename_regex}` will auto-clean.")
        return

    if existing:
        title = "💾 Update template"
        hint = f"This file matched **{existing.name}**. Save again to update the rules."
    else:
        title = "💾 Save as template  ← recommended for new files"
        hint = ("This is a **new file** with no saved template. Save one so that similar "
                "files (e.g. next month's version) auto-clean without review.")

    with st.expander(title, expanded=expanded):
        if existing:
            st.caption(hint)
        else:
            st.info(hint)

        if existing:
            default_name = existing.name
            default_regex = existing.filename_regex
            suggestion = None
        else:
            suggestion = suggest_regex(filename)
            default_name = filename.rsplit(".", 1)[0]
            default_regex = suggestion.pattern

        with st.form(f"{prefix}_save_template"):
            name = st.text_input("Template name", value=default_name)
            regex_input = st.text_input("Filename pattern (regex)", value=default_regex)

            if suggestion:
                st.markdown(f"**Pattern preview:** {suggestion.human_description}")
                for exp in suggestion.explanation:
                    st.caption(f"- {exp}")
                if suggestion.matching_examples:
                    st.caption("Matches: " + ", ".join(f"`{e}`" for e in suggestion.matching_examples))
                if suggestion.non_matching_examples:
                    st.caption("Does NOT match: " + ", ".join(f"`{e}`" for e in suggestion.non_matching_examples))

            if regex_input:
                try:
                    re.compile(regex_input)
                    if test_regex(regex_input, filename):
                        st.success(f"✅ Pattern matches `{filename}`")
                    else:
                        st.warning(f"⚠️ Pattern does NOT match `{filename}`")
                except re.error as e:
                    st.error(f"❌ Regex error: {e}")

            submitted = st.form_submit_button(
                "💾 Save template" if not existing else "💾 Update template",
                type="primary",
            )
            if submitted:
                if not name or not regex_input:
                    st.error("Name and pattern are required.")
                    return
                try:
                    template = _save_template_from_entry(entry, user.username, name, regex_input)
                    entry.updated_template = template  # remember so we don't re-prompt
                    st.success(f"✅ Saved template `{template.name}` (v{template.version})")
                    st.rerun()
                except Exception as e:
                    st.error(f"Save failed: {e}")


# ============================================================================
# PHASE: BATCH DASHBOARD
# ============================================================================

def phase_batch_dashboard() -> None:
    entries: list[BatchFileEntry] = st.session_state["batch_entries"]
    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    st.title("📦 Batch")
    st.caption(f"{len(entries)} files uploaded")

    summary = batch_summary(entries)
    ready = summary[FileStatus.READY] + summary[FileStatus.DONE]
    changed = summary[FileStatus.CHANGED]
    new = summary[FileStatus.NEW]
    cleaned = summary[FileStatus.CLEANED]
    errors = summary[FileStatus.ERROR]

    # Top-level status cards
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("✅ Ready", ready, help="Template matches, structure OK")
    c2.metric("⚠️ Changed", changed, help="Template matches but structure differs — review needed")
    c3.metric("🆕 New", new, help="No template matched — review needed")
    c4.metric("🧹 Cleaned", cleaned, help="Already processed this session")

    if errors > 0:
        st.error(f"❌ {errors} file(s) failed to read.")

    st.divider()

    # Bulk action
    actionable = [e for e in entries if e.is_actionable]
    if actionable:
        if st.button(
            f"⚡ Clean all {len(actionable)} ready files",
            type="primary",
            use_container_width=False,
        ):
            for entry in actionable:
                try:
                    _execute_cleaning(entry)
                except Exception as e:
                    entry.status = FileStatus.ERROR
                    entry.error_message = str(e)
            # If everything is cleaned now, jump to result
            if all(e.status in (FileStatus.CLEANED, FileStatus.ERROR) for e in entries):
                st.session_state["phase"] = "batch_result"
            st.rerun()
    else:
        if changed + new > 0:
            st.info(
                "No files ready to clean yet. Review the files that need attention below."
            )

    # If anything was cleaned, show button to go to batch result
    if cleaned > 0:
        if st.button(f"📦 View results ({cleaned} cleaned)"):
            st.session_state["phase"] = "batch_result"
            st.rerun()

    st.divider()
    st.subheader("Files")

    # Build status table
    for i, entry in enumerate(entries):
        with st.container(border=True):
            cols = st.columns([4, 2, 2, 2])
            cols[0].markdown(f"**{entry.filename}**")

            if entry.matched_template:
                cols[1].caption(f"📋 {entry.matched_template.name}")
            elif entry.detected_transformer is not None:
                cols[1].caption(f"🎯 {entry.detected_transformer.display_name}")
            else:
                cols[1].caption("—")

            status_emoji = {
                FileStatus.READY: "🎯 Ready (advanced)" if entry.detected_transformer else "✅ Ready",
                FileStatus.CHANGED: "⚠️ Changed",
                FileStatus.NEW: "🆕 New",
                FileStatus.DONE: "✅ Reviewed",
                FileStatus.CLEANED: "🧹 Cleaned",
                FileStatus.ERROR: "❌ Error",
            }
            cols[2].caption(status_emoji.get(entry.status, str(entry.status)))

            # Action button per row
            with cols[3]:
                if entry.status == FileStatus.READY:
                    if st.button("Review (optional)", key=f"review_{i}", use_container_width=True):
                        st.session_state["review_index"] = i
                        st.session_state["return_phase"] = "batch_dashboard"
                        st.session_state["phase"] = "batch_review"
                        st.rerun()
                elif entry.status in (FileStatus.CHANGED, FileStatus.NEW):
                    if st.button("Review →", key=f"review_{i}", use_container_width=True, type="primary"):
                        st.session_state["review_index"] = i
                        st.session_state["return_phase"] = "batch_dashboard"
                        st.session_state["phase"] = "batch_review"
                        st.rerun()
                elif entry.status == FileStatus.DONE:
                    st.caption("Ready to clean")
                elif entry.status == FileStatus.CLEANED:
                    st.caption("✅")
                elif entry.status == FileStatus.ERROR:
                    st.caption(entry.error_message or "Error")

            # Short summary details per entry (if changed show diff summary)
            if entry.status == FileStatus.CHANGED and entry.diff:
                details = []
                for s in entry.diff.sheets:
                    if s.added_columns:
                        details.append(f"{s.sheet_name}: +{len(s.added_columns)} col")
                    if s.removed_columns:
                        details.append(f"{s.sheet_name}: -{len(s.removed_columns)} col")
                    if s.possible_renames:
                        details.append(f"{s.sheet_name}: ~{len(s.possible_renames)} rename")
                if details:
                    st.caption("Changes: " + " · ".join(details))

    st.divider()
    if st.button("❌ Cancel batch"):
        _reset()
        st.rerun()


# ============================================================================
# PHASE: BATCH REVIEW (single file in batch context)
# ============================================================================

def phase_batch_review() -> None:
    idx = st.session_state["review_index"]
    entries: list[BatchFileEntry] = st.session_state["batch_entries"]
    entry = entries[idx]
    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    # Breadcrumb
    bc1, bc2 = st.columns([1, 5])
    if bc1.button("← Back to batch"):
        st.session_state["phase"] = st.session_state["return_phase"] or "batch_dashboard"
        st.rerun()
    bc2.caption(f"Reviewing file {idx + 1} of {len(entries)}")

    st.title(f"📄 {entry.filename}")

    # Transformer path
    if entry.detected_transformer is not None:
        _render_transformer_banner(entry, prefix=f"batch_{idx}")
        st.divider()
        col1, col2 = st.columns([1, 1])
        if col1.button(
            "✅ Confirm and return to batch",
            type="primary",
            use_container_width=True,
            key=f"batch_{idx}_confirm_transformer",
        ):
            entry.status = FileStatus.DONE
            st.session_state["phase"] = st.session_state["return_phase"] or "batch_dashboard"
            st.rerun()
        if col2.button(
            "← Back without changes",
            use_container_width=True,
            key=f"batch_{idx}_back_transformer",
        ):
            st.session_state["phase"] = st.session_state["return_phase"] or "batch_dashboard"
            st.rerun()
        return

    # Basic cleanup path (unchanged from before)
    if entry.status == FileStatus.CHANGED:
        st.warning(
            f"⚠️ Matches template **{entry.matched_template.name}**, "
            f"but structure differs."
        )
        render_diff(entry.diff)
        st.divider()
    elif entry.status == FileStatus.NEW:
        st.info("🆕 No matching template — review and optionally save one.")
    elif entry.status == FileStatus.READY:
        st.success(
            f"✅ Matched template **{entry.matched_template.name}** "
            f"(v{entry.matched_template.version}). Review below is optional."
        )

    _render_transformer_switcher(entry, prefix=f"batch_{idx}")

    st.subheader("What will be cleaned")

    for sheet in entry.analysis.sheets:
        if sheet.sheet_name not in entry.decisions:
            st.caption(f"📄 {sheet.sheet_name} — not in template (will be skipped)")
            continue
        decision = entry.decisions[sheet.sheet_name]
        with st.container(border=True):
            st.markdown(f"**📄 {sheet.sheet_name}** · {sheet.n_rows} × {sheet.n_cols}")
            with st.expander("Summary", expanded=True):
                st.markdown(sheet_summary(sheet, decision))
            with st.expander("⚙️ Adjust manually", expanded=False):
                render_sheet_editor(sheet, f"batch_{idx}", entry.decisions)

    st.divider()
    _template_save_section(entry, user, prefix=f"batch_{idx}")

    st.divider()
    col1, col2 = st.columns([1, 1])
    if col1.button(
        "✅ Confirm and return to batch",
        type="primary",
        use_container_width=True,
    ):
        entry.status = FileStatus.DONE
        st.session_state["phase"] = st.session_state["return_phase"] or "batch_dashboard"
        st.rerun()
    if col2.button("← Back without changes", use_container_width=True):
        st.session_state["phase"] = st.session_state["return_phase"] or "batch_dashboard"
        st.rerun()


# ============================================================================
# PHASE: BATCH RESULT
# ============================================================================

def phase_batch_result() -> None:
    entries: list[BatchFileEntry] = st.session_state["batch_entries"]
    user = get_current_user()
    cfg = load_config()
    _render_sidebar(user, cfg)

    cleaned = [e for e in entries if e.status == FileStatus.CLEANED]
    errors = [e for e in entries if e.status == FileStatus.ERROR]
    pending = [e for e in entries if e.status not in (FileStatus.CLEANED, FileStatus.ERROR)]

    st.title("📦 Batch complete")

    c1, c2, c3 = st.columns(3)
    c1.metric("✅ Cleaned", len(cleaned))
    c2.metric("⏳ Still pending", len(pending))
    c3.metric("❌ Errors", len(errors))

    if cleaned:
        st.subheader("Download")
        zip_bytes = _build_batch_zip(cleaned, user.username)
        zip_name = f"batch_cleaned_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.zip"
        st.download_button(
            f"⬇️ Download all {len(cleaned)} cleaned files (ZIP)",
            data=zip_bytes,
            file_name=zip_name,
            mime="application/zip",
            type="primary",
        )
        st.caption(f"ZIP contains: files/*.xlsx (cleaned files) + report.txt (combined report)")

    # Offer to save templates for NEW files that were cleaned without saving one
    unsaved_new = [
        e for e in cleaned
        if e.matched_template is None and e.updated_template is None
    ]
    if unsaved_new:
        st.divider()
        st.subheader(f"💾 Save templates ({len(unsaved_new)} new file(s))")
        st.info(
            "These files had no matching template. Save one now so that next time "
            "a similar file auto-cleans without review."
        )
        for idx, entry in enumerate(unsaved_new):
            with st.container(border=True):
                st.markdown(f"**{entry.filename}**")
                _template_save_section(entry, user, prefix=f"result_{idx}", expanded=True)

    if pending:
        st.warning(f"{len(pending)} file(s) still need review.")
        if st.button("← Back to dashboard"):
            st.session_state["phase"] = "batch_dashboard"
            st.rerun()

    if errors:
        with st.expander(f"❌ {len(errors)} error(s)", expanded=False):
            for e in errors:
                st.error(f"**{e.filename}**: {e.error_message}")

    st.divider()
    if st.button("🔄 Process another batch"):
        _reset()
        st.rerun()


# ============================================================================
# ROUTER
# ============================================================================

def main() -> None:
    _init_state()
    phase = st.session_state["phase"]
    if phase == "upload":
        phase_upload()
    elif phase == "single_review":
        phase_single_review()
    elif phase == "single_result":
        phase_single_result()
    elif phase == "batch_dashboard":
        phase_batch_dashboard()
    elif phase == "batch_review":
        phase_batch_review()
    elif phase == "batch_result":
        phase_batch_result()
    else:
        st.error(f"Unknown phase: {phase}")
        if st.button("Reset"):
            _reset()
            st.rerun()


if __name__ == "__main__":
    main()
