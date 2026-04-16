"""Reusable UI components used across phases."""
from __future__ import annotations

import streamlit as st
import pandas as pd
from openpyxl.utils import get_column_letter

from cleaning.analyzer import SheetAnalysis
from cleaning.operations import (
    CleaningDecision,
    clean_sheet,
    decision_from_analysis,
)
from templates.model import MergeRules
from ui.preview_view import render_before_panel, render_after_panel, render_legend


def sheet_summary(analysis: SheetAnalysis, decision: CleaningDecision) -> str:
    """Build a short plain-English summary of planned operations for a sheet."""
    actions = []
    if decision.remove_top_rows > 0:
        actions.append(f"Remove **{decision.remove_top_rows}** row(s) at the top")
    if decision.remove_bottom_rows > 0:
        actions.append(f"Remove **{decision.remove_bottom_rows}** row(s) at the bottom (footer/totals)")
    if decision.remove_columns:
        col_letters = ", ".join(get_column_letter(c + 1) for c in decision.remove_columns)
        actions.append(f"Remove **{len(decision.remove_columns)}** empty column(s): {col_letters}")
    if analysis.merges:
        actions.append(f"Handle **{len(analysis.merges)}** merged cell range(s)")
    if not actions:
        return "No changes needed — file is already clean."
    return "\n".join(f"- {a}" for a in actions)


def render_sheet_editor(
    sheet: SheetAnalysis,
    state_key_prefix: str,
    decisions_state: dict,
) -> CleaningDecision:
    """Render detailed sheet editor (collapsible section).

    Mutates `decisions_state[sheet.sheet_name]` with current decision.
    Returns the current decision.
    """
    decision: CleaningDecision = decisions_state.get(sheet.sheet_name)
    if decision is None:
        decision = decision_from_analysis(sheet, MergeRules())
        decisions_state[sheet.sheet_name] = decision

    c1, c2 = st.columns(2)

    with c1:
        new_top = st.number_input(
            "Remove N rows at top",
            min_value=0,
            max_value=sheet.n_rows,
            value=decision.remove_top_rows,
            key=f"{state_key_prefix}_top_{sheet.sheet_name}",
        )
        new_bottom = st.number_input(
            "Remove N rows at bottom (footer/totals)",
            min_value=0,
            max_value=sheet.n_rows,
            value=decision.remove_bottom_rows,
            key=f"{state_key_prefix}_bottom_{sheet.sheet_name}",
        )

    with c2:
        col_labels = [f"{get_column_letter(i+1)} (col. {i+1})" for i in range(sheet.n_cols)]
        default_idx = [col_labels[i] for i in decision.remove_columns if i < len(col_labels)]
        selected_cols = st.multiselect(
            "Columns to remove (empty separators)",
            options=col_labels,
            default=default_idx,
            key=f"{state_key_prefix}_cols_{sheet.sheet_name}",
        )
        new_remove_cols = [col_labels.index(s) for s in selected_cols]

    new_merge_rules = decision.merge_rules
    if sheet.merges:
        with st.expander("🔧 Advanced: merged cell rules", expanded=False):
            st.caption(
                "Defaults work in most cases. Change only if cleaning doesn't give expected results."
            )
            mc1, mc2, mc3 = st.columns(3)
            title_rule = mc1.selectbox(
                "Titles (above header)",
                options=["remove_row", "keep_value"],
                index=0 if decision.merge_rules.title_zone == "remove_row" else 1,
                key=f"{state_key_prefix}_mrt_{sheet.sheet_name}",
            )
            header_rule = mc2.selectbox(
                "Header row",
                options=["unmerge_copy", "keep_value"],
                index=0 if decision.merge_rules.header_zone == "unmerge_copy" else 1,
                key=f"{state_key_prefix}_mrh_{sheet.sheet_name}",
            )
            data_rule = mc3.selectbox(
                "Data rows",
                options=["unmerge_filldown", "keep_value"],
                index=0 if decision.merge_rules.data_zone == "unmerge_filldown" else 1,
                key=f"{state_key_prefix}_mrd_{sheet.sheet_name}",
            )
            new_merge_rules = MergeRules(
                title_zone=title_rule,
                header_zone=header_rule,
                data_zone=data_rule,
            )

    updated = CleaningDecision(
        sheet_name=sheet.sheet_name,
        remove_top_rows=int(new_top),
        remove_bottom_rows=int(new_bottom),
        remove_columns=new_remove_cols,
        header_row_idx=int(new_top) + 1,
        merge_rules=new_merge_rules,
    )
    decisions_state[sheet.sheet_name] = updated

    # Live preview (collapsed by default)
    with st.expander("👁️ Preview changes", expanded=False):
        render_legend()
        p1, p2 = st.columns(2)
        with p1:
            render_before_panel(sheet, updated)
        with p2:
            try:
                preview_result = clean_sheet(sheet, updated)
                render_after_panel(preview_result.df)
            except Exception as e:
                st.error(f"Preview error: {e}")

    return updated
