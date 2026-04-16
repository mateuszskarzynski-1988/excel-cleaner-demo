"""Before/after preview panels with colored cells."""
from __future__ import annotations

import streamlit as st
import pandas as pd
from openpyxl.utils import get_column_letter

from cleaning.analyzer import SheetAnalysis
from cleaning.operations import CleaningDecision


COLOR_REMOVE = "#ffcccc"       # red - to be removed
COLOR_HEADER = "#c8e6c9"       # green - header row
COLOR_MERGE = "#fff3b0"        # yellow - merged cells
COLOR_EMPTY_COL = "#ffe0b2"    # orange - empty separator column

MAX_PREVIEW_ROWS = 150


def _build_color_grid(
    analysis: SheetAnalysis,
    decision: CleaningDecision,
    n_preview_rows: int,
) -> list[list[str]]:
    n_rows = n_preview_rows
    n_cols = analysis.n_cols
    colors = [["" for _ in range(n_cols)] for _ in range(n_rows)]

    for r in range(min(decision.remove_top_rows, n_rows)):
        for c in range(n_cols):
            colors[r][c] = COLOR_REMOVE

    if decision.remove_bottom_rows > 0:
        total_rows = len(analysis.raw_grid)
        for r in range(total_rows - decision.remove_bottom_rows, total_rows):
            if 0 <= r < n_rows:
                for c in range(n_cols):
                    colors[r][c] = COLOR_REMOVE

    for c in decision.remove_columns:
        if 0 <= c < n_cols:
            for r in range(n_rows):
                if colors[r][c] != COLOR_REMOVE:
                    colors[r][c] = COLOR_EMPTY_COL

    if decision.header_row_idx is not None:
        r = decision.header_row_idx - 1
        if 0 <= r < n_rows:
            for c in range(n_cols):
                if colors[r][c] == "":
                    colors[r][c] = COLOR_HEADER

    for m in analysis.merges:
        for r in range(m.min_row - 1, m.max_row):
            for c in range(m.min_col - 1, m.max_col):
                if 0 <= r < n_rows and 0 <= c < n_cols:
                    if colors[r][c] == "":
                        colors[r][c] = COLOR_MERGE

    return colors


def render_before_panel(analysis: SheetAnalysis, decision: CleaningDecision) -> None:
    raw = analysis.raw_grid
    if not raw:
        st.info("Sheet is empty.")
        return

    preview_rows = min(len(raw), MAX_PREVIEW_ROWS)
    n_cols = analysis.n_cols
    col_labels = [get_column_letter(c + 1) for c in range(n_cols)]
    df = pd.DataFrame(raw[:preview_rows], columns=col_labels)
    df.index = [str(i + 1) for i in range(preview_rows)]

    colors = _build_color_grid(analysis, decision, preview_rows)

    def style_fn(_):
        styled = pd.DataFrame("", index=df.index, columns=df.columns)
        for r in range(preview_rows):
            for c in range(n_cols):
                if colors[r][c]:
                    styled.iat[r, c] = f"background-color: {colors[r][c]}"
        return styled

    styled_df = df.style.apply(style_fn, axis=None).format(
        lambda v: "" if v is None else str(v)
    )
    st.markdown("**Original (raw file):**")
    st.dataframe(styled_df, use_container_width=True, height=min(400, 40 + 28 * preview_rows))
    if len(raw) > MAX_PREVIEW_ROWS:
        st.caption(f"Showing first {MAX_PREVIEW_ROWS} of {len(raw)} rows.")


def render_after_panel(df_clean) -> None:
    st.markdown("**After cleaning (ready for MDM):**")
    if df_clean is None or len(df_clean) == 0:
        st.warning("No data after cleaning.")
        return
    preview = df_clean.head(MAX_PREVIEW_ROWS)
    st.dataframe(preview, use_container_width=True, height=min(400, 40 + 28 * len(preview)))
    if len(df_clean) > MAX_PREVIEW_ROWS:
        st.caption(f"Showing first {MAX_PREVIEW_ROWS} of {len(df_clean)} rows.")
    st.caption(f"{len(df_clean)} rows × {len(df_clean.columns)} columns")


def render_legend() -> None:
    st.markdown(
        f"""
<div style='font-size: 0.85rem; padding: 8px 0;'>
  <span style='background:{COLOR_REMOVE}; padding:2px 8px; margin-right:6px;'>🔴 To remove</span>
  <span style='background:{COLOR_HEADER}; padding:2px 8px; margin-right:6px;'>🟢 Header</span>
  <span style='background:{COLOR_EMPTY_COL}; padding:2px 8px; margin-right:6px;'>🟠 Empty column</span>
  <span style='background:{COLOR_MERGE}; padding:2px 8px; margin-right:6px;'>🟡 Merge</span>
</div>
""",
        unsafe_allow_html=True,
    )
