"""View for structure differences between file and template."""
from __future__ import annotations

import streamlit as st
from cleaning.diff import FileDiff


def render_diff(diff: FileDiff) -> None:
    """Show differences between detected structure and template."""
    st.warning(
        f"⚠️ File structure differs from template **{diff.template_name}**. "
        f"Review the changes before continuing."
    )

    if diff.missing_sheets:
        st.error(f"Template expects sheets that are **not in the file**: {', '.join(diff.missing_sheets)}")

    if diff.extra_sheets:
        st.info(f"File contains extra sheets (will be **skipped**): {', '.join(diff.extra_sheets)}")

    for sheet_diff in diff.sheets:
        with st.expander(f"📄 Sheet: {sheet_diff.sheet_name}", expanded=sheet_diff.has_changes):
            if not sheet_diff.has_changes:
                st.success("No changes from template.")
                continue

            if sheet_diff.added_columns:
                st.markdown("**➕ New columns:**")
                for c in sheet_diff.added_columns:
                    st.write(f"- `{c}`")

            if sheet_diff.removed_columns:
                st.markdown("**➖ Missing columns (in template, not in file):**")
                for c in sheet_diff.removed_columns:
                    st.write(f"- `{c}`")

            if sheet_diff.possible_renames:
                st.markdown("**✏️ Possible column renames:**")
                for old, new in sheet_diff.possible_renames:
                    st.write(f"- `{old}` → `{new}` — same column?")

            for note in sheet_diff.notes:
                st.info(note)
