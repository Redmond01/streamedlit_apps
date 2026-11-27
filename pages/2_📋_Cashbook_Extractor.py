from __future__ import annotations

import importlib
import io
import json
from typing import Any
import zipfile
import openpyxl
import streamlit as st

import core.pos_recon.cashbook_extractor as _cb_ext_mod

if not hasattr(_cb_ext_mod, "extract_multiple_cashbook_loops"):
    _cb_ext_mod = importlib.reload(_cb_ext_mod)

extract_cashbook_loop = _cb_ext_mod.extract_cashbook_loop
extract_multiple_cashbook_loops = _cb_ext_mod.extract_multiple_cashbook_loops
find_cashbook_blocks = _cb_ext_mod.find_cashbook_blocks
from core.memory import get_memory_usage_mb
from utils.audit_viewer import render_audit_table
from utils.ui_components import (
    render_header,
    render_memory_badge,
    render_metric_cards,
)

try:
    st.set_page_config(
        page_title="EOD JSON Extractor | POS Automation",
        page_icon="📋",
        layout="wide",
    )
except Exception:
    pass

render_memory_badge()

render_header(
    title="Cashbook Loop Extractor",
    subtitle="Extract active POS lists from Excel cashbook reports for the Moniepoint Chrome Extension",
    icon="📋",
)

col_intro, col_toggle = st.columns([3, 1])
with col_intro:
    st.markdown(
        """
        Upload an Excel cashbook reconciliation workbook (e.g. `Book21SEPT.xlsx` or multi-day `Book9-10SEPT.xlsx`). 
        The tool extracts the active terminal numbers for **SGR, OBX, AGS, and TA** groups formatted for extension injection.
        """
    )
with col_toggle:
    multi_mode = st.toggle(
        "📑 Multi-Day Extraction",
        value=False,
        help="Toggle ON to extract POS loop JSON configurations for 2 or more report blocks in a single pass.",
    )

# -------------------------------------------------------------
# MODE 1: SINGLE-DAY EXTRACTION
# -------------------------------------------------------------
if not multi_mode:
    with st.form("cashbook_extractor_form"):
        col1, col2 = st.columns([1, 1])

        with col1:
            st.subheader("1. Reconciliation Workbook")
            workbook_file = st.file_uploader(
                "Upload Cashbook Workbook (.xlsx / .xlsm)",
                type=["xlsx", "xlsm"],
                help="Excel workbook containing 'cashbook' in row 4 headers.",
            )
            date_input = st.text_input(
                "Report Date (YYYY-MM-DD)",
                value="",
                placeholder="e.g. 2026-09-21 (leave blank to auto-detect)",
                help="Selects a specific date report block when the workbook covers multiple days.",
            )

        with col2:
            st.subheader("2. Filtering & Extraction Options")
            block_number = st.number_input(
                "Report Block Number",
                min_value=1,
                value=1,
                help="Used if the date is omitted and multiple blocks exist.",
            )
            min_number = st.number_input(
                "Minimum POS Number (Skip SGR/OBX below this)",
                min_value=1,
                value=2,
                help="Skips POS below this threshold for SGR and OBX to avoid inconsistent legacy labels.",
            )
            target_day_val = st.text_input(
                "Target Day Override (Optional)",
                value="",
                placeholder="e.g. 21 (defaults to report date day)",
            )

        col_t1, col_t2 = st.columns(2)
        with col_t1:
            compact_mode = st.toggle("Compact Single-Line Output", value=True, help="Recommended for pasting directly into the Chrome extension.")
        with col_t2:
            include_audit = st.checkbox("Include Audit Details (Skipped 1-10 & Ignored Rows)", value=False)

        submit_button = st.form_submit_button("🔍 Extract POS Loop Configuration", type="primary", use_container_width=True)

    if submit_button:
        if not workbook_file:
            st.error("Please upload a Cashbook workbook before extracting.")
        else:
            target_day = int(target_day_val.strip()) if target_day_val.strip().isdigit() else None
            date_clean = date_input.strip() or None

            try:
                with st.spinner("Extracting POS terminal loop..."):
                    result = extract_cashbook_loop(
                        workbook_input=workbook_file,
                        date=date_clean,
                        block_number=int(block_number),
                        min_number=int(min_number),
                        target_day=target_day,
                        include_audit=include_audit,
                    )

                st.success(f"Successfully extracted POS loop for Report Date: **{result.get('date', 'N/A')}** (Target Day: {result.get('targetDay', 'N/A')})")

                # Metrics
                groups = result.get("groups", {})
                render_metric_cards([
                    ("SGR Terminals", len(groups.get("SGR", [])), None),
                    ("OBX Terminals", len(groups.get("OBX", [])), None),
                    ("AGS Terminals", len(groups.get("AGS", [])), None),
                    ("TA Terminals", len(groups.get("TA", [])), None),
                ])

                # JSON Preview
                json_text = json.dumps(result, separators=(",", ":")) if compact_mode else json.dumps(result, indent=2)

                st.markdown("### 📋 Generated Loop JSON")
                st.caption("Click the copy icon on the top right of the code block to copy into the Chrome extension:")
                st.code(json_text, language="json")

                download_filename = f"pos_loop_{result.get('date', 'export')}.json"
                st.download_button(
                    label="📥 Download Loop JSON (.json)",
                    data=json_text,
                    file_name=download_filename,
                    mime="application/json",
                    type="primary",
                    use_container_width=True,
                )

                # Audit Details
                if include_audit:
                    st.markdown("### 🔍 Audit Information")
                    skipped = result.get("skippedFirstTen", [])
                    if skipped:
                        render_audit_table(skipped, title="Skipped Terminals (< Minimum Number)")
                    ignored = result.get("ignoredOther", [])
                    if ignored:
                        render_audit_table(ignored, title="Ignored Non-Terminal Rows")

            except Exception as exc:
                st.error(f"Extraction Error: {exc}")

# -------------------------------------------------------------
# MODE 2: MULTI-DAY EXTRACTION
# -------------------------------------------------------------
else:
    st.subheader("1. Upload Multi-Day Reconciliation Workbook")
    workbook_file = st.file_uploader(
        "Upload Cashbook Workbook (.xlsx / .xlsm)",
        type=["xlsx", "xlsm"],
        key="multi_cb_wb_uploader",
        help="Master reconciliation workbook containing 2 or more daily cashbook blocks.",
    )

    available_blocks: list[dict[str, Any]] = []
    if workbook_file:
        try:
            wb_peek = openpyxl.load_workbook(workbook_file, data_only=True)
            ws_peek = wb_peek.active
            available_blocks = find_cashbook_blocks(ws_peek)
            wb_peek.close()
            workbook_file.seek(0)
        except Exception:
            available_blocks = []

    if available_blocks:
        with st.expander(f"ℹ️ Detected {len(available_blocks)} Cashbook Report Blocks in Workbook", expanded=False):
            block_summary = [
                {
                    "Block #": i + 1,
                    "Date in Row 1": b.get("date") or "(No Date)",
                    "Terminal Col": b["terminal_col"],
                    "Cashbook EOD Col": b["cashbook_col"],
                }
                for i, b in enumerate(available_blocks)
            ]
            st.dataframe(block_summary, use_container_width=True)

    st.subheader("2. Multi-Day Extraction Plan")
    default_count = len(available_blocks) if len(available_blocks) >= 2 else 2
    max_blocks = max(len(available_blocks), 31)

    col_count, _ = st.columns([1, 2])
    with col_count:
        num_reports = st.number_input(
            "Number of Report Blocks to Extract",
            min_value=1,
            max_value=max_blocks,
            value=default_count,
            key="multi_cb_num_reports",
            help="Choose how many report blocks in the sheet to extract simultaneously.",
        )

    st.caption("Verify and configure the Block Number, Report Date, and optional Target Day for each report:")

    plan_configs: list[dict[str, Any]] = []
    for idx in range(1, int(num_reports) + 1):
        detected_block = available_blocks[idx - 1] if idx <= len(available_blocks) else None
        inferred_date = (detected_block.get("date") or "") if detected_block else ""
        default_blk_num = idx if idx <= max(1, len(available_blocks)) else 1

        c_idx, c_block, c_date, c_day = st.columns([0.5, 1.2, 2.0, 1.5])
        with c_idx:
            st.write(f"**#{idx}**")
        with c_block:
            item_block = st.number_input(
                f"Block # (#{idx})",
                min_value=1,
                value=default_blk_num,
                key=f"m_cb_block_{idx}",
                help="1-based report block number in the worksheet.",
            )
        with c_date:
            item_date = st.text_input(
                f"Report Date (#{idx})",
                value=inferred_date,
                key=f"m_cb_date_{idx}",
                placeholder="YYYY-MM-DD (auto-detected if blank)",
            )
        with c_day:
            item_day_str = st.text_input(
                f"Target Day Override (#{idx})",
                value="",
                key=f"m_cb_day_{idx}",
                placeholder="Auto from date",
            )

        target_day_int = int(item_day_str.strip()) if item_day_str.strip().isdigit() else None
        plan_configs.append({
            "index": idx,
            "block_number": int(item_block),
            "date": item_date.strip() or None,
            "target_day": target_day_int,
        })

    st.subheader("3. Filtering & Output Settings")
    c_set1, c_set2, c_set3 = st.columns(3)
    with c_set1:
        min_number = st.number_input(
            "Minimum POS Number (Skip SGR/OBX below this)",
            min_value=1,
            value=2,
            key="multi_cb_min_num",
            help="Skips POS below this threshold for SGR and OBX.",
        )
    with c_set2:
        compact_mode = st.toggle(
            "Compact Single-Line Output",
            value=True,
            key="multi_cb_compact",
            help="Recommended for pasting directly into the Chrome extension.",
        )
    with c_set3:
        include_audit = st.checkbox(
            "Include Audit Details",
            value=False,
            key="multi_cb_audit",
        )

    submit_multi = st.button(
        "🔍 Extract Multi-Day POS Loop Configurations",
        type="primary",
        use_container_width=True,
    )

    if submit_multi:
        if not workbook_file:
            st.error("Please upload a Cashbook workbook before extracting.")
        else:
            try:
                with st.spinner(f"Extracting POS terminal loops for {len(plan_configs)} report block(s)..."):
                    multi_stats = extract_multiple_cashbook_loops(
                        workbook_input=workbook_file,
                        items=plan_configs,
                        min_number=int(min_number),
                        include_audit=include_audit,
                    )

                items_out = multi_stats["items"]
                st.success(f"🎉 Successfully extracted **{multi_stats['totalBlocks']} report blocks** ({multi_stats['totalTerminals']} active terminals total)!")

                # Overall Metrics
                render_metric_cards([
                    ("Blocks Extracted", multi_stats["totalBlocks"], None),
                    ("Total Active POS", multi_stats["totalTerminals"], None),
                    ("Total SGR", sum(i["sgrCount"] for i in items_out), None),
                    ("Total OBX", sum(i["obxCount"] for i in items_out), None),
                    ("Total AGS + TA", sum(i["agsCount"] + i["taCount"] for i in items_out), None),
                ])

                # Summary Table
                st.markdown("### 📋 Multi-Day Extraction Breakdown")
                breakdown_rows = [
                    {
                        "Report #": item["index"],
                        "Block #": item["blockNumber"],
                        "Report Date": item["date"] or "(No Date)",
                        "Target Day": item["targetDay"] if item["targetDay"] is not None else "N/A",
                        "SGR Terminals": item["sgrCount"],
                        "OBX Terminals": item["obxCount"],
                        "AGS Terminals": item["agsCount"],
                        "TA Terminals": item["taCount"],
                        "Total Active": item["totalTerminals"],
                    }
                    for item in items_out
                ]
                st.dataframe(breakdown_rows, use_container_width=True)

                # Build ZIP of all JSONs for one-click batch download
                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for item in items_out:
                        res = item["result"]
                        j_str = json.dumps(res, separators=(",", ":")) if compact_mode else json.dumps(res, indent=2)
                        date_tag = item["date"] or f"block_{item['blockNumber']}"
                        fname = f"pos_loop_block{item['blockNumber']}_{date_tag}.json"
                        zf.writestr(fname, j_str)
                zip_buffer.seek(0)

                st.download_button(
                    label=f"📦 Download All {len(items_out)} Loop JSONs (.zip)",
                    data=zip_buffer.getvalue(),
                    file_name="pos_loops_multi_day.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True,
                )

                # Individual Copyable JSON & Download per Block
                st.markdown("### 📄 Generated Loop JSONs by Report Block")
                for item in items_out:
                    res = item["result"]
                    j_text = json.dumps(res, separators=(",", ":")) if compact_mode else json.dumps(res, indent=2)
                    date_label = item["date"] or f"Block {item['blockNumber']}"
                    day_label = item["targetDay"] if item["targetDay"] is not None else "N/A"

                    with st.expander(
                        f"📋 Report #{item['index']} — Block #{item['blockNumber']} | Date: {date_label} (Target Day: {day_label}) — {item['totalTerminals']} Terminals",
                        expanded=True,
                    ):
                        st.caption("Click the copy icon on the top right of the code block to copy into the Chrome extension:")
                        st.code(j_text, language="json")
                        dl_name = f"pos_loop_block{item['blockNumber']}_{item['date'] or 'export'}.json"
                        st.download_button(
                            label=f"📥 Download Block #{item['blockNumber']} ({date_label}) JSON",
                            data=j_text,
                            file_name=dl_name,
                            mime="application/json",
                            key=f"dl_multi_cb_{item['index']}_{item['blockNumber']}",
                            use_container_width=True,
                        )

                        if include_audit:
                            skipped = res.get("skippedFirstTen", [])
                            if skipped:
                                render_audit_table(skipped, title=f"Block #{item['blockNumber']} — Skipped Terminals (< Minimum Number)")
                            ignored = res.get("ignoredOther", [])
                            if ignored:
                                render_audit_table(ignored, title=f"Block #{item['blockNumber']} — Ignored Non-Terminal Rows")

            except Exception as exc:
                st.error(f"Multi-Day Extraction Error: {exc}")
