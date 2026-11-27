from __future__ import annotations

from datetime import datetime, date
import importlib
import re
from typing import Any
import openpyxl
import streamlit as st

import core.pos_recon.eod_extractor as _eod_ext_mod

if not hasattr(_eod_ext_mod, "write_multiple_eod_to_workbook"):
    _eod_ext_mod = importlib.reload(_eod_ext_mod)

write_eod_to_workbook = _eod_ext_mod.write_eod_to_workbook
write_multiple_eod_to_workbook = _eod_ext_mod.write_multiple_eod_to_workbook
from core.pos_recon.common import find_report_blocks
from core.memory import get_memory_usage_mb
from utils.audit_viewer import render_audit_table
from utils.ui_components import (
    render_download_button,
    render_header,
    render_memory_badge,
    render_metric_cards,
)

try:
    st.set_page_config(
        page_title="EOD API Loader | POS Automation",
        page_icon="📥",
        layout="wide",
    )
except Exception:
    pass

render_memory_badge()

render_header(
    title="EOD Cashbook Synchronization",
    subtitle="Sync daily Moniepoint EOD transactions into the master reconciliation CASHBOOK column",
    icon="📥",
)

col_intro, col_toggle = st.columns([3, 1])
with col_intro:
    st.markdown(
        """
        Upload your **Moniepoint EOD export** (daily or multi-day monthly workbook) and the **Target Reconciliation workbook**. 
        The engine filters transactions matching the target date, maps normalized POS rows, calculates difference formulas, 
        and inserts an **EOD Extract Audit** sheet with full metric reporting.
        """
    )
with col_toggle:
    multi_mode = st.toggle(
        "📑 Multi-Day Sync",
        value=False,
        help="Toggle ON to sync 2 or more EOD report dates across multiple workbook blocks in a single pass.",
    )

# -------------------------------------------------------------
# MODE 1: SINGLE-DAY SYNC
# -------------------------------------------------------------
if not multi_mode:
    with st.form("eod_sync_form"):
        col1, col2 = st.columns(2)

        with col1:
            st.subheader("1. Source & Target Workbooks")
            source_file = st.file_uploader(
                "Moniepoint EOD Source Workbook (.xlsx / .xlsm)",
                type=["xlsx", "xlsm"],
                help="Contains columns: Timestamp, Submission ID, Station, Report Date, Full POS ID, Amount.",
            )
            target_file = st.file_uploader(
                "Target Reconciliation Workbook (.xlsx / .xlsm)",
                type=["xlsx", "xlsm"],
                help="The master cashbook reconciliation workbook to be updated.",
            )

        with col2:
            st.subheader("2. Synchronization Parameters")
            target_date = st.date_input(
                "Target Report Date",
                value=date.today(),
                help="Select the exact report date to filter from the EOD source.",
            )
            source_sheet_override = st.text_input(
                "Source Sheet Name Override (Optional)",
                value="",
                placeholder="e.g. Daily_POS_2026_09_22 (auto-computed if blank)",
                help="Leave blank to use standard sheet naming format based on the selected date.",
            )
            block_number = st.number_input(
                "Target Report Block Number",
                min_value=1,
                value=1,
                help="1-based report block number in the target workbook if date matching has multiple matches.",
            )
            use_latest_duplicate = st.toggle(
                "🕒 Use Latest Submitted POS (by Timestamp)",
                value=True,
                help="When enabled (default), if duplicate POS submissions exist on the report date, the engine resolves duplicates by selecting the latest submission using its timestamp (IF POS DUPLICATE == TRUE -> LATEST SUBMITTED POS AMOUNT = TRUE AMOUNT). When disabled, duplicate amounts are summed together.",
            )
            remap_ags10 = st.toggle(
                "🔄 Map AGS 10 to SGR 10",
                value=True,
                help="When enabled (default), terminal AGS 10 (Igbesa AGS) in the Moniepoint export is automatically mapped to SGR 10 in the reconciliation workbook.",
            )

        submit_button = st.form_submit_button("🔄 Execute EOD Reconciliation Sync", type="primary", use_container_width=True)

    if submit_button:
        if not source_file:
            st.error("Please upload the Moniepoint EOD Source workbook.")
        elif not target_file:
            st.error("Please upload the Target Reconciliation workbook.")
        else:
            date_str = target_date.isoformat()
            sheet_override = source_sheet_override.strip() or None

            try:
                with st.spinner("Processing EOD transactions and updating reconciliation workbook..."):
                    output_path, stats = write_eod_to_workbook(
                        source_input=source_file,
                        target_workbook_input=target_file,
                        date_str=date_str,
                        source_sheet=sheet_override,
                        block_number=int(block_number),
                        use_latest_duplicate=use_latest_duplicate,
                        remap_ags10=remap_ags10,
                    )

                st.success(f"EOD sync completed successfully for date **{date_str}** (Source sheet: `{stats['sourceSheet']}`).")

                # Metrics
                if stats.get("entryModeEnabled"):
                    render_metric_cards([
                        ("Target DEFAULT", stats["defaultCount"], None),
                        ("Prior CURRENT Fill-ins", stats["currentFillinCount"], None),
                        ("Duplicates Resolved", stats["crossDayDuplicatesCount"], None),
                        ("Mapped into Workbook", stats["mappedRows"], None),
                        ("Unmatched Terminals", len(stats["unmatchedSourceTerminals"]), None),
                    ])

                    # Cross-Day Duplicates Breakdown
                    if stats.get("crossDayDuplicates"):
                        cross_count = len(stats["crossDayDuplicates"])
                        with st.expander(f"🔁 Cross-Day Duplicates ({cross_count} resolved — DEFAULT Kept)", expanded=True):
                            st.info(
                                f"Found **{cross_count}** POS terminal(s) submitted on both days (as CURRENT yesterday and as DEFAULT today). "
                                f"Per directive, today's **DEFAULT** amount was kept as the TRUE amount, and yesterday's CURRENT submission was superseded."
                            )
                            cross_rows = [
                                {
                                    "POS Terminal": d["pos"],
                                    "Selected TRUE Amount (DEFAULT)": f"₦{d['defaultAmount']:,.2f}",
                                    "Discarded Amount (Prior CURRENT)": f"₦{d['currentAmount']:,.2f}",
                                    "DEFAULT Submission ID": d.get("defaultSubmissionId", "-"),
                                    "Prior CURRENT Submission ID": d.get("currentSubmissionId", "-"),
                                    "Station": d.get("defaultStation", "-"),
                                }
                                for d in stats["crossDayDuplicates"]
                            ]
                            st.dataframe(cross_rows, use_container_width=True)

                    # Prior Day CURRENT Fill-ins Breakdown
                    if stats.get("fillinTerminals"):
                        fillin_count = len(stats["fillinTerminals"])
                        prev_sheet = stats.get("prevSourceSheet", "prior day sheet")
                        with st.expander(f"📥 Prior Day Fill-ins ({fillin_count} adopted from `{prev_sheet}`)", expanded=True):
                            st.info(
                                f"Found **{fillin_count}** POS terminal(s) that were **not submitted today as DEFAULT**, but were submitted yesterday as **CURRENT**. "
                                f"These records have been automatically adopted to ensure complete reconciliation coverage."
                            )
                            fillin_rows = [
                                {
                                    "POS Terminal": f["pos"],
                                    "Adopted Amount": f"₦{f['amount']:,.2f}",
                                    "Timestamp": f.get("timestamp", "-"),
                                    "Station": f.get("station", "-"),
                                    "Submission ID": f.get("submissionId", "-"),
                                }
                                for f in stats["fillinTerminals"]
                            ]
                            st.dataframe(fillin_rows, use_container_width=True)

                else:
                    dup_count = len(stats.get("duplicateTerminals", []))
                    dup_metric_title = "Duplicates Resolved (Latest)" if use_latest_duplicate else "Duplicates Summed"
                    render_metric_cards([
                        ("Source Rows", stats["sourceRows"], None),
                        ("Kept for Date", stats["keptRows"], None),
                        ("Mapped into Workbook", stats["mappedRows"], None),
                        (dup_metric_title, dup_count, None),
                        ("Unmatched Terminals", len(stats["unmatchedSourceTerminals"]), None),
                    ])

                    # Legacy Duplicate Breakdown Table
                    if stats.get("duplicateTerminals"):
                        dup_mode_label = "Latest Submission by Timestamp" if use_latest_duplicate else "Summed Together"
                        with st.expander(f"🔁 Duplicate POS Terminals ({dup_count} detected - {dup_mode_label})", expanded=True):
                            if use_latest_duplicate:
                                st.info(
                                    f"Found **{dup_count}** POS terminal(s) with multiple submissions for **{date_str}**. "
                                    f"Resolved by selecting the **latest submitted POS amount based on timestamp**."
                                )
                            else:
                                st.info(
                                    f"Found **{dup_count}** POS terminal(s) with multiple submissions for **{date_str}**. "
                                    f"Amounts were **summed together**."
                                )
                            dup_rows = [
                                {
                                    "POS Terminal": d["pos"],
                                    "Submission Count": d["count"],
                                    "Latest Timestamp": d.get("latestTimestamp", "-"),
                                    "Selected Cashbook Amount": f"₦{d['computedAmount']:,.2f}",
                                    "All Submissions": ", ".join(f"₦{a:,.2f}" for a in d["amounts"]),
                                    "Total If Summed": f"₦{d['totalSum']:,.2f}",
                                }
                                for d in stats["duplicateTerminals"]
                            ]
                            st.dataframe(dup_rows, use_container_width=True)

                # Download Action
                st.markdown("### 📥 Download Reconciled Workbook")
                render_download_button(
                    file_path=output_path,
                    label="📥 Download Updated Reconciliation Workbook (.xlsx)",
                    download_filename=f"{target_file.name.rsplit('.', 1)[0]}_eod_synced_{date_str.replace('-', '')}.xlsx",
                )

                # Unmatched Terminals Warning
                if stats["unmatchedSourceTerminals"]:
                    st.warning(f"Found {len(stats['unmatchedSourceTerminals'])} terminals in EOD source not present in target workbook:")
                    st.write(", ".join(stats["unmatchedSourceTerminals"]))

                st.info("ℹ️ A styled 'EOD Extract Audit' sheet with complete metric details has been appended to the downloaded workbook.")

            except Exception as exc:
                st.error(f"Sync Error: {exc}")

# -------------------------------------------------------------
# MODE 2: MULTI-DAY SYNC
# -------------------------------------------------------------
else:
    st.subheader("1. Upload Source & Target Workbooks")
    col_s, col_t = st.columns(2)

    with col_s:
        source_file = st.file_uploader(
            "Moniepoint EOD Source Workbook (.xlsx / .xlsm)",
            type=["xlsx", "xlsm"],
            key="multi_eod_src_uploader",
            help="Monthly or multi-sheet EOD workbook containing Daily_POS_YYYY_MM_DD tabs.",
        )

    with col_t:
        target_file = st.file_uploader(
            "Target Reconciliation Workbook (.xlsx / .xlsm)",
            type=["xlsx", "xlsm"],
            key="multi_eod_tgt_uploader",
            help="Master cashbook reconciliation workbook containing multiple daily report blocks.",
        )

    # Peek available report blocks from Target Workbook
    available_blocks: list[dict[str, Any]] = []
    if target_file:
        try:
            wb_peek = openpyxl.load_workbook(target_file, data_only=True)
            ws_peek = wb_peek.active
            available_blocks = find_report_blocks(ws_peek)
            wb_peek.close()
            target_file.seek(0)
        except Exception:
            available_blocks = []

    # Peek available daily sheets/dates from Source Workbook
    source_sheets: list[str] = []
    source_dates: list[date] = []
    if source_file:
        try:
            wb_src_peek = openpyxl.load_workbook(source_file, read_only=True, data_only=True)
            source_sheets = list(wb_src_peek.sheetnames)
            wb_src_peek.close()
            source_file.seek(0)
            for sname in source_sheets:
                m = re.match(r"^Daily_POS_(\d{4})_(\d{2})_(\d{2})$", sname)
                if m:
                    try:
                        source_dates.append(date(int(m.group(1)), int(m.group(2)), int(m.group(3))))
                    except ValueError:
                        pass
        except Exception:
            source_sheets = []

    if available_blocks or source_sheets:
        col_exp1, col_exp2 = st.columns(2)
        with col_exp1:
            if available_blocks:
                with st.expander(f"ℹ️ Detected {len(available_blocks)} Report Blocks in Target Workbook", expanded=False):
                    block_summary = [
                        {
                            "Block #": i + 1,
                            "Date in Row 1": b.get("date") or "(No Date)",
                            "Terminal Col": b["terminal_col"],
                            "Cashbook Col": b["cashbook_col"],
                            "Bank Statement Col": b["bank_col"],
                        }
                        for i, b in enumerate(available_blocks)
                    ]
                    st.dataframe(block_summary, use_container_width=True)
        with col_exp2:
            if source_sheets:
                with st.expander(f"ℹ️ Detected {len(source_sheets)} Sheets in EOD Source Workbook", expanded=False):
                    sheet_rows = [{"Sheet #": i + 1, "Sheet Name": s} for i, s in enumerate(source_sheets)]
                    st.dataframe(sheet_rows, use_container_width=True)

    st.subheader("2. Multi-Day Sync Plan")
    default_num_days = len(available_blocks) if len(available_blocks) >= 2 else 2
    max_num_days = max(len(available_blocks), 31)

    c_num, _ = st.columns([1, 2])
    with c_num:
        num_days = st.number_input(
            "Number of Reports / Days to Sync",
            min_value=1,
            max_value=max_num_days,
            value=default_num_days,
            key="multi_eod_num_days",
            help="Configure how many daily reports to sync into the target workbook simultaneously.",
        )

    st.caption("Configure the Target Report Date, Target Block #, and optional Source Sheet Override for each report:")

    plan_configs: list[dict[str, Any]] = []
    for idx in range(1, int(num_days) + 1):
        # Determine sensible default date for row idx
        default_date_val = date.today()
        if idx <= len(available_blocks):
            blk_date_str = available_blocks[idx - 1].get("date") or ""
            if blk_date_str:
                try:
                    default_date_val = datetime.fromisoformat(blk_date_str).date()
                except ValueError:
                    pass
            elif idx <= len(source_dates):
                default_date_val = source_dates[idx - 1]
        elif idx <= len(source_dates):
            default_date_val = source_dates[idx - 1]

        default_block_num = idx if idx <= max(1, len(available_blocks)) else 1

        c_idx, c_date, c_block, c_sheet = st.columns([0.5, 1.5, 1.2, 2.2])
        with c_idx:
            st.write(f"**#{idx}**")
        with c_date:
            item_date = st.date_input(
                f"Target Report Date (#{idx})",
                value=default_date_val,
                key=f"m_eod_date_{idx}",
            )
        with c_block:
            item_block = st.number_input(
                f"Target Block # (#{idx})",
                min_value=1,
                value=default_block_num,
                key=f"m_eod_block_{idx}",
                help="1-based report block number in the target workbook.",
            )
        with c_sheet:
            item_sheet = st.text_input(
                f"Source Sheet Override (#{idx})",
                value="",
                key=f"m_eod_sheet_{idx}",
                placeholder=f"Auto (Daily_POS_{item_date:%Y_%m_%d})",
            )

        plan_configs.append({
            "index": idx,
            "date_str": item_date.isoformat(),
            "block_number": int(item_block),
            "source_sheet": item_sheet.strip() or None,
        })

    st.subheader("3. Synchronization Settings")
    c_set1, c_set2 = st.columns(2)
    with c_set1:
        use_latest_duplicate = st.toggle(
            "🕒 Use Latest Submitted POS (by Timestamp)",
            value=True,
            key="multi_eod_latest_dup",
            help="When enabled (default), duplicate POS submissions are resolved by selecting the latest submission by timestamp (or today's DEFAULT over prior CURRENT).",
        )
    with c_set2:
        remap_ags10 = st.toggle(
            "🔄 Map AGS 10 to SGR 10",
            value=True,
            key="multi_eod_remap_ags10",
            help="When enabled (default), terminal AGS 10 (Igbesa AGS) is automatically mapped to SGR 10.",
        )

    submit_multi = st.button(
        "🔄 Execute Multi-Day EOD Reconciliation Sync",
        type="primary",
        use_container_width=True,
    )

    if submit_multi:
        if not source_file:
            st.error("Please upload the Moniepoint EOD Source workbook.")
        elif not target_file:
            st.error("Please upload the Target Reconciliation workbook.")
        else:
            try:
                with st.spinner(f"Syncing {len(plan_configs)} EOD reports into target workbook blocks..."):
                    output_path, stats = write_multiple_eod_to_workbook(
                        source_input=source_file,
                        target_workbook_input=target_file,
                        items=plan_configs,
                        use_latest_duplicate=use_latest_duplicate,
                        remap_ags10=remap_ags10,
                    )

                st.success(f"🎉 Successfully synced **{stats['totalDays']} reports** across target workbook blocks!")

                # Summary Metrics
                any_entry_mode = any(item.get("entryModeEnabled") for item in stats["items"])
                if any_entry_mode:
                    render_metric_cards([
                        ("Days Synced", stats["totalDays"], None),
                        ("Total Mapped POS", stats["totalMappedRows"], None),
                        ("Total DEFAULT", stats["totalDefaultCount"], None),
                        ("Total Prior Fill-ins", stats["totalCurrentFillinCount"], None),
                        ("Cross-Day Duplicates", stats["totalCrossDayDuplicatesCount"], None),
                    ])
                else:
                    render_metric_cards([
                        ("Days Synced", stats["totalDays"], None),
                        ("Total Source Rows", stats["totalSourceRows"], None),
                        ("Total Kept Rows", stats["totalKeptRows"], None),
                        ("Total Mapped POS", stats["totalMappedRows"], None),
                        ("Duplicates Resolved", stats["totalDuplicatesCount"], None),
                    ])

                # Multi-Day Breakdown Table
                st.markdown("### 📋 Multi-Day Execution Breakdown")
                breakdown_data = [
                    {
                        "Report #": item["index"],
                        "Target Date": item["date"],
                        "Block #": item["blockNumber"],
                        "Source Sheet": item["sourceSheet"],
                        "Prior Sheet": item.get("prevSourceSheet") or "-",
                        "Mapped into Workbook": item["mappedRows"],
                        "DEFAULT / Kept": item["defaultCount"] if item.get("entryModeEnabled") else item["keptRows"],
                        "Prior Fill-ins": item.get("currentFillinCount", 0),
                        "Duplicates Resolved": item["crossDayDuplicatesCount"] if item.get("entryModeEnabled") else len(item.get("duplicateTerminals", [])),
                        "Unmatched Source POS": len(item.get("unmatchedSourceTerminals", [])),
                    }
                    for item in stats["items"]
                ]
                st.dataframe(breakdown_data, use_container_width=True)

                # Download Action
                st.markdown("### 📥 Download Reconciled Workbook")
                date_tags = "_".join(i["date"].replace("-", "") for i in stats["items"][:3])
                if len(stats["items"]) > 3:
                    date_tags += f"_plus{len(stats['items']) - 3}"
                render_download_button(
                    file_path=output_path,
                    label="📥 Download Multi-Day Updated Reconciliation Workbook (.xlsx)",
                    download_filename=f"{target_file.name.rsplit('.', 1)[0]}_multi_eod_synced_{date_tags}.xlsx",
                )

                # Per-Day Detailed Audit Expanders
                st.markdown("### 🔍 Per-Day Audit & Duplicate Details")
                for item in stats["items"]:
                    d_str = item["date"]
                    b_num = item["blockNumber"]
                    s_sheet = item["sourceSheet"]
                    with st.expander(
                        f"📅 Report #{item['index']} — Date: {d_str} (Block #{b_num} | Sheet: `{s_sheet}`) — {item['mappedRows']} Mapped",
                        expanded=False,
                    ):
                        if item.get("entryModeEnabled"):
                            if item.get("crossDayDuplicates"):
                                st.markdown(f"**🔁 Cross-Day Duplicates ({len(item['crossDayDuplicates'])} resolved — DEFAULT Kept):**")
                                cross_rows = [
                                    {
                                        "POS Terminal": d["pos"],
                                        "Selected TRUE Amount (DEFAULT)": f"₦{d['defaultAmount']:,.2f}",
                                        "Discarded Amount (Prior CURRENT)": f"₦{d['currentAmount']:,.2f}",
                                        "DEFAULT Submission ID": d.get("defaultSubmissionId", "-"),
                                        "Prior CURRENT Submission ID": d.get("currentSubmissionId", "-"),
                                        "Station": d.get("defaultStation", "-"),
                                    }
                                    for d in item["crossDayDuplicates"]
                                ]
                                st.dataframe(cross_rows, use_container_width=True)

                            if item.get("fillinTerminals"):
                                st.markdown(f"**📥 Prior Day CURRENT Fill-ins ({len(item['fillinTerminals'])} adopted):**")
                                fillin_rows = [
                                    {
                                        "POS Terminal": f["pos"],
                                        "Adopted Amount": f"₦{f['amount']:,.2f}",
                                        "Timestamp": f.get("timestamp", "-"),
                                        "Station": f.get("station", "-"),
                                        "Submission ID": f.get("submissionId", "-"),
                                    }
                                    for f in item["fillinTerminals"]
                                ]
                                st.dataframe(fillin_rows, use_container_width=True)
                        else:
                            if item.get("duplicateTerminals"):
                                st.markdown(f"**🔁 Duplicate POS Terminals ({len(item['duplicateTerminals'])} detected):**")
                                dup_rows = [
                                    {
                                        "POS Terminal": d["pos"],
                                        "Submission Count": d["count"],
                                        "Latest Timestamp": d.get("latestTimestamp", "-"),
                                        "Selected Cashbook Amount": f"₦{d['computedAmount']:,.2f}",
                                        "All Submissions": ", ".join(f"₦{a:,.2f}" for a in d["amounts"]),
                                        "Total If Summed": f"₦{d['totalSum']:,.2f}",
                                    }
                                    for d in item["duplicateTerminals"]
                                ]
                                st.dataframe(dup_rows, use_container_width=True)

                        if item.get("unmatchedSourceTerminals"):
                            st.warning(
                                f"Unmatched terminals in `{s_sheet}` ({len(item['unmatchedSourceTerminals'])}): "
                                + ", ".join(item["unmatchedSourceTerminals"])
                            )
                        elif not item.get("crossDayDuplicates") and not item.get("fillinTerminals") and not item.get("duplicateTerminals"):
                            st.info("All terminals mapped cleanly with no duplicates or unmatched records.")

                st.info("ℹ️ A consolidated 'EOD Extract Audit' sheet with multi-day metrics has been appended to the downloaded workbook.")

            except Exception as exc:
                st.error(f"Multi-Day Sync Error: {exc}")
