from __future__ import annotations

from datetime import date, datetime
import importlib
import inspect
import io
from pathlib import Path
import re
import zipfile
import streamlit as st

import core.sales.config as _sales_cfg_mod
import core.sales.extractors as _sales_ext_mod
import core.sales.matcher as _sales_mat_mod
import core.sales.regional_splitter as _sales_reg_mod
import core.sales.engine as _sales_eng_mod

if not hasattr(_sales_eng_mod.SalesBatchResult, "all_output_paths"):
    _sales_cfg_mod = importlib.reload(_sales_cfg_mod)
    _sales_ext_mod = importlib.reload(_sales_ext_mod)
    _sales_mat_mod = importlib.reload(_sales_mat_mod)
    _sales_reg_mod = importlib.reload(_sales_reg_mod)
    _sales_eng_mod = importlib.reload(_sales_eng_mod)

SalesConfig = _sales_cfg_mod.SalesConfig
process_sales_batch = _sales_eng_mod.process_sales_batch

from core.memory import cleanup_files, get_memory_usage_mb
from utils.audit_viewer import render_audit_table
from utils.ui_components import (
    render_header,
    render_memory_badge,
    render_metric_cards,
)

try:
    st.set_page_config(
        page_title="Daily Sales Aggregator | Station Sales Sync",
        page_icon="📊",
        layout="wide",
    )
except Exception:
    pass

render_memory_badge()

render_header(
    title="Daily Fuel Sales Aggregator",
    subtitle="Batch aggregation of PMS, AGO, LPG, and CNG sales into 4 segmented outputs: Ogun, Lagos, Oyo & Overall",
    icon="📊",
)

st.markdown(
    """
    Upload your master monthly **Sales Report workbook** (**v1** or **v2** layout is auto-detected automatically), 
    your daily **station workbooks** (`PMS / AGO / LPG`), and optionally your dedicated **CNG workbook(s)** (`CNG` only). 
    The engine generates **4 outputs in total**: segmented regional workbooks for **Ogun**, **Lagos**, and **Oyo**, plus the **Overall** master sales report.
    """
)


def _clean_master_base_name(raw_filename: str) -> str:
    stem = Path(raw_filename).stem
    # Strip trailing browser download counters like ' (1)', ' (14)'
    cleaned = re.sub(r"(\s*\(\d+\))+$", "", stem).strip()
    return cleaned or "SALES REPORT"


with st.form("daily_sales_aggregation_form"):
    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("1. Master Monthly Sales Workbook")
        master_file = st.file_uploader(
            "Upload the prepared destination Sales Report workbook (v1 or v2)",
            type=["xlsx", "xlsm"],
            accept_multiple_files=False,
            help="Supports both v1 (PMS, AGO, LPG flat layout) and v2 (Regional blocks + CNG sheet). Header rows and regional subtotals are auto-detected.",
        )

        st.markdown("**Worksheet Names in Master**")
        sc1, sc2, sc3, sc4 = st.columns(4)
        with sc1:
            pms_sheet_name = st.text_input("PMS Sheet", value="PMS")
        with sc2:
            ago_sheet_name = st.text_input("AGO Sheet", value="AGO")
        with sc3:
            lpg_sheet_name = st.text_input("LPG Sheet", value="LPG")
        with sc4:
            cng_sheet_name = st.text_input(
                "CNG Sheet (v2)",
                value="CNG",
                help="Optional in v1 workbooks; automatically populated when present in v2 workbooks.",
            )

        st.markdown("---")
        st.subheader("2. Dedicated CNG Workbook(s) (CNG Only)")
        cng_files = st.file_uploader(
            "Upload CNG station workbook(s) (Optional — populates ONLY the CNG sheet)",
            type=["xlsx", "xlsm"],
            accept_multiple_files=True,
            help="Upload dedicated CNG daily report workbook(s) such as 'SHAPADE CNG sgr.xlsx'. Evaluates 'CNG SCM' / 'CNG' sales exclusively into the CNG tab.",
        )

    with col2:
        st.subheader("3. Station Workbooks (PMS / AGO / LPG Batch)")
        source_files = st.file_uploader(
            "Upload daily station files (drag & drop 50–61+ files)",
            type=["xlsx", "xlsm"],
            accept_multiple_files=True,
            help="Upload station sales workbooks for PMS, AGO, and LPG. Files are streamed iteratively to conserve RAM.",
        )

        sync_mode_choice = st.radio(
            "📅 Sync Mode",
            options=[
                "All Available Days (Full Sync)",
                "Latest Day Only (Last Sheet)",
                "Specific Calendar Date",
            ],
            index=0,
            help="Applies to both Station Workbooks and CNG Workbook(s): sync all daily sheets, only the latest sheet, or a specific calendar date.",
        )

        target_date_val = None
        if sync_mode_choice == "Specific Calendar Date":
            target_date_val = st.date_input("Select Target Date to Extract", value=date.today())

        dry_run = st.checkbox(
            "Preview / Dry Run Only",
            value=False,
            help="Validates mappings, extracts values, and checks formula repairs without modifying or generating output workbooks.",
        )

    with st.expander("⚙️ Advanced Layout Detection, Formula Repair & Matching Settings", expanded=False):
        st.info(
            "By default, header rows (v1 Row 2/3 vs. v2 Row 3/4/2) are auto-detected via the 'DATE' anchor, "
            "and broken regional/total SUM formulas in v2 templates are auto-repaired."
        )
        tcol1, tcol2 = st.columns(2)
        with tcol1:
            auto_detect_layout = st.toggle(
                "🔍 Auto-Detect v1 / v2 Layout & Header Rows",
                value=True,
                help="Automatically detects station header rows ('DATE' in Column A) and protects regional '* TOTAL' columns.",
            )
        with tcol2:
            auto_repair_formulas = st.toggle(
                "🛠️ Auto-Repair Master Formulas (v2)",
                value=True,
                help="Automatically repairs shifted/missing regional subtotals, overall totals, and bottom SUM ranges on v2 workbooks.",
            )

        rcol1, rcol2, rcol3, rcol4, rcol5 = st.columns(5)
        with rcol1:
            pms_header_row = st.number_input("PMS Fallback Row", min_value=1, value=2)
        with rcol2:
            ago_header_row = st.number_input("AGO Fallback Row", min_value=1, value=2)
        with rcol3:
            lpg_header_row = st.number_input("LPG Fallback Row", min_value=1, value=3)
        with rcol4:
            cng_header_row = st.number_input("CNG Fallback Row", min_value=1, value=2)
        with rcol5:
            match_threshold = st.slider("Fuzzy Match Sensitivity", min_value=0.3, max_value=0.9, value=0.55, step=0.05)

    submit_button = st.form_submit_button("🚀 Run Daily Sales Aggregation Pipeline", type="primary", use_container_width=True)

if submit_button:
    if not master_file:
        st.error("Please upload the Master Sales Report Workbook before executing.")
    elif not source_files and not cng_files:
        st.error("Please upload at least one Station Workbook or CNG Workbook to process.")
    else:
        sync_mode_code = "all"
        if sync_mode_choice == "Latest Day Only (Last Sheet)":
            sync_mode_code = "latest"
        elif sync_mode_choice == "Specific Calendar Date":
            sync_mode_code = "specific_date"

        config = SalesConfig(
            pms_sheet_name=pms_sheet_name.strip(),
            ago_sheet_name=ago_sheet_name.strip(),
            lpg_sheet_name=lpg_sheet_name.strip(),
            cng_sheet_name=cng_sheet_name.strip() or "CNG",
            pms_header_row=int(pms_header_row),
            ago_header_row=int(ago_header_row),
            lpg_header_row=int(lpg_header_row),
            cng_header_row=int(cng_header_row),
            auto_detect_layout=bool(auto_detect_layout),
            auto_repair_formulas=bool(auto_repair_formulas),
            sync_mode=sync_mode_code,
            target_date=target_date_val if isinstance(target_date_val, date) else None,
            match_threshold=float(match_threshold),
        )

        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def on_progress(current: int, total: int, filename: str) -> None:
            pct = current / max(total, 1)
            progress_bar.progress(pct)
            status_text.markdown(f"**Processing:** `{filename}` ({current}/{total})")

        try:
            with st.spinner("Executing sales batch pipeline and splitting regional outputs..."):
                result = process_sales_batch(
                    master_sales_file=master_file,
                    source_files=source_files,
                    config=config,
                    dry_run=dry_run,
                    progress_callback=on_progress,
                    cng_files=cng_files,
                )

            progress_bar.progress(1.0)
            base_title = _clean_master_base_name(getattr(master_file, "name", "SALES REPORT.xlsx"))
            ts_tag = datetime.now().strftime("%Y%m%d_%H%M%S")

            # Load generated file bytes into session_state so clicking individual download buttons
            # does not clear the other 3 outputs on Streamlit rerun, and clean up temp disk files immediately.
            downloads_payload: dict[str, tuple[str, bytes]] = {}
            all_paths = result.all_output_paths()
            label_order = [
                ("ogun", "OGUN"),
                ("lagos", "LAGOS"),
                ("oyo", "OYO"),
                ("overall", "OVERALL"),
            ]
            if not dry_run and all_paths:
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for key, prefix in label_order:
                        fpath = all_paths.get(key)
                        if fpath and fpath.exists():
                            data_bytes = fpath.read_bytes()
                            dl_name = f"{prefix} - {base_title}.xlsx"
                            downloads_payload[key] = (dl_name, data_bytes)
                            zf.writestr(dl_name, data_bytes)
                zip_buf.seek(0)
                downloads_payload["zip"] = (f"SalesReports_4_Outputs_{ts_tag}.zip", zip_buf.getvalue())

            # Clean temporary disk files right away
            cleanup_files(*[p for p in all_paths.values() if p is not None])

            st.session_state["sales_agg_last_run"] = {
                "dry_run": dry_run,
                "total_uploaded": len(source_files or []) + len(cng_files or []),
                "processed_count": result.processed_count,
                "skipped_count": result.skipped_count,
                "total_records_written": result.total_records_written,
                "summary_metrics": result.summary_metrics,
                "logs": result.logs,
                "downloads": downloads_payload,
            }

        except Exception as exc:
            st.error(f"Execution Error: {exc}")

# Render persisted results so user can click all 4 individual downloads seamlessly
if "sales_agg_last_run" in st.session_state:
    run_state = st.session_state["sales_agg_last_run"]
    metrics = run_state["summary_metrics"]
    is_dry = run_state["dry_run"]
    tpl_ver = metrics.get("template_version", "v1").upper()
    repaired_cnt = metrics.get("repaired_formulas_count", 0)
    repair_note = f" Auto-repaired **{repaired_cnt}** regional/summary formulas." if repaired_cnt > 0 else ""

    st.success(
        f"Processing complete (**{tpl_ver}** template detected): "
        f"{run_state['processed_count']} workbook(s) processed successfully "
        f"({run_state['total_records_written']} cell records {'projected' if is_dry else 'written'}).{repair_note}"
    )

    pms_tot = metrics.get("total_pms_litres", 0.0)
    ago_tot = metrics.get("total_ago_litres", 0.0)
    lpg_tot = metrics.get("total_lpg_kg", 0.0)
    cng_tot = metrics.get("total_cng_scm", 0.0)

    metric_items = [
        ("Detected Layout", tpl_ver, None),
        ("Workbooks Processed", f"{run_state['processed_count']} / {run_state['total_uploaded']}", None),
        ("Skipped / Errors", run_state["skipped_count"], None),
        ("Records Written", run_state["total_records_written"], None),
        ("Total PMS", f"{pms_tot:,.2f} L", None),
        ("Total AGO", f"{ago_tot:,.2f} L", None),
        ("Total LPG", f"{lpg_tot:,.2f} KG", None),
    ]
    if tpl_ver == "V2" or cng_tot > 0:
        metric_items.append(("Total CNG", f"{cng_tot:,.2f} SCM", None))
    if tpl_ver == "V2":
        metric_items.append(("Formulas Repaired", repaired_cnt, None))
    metric_items.append(("Current RAM", f"{get_memory_usage_mb():.1f} MB", None))

    render_metric_cards(metric_items)

    downloads = run_state.get("downloads", {})
    if not is_dry and downloads:
        st.markdown("### 📥 Download Sales Reports (4 Outputs: Ogun, Lagos, Oyo & Overall)")
        st.caption("Download each regional report individually below, or grab all 4 reports in a single ZIP archive:")

        # 4 Individual Output Buttons: [Ogun, Lagos, Oyo, Overall]
        dcol1, dcol2, dcol3, dcol4 = st.columns(4)
        button_specs = [
            (dcol1, "ogun", "📥 Ogun Sales Report (.xlsx)", "dl_sales_ogun"),
            (dcol2, "lagos", "📥 Lagos Sales Report (.xlsx)", "dl_sales_lagos"),
            (dcol3, "oyo", "📥 Oyo Sales Report (.xlsx)", "dl_sales_oyo"),
            (dcol4, "overall", "📥 Overall Sales Report (.xlsx)", "dl_sales_overall"),
        ]
        for col_ui, key, btn_label, widget_key in button_specs:
            with col_ui:
                if key in downloads:
                    fname, fbytes = downloads[key]
                    st.download_button(
                        label=btn_label,
                        data=fbytes,
                        file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=widget_key,
                        type="primary" if key == "overall" else "secondary",
                        use_container_width=True,
                    )

        # Regional Sheet Breakdown Preview
        reg_counts = metrics.get("regional_station_counts", {})
        if reg_counts:
            summary_rows = []
            for rkey, rlabel in (("ogun", "Ogun Region"), ("lagos", "Lagos Region"), ("oyo", "Oyo & Environs Region")):
                scounts = reg_counts.get(rkey, {})
                if scounts:
                    summary_rows.append({
                        "Output Workbook": downloads.get(rkey, (rlabel, b""))[0],
                        "Region": rlabel,
                        "Worksheets Included": ", ".join(scounts.keys()),
                        "AGO Stations": scounts.get("AGO", 0),
                        "PMS Stations": scounts.get("PMS", 0),
                        "LPG Stations": scounts.get("LPG", 0),
                        "CNG Stations": scounts.get("CNG", 0),
                    })
            if summary_rows:
                with st.expander("🗺️ Regional Output Structure Summary (Ogun, Lagos, Oyo)", expanded=False):
                    st.dataframe(summary_rows, use_container_width=True)

        # 1-Click All-4 ZIP Bundle Download
        if "zip" in downloads:
            zname, zbytes = downloads["zip"]
            st.download_button(
                label="📦 Download All 4 Sales Reports — Ogun, Lagos, Oyo & Overall (.zip)",
                data=zbytes,
                file_name=zname,
                mime="application/zip",
                key="dl_sales_all_4_zip",
                type="primary",
                use_container_width=True,
            )
    elif is_dry:
        st.info("Dry-run preview completed. Review extracted values and target cell coordinates below.")

    render_audit_table(run_state["logs"], title="Station & CNG Sales Extraction & Mapping Log")
