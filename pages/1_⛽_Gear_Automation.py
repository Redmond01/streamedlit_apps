from __future__ import annotations

from datetime import datetime
import importlib
import io
from pathlib import Path
import re
import zipfile
import streamlit as st

import inspect
import core.sales.extractors as _sales_ext_mod
if not hasattr(_sales_ext_mod, "_eval_cell_float") or not hasattr(_sales_ext_mod, "MONTH_NAME_TO_INT"):
    _sales_ext_mod = importlib.reload(_sales_ext_mod)

import core.gear.utils as _gear_utl_mod
import core.gear.config as _gear_cfg_mod
if not hasattr(_gear_cfg_mod.GearConfig, "has_explicit_target_rows"):
    _gear_utl_mod = importlib.reload(_gear_utl_mod)
    _gear_cfg_mod = importlib.reload(_gear_cfg_mod)

import core.gear.matcher as _gear_mat_mod
if not hasattr(_gear_mat_mod, "get_merged_or_cell_value"):
    _gear_mat_mod = importlib.reload(_gear_mat_mod)

import core.gear.extractors as _gear_ext_mod
if not hasattr(_gear_ext_mod, "extract_station_sheet_date"):
    _gear_ext_mod = importlib.reload(_gear_ext_mod)

import core.gear.layout as _gear_lay_mod
if not hasattr(_gear_lay_mod, "resolve_gear_layout"):
    _gear_lay_mod = importlib.reload(_gear_lay_mod)

import core.gear.formulas as _gear_frm_mod
if not hasattr(_gear_frm_mod, "discover_total_column_specs"):
    _gear_frm_mod = importlib.reload(_gear_frm_mod)

import core.gear.xml_preserver as _gear_xml_mod
if "donor_gear_percent_row" not in inspect.signature(_gear_xml_mod.preserve_gear_extensions).parameters:
    _gear_xml_mod = importlib.reload(_gear_xml_mod)

import core.gear.regional_splitter as _gear_reg_mod
if not hasattr(_gear_reg_mod, "generate_regional_gear_workbooks"):
    _gear_reg_mod = importlib.reload(_gear_reg_mod)

import core.gear.engine as _gear_eng_mod
if not hasattr(_gear_eng_mod.GearBatchResult, "all_output_paths"):
    _gear_eng_mod = importlib.reload(_gear_eng_mod)

GearConfig = _gear_cfg_mod.GearConfig
process_gear_batch = _gear_eng_mod.process_gear_batch

from core.memory import cleanup_files, get_memory_usage_mb
from utils.audit_viewer import render_audit_table
from utils.ui_components import (
    render_header,
    render_memory_badge,
    render_metric_cards,
)

try:
    st.set_page_config(
        page_title="Gear Automation | Station Fuel Aggregator",
        page_icon="⛽",
        layout="wide",
    )
except Exception:
    pass

render_memory_badge()

render_header(
    title="Station Fuel Gear Automation (v2)",
    subtitle="Smart auto-detection of last daily report block, gap row placement, running averages, and regional totals",
    icon="⛽",
)

st.markdown(
    """
    Upload your master prepared **Gear workbook** (**v1** or **v2** regional template is auto-detected) along with all daily **station workbooks**.  
    The v2 engine automatically locates the last daily report block, leaves the required **1-row blank gap** (or updates in-place if that date already exists), labels the new date block, and computes all station, regional, and overall Gear formulas.
    """
)


def _clean_master_base_name(raw_filename: str) -> str:
    stem = Path(raw_filename).stem
    cleaned = re.sub(r"(\s*\(\d+\))+$", "", stem).strip()
    return cleaned or "Gear_Report"


with st.form("gear_automation_form"):
    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader("1. Master Gear Workbook")
        master_file = st.file_uploader(
            "Upload the prepared destination Gear workbook (v1 or v2)",
            type=["xlsx", "xlsm"],
            accept_multiple_files=False,
            help="Header rows, last populated daily report block, gap row, and regional/overall total columns are detected automatically.",
        )
        gear_sheet_name = st.text_input(
            "Gear Sheet Name",
            value="Sheet1",
            help="Target worksheet in the master Gear workbook (auto-discovers the active Gear sheet if left as 'Sheet1').",
        )

    with col2:
        st.subheader("2. Station Workbooks (Batch)")
        source_files = st.file_uploader(
            "Upload daily station files (drag & drop 50–61+ files)",
            type=["xlsx", "xlsm"],
            accept_multiple_files=True,
            help="Reads the latest visible daily sheet from each station workbook iteratively to keep RAM usage flat.",
        )
        split_by_region = st.toggle(
            "🗺️ Output 4 Separate Regional Reports (Lagos, Ogun, Oyo & Overall)",
            value=False,
            help="OFF by default (outputs 1 updated Master Gear workbook). Turn ON to generate 4 separate workbooks: Lagos, Ogun, Oyo, and Overall (+ 1-click ZIP bundle).",
        )
        dry_run = st.checkbox(
            "Preview / Dry Run Only",
            value=False,
            help="Validates auto-detected target rows, date labels, and station mappings without modifying or generating workbooks.",
        )

    submit_button = st.form_submit_button(
        "🚀 Run Gear Aggregation Pipeline",
        type="primary",
        use_container_width=True,
    )

if submit_button:
    if not master_file:
        st.error("Please upload the Master Gear Workbook before executing.")
    elif not source_files:
        st.error("Please upload at least one Station Workbook to process.")
    else:
        config = GearConfig(
            gear_sheet_name=gear_sheet_name.strip() or "Sheet1",
            split_by_region=bool(split_by_region),
        )

        progress_bar = st.progress(0.0)
        status_text = st.empty()

        def on_progress(current: int, total: int, filename: str) -> None:
            pct = current / max(total, 1)
            progress_bar.progress(pct)
            status_text.markdown(f"**Processing:** `{filename}` ({current}/{total})")

        try:
            spinner_msg = (
                "Executing Gear v2 batch pipeline and splitting 4 regional reports..."
                if split_by_region and not dry_run
                else "Executing Gear v2 batch pipeline..."
            )
            with st.spinner(spinner_msg):
                result = process_gear_batch(
                    master_gear_file=master_file,
                    source_files=source_files,
                    config=config,
                    dry_run=dry_run,
                    progress_callback=on_progress,
                )

            progress_bar.progress(1.0)
            status_text.empty()

            base_title = _clean_master_base_name(getattr(master_file, "name", "Gear_Report.xlsx"))
            ts_tag = datetime.now().strftime("%Y%m%d_%H%M%S")
            layout = result.resolved_layout
            date_tag = (
                layout.report_date_label.replace(" ", "_")
                if layout and layout.report_date_label
                else ts_tag
            )

            downloads_payload: dict[str, tuple[str, bytes]] = {}
            all_paths = result.all_output_paths()

            if not dry_run and all_paths:
                if split_by_region:
                    label_order = [
                        ("lagos", "LAGOS"),
                        ("ogun", "OGUN"),
                        ("oyo", "OYO"),
                        ("overall", "OVERALL"),
                    ]
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for key, prefix in label_order:
                            fpath = all_paths.get(key)
                            if fpath and fpath.exists():
                                data_bytes = fpath.read_bytes()
                                dl_name = f"{prefix} - {base_title}_{date_tag}.xlsx"
                                downloads_payload[key] = (dl_name, data_bytes)
                                zf.writestr(dl_name, data_bytes)
                    zip_buf.seek(0)
                    downloads_payload["zip"] = (
                        f"GearReports_4_Outputs_{date_tag}_{ts_tag}.zip",
                        zip_buf.getvalue(),
                    )
                else:
                    overall_path = all_paths.get("overall")
                    if overall_path and overall_path.exists():
                        dl_name = f"{base_title}_{date_tag}.xlsx"
                        downloads_payload["overall"] = (dl_name, overall_path.read_bytes())

            # Clean temporary disk files right away
            cleanup_files(*[p for p in all_paths.values() if p is not None])

            layout_summary: dict[str, str] = {}
            if layout is not None:
                if layout.is_in_place_update:
                    placement = "In-Place Update"
                elif layout.previous_average_gear_row is None:
                    placement = f"Day 1 Block (+{layout.gap_rows} Gap)"
                else:
                    placement = f"New Block (+{layout.gap_rows} Gap Row)"
                layout_summary = {
                    "template_version": layout.template_version.upper(),
                    "sheet_name": layout.sheet_name,
                    "report_date_label": layout.report_date_label or "Auto",
                    "target_rows": f"Rows {layout.sales_meter_row}–{layout.average_gear_row}",
                    "placement": placement,
                    "prev_avg_row": (
                        f"Row {layout.previous_average_gear_row}"
                        if layout.previous_average_gear_row
                        else "None (First Day)"
                    ),
                }

            st.session_state["gear_auto_last_run"] = {
                "dry_run": dry_run,
                "split_by_region": bool(split_by_region),
                "total_uploaded": len(source_files),
                "processed_count": result.processed_count,
                "skipped_count": result.skipped_count,
                "layout_summary": layout_summary,
                "logs": result.logs,
                "downloads": downloads_payload,
            }

        except Exception as exc:
            st.error(f"Execution Error: {exc}")

if "gear_auto_last_run" in st.session_state:
    run_state = st.session_state["gear_auto_last_run"]
    is_dry = run_state["dry_run"]
    is_split = run_state.get("split_by_region", False)
    lsum = run_state.get("layout_summary", {})
    tpl_ver = lsum.get("template_version", "V2")
    date_lbl = lsum.get("report_date_label", "Auto")
    rows_lbl = lsum.get("target_rows", "-")
    placement_lbl = lsum.get("placement", "-")

    st.success(
        f"Processing complete (**{tpl_ver}** template detected — **{date_lbl}** at **{rows_lbl}**, {placement_lbl}): "
        f"{run_state['processed_count']} workbook(s) {'previewed' if is_dry else 'processed'} successfully."
    )

    render_metric_cards([
        ("Detected Layout", tpl_ver, None),
        ("Report Date", date_lbl, None),
        ("Target Block", rows_lbl, None),
        ("Block Mode", placement_lbl, None),
        ("Workbooks Processed", f"{run_state['processed_count']} / {run_state['total_uploaded']}", None),
        ("Skipped / Errors", run_state["skipped_count"], None),
        ("Current RAM", f"{get_memory_usage_mb():.1f} MB", None),
    ])

    downloads = run_state.get("downloads", {})
    if not is_dry and downloads:
        if is_split:
            st.markdown("### 📥 Download Gear Reports (4 Outputs: Lagos, Ogun, Oyo & Overall)")
            st.caption("Download each regional Gear report individually below, or grab all 4 reports in a single ZIP archive:")

            dcol1, dcol2, dcol3, dcol4 = st.columns(4)
            button_specs = [
                (dcol1, "lagos", "📥 Lagos Gear Report (.xlsx)", "dl_gear_lagos"),
                (dcol2, "ogun", "📥 Ogun Gear Report (.xlsx)", "dl_gear_ogun"),
                (dcol3, "oyo", "📥 Oyo Gear Report (.xlsx)", "dl_gear_oyo"),
                (dcol4, "overall", "📥 Overall Gear Report (.xlsx)", "dl_gear_overall"),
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

            if "zip" in downloads:
                zname, zbytes = downloads["zip"]
                st.download_button(
                    label="📦 Download All 4 Gear Reports — Lagos, Ogun, Oyo & Overall (.zip)",
                    data=zbytes,
                    file_name=zname,
                    mime="application/zip",
                    key="dl_gear_all_4_zip",
                    type="primary",
                    use_container_width=True,
                )
        elif "overall" in downloads:
            st.markdown("### 📥 Download Processed Workbook")
            fname, fbytes = downloads["overall"]
            st.download_button(
                label="📥 Download Updated Gear Master Workbook (.xlsx)",
                data=fbytes,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_gear_master_single",
                type="primary",
                use_container_width=True,
            )
    elif is_dry:
        st.info("Dry-run preview completed. Review auto-detected rows and station mappings in the table below.")

    render_audit_table(run_state["logs"], title="Station Mapping & Extraction Log")
