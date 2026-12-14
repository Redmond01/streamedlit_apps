from __future__ import annotations

from datetime import datetime
from decimal import Decimal
from pathlib import Path
import tempfile
import zipfile

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill

from core.gear.config import ConfigError, GearConfig
from core.gear.engine import process_gear_batch
from core.gear.formulas import build_average_formula, extract_divisor, extract_formula_refs
from core.gear.utils import decimal_to_excel, normalize_tank_name, parse_number
from core.gear.xml_preserver import preserve_gear_extensions
from core.memory import cleanup_files


def test_gear_config():
    valid = GearConfig()
    valid.validate()

    invalid = GearConfig(sales_meter_row=130, sales_dipping_row=130)
    try:
        invalid.validate()
        assert False, "Should have raised ConfigError for duplicate rows"
    except ConfigError:
        pass


def test_formula_engine():
    prev_formula = "=(E134+E135)/2"
    refs = extract_formula_refs(prev_formula)
    assert refs == ["E134", "E135"]
    assert extract_divisor(prev_formula) == 2

    # Column 5 is E, today row 134
    avg_formula = build_average_formula(prev_formula, column_index=5, today_gear_percent_row=134, meter_sales=Decimal("500"))
    assert avg_formula == "=(E134+E135)/3"

    # With zero meter sales, divisor shouldn't increment
    avg_zero = build_average_formula(prev_formula, column_index=5, today_gear_percent_row=134, meter_sales=Decimal("0"))
    assert avg_zero == "=(E134+E135)/2"


def test_utils_parsing():
    assert normalize_tank_name("PMS 1") == "PMS1"
    assert normalize_tank_name("AGO 02") == "AGO2"
    assert normalize_tank_name("AG0 3") == "AGO3"
    assert normalize_tank_name("Random Text") is None

    assert parse_number(" 1,234.50 ") == Decimal("1234.50")
    assert parse_number("50%") == Decimal("50")
    assert parse_number(None) is None
    assert parse_number("N/A") is None

    assert decimal_to_excel(Decimal("100.00")) == 100
    assert decimal_to_excel(Decimal("100.50")) == 100.5


def test_process_gear_batch_integration(tmp_path_factory=None):
    # 1. Create a Master Gear workbook (v1 style explicit rows)
    master_wb = openpyxl.Workbook()
    ws = master_wb.active
    ws.title = "Sheet1"

    # Row 1: Station headers
    ws["B1"] = "STATION ALPHA"
    ws.merge_cells("B1:D1")
    ws["E1"] = "TOTAL"
    ws["F1"] = "TOTAL"

    # Row 2: Tank headers
    ws["B2"] = "PMS1"
    ws["C2"] = "PMS2"
    ws["D2"] = "AGO1"
    ws["E2"] = "PMS"
    ws["F2"] = "AGO"

    # Row 128: Previous averages
    ws["B128"] = "=(B120)/1"
    ws["C128"] = "=(C120)/1"
    ws["D128"] = "=(D120)/1"
    ws["E128"] = "=(E120)/1"
    ws["F128"] = "=(F120)/1"

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_master:
        master_wb.save(f_master.name)
        master_path = Path(f_master.name)
    master_wb.close()

    # 2. Create a Station Source workbook (Station Alpha.xlsx)
    src_wb = openpyxl.Workbook()
    sws = src_wb.active
    sws.title = "Record"

    sws["A2"] = "TANK"
    sws["B2"] = "SALES"
    sws["C2"] = "ACTUAL GEAR"
    sws["D2"] = "EXPCTD GEAR"

    sws["A3"] = "PMS 1"
    sws["B3"] = 1500
    sws["C3"] = 12
    sws["D3"] = 14

    sws["A4"] = "PMS 2"
    sws["B4"] = 2500
    sws["C4"] = 20
    sws["D4"] = 22

    sws["A5"] = "AGO 1"
    sws["B5"] = 800
    sws["C5"] = 8
    sws["D5"] = 9

    sws["F2"] = "TOTAL PMS"
    sws["G2"] = 4000
    sws["F3"] = "TOTAL AGO"
    sws["G3"] = 800

    with tempfile.NamedTemporaryFile(suffix=".xlsx", prefix="Station_Alpha_", delete=False) as f_src:
        src_wb.save(f_src.name)
        src_path = Path(f_src.name)
    src_wb.close()

    try:
        config = GearConfig(
            gear_sheet_name="Sheet1",
            header_row_for_tanks=2,
            sales_meter_row=130,
            sales_dipping_row=131,
            actual_gear_row=132,
            expected_gear_row=133,
            gear_percent_row=134,
            average_gear_row=135,
            previous_average_gear_row=128,
            protected_last_columns_count=0,
            source_sheet_index=-1,
        )

        result = process_gear_batch(
            master_gear_file=master_path,
            source_files=[src_path],
            config=config,
            dry_run=False,
        )

        assert result.processed_count == 1
        assert result.skipped_count == 0
        assert result.output_path is not None
        assert result.output_path.exists()

        out_wb = openpyxl.load_workbook(result.output_path)
        out_ws = out_wb["Sheet1"]

        assert out_ws.cell(131, 2).value == 1500
        assert out_ws.cell(132, 2).value == 12
        assert out_ws.cell(133, 2).value == 14
        assert out_ws.cell(135, 2).value == "=(B120+B134)/2"

        # Total PMS (col E = 5) uses 0.055 expected gear rate; Total AGO (col F = 6) uses 0.0775
        assert out_ws.cell(132, 5).value == "=E130-E131"
        assert out_ws.cell(133, 5).value == "=E130*0.055"
        assert out_ws.cell(133, 6).value == "=F130*0.0775"

        out_wb.close()
        cleanup_files(result.output_path)

    finally:
        cleanup_files(master_path, src_path)


def test_preserve_gear_extensions_integration():
    master_wb = openpyxl.Workbook()
    ws = master_wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Test"

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_orig:
        master_wb.save(f_orig.name)
        orig_path = Path(f_orig.name)
    master_wb.close()

    with zipfile.ZipFile(orig_path, "r") as z:
        files = {name: z.read(name) for name in z.namelist()}

    sheet_xml = files["xl/worksheets/sheet1.xml"].decode("utf-8")
    dummy_ext = (
        '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        '<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
        '<x14:cfRule type="cellIs" priority="1" operator="lessThan" id="{11111111-2222-3333-4444-555555555555}">'
        '<xm:f>1</xm:f><x14:dxf><font><b/><color indexed="2"/></font></x14:dxf></x14:cfRule>'
        '<xm:sqref>A134:IW134</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
    )
    sheet_xml = sheet_xml.replace("</worksheet>", dummy_ext + "</worksheet>")
    files["xl/worksheets/sheet1.xml"] = sheet_xml.encode("utf-8")

    with zipfile.ZipFile(orig_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)

    wb_out = openpyxl.load_workbook(orig_path)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_out:
        wb_out.save(f_out.name)
        out_path = Path(f_out.name)
    wb_out.close()

    try:
        with zipfile.ZipFile(out_path, "r") as z:
            assert "<extLst>" not in z.read("xl/worksheets/sheet1.xml").decode("utf-8")

        success = preserve_gear_extensions(
            source_master_path=orig_path,
            generated_output_path=out_path,
            gear_sheet_name="Sheet1",
            gear_percent_row=134,
            average_gear_row=135,
        )
        assert success is True

        with zipfile.ZipFile(out_path, "r") as z:
            restored_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
            assert "<extLst>" in restored_xml
            assert "x14:conditionalFormatting" in restored_xml
            assert "xmlns:x14=" in restored_xml

    finally:
        cleanup_files(orig_path, out_path)


def _build_v2_master_fixture(with_existing_days: bool = True) -> Path:
    """Builds a multi-region v2 Master Gear workbook matching the real template structure.

    Columns:
      A: Labels ('REGIONS', 'STATIONS', 'TANKS')
      B..C: AGEGE SGR (PMS 1, AGO 1)          [LAGOS]
      D..F: IBA 2 (D2 blank orphan PMS 1, E2:F2 merged 'IBA 2' with PMS 2, AGO 1) [LAGOS]
      G..H: LAGOS TOTAL (AGO, PMS)
      I:    Blank spacer
      J..K: SAGAM 3 SGR (PMS 1, AGO 1)        [OGUN]
      L..M: OGUN TOTAL (AGO, PMS)
      N:    Blank spacer
      O..P: OGBOMOSO 1 SGR (PMS 1, AGO 1)     [OYO]
      Q..R: OYO TOTAL (AGO, PMS)
      S:    Blank spacer
      T..U: OVERALL / TOTAL (AGO, PMS)
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    # Row 1: REGIONS
    ws["A1"] = "REGIONS"
    ws["B1"] = "LAGOS "
    ws.merge_cells("B1:H1")
    ws["J1"] = "OGUN"
    ws.merge_cells("J1:M1")
    ws["O1"] = "OYO "
    ws.merge_cells("O1:R1")
    ws["T1"] = "OVERALL"
    ws.merge_cells("T1:U1")

    # Row 2: STATIONS (note D2 intentionally left unmerged/blank before E2:F2 'IBA 2'!)
    ws["A2"] = "STATIONS"
    ws["B2"] = "AGEGE SGR"
    ws.merge_cells("B2:C2")
    ws["E2"] = "IBA 2"
    ws.merge_cells("E2:F2")
    ws["G2"] = "LAGOS TOTAL"
    ws.merge_cells("G2:H2")

    ws["J2"] = "SAGAM 3 SGR"
    ws.merge_cells("J2:K2")
    ws["L2"] = "OGUN TOTAL"
    ws.merge_cells("L2:M2")

    ws["O2"] = "OGBOMOSO 1 SGR"
    ws.merge_cells("O2:P2")
    ws["Q2"] = "OYO TOTAL"
    ws.merge_cells("Q2:R2")

    ws["T2"] = "TOTAL"
    ws.merge_cells("T2:U2")

    # Row 3: TANKS
    ws["A3"] = "TANKS"
    tank_map = {
        "B": "PMS 1",
        "C": "AGO 1",
        "D": "PMS 1",  # orphan leading tank of IBA 2
        "E": "PMS 2",
        "F": "AGO 1",
        "G": "AGO",
        "H": "PMS",
        "J": "PMS 1",
        "K": "AGO 1",
        "L": "AGO",
        "M": "PMS",
        "O": "PMS 1",
        "P": "AGO 1",
        "Q": "AGO",
        "R": "PMS",
        "T": "AGO",
        "U": "PMS",
    }
    for col_let, t_lbl in tank_map.items():
        ws[f"{col_let}3"] = t_lbl

    # Standard conditional formatting on Day 1
    green_fill = PatternFill(start_color="FF8ED973", end_color="FF8ED973", fill_type="solid")
    ws.conditional_formatting.add(
        "A9:U10",
        CellIsRule(operator="greaterThanOrEqual", formula=["90"], stopIfTrue=True, fill=green_fill),
    )

    if with_existing_days:
        # Day 1 (Dec 1) at Rows 5..10 (Row 4 is blank gap)
        # Day 2 (Dec 2) at Rows 12..17 (Row 11 is blank gap)
        for day_num, start_r in ((1, 5), (2, 12)):
            ws.cell(start_r, 1, "SALES (METER)")
            ws.cell(start_r + 1, 1, "SALES (DIPPING)")
            ws.cell(start_r + 2, 1, "ACTUAL GEAR")
            ws.cell(start_r + 3, 1, "EXPECTED GEAR")
            ws.cell(start_r + 4, 1, f"GEAR % (Dec {day_num})")
            ws.cell(start_r + 5, 1, "AVERAGE GEAR")

            for col_let in ("B", "C", "D", "E", "F", "J", "K", "O", "P"):
                ws[f"{col_let}{start_r}"] = 1000
                ws[f"{col_let}{start_r + 1}"] = 945
                ws[f"{col_let}{start_r + 2}"] = 55
                ws[f"{col_let}{start_r + 3}"] = 55
                ws[f"{col_let}{start_r + 4}"] = f"={col_let}{start_r + 2}/{col_let}{start_r + 3}*100"
                if day_num == 1:
                    ws[f"{col_let}{start_r + 5}"] = f"=({col_let}9)/1"
                else:
                    ws[f"{col_let}{start_r + 5}"] = f"=({col_let}9+{col_let}16)/2"

    tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", prefix="DECEMBER_2026_GEAR_", delete=False)
    tmp.close()
    wb.save(tmp.name)
    wb.close()
    return Path(tmp.name)


def _build_station_file(
    tmp_dir: Path,
    filename: str,
    sheet_date: datetime,
    tanks: list[tuple[str, float, float, float, float]],
) -> Path:
    """Creates a synthetic daily station workbook.

    `tanks`: list of (tank_label, meter_sales, dipping_sales, actual_gear, expected_gear).
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"DAY_{sheet_date.day}"
    ws["A1"] = sheet_date

    ws["A3"] = "TANK"
    ws["B3"] = "SALES"
    ws["C3"] = "ACTUAL GEAR"
    ws["D3"] = "EXPCTD GEAR"

    for idx, (t_lbl, m_val, dip_val, act_val, exp_val) in enumerate(tanks, start=4):
        ws.cell(idx, 1, t_lbl)
        ws.cell(idx, 2, dip_val)
        ws.cell(idx, 3, act_val)
        ws.cell(idx, 4, exp_val)

        # Meter total cells on right side (e.g. 'TOTAL PMS 1' -> value)
        ws.cell(idx, 6, f"TOTAL {t_lbl}")
        ws.cell(idx, 7, m_val)

    fpath = tmp_dir / filename
    wb.save(fpath)
    wb.close()
    return fpath


def test_v2_auto_detect_gap_row_orphan_tank_and_regional_totals():
    master_path = _build_v2_master_fixture(with_existing_days=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="gear_v2_test_"))
    created_files: list[Path] = [master_path]

    try:
        dt_dec3 = datetime(2026, 12, 3)
        # IBA 2 (has 3 tanks: PMS 1 at orphan col D, PMS 2 at col E, AGO 1 at col F with 0 sales)
        f_iba2 = _build_station_file(
            tmp_dir,
            "DECEMBER IBA 2_synced.xlsx",
            dt_dec3,
            [
                ("PMS 1", 2000, 1890, 110, 110),
                ("PMS 2", 3000, 2835, 165, 165),
                ("AGO 1", 0, 0, 0, 0),
            ],
        )
        # SAGAMU 3 -> alias match to 'SAGAM 3 SGR'
        f_sagam3 = _build_station_file(
            tmp_dir,
            "DECEMBER SAGAMU 3 sgr.xlsx",
            dt_dec3,
            [
                ("PMS 1", 1800, 1701, 99, 99),
                ("AGO 1", 1000, 922.5, 77.5, 77.5),
            ],
        )
        # OGBOMOSHO 1 -> alias match to 'OGBOMOSO 1 SGR'
        f_ogb1 = _build_station_file(
            tmp_dir,
            "DECEMBER OGBOMOSHO 1 sgr.xlsx",
            dt_dec3,
            [
                ("PMS 1", 2200, 2079, 121, 121),
                ("AGO 1", 500, 461.25, 38.75, 38.75),
            ],
        )
        # Unmatched alien file -> must be skipped, NEVER overwrite Station #1 (AGEGE SGR)!
        f_alien = _build_station_file(
            tmp_dir,
            "MYSTERY_DEPOT_99.xlsx",
            dt_dec3,
            [("PMS 1", 99999, 99999, 999, 999)],
        )
        created_files.extend([f_iba2, f_sagam3, f_ogb1, f_alien])

        # Default GearConfig() — zero manual row numbers, split_by_region=False (OFF by default)
        cfg = GearConfig()
        result = process_gear_batch(
            master_gear_file=master_path,
            source_files=[f_iba2, f_sagam3, f_ogb1, f_alien],
            config=cfg,
            dry_run=False,
        )

        assert result.processed_count == 3
        assert result.skipped_count == 1
        assert result.output_path is not None and result.output_path.exists()
        assert list(result.all_output_paths().keys()) == ["overall"]

        layout = result.resolved_layout
        assert layout is not None
        assert layout.template_version == "v2"
        assert layout.header_row_for_tanks == 3
        assert layout.is_in_place_update is False
        assert layout.previous_average_gear_row == 17
        # Last block ended at Row 17 -> Row 18 is blank gap -> New block at Rows 19..24!
        assert (layout.sales_meter_row, layout.average_gear_row) == (19, 24)
        assert layout.report_date_label == "Dec 3"

        out_wb = openpyxl.load_workbook(result.output_path)
        ws = out_wb["Sheet1"]

        # Verify Row 18 is strictly blank (1-row gap)
        for c in range(1, 22):
            assert ws.cell(18, c).value is None

        # Verify Column A labels on new block (Rows 19..24)
        assert ws["A19"].value == "SALES (METER)"
        assert ws["A20"].value == "SALES (DIPPING)"
        assert ws["A21"].value == "ACTUAL GEAR"
        assert ws["A22"].value == "EXPECTED GEAR"
        assert ws["A23"].value == "GEAR % (Dec 3)"
        assert ws["A24"].value == "AVERAGE GEAR"

        # Verify orphan column D ('PMS 1' of IBA 2) was rescued and written!
        assert ws["D19"].value == 2000
        assert ws["D20"].value == 1890
        assert ws["D23"].value == "=D21/D22*100"
        assert ws["D24"].value == "=(D9+D16+D23)/3"

        # Verify zero-sales tank F ('AGO 1' of IBA 2) avoids #DIV/0! and keeps divisor at /2
        assert ws["F19"].value == 0
        assert ws["F23"].value is None
        assert ws["F24"].value == "=(F9+F16+F23)/2"

        # Verify unuploaded station AGEGE SGR (Col B) was NOT overwritten by alien file
        # AND carried forward its month-to-date running AVERAGE GEAR formula cleanly!
        assert ws["B19"].value is None
        assert ws["B24"].value == "=(B9+B16+B23)/2"

        # Verify Regional Totals: LAGOS TOTAL (G=AGO, H=PMS), OGUN TOTAL (L=AGO, M=PMS), OYO TOTAL (Q=AGO, R=PMS)
        assert ws["G19"].value == "=C19+F19"
        assert ws["G22"].value == "=G19*0.0775"
        assert ws["H19"].value == "=B19+D19+E19"
        assert ws["H22"].value == "=H19*0.055"
        assert ws["H24"].value == "=(H9+H16+H23)/3"

        assert ws["L19"].value == "=K19"
        assert ws["M19"].value == "=J19"
        assert ws["Q19"].value == "=P19"
        assert ws["R19"].value == "=O19"

        # Verify OVERALL TOTAL (T=AGO, U=PMS) sums the 3 regional totals and tracks cumulative average
        assert ws["T19"].value == "=G19+L19+Q19"
        assert ws["T22"].value == "=T19*0.0775"
        assert ws["U19"].value == "=H19+M19+R19"
        assert ws["U22"].value == "=U19*0.055"
        assert ws["U24"].value == "=(U9+U16+U23)/3"

        # Verify standard conditional formatting now covers U23:U24 (OVERALL on new block)
        assert any("U23" in cf.sqref and "U24" in cf.sqref for cf in ws.conditional_formatting)

        out_wb.close()
        cleanup_files(result.output_path)
    finally:
        cleanup_files(*created_files)
        try:
            tmp_dir.rmdir()
        except Exception:
            pass


def test_v2_in_place_idempotent_same_date_update():
    master_path = _build_v2_master_fixture(with_existing_days=True)
    tmp_dir = Path(tempfile.mkdtemp(prefix="gear_v2_inplace_"))
    created_files: list[Path] = [master_path]

    try:
        # Re-upload Dec 2 (already exists at Rows 12..17!)
        f_sagam3 = _build_station_file(
            tmp_dir,
            "DECEMBER SAGAMU 3 sgr.xlsx",
            datetime(2026, 12, 2),
            [
                ("PMS 1", 4500, 4252.5, 247.5, 247.5),
                ("AGO 1", 1200, 1107, 93, 93),
            ],
        )
        created_files.append(f_sagam3)

        result = process_gear_batch(
            master_gear_file=master_path,
            source_files=[f_sagam3],
            config=GearConfig(),
            dry_run=False,
        )

        layout = result.resolved_layout
        assert layout is not None
        assert layout.is_in_place_update is True
        assert (layout.sales_meter_row, layout.average_gear_row) == (12, 17)
        assert layout.previous_average_gear_row == 10

        out_wb = openpyxl.load_workbook(result.output_path)
        ws = out_wb["Sheet1"]

        # Updated in-place on Row 12..17 without incrementing divisor beyond /2 or appending Row 19
        assert ws["J12"].value == 4500
        assert ws["J17"].value == "=(J9+J16)/2"
        assert ws.cell(19, 1).value is None

        out_wb.close()
        cleanup_files(result.output_path)
    finally:
        cleanup_files(*created_files)
        try:
            tmp_dir.rmdir()
        except Exception:
            pass


def test_v2_fresh_day1_template_and_4_regional_outputs_toggle():
    master_path = _build_v2_master_fixture(with_existing_days=False)
    tmp_dir = Path(tempfile.mkdtemp(prefix="gear_v2_split_"))
    created_files: list[Path] = [master_path]

    try:
        dt_dec1 = datetime(2026, 12, 1)
        f_agege = _build_station_file(
            tmp_dir,
            "AGEGE SGR.xlsx",
            dt_dec1,
            [("PMS 1", 3000, 2835, 165, 165), ("AGO 1", 1000, 922.5, 77.5, 77.5)],
        )
        f_sagam3 = _build_station_file(
            tmp_dir,
            "SAGAM 3 SGR.xlsx",
            dt_dec1,
            [("PMS 1", 2000, 1890, 110, 110), ("AGO 1", 800, 738, 62, 62)],
        )
        f_ogb1 = _build_station_file(
            tmp_dir,
            "OGBOMOSO 1 SGR.xlsx",
            dt_dec1,
            [("PMS 1", 1500, 1417.5, 82.5, 82.5), ("AGO 1", 600, 553.5, 46.5, 46.5)],
        )
        created_files.extend([f_agege, f_sagam3, f_ogb1])

        result = process_gear_batch(
            master_gear_file=master_path,
            source_files=[f_agege, f_sagam3, f_ogb1],
            config=GearConfig(split_by_region=True),
            dry_run=False,
        )

        layout = result.resolved_layout
        assert layout is not None
        # Fresh template: Row 3 is TANKS, Row 4 is blank gap, Rows 5..10 is Day 1 block!
        assert (layout.sales_meter_row, layout.average_gear_row) == (5, 10)
        assert layout.previous_average_gear_row is None

        paths = result.all_output_paths()
        assert set(paths.keys()) == {"lagos", "ogun", "oyo", "overall"}

        # Inspect Ogun regional workbook: SAGAM 3 SGR moved from cols J..K to cols B..C, OGUN TOTAL at D..E!
        ogun_wb = openpyxl.load_workbook(paths["ogun"])
        ogun_ws = ogun_wb["Sheet1"]
        assert ogun_ws["B1"].value == "OGUN"
        assert ogun_ws["B2"].value == "SAGAM 3 SGR"
        assert ogun_ws["D2"].value == "OGUN TOTAL"
        assert ogun_ws["B3"].value == "PMS 1"
        assert ogun_ws["C3"].value == "AGO 1"
        assert ogun_ws["D3"].value == "AGO"
        assert ogun_ws["E3"].value == "PMS"
        assert ogun_ws["B5"].value == 2000
        # Remapped tank formulas from J -> B!
        assert ogun_ws["B9"].value == "=B7/B8*100"
        assert ogun_ws["B10"].value == "=(B9)/1"
        # Regional total formulas on cols D (AGO) and E (PMS)
        assert ogun_ws["D5"].value == "=C5"
        assert ogun_ws["D8"].value == "=D5*0.0775"
        assert ogun_ws["E5"].value == "=B5"
        assert ogun_ws["E8"].value == "=E5*0.055"
        ogun_wb.close()

        cleanup_files(*paths.values())
    finally:
        cleanup_files(*created_files)
        try:
            tmp_dir.rmdir()
        except Exception:
            pass


def test_preserve_gear_extensions_dynamic_donor_row():
    master_wb = openpyxl.Workbook()
    ws = master_wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Test"

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_orig:
        master_wb.save(f_orig.name)
        orig_path = Path(f_orig.name)
    master_wb.close()

    with zipfile.ZipFile(orig_path, "r") as z:
        files = {name: z.read(name) for name in z.namelist()}

    sheet_xml = files["xl/worksheets/sheet1.xml"].decode("utf-8")
    dummy_ext = (
        '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        '<x14:conditionalFormattings>'
        '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
        '<x14:cfRule type="cellIs" priority="1" operator="lessThan" id="{11111111-2222-3333-4444-555555555555}">'
        '<xm:f>1</xm:f><x14:dxf><font><b/><color indexed="2"/></font></x14:dxf></x14:cfRule>'
        '<xm:sqref>A86:JU86</xm:sqref></x14:conditionalFormatting>'
        '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
        '<x14:cfRule type="cellIs" priority="2" operator="lessThan" id="{22222222-3333-4444-5555-666666666666}">'
        '<xm:f>1</xm:f><x14:dxf><font><b/><color indexed="2"/></font></x14:dxf></x14:cfRule>'
        '<xm:sqref>A87:JU87</xm:sqref></x14:conditionalFormatting>'
        '</x14:conditionalFormattings></ext></extLst>'
    )
    sheet_xml = sheet_xml.replace("</worksheet>", dummy_ext + "</worksheet>")
    files["xl/worksheets/sheet1.xml"] = sheet_xml.encode("utf-8")

    with zipfile.ZipFile(orig_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)

    wb_out = openpyxl.load_workbook(orig_path)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f_out:
        wb_out.save(f_out.name)
        out_path = Path(f_out.name)
    wb_out.close()

    try:
        ok = preserve_gear_extensions(
            source_master_path=orig_path,
            generated_output_path=out_path,
            gear_sheet_name="Sheet1",
            gear_percent_row=93,
            average_gear_row=94,
            donor_gear_percent_row=86,
            donor_average_gear_row=87,
            max_col_letter="JU",
        )
        assert ok is True
        with zipfile.ZipFile(out_path, "r") as z:
            restored_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
            assert "<xm:sqref>A93:JU93</xm:sqref>" in restored_xml
            assert "<xm:sqref>A94:JU94</xm:sqref>" in restored_xml
    finally:
        cleanup_files(orig_path, out_path)
