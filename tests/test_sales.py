from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
import unittest
import openpyxl

from core.sales.config import ConfigError, SalesConfig
from core.sales.engine import process_sales_batch
from core.sales.extractors import (
    extract_date_from_sheet,
    extract_sales_from_sheet,
    extract_station_sales_records,
)
from core.sales.matcher import (
    build_date_row_map,
    build_station_column_map,
    match_station_column,
)


class TestSalesConfig(unittest.TestCase):
    def test_default_config_valid(self):
        cfg = SalesConfig()
        cfg.validate()
        self.assertEqual(cfg.pms_sheet_name, "PMS")
        self.assertEqual(cfg.ago_sheet_name, "AGO")
        self.assertEqual(cfg.lpg_sheet_name, "LPG")
        self.assertEqual(cfg.sync_mode, "all")

    def test_invalid_header_row(self):
        cfg = SalesConfig(pms_header_row=0)
        with self.assertRaises(ConfigError):
            cfg.validate()

    def test_invalid_sync_mode(self):
        cfg = SalesConfig(sync_mode="invalid_mode")
        with self.assertRaises(ConfigError):
            cfg.validate()

    def test_specific_date_requires_target_date(self):
        cfg = SalesConfig(sync_mode="specific_date", target_date=None)
        with self.assertRaises(ConfigError):
            cfg.validate()

        cfg_ok = SalesConfig(sync_mode="specific_date", target_date=date(2026, 9, 1))
        cfg_ok.validate()


class TestSalesExtractors(unittest.TestCase):
    def test_extract_date_and_sales_synthetic(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Day1"

        # Date in row 1
        ws["B1"] = datetime(2026, 9, 15, 0, 0)

        # Sales summary table
        ws["U3"] = "SALES"
        ws["U4"] = "PMS"
        ws["V4"] = 12500.50
        ws["U5"] = "AGO"
        ws["V5"] = 8300.25
        ws["U6"] = "LPG"
        ws["V6"] = 450.00

        d = extract_date_from_sheet(ws)
        self.assertEqual(d, date(2026, 9, 15))

        sales = extract_sales_from_sheet(ws)
        self.assertEqual(sales.get("PMS"), Decimal("12500.50"))
        self.assertEqual(sales.get("AGO"), Decimal("8300.25"))
        self.assertEqual(sales.get("LPG"), Decimal("450.00"))


class TestSalesMatcher(unittest.TestCase):
    def test_station_matching(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A2"] = "DATE"
        ws["B2"] = "AGBARA 1"
        ws["C2"] = "SAGAM 3"
        ws["D2"] = "SAGAM 4"
        ws["E2"] = "SAAPADE"
        ws["F2"] = "TOTAL"

        col_map = build_station_column_map(ws, header_row=2)
        self.assertEqual(len(col_map), 4)
        self.assertNotIn(1, col_map)
        self.assertNotIn(6, col_map)

        # Match Sagam 3
        col, name, score = match_station_column("SEPTEMBER Sagam 3 sgr.xlsx", col_map)
        self.assertEqual(col, 3)
        self.assertEqual(name, "SAGAM 3")
        self.assertGreaterEqual(score, 1.0)

        # Match Sagam 4
        col, name, score = match_station_column("SEPTEMBER Sagam 4 sgr.xlsx", col_map)
        self.assertEqual(col, 4)
        self.assertEqual(name, "SAGAM 4")

        # Match Saapade daily
        col, name, score = match_station_column("Saapade daily sales.xlsx", col_map)
        self.assertEqual(col, 5)
        self.assertEqual(name, "SAAPADE")

        # Match October Shapade to Saapade header
        col, name, score = match_station_column("OCTOBER Shapade sgr.xlsx", col_map)
        self.assertEqual(col, 5)
        self.assertEqual(name, "SAAPADE")
        self.assertGreaterEqual(score, 1.0)

    def test_inverted_date_resolution(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Day1"
        # 01/10/2026 entered in mm-dd-yy format parsed by Excel as Jan 10 (2026-01-10)
        ws["A1"] = datetime(2026, 1, 10, 0, 0)

        # Extracted with October filename
        d = extract_date_from_sheet(ws, filename="OCTOBER Ogere 1 sgr.xlsx")
        self.assertEqual(d, date(2026, 10, 1))

        # Extracted with target_date
        d2 = extract_date_from_sheet(ws, target_date=date(2026, 10, 1))
        self.assertEqual(d2, date(2026, 10, 1))

        # Extracted with expected_month
        d3 = extract_date_from_sheet(ws, expected_month=10)
        self.assertEqual(d3, date(2026, 10, 1))

    def test_date_row_mapping(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "DATE"
        ws["A2"] = datetime(2026, 9, 1, 0, 0)
        ws["A3"] = datetime(2026, 9, 2, 0, 0)
        ws["A4"] = "2026-09-03"

        date_map = build_date_row_map(ws)
        self.assertEqual(date_map.get(date(2026, 9, 1)), 2)
        self.assertEqual(date_map.get(date(2026, 9, 2)), 3)
        self.assertEqual(date_map.get(date(2026, 9, 3)), 4)


class TestSalesIntegration(unittest.TestCase):
    def test_integration_sample_workbooks(self):
        master_file = Path("scratch/SEPTEMBER SALES REPORT 2026.xlsx")
        s3_file = Path("scratch/SEPTEMBER Sagam 3 sgr.xlsx")
        s4_file = Path("scratch/SEPTEMBER Sagam 4 sgr.xlsx")

        if not (master_file.exists() and s3_file.exists() and s4_file.exists()):
            self.skipTest("Sample scratch workbooks not present.")

        cfg = SalesConfig(sync_mode="all")
        result = process_sales_batch(
            master_sales_file=master_file,
            source_files=[s3_file, s4_file],
            config=cfg,
            dry_run=False,
        )

        self.assertEqual(result.processed_count, 2)
        self.assertEqual(result.skipped_count, 0)
        self.assertEqual(result.total_records_written, 92)
        self.assertIsNotNone(result.output_path)
        self.assertTrue(result.output_path.exists())

        # Verify output formulas & values
        out_wb = openpyxl.load_workbook(result.output_path, data_only=False)
        pms_ws = out_wb["PMS"]
        ago_ws = out_wb["AGO"]

        # Sagam 3 (col 57) Day 1 (row 3)
        self.assertAlmostEqual(float(pms_ws.cell(3, 57).value), 12626.72, places=2)
        self.assertAlmostEqual(float(ago_ws.cell(3, 57).value), 13586.58, places=2)

        # Sagam 4 (col 58) Day 1 (row 3)
        self.assertAlmostEqual(float(pms_ws.cell(3, 58).value), 5993.29, places=2)
        self.assertAlmostEqual(float(ago_ws.cell(3, 58).value), 987.01, places=2)

        # Check Total Column formula
        self.assertEqual(pms_ws.cell(3, 62).value, "=SUM(B3:BI3)")
        self.assertEqual(ago_ws.cell(3, 62).value, "=SUM(B3:BI3)")

        # Check Total Row formula
        self.assertEqual(pms_ws.cell(34, 57).value, "=SUM(BE3:BE33)")
        self.assertEqual(pms_ws.cell(34, 62).value, "=SUM(BJ3:BJ33)")

        out_wb.close()
        for p in result.all_output_paths().values():
            if p.exists():
                p.unlink()

    def test_v2_autodetect_cng_and_formula_autorepair_synthetic(self):
        import tempfile
        from core.sales.matcher import detect_header_row, detect_template_version

        # 1. Build a synthetic v2 master workbook with intentional formula defects matching the real v2 template
        m_wb = openpyxl.Workbook()

        # --- AGO Sheet (Header on Row 3, Data Rows 4..6, TOTAL Row 7) ---
        ago_ws = m_wb.active
        ago_ws.title = "AGO"
        ago_ws["B2"] = "LAGOS REGION"
        ago_ws["E2"] = "OGUN REGION"
        ago_ws["I2"] = "OYO & ENVIRONS REGION"
        ago_ws["L2"] = "OVERALL"

        ago_headers = {
            1: "DATE",
            2: "IPAJA",           # B
            3: "LAGOS TOTAL",     # C
            # 4 (D) is blank spacer
            5: "AGBARA 2",        # E
            6: "SAAPADE",         # F
            7: "OGUN TOTAL",      # G
            # 8 (H) is blank spacer
            9: "CARGO 1",         # I
            10: "TOLLGATE",       # J
            11: "OYO TOTAL",      # K
            12: "TOTAL",          # L
        }
        for col_idx, text in ago_headers.items():
            ago_ws.cell(3, col_idx, text)

        for offset, day_num in enumerate((1, 2, 3)):
            r = 4 + offset
            ago_ws.cell(r, 1, datetime(2026, 12, day_num))

        # Row 4 valid formulas, Row 5-6 broken/shifted like real v2 AGO rows 16-34!
        ago_ws["C4"] = "=SUM(B4:B4)"
        ago_ws["G4"] = "=SUM(E4:F4)"
        ago_ws["K4"] = "=SUM(I4:J4)"
        ago_ws["L4"] = "=C4+G4+K4"

        # Intentional defects on Row 5: shifted into station cols F5 & J5, #REF! in K5, missing C5 & L5
        ago_ws["F5"] = "=SUM(E5:E5)"
        ago_ws["J5"] = "=SUM(H5:I5)"
        ago_ws["K5"] = "=#REF!+F5+J5"

        # Row 7 TOTAL with truncated P35-like range, missing G7, stray spacer H7, truncated L7
        ago_ws.cell(7, 1, "TOTAL")
        ago_ws["B7"] = "=SUM(B6:B6)"   # truncated! should become =SUM(B4:B6)
        ago_ws["G7"] = None            # missing! should become =SUM(G4:G6)
        ago_ws["H7"] = "=SUM(H4:H6)"   # stray formula in blank spacer! should become None
        ago_ws["L7"] = "=SUM(L6:L6)"   # truncated! should become =SUM(L4:L6)

        # --- PMS Sheet (Header on Row 3, Data Rows 4..6, TOTAL Row 7, spacer before OVERALL) ---
        pms_ws = m_wb.create_sheet("PMS")
        pms_ws["B2"] = "LAGOS"
        pms_ws["E2"] = "OGUN"
        pms_ws["I2"] = "OYO"
        pms_ws["M2"] = "OVERALL"
        pms_headers = {
            1: "DATE",
            2: "IPAJA",
            3: "LAGOS TOTAL",
            # 4 (D) spacer with stray formula!
            5: "AGBARA 2",
            6: "SAAPADE",
            7: "OGUN TOTAL",
            # 8 (H) spacer
            9: "CARGO 1",
            10: "TOLLGATE",
            11: "OYO TOTAL",
            # 12 (L) spacer
            13: "TOTAL",
        }
        for col_idx, text in pms_headers.items():
            pms_ws.cell(3, col_idx, text)
        for offset, day_num in enumerate((1, 2, 3)):
            r = 4 + offset
            pms_ws.cell(r, 1, datetime(2026, 12, day_num))
        # Stray formula in spacer D5 & truncated Ogun range skipping E5
        pms_ws["D5"] = "=SUM(B5:C5)"
        pms_ws["G5"] = "=SUM(F5:F5)"
        pms_ws.cell(7, 1, "TOTAL")

        # --- LPG Sheet (Header on Row 4, Data Rows 5..7, TOTAL Row 8, Oyo Z-like bug) ---
        lpg_ws = m_wb.create_sheet("LPG")
        lpg_ws["B3"] = "LAGOS REGION"
        lpg_ws["E3"] = "OGUN REGION"
        lpg_ws["H3"] = "OYO & ENVIRONS REGION"
        lpg_ws["L3"] = "OVERALL"
        lpg_headers = {
            1: "DATE",
            2: "IPAJA",        # B
            3: "LAGOS TOTAL",  # C
            # 4 (D) spacer
            5: "SHAPADE",      # E
            6: "OGUN TOTAL",   # F
            # 7 (G) spacer
            8: "CARGO 2",      # H (Note: CARGO 2 only, NOT CARGO 1!)
            9: "OLORUNSOGO",   # I
            10: "TOTAL",       # J (Oyo subtotal)
            # 11 (K) spacer
            12: "TOTAL",       # L (Overall total)
        }
        for col_idx, text in lpg_headers.items():
            lpg_ws.cell(4, col_idx, text)
        for offset, day_num in enumerate((1, 2, 3)):
            r = 5 + offset
            lpg_ws.cell(r, 1, datetime(2026, 12, day_num))
            # Intentional double-counting bug: J sums B:I instead of H:I!
            lpg_ws.cell(r, 10, f"=SUM(B{r}:I{r})")
        lpg_ws.cell(8, 1, "TOTAL")

        # --- CNG Sheet (Header on Row 2, Data Rows 3..5, TOTAL Row 6) ---
        cng_ws = m_wb.create_sheet("CNG")
        cng_ws["B1"] = "CNG SALES"
        cng_ws["A2"] = "DATE"
        cng_ws["B2"] = "SHAPADE"
        for offset, day_num in enumerate((1, 2, 3)):
            cng_ws.cell(3 + offset, 1, datetime(2026, 12, day_num))
        cng_ws["A6"] = "TOTAL"
        cng_ws["B6"] = "=SUM(B3:B5)"

        # Verify v2 & header row detection
        cfg = SalesConfig(sync_mode="all")
        self.assertEqual(detect_template_version(m_wb, cfg), "v2")
        self.assertEqual(detect_header_row(ago_ws, 2), 3)
        self.assertEqual(detect_header_row(pms_ws, 2), 3)
        self.assertEqual(detect_header_row(lpg_ws, 3), 4)
        self.assertEqual(detect_header_row(cng_ws, 2), 2)

        # Verify subtotal headers are excluded from station maps
        ago_cmap = build_station_column_map(ago_ws, 3)
        self.assertEqual(set(ago_cmap.values()), {"IPAJA", "AGBARA 2", "SAAPADE", "CARGO 1", "TOLLGATE"})

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_m:
            m_wb.save(tmp_m.name)
            master_path = Path(tmp_m.name)

        # 2. Build Cargo 1 station workbook (even with LPG=999, must NOT false-match CARGO 2 on LPG!)
        c1_wb = openpyxl.Workbook()
        c1_ws = c1_wb.active
        c1_ws.title = "Day2"
        c1_ws["A1"] = datetime(2026, 12, 2)
        c1_ws["S2"] = "SALES"
        c1_ws["S3"] = "PMS"
        c1_ws["T3"] = "=D4+D5"  # uncached formula!
        c1_ws["D4"] = 1200.25
        c1_ws["D5"] = 800.50
        c1_ws["S4"] = "AGO"
        c1_ws["T4"] = 650.75
        c1_ws["S5"] = "LPG"
        c1_ws["T5"] = 999.00
        c1_dir = Path(tempfile.mkdtemp())
        c1_path = c1_dir / "DECEMBER Cargo 1 obx.xlsx"
        c1_wb.save(c1_path)

        # 3. Build Shapade station workbook (PMS, AGO, LPG)
        sh_wb = openpyxl.Workbook()
        sh_ws = sh_wb.active
        sh_ws.title = "Day2"
        sh_ws["A1"] = datetime(2026, 12, 2)
        sh_ws["S2"] = "SALES"
        sh_ws["S3"] = "PMS"
        sh_ws["T3"] = 15000.00
        sh_ws["S4"] = "AGO"
        sh_ws["T4"] = 21000.00
        sh_ws["S5"] = "LPG"
        sh_ws["T5"] = 45.50
        sh_path = c1_dir / "DECEMBER Shapade sgr.xlsx"
        sh_wb.save(sh_path)

        # 4. Build Dedicated SHAPADE CNG workbook with uncached multi-level 'CNG SCM' formulas
        cng_src_wb = openpyxl.Workbook()
        cng_src_ws = cng_src_wb.active
        cng_src_ws.title = "Sheet1"
        cng_src_ws["A1"] = datetime(2026, 12, 2)
        cng_src_ws["D3"] = 100.0
        cng_src_ws["E3"] = 446.43
        cng_src_ws["I3"] = "=E3-D3"
        cng_src_ws["I5"] = "=SUM(I3:I4)"
        cng_src_ws["C5"] = "=I5+K5"
        cng_src_ws["S2"] = "SALES"
        cng_src_ws["S3"] = "CNG SCM"
        cng_src_ws["T3"] = "=C5+C8"
        cng_src_path = c1_dir / "SHAPADE CNG sgr.xlsx"
        cng_src_wb.save(cng_src_path)

        try:
            res = process_sales_batch(
                master_sales_file=master_path,
                source_files=[c1_path, sh_path],
                config=cfg,
                dry_run=False,
                cng_files=[cng_src_path],
            )
            self.assertEqual(res.summary_metrics["template_version"], "v2")
            self.assertEqual(res.processed_count, 3)
            self.assertEqual(res.skipped_count, 0)
            self.assertAlmostEqual(res.summary_metrics["total_cng_scm"], 346.43, places=2)
            self.assertGreater(res.summary_metrics["repaired_formulas_count"], 0)

            out_wb = openpyxl.load_workbook(res.output_path, data_only=False)

            # Check Cargo 1 written to PMS & AGO (Row 5 = Dec 2, Col I = 9), and NOT written to CARGO 2 on LPG!
            self.assertAlmostEqual(float(out_wb["PMS"]["I5"].value), 2000.75, places=2)
            self.assertAlmostEqual(float(out_wb["AGO"]["I5"].value), 650.75, places=2)
            self.assertIsNone(out_wb["LPG"]["H6"].value)  # CARGO 2 untouched!

            # Check Shapade written to PMS/AGO (SAAPADE Col F) and LPG (SHAPADE Col E, Row 6 = Dec 2)
            self.assertAlmostEqual(float(out_wb["PMS"]["F5"].value), 15000.0, places=2)
            self.assertAlmostEqual(float(out_wb["AGO"]["F5"].value), 21000.0, places=2)
            self.assertAlmostEqual(float(out_wb["LPG"]["E6"].value), 45.5, places=2)

            # Check Dedicated CNG written to CNG sheet (SHAPADE Col B, Row 4 = Dec 2)
            self.assertAlmostEqual(float(out_wb["CNG"]["B4"].value), 346.43, places=2)

            # Verify Formula Auto-Repairs!
            # 1) AGO Row 5: C5, G5, K5, L5 restored; station J5 stray formula cleared; Row 7 totals fixed!
            self.assertEqual(out_wb["AGO"]["C5"].value, "=B5")
            self.assertEqual(out_wb["AGO"]["G5"].value, "=SUM(E5:F5)")
            self.assertIsNone(out_wb["AGO"]["J5"].value)  # stray formula cleared on unfilled Tollgate
            self.assertEqual(out_wb["AGO"]["K5"].value, "=SUM(I5:J5)")  # #REF! repaired!
            self.assertEqual(out_wb["AGO"]["L5"].value, "=C5+G5+K5")
            self.assertEqual(out_wb["AGO"]["B7"].value, "=SUM(B4:B6)")  # truncated B6:B6 repaired!
            self.assertEqual(out_wb["AGO"]["G7"].value, "=SUM(G4:G6)")  # missing Ogun total repaired!
            self.assertIsNone(out_wb["AGO"]["H7"].value)                # spacer formula cleared!
            self.assertEqual(out_wb["AGO"]["L7"].value, "=SUM(L4:L6)")

            # 2) PMS Row 5: spacer D5 cleared, Ogun G5 includes E5:F5, Overall M5 = C5+G5+K5
            self.assertIsNone(out_wb["PMS"]["D5"].value)
            self.assertEqual(out_wb["PMS"]["G5"].value, "=SUM(E5:F5)")
            self.assertEqual(out_wb["PMS"]["M5"].value, "=C5+G5+K5")

            # 3) LPG Row 6: Oyo subtotal J6 fixed from =SUM(B6:I6) to =SUM(H6:I6), Ogun F6 = =E6, Overall L6 = =C6+F6+J6
            self.assertEqual(out_wb["LPG"]["C6"].value, "=B6")
            self.assertEqual(out_wb["LPG"]["F6"].value, "=E6")
            self.assertEqual(out_wb["LPG"]["J6"].value, "=SUM(H6:I6)")
            self.assertEqual(out_wb["LPG"]["L6"].value, "=C6+F6+J6")

            out_wb.close()
            for p in res.all_output_paths().values():
                if p.exists():
                    p.unlink()
        finally:
            for p in (master_path, c1_path, sh_path, cng_src_path):
                if p.exists():
                    p.unlink()
            if c1_dir.exists():
                c1_dir.rmdir()

    def test_real_v2_december_and_shapade_cng_if_available(self):
        v2_master = Path(
            "/home/im-redmond/.gemini/antigravity/brain/082953db-c1e9-4812-9851-757b0067cd34/.user_uploaded/media_1797236311887_a7a69307.xlsx"
        )
        cng_file = Path("/home/im-redmond/Downloads/SHAPADE CNG sgr.xlsx")
        if not (v2_master.exists() and cng_file.exists()):
            self.skipTest("Real December v2 master or SHAPADE CNG file not present.")

        cfg = SalesConfig(sync_mode="specific_date", target_date=date(2026, 12, 12))
        res = process_sales_batch(
            master_sales_file=v2_master,
            source_files=[],
            config=cfg,
            dry_run=False,
            cng_files=[cng_file],
        )
        try:
            self.assertEqual(res.summary_metrics["template_version"], "v2")
            self.assertEqual(res.processed_count, 1)
            self.assertAlmostEqual(res.summary_metrics["total_cng_scm"], 18393.93, places=2)

            out_wb = openpyxl.load_workbook(res.output_path, data_only=False)
            # Dec 12 on CNG is Row 14, Col B
            self.assertAlmostEqual(float(out_wb["CNG"]["B14"].value), 18393.93, places=2)
            # Check real v2 broken formulas were auto-repaired across AGO, PMS, LPG!
            self.assertEqual(out_wb["AGO"]["Y16"].value, "=SUM(B16:X16)")
            self.assertEqual(out_wb["AGO"]["AR16"].value, "=SUM(AA16:AQ16)")
            self.assertIsNone(out_wb["AGO"]["AQ16"].value)  # SAAPADE station cell cleared of stray SUM
            self.assertEqual(out_wb["AGO"]["BO16"].value, "=SUM(AT16:BN16)")
            self.assertEqual(out_wb["AGO"]["BP16"].value, "=Y16+AR16+BO16")
            self.assertEqual(out_wb["AGO"]["P35"].value, "=SUM(P4:P34)")
            self.assertEqual(out_wb["AGO"]["R35"].value, "=SUM(R4:R34)")
            self.assertEqual(out_wb["AGO"]["BP35"].value, "=SUM(BP4:BP34)")

            self.assertIsNone(out_wb["PMS"]["Z17"].value)
            self.assertEqual(out_wb["PMS"]["Y17"].value, "=SUM(B17:X17)")
            self.assertEqual(out_wb["PMS"]["AR17"].value, "=SUM(AA17:AQ17)")
            self.assertEqual(out_wb["PMS"]["AA35"].value, "=SUM(AA4:AA34)")
            self.assertEqual(out_wb["PMS"]["AI35"].value, "=SUM(AI4:AI34)")

            self.assertEqual(out_wb["LPG"]["Z5"].value, "=SUM(R5:Y5)")
            self.assertEqual(out_wb["LPG"]["AB5"].value, "=M5+P5+Z5")
            out_wb.close()
        finally:
            for p in res.all_output_paths().values():
                if p and p.exists():
                    p.unlink()

    def test_cng_18_arm_template_extraction_and_generic_filename(self):
        import tempfile

        # 1. Test synthetic 18-arm CNG workbook with generic filename ('DECEMBER CNG REPORT.xlsx'),
        #    TOTAL ARM fallback, and unworked trailing synced sheet skipping
        m_wb = openpyxl.Workbook()
        pms_ws = m_wb.active
        pms_ws.title = "PMS"
        pms_ws["A3"] = "DATE"
        pms_ws["B3"] = "SAAPADE"
        pms_ws["A4"] = datetime(2026, 12, 6)
        pms_ws["A5"] = datetime(2026, 12, 7)
        pms_ws["A6"] = datetime(2026, 12, 8)

        ago_ws = m_wb.create_sheet("AGO")
        ago_ws["A3"] = "DATE"
        ago_ws["B3"] = "SAAPADE"
        ago_ws["A4"] = datetime(2026, 12, 6)
        ago_ws["A5"] = datetime(2026, 12, 7)
        ago_ws["A6"] = datetime(2026, 12, 8)

        cng_ws = m_wb.create_sheet("CNG")
        cng_ws["B1"] = "CNG SALES"
        cng_ws["A2"] = "DATE"
        cng_ws["B2"] = "SHAPADE"
        cng_ws["A3"] = datetime(2026, 12, 6)
        cng_ws["A4"] = datetime(2026, 12, 7)
        cng_ws["A5"] = datetime(2026, 12, 8)
        cng_ws["A6"] = "TOTAL"
        cng_ws["B6"] = "=SUM(B3:B5)"

        tmp_dir = Path(tempfile.mkdtemp())
        m_path = tmp_dir / "MASTER_V2.xlsx"
        m_wb.save(m_path)

        # Build CNG workbook without 'SHAPADE' in filename
        cng_wb = openpyxl.Workbook()
        # Sheet1 (12/6): standard S2='SALES', S3='CNG SCM', T3=346.43, plus REMITTANCE REPORT TOTAL SALES=157625.65
        s1 = cng_wb.active
        s1.title = "Sheet1"
        s1["A1"] = datetime(2026, 12, 6)
        s1["C3"] = "ARM 1 A"
        s1["B5"] = "TOTAL ARM 1"
        s1["C5"] = 346.43
        s1["S2"] = "SALES"
        s1["S3"] = "CNG SCM"
        s1["T3"] = "=C5"
        s1["W2"] = "REMITTANCE REPORT"
        s1["W3"] = "TOTAL SALES"
        s1["X3"] = 157625.65
        s1["B62"] = "7-Dec"

        # Sheet2 (12/7): shifted layout where 'SALES -> CNG SCM' was omitted -> tests 'TOTAL ARM <N>' fallback!
        s2 = cng_wb.create_sheet("Sheet2")
        s2["A1"] = datetime(2026, 12, 7)
        s2["D3"] = "ARM 1 A"
        s2["C5"] = "TOTAL ARM 1"
        s2["D5"] = 1000.40
        s2["C8"] = "TOTAL ARM 2"
        s2["D8"] = 1437.50
        s2["B62"] = "8-Dec"

        # Sheet3 (12/8): unworked next-day synced template sheet (0.00 SCM, 0 POS remittances) -> skipped in 'all' mode!
        s3 = cng_wb.create_sheet("Sheet3")
        s3["A1"] = datetime(2026, 12, 8)
        s3["D3"] = "ARM 1 A"
        s3["C5"] = "TOTAL ARM 1"
        s3["D5"] = 0
        s3["T2"] = "SALES"
        s3["T3"] = "CNG SCM"
        s3["U3"] = 0
        s3["C59"] = "cash/transfer"
        s3["D59"] = "SGR 430"

        generic_cng_path = tmp_dir / "DECEMBER CNG REPORT.xlsx"
        cng_wb.save(generic_cng_path)

        try:
            res = process_sales_batch(
                master_sales_file=m_path,
                source_files=[],
                config=SalesConfig(sync_mode="all"),
                dry_run=False,
                cng_files=[generic_cng_path],
            )
            self.assertEqual(res.processed_count, 1)
            self.assertEqual(res.skipped_count, 0)
            self.assertEqual(res.total_records_written, 2)
            self.assertAlmostEqual(res.summary_metrics["total_cng_scm"], 346.43 + 2437.90, places=2)

            out_wb = openpyxl.load_workbook(res.output_path, data_only=False)
            self.assertAlmostEqual(float(out_wb["CNG"]["B3"].value), 346.43, places=2)
            self.assertAlmostEqual(float(out_wb["CNG"]["B4"].value), 2437.90, places=2)
            self.assertIsNone(out_wb["CNG"]["B5"].value)  # unworked trailing synced sheet stayed blank!
            out_wb.close()
            for p in res.all_output_paths().values():
                if p.exists():
                    p.unlink()
        finally:
            for p in (m_path, generic_cng_path):
                if p.exists():
                    p.unlink()
            if tmp_dir.exists():
                tmp_dir.rmdir()

        # 2. Also verify against the exact user-uploaded CNG template + all 4 outputs (Ogun, Lagos, Oyo, Overall)
        uploaded_cng = Path(
            "/home/im-redmond/.gemini/antigravity/brain/082953db-c1e9-4812-9851-757b0067cd34/.user_uploaded/media_1797239830004_6436658a.xlsx"
        )
        uploaded_v2 = Path(
            "/home/im-redmond/.gemini/antigravity/brain/082953db-c1e9-4812-9851-757b0067cd34/.user_uploaded/media_1797236311887_a7a69307.xlsx"
        )
        if uploaded_cng.exists() and uploaded_v2.exists():
            res_real = process_sales_batch(
                master_sales_file=uploaded_v2,
                source_files=[],
                config=SalesConfig(sync_mode="all"),
                dry_run=False,
                cng_files=[uploaded_cng],
            )
            try:
                self.assertEqual(res_real.processed_count, 1)
                self.assertEqual(res_real.total_records_written, 7)
                self.assertAlmostEqual(res_real.summary_metrics["total_cng_scm"], 78301.92, places=2)

                # Verify all 4 outputs exist: ogun, lagos, oyo, overall!
                all_outs = res_real.all_output_paths()
                self.assertEqual(set(all_outs.keys()), {"ogun", "lagos", "oyo", "overall"})
                for k, fpath in all_outs.items():
                    self.assertTrue(fpath.exists(), f"Missing output for {k}")

                # 1) Verify Overall output
                out_wb2 = openpyxl.load_workbook(all_outs["overall"], data_only=False)
                expected_cng = [346.43, 2437.90, 7618.68, 8806.60, 18666.03, 22032.35, 18393.93]
                for i, exp_val in enumerate(expected_cng):
                    self.assertAlmostEqual(float(out_wb2["CNG"].cell(8 + i, 2).value), exp_val, places=2)
                out_wb2.close()

                # 2) Verify Ogun regional output (17 AGO/PMS stations, 1 LPG station SHAPADE, 1 CNG station SHAPADE)
                ogun_wb = openpyxl.load_workbook(all_outs["ogun"], data_only=False)
                self.assertEqual(ogun_wb.sheetnames, ["AGO", "PMS", "LPG", "CNG"])
                self.assertEqual(ogun_wb["AGO"]["B3"].value, "AGBARA 1")
                self.assertEqual(ogun_wb["AGO"]["C3"].value, "AGBARA 2")
                self.assertEqual(ogun_wb["AGO"]["R3"].value, "SAAPADE")
                self.assertEqual(ogun_wb["AGO"]["S3"].value, "OGUN TOTAL")
                self.assertEqual(ogun_wb["AGO"]["S4"].value, "=SUM(B4:R4)")
                self.assertEqual(ogun_wb["AGO"]["S35"].value, "=SUM(S4:S34)")
                self.assertEqual(ogun_wb["LPG"]["B4"].value, "SHAPADE")
                self.assertEqual(ogun_wb["LPG"]["C4"].value, "OGUN TOTAL")
                self.assertEqual(ogun_wb["LPG"]["C5"].value, "=B5")
                self.assertAlmostEqual(float(ogun_wb["CNG"]["B14"].value), 18393.93, places=2)
                self.assertEqual(ogun_wb["CNG"]["B34"].value, "=SUM(B3:B33)")
                ogun_wb.close()

                # 3) Verify Lagos regional output (23 AGO/PMS stations, 11 LPG stations, no CNG tab)
                lagos_wb = openpyxl.load_workbook(all_outs["lagos"], data_only=False)
                self.assertEqual(lagos_wb.sheetnames, ["AGO", "PMS", "LPG"])
                self.assertEqual(lagos_wb["PMS"]["B3"].value, "AGEGE")
                self.assertEqual(lagos_wb["PMS"]["X3"].value, "OJOGBE IKORODU")
                self.assertEqual(lagos_wb["PMS"]["Y3"].value, "LAGOS TOTAL")
                self.assertEqual(lagos_wb["PMS"]["Y4"].value, "=SUM(B4:X4)")
                self.assertEqual(lagos_wb["LPG"]["M4"].value, "LAGOS TOTAL")
                self.assertEqual(lagos_wb["LPG"]["M5"].value, "=SUM(B5:L5)")
                lagos_wb.close()

                # 4) Verify Oyo regional output (21 AGO/PMS stations, 8 LPG stations, no CNG tab)
                oyo_wb = openpyxl.load_workbook(all_outs["oyo"], data_only=False)
                self.assertEqual(oyo_wb.sheetnames, ["AGO", "PMS", "LPG"])
                self.assertEqual(oyo_wb["AGO"]["B3"].value, "AGODI")
                self.assertEqual(oyo_wb["AGO"]["V3"].value, "TOLLGATE")
                self.assertEqual(oyo_wb["AGO"]["W3"].value, "OYO TOTAL")
                self.assertEqual(oyo_wb["AGO"]["W4"].value, "=SUM(B4:V4)")
                self.assertEqual(oyo_wb["LPG"]["B4"].value, "APATA")
                self.assertEqual(oyo_wb["LPG"]["I4"].value, "OLORUNSOGO")
                self.assertEqual(oyo_wb["LPG"]["J4"].value, "OYO TOTAL")
                self.assertEqual(oyo_wb["LPG"]["J5"].value, "=SUM(B5:I5)")
                oyo_wb.close()
            finally:
                for p in res_real.all_output_paths().values():
                    if p and p.exists():
                        p.unlink()


if __name__ == "__main__":
    unittest.main()
