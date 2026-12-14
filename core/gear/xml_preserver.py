from __future__ import annotations

import logging
from pathlib import Path
import re
import uuid
import xml.etree.ElementTree as ET
import zipfile

logger = logging.getLogger(__name__)


def _resolve_worksheet_xml_path(zf: zipfile.ZipFile, gear_sheet_name: str) -> str | None:
    """Resolves the internal zip path (e.g. 'xl/worksheets/sheet1.xml') for `gear_sheet_name`."""
    namelist = set(zf.namelist())
    clean_name = (gear_sheet_name or "").strip()

    if clean_name and "xl/workbook.xml" in namelist and "xl/_rels/workbook.xml.rels" in namelist:
        try:
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

            rid_to_target: dict[str, str] = {}
            for rel in rels_root:
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target")
                if rid and target:
                    norm_target = target.lstrip("/")
                    if not norm_target.startswith("xl/"):
                        norm_target = f"xl/{norm_target}"
                    rid_to_target[rid] = norm_target

            matched_rid: str | None = None
            ci_rid: str | None = None
            for elem in wb_root.iter():
                if elem.tag.endswith("sheet"):
                    sname = elem.attrib.get("name", "")
                    rid = next(
                        (v for k, v in elem.attrib.items() if k.endswith("id")),
                        None,
                    )
                    if not rid:
                        continue
                    if sname == clean_name:
                        matched_rid = rid
                        break
                    if sname.strip().upper() == clean_name.upper() and ci_rid is None:
                        ci_rid = rid

            chosen_rid = matched_rid or ci_rid
            if chosen_rid and chosen_rid in rid_to_target:
                candidate = rid_to_target[chosen_rid]
                if candidate in namelist:
                    return candidate
        except Exception:
            pass

    default_target = "xl/worksheets/sheet1.xml"
    if default_target in namelist:
        return default_target
    for name in sorted(namelist):
        if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
            return name
    return None


def preserve_gear_extensions(
    source_master_path: Path,
    generated_output_path: Path,
    gear_sheet_name: str = "Sheet1",
    gear_percent_row: int | None = None,
    average_gear_row: int | None = None,
    donor_gear_percent_row: int | None = None,
    donor_average_gear_row: int | None = None,
    max_col_letter: str | None = None,
) -> bool:
    """Restores modern Excel OpenXML extensions (such as x14:conditionalFormattings) stripped by openpyxl.

    Openpyxl drops the <extLst> block containing enhanced conditional formatting rules
    (UserWarning: Conditional Formatting extension is not supported and will be removed).
    This function extracts the original <extLst> from the template, clones rules onto newly appended
    target rows when needed, and re-injects it into the generated output workbook.
    """
    if not source_master_path.exists() or not generated_output_path.exists():
        return False

    try:
        with zipfile.ZipFile(source_master_path, "r") as z_orig:
            sheet_target = _resolve_worksheet_xml_path(z_orig, gear_sheet_name)
            if not sheet_target:
                return False

            namelist_orig = set(z_orig.namelist())
            orig_sheet = z_orig.read(sheet_target).decode("utf-8", errors="ignore")
            orig_styles = (
                z_orig.read("xl/styles.xml").decode("utf-8", errors="ignore")
                if "xl/styles.xml" in namelist_orig
                else ""
            )

        extLst_match = re.search(r"<extLst>.*?</extLst>", orig_sheet, re.DOTALL)
        if not extLst_match:
            return False

        extLst = extLst_match.group(0)

        # Ensure newly appended / targeted day rows have conditional formatting rules in extLst
        if gear_percent_row is not None or average_gear_row is not None:
            extLst = _ensure_rows_in_extlst(
                extLst=extLst,
                gear_percent_row=gear_percent_row,
                average_gear_row=average_gear_row,
                donor_gear_percent_row=donor_gear_percent_row,
                donor_average_gear_row=donor_average_gear_row,
                max_col_letter=max_col_letter,
            )

        # Read generated output zip
        with zipfile.ZipFile(generated_output_path, "r") as z_gen:
            gen_sheet_target = _resolve_worksheet_xml_path(z_gen, gear_sheet_name) or sheet_target
            files = {name: z_gen.read(name) for name in z_gen.namelist()}

        if gen_sheet_target not in files:
            return False

        sheet_xml = files[gen_sheet_target].decode("utf-8", errors="ignore")

        # Add required namespaces if missing from <worksheet>
        namespaces = (
            ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
            ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
            ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"'
            ' xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
            ' mc:Ignorable="x14ac"'
        )
        if "xmlns:x14" not in sheet_xml:
            sheet_xml = re.sub(r"(<worksheet\b[^>]*)>", r"\1" + namespaces + ">", sheet_xml, count=1)

        # Inject extLst right before </worksheet>
        if "</worksheet>" in sheet_xml and "<extLst>" not in sheet_xml:
            sheet_xml = sheet_xml.replace("</worksheet>", extLst + "</worksheet>")

        files[gen_sheet_target] = sheet_xml.encode("utf-8")

        # Also preserve extLst in xl/styles.xml if present in original
        styles_ext_match = re.search(r"<extLst>.*?</extLst>", orig_styles, re.DOTALL)
        if styles_ext_match and "xl/styles.xml" in files:
            styles_xml = files["xl/styles.xml"].decode("utf-8", errors="ignore")
            if "</styleSheet>" in styles_xml and "<extLst>" not in styles_xml:
                styles_xml = styles_xml.replace("</styleSheet>", styles_ext_match.group(0) + "</styleSheet>")
                files["xl/styles.xml"] = styles_xml.encode("utf-8")

        # Write back into generated_output_path atomically
        temp_zip = generated_output_path.with_name(f"{generated_output_path.name}.tmp")
        with zipfile.ZipFile(temp_zip, "w", compression=zipfile.ZIP_DEFLATED) as z_final:
            for name, data in files.items():
                z_final.writestr(name, data)

        temp_zip.replace(generated_output_path)
        logger.info("Successfully restored conditional formatting extensions to %s", generated_output_path)
        return True

    except Exception as exc:
        logger.warning("Failed to restore Excel extensions: %s", exc)
        return False


def _find_x14_blocks_for_row(extLst: str, row_num: int | None) -> list[str]:
    if row_num is None:
        return []
    pattern = (
        r"<x14:conditionalFormatting\b.*?<xm:sqref>(?:(?!</xm:sqref>).)*?(?<!\d)"
        + str(row_num)
        + r"(?!\d)(?:(?!</xm:sqref>).)*?</xm:sqref></x14:conditionalFormatting>"
    )
    return re.findall(pattern, extLst, re.DOTALL)


def _extract_end_col_from_x14_block(block: str, fallback: str = "IW") -> str:
    m = re.search(r"<xm:sqref>[^<]*?:([A-Z]{1,3})\d+", block)
    if m:
        return m.group(1)
    return fallback


def _has_row_rule_in_extlst(extLst: str, row_num: int, end_col: str) -> bool:
    pattern = (
        r"<xm:sqref>[^<]*?:?"
        + re.escape(end_col)
        + str(row_num)
        + r"(?!\d)[^<]*</xm:sqref>"
    )
    return bool(re.search(pattern, extLst))


def _ensure_rows_in_extlst(
    extLst: str,
    gear_percent_row: int | None,
    average_gear_row: int | None,
    donor_gear_percent_row: int | None = None,
    donor_average_gear_row: int | None = None,
    max_col_letter: str | None = None,
) -> str:
    """Clones conditional formatting rules for newly targeted day rows if not already present."""
    all_blocks = re.findall(
        r"<x14:conditionalFormatting\b.*?</x14:conditionalFormatting>",
        extLst,
        re.DOTALL,
    )
    if not all_blocks:
        return extLst

    percent_match = (
        _find_x14_blocks_for_row(extLst, donor_gear_percent_row)
        or _find_x14_blocks_for_row(extLst, 134)
        or [all_blocks[-1]]
    )
    average_match = (
        _find_x14_blocks_for_row(extLst, donor_average_gear_row)
        or _find_x14_blocks_for_row(extLst, 135)
        or percent_match
    )

    new_rules: list[str] = []

    if gear_percent_row is not None and percent_match:
        end_col = max_col_letter or _extract_end_col_from_x14_block(percent_match[0])
        if not _has_row_rule_in_extlst(extLst, gear_percent_row, end_col):
            for block in percent_match:
                cloned = re.sub(
                    r'id="\{[^\}]+\}"',
                    lambda _: f'id="{{{str(uuid.uuid4()).upper()}}}"',
                    block,
                )
                cloned = re.sub(
                    r"<xm:sqref>.*?</xm:sqref>",
                    f"<xm:sqref>A{gear_percent_row}:{end_col}{gear_percent_row}</xm:sqref>",
                    cloned,
                )
                new_rules.append(cloned)

    if average_gear_row is not None and average_match:
        end_col = max_col_letter or _extract_end_col_from_x14_block(average_match[0])
        if not _has_row_rule_in_extlst(extLst, average_gear_row, end_col):
            for block in average_match:
                cloned = re.sub(
                    r'id="\{[^\}]+\}"',
                    lambda _: f'id="{{{str(uuid.uuid4()).upper()}}}"',
                    block,
                )
                cloned = re.sub(
                    r"<xm:sqref>.*?</xm:sqref>",
                    f"<xm:sqref>A{average_gear_row}:{end_col}{average_gear_row}</xm:sqref>",
                    cloned,
                )
                new_rules.append(cloned)

    if new_rules:
        insert_marker = "</x14:conditionalFormattings>"
        if insert_marker in extLst:
            extLst = extLst.replace(insert_marker, "".join(new_rules) + insert_marker)

    return extLst
