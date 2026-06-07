"""Direct OOXML (ZIP) manipulation for border-safe Excel writing.

Openpyxl corrupts xfId/style references for cells inside merged ranges
on any load-save cycle (1271 cells affected even with no modifications).
This module works directly with the OOXML ZIP structure, modifying only
cell values while preserving ALL formatting, styles, and borders.
"""
import os
import re
import xml.etree.ElementTree as ET
from datetime import datetime
from io import BytesIO
from typing import Optional

# Namespaces
NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"

# Register all namespaces so ET doesn't generate ns0, ns1, etc.
for prefix, uri in [
    ("", NS_S),
    ("r", NS_R),
    ("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"),
    ("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"),
    ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
    ("etc", "http://www.wps.cn/officeDocument/2017/etCustomData"),
]:
    ET.register_namespace(prefix, uri)


def _s(tag: str) -> str:
    """Spreadsheetml namespace qualified tag."""
    return f"{{{NS_S}}}{tag}"


def _r(tag: str) -> str:
    """Relationships namespace qualified tag."""
    return f"{{{NS_R}}}{tag}"


def excel_serial_date(dt: datetime) -> float:
    """Convert datetime to Excel serial date (1900 date system)."""
    epoch = datetime(1899, 12, 30)
    delta = dt - epoch
    return delta.days + delta.seconds / 86400.0


def _find_cell_in_row(row_el: ET.Element, ref: str) -> Optional[ET.Element]:
    """Find a cell element by reference within a row."""
    for c in row_el.findall(_s("c")):
        if c.get("r") == ref:
            return c
    return None


def _get_or_create_row(sheet_data: ET.Element, row_num: int) -> ET.Element:
    """Find or create a row element."""
    for r_el in sheet_data.findall(_s("row")):
        if int(r_el.get("r", "0")) == row_num:
            return r_el
    row = ET.SubElement(sheet_data, _s("row"))
    row.set("r", str(row_num))
    return row


def _col_index(col_letter: str) -> int:
    """Convert a column letter to a 0-based index (A=0, B=1, ..., Z=25, AA=26, ...)."""
    n = 0
    for ch in col_letter.upper():
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n - 1


def _insert_cell_sorted(row_el: ET.Element, new_cell: ET.Element):
    """Insert a cell into a row maintaining ascending column order."""
    new_ref = new_cell.get("r", "")
    new_col = _col_index(re.match(r"^[A-Z]+", new_ref).group())
    new_row = int(re.search(r"\d+", new_ref).group())

    insert_at = len(list(row_el))
    for idx, existing in enumerate(row_el):
        existing_ref = existing.get("r", "")
        if not existing_ref:
            continue
        existing_col = _col_index(re.match(r"^[A-Z]+", existing_ref).group())
        existing_row = int(re.search(r"\d+", existing_ref).group())
        if existing_row > new_row or (existing_row == new_row and existing_col > new_col):
            insert_at = idx
            break

    row_el.insert(insert_at, new_cell)


def _get_existing_style(root: ET.Element, ref: str) -> Optional[str]:
    """Get the style (s attribute) from an existing cell in the sheet XML."""
    col_letter = re.match(r"^[A-Z]+", ref).group()
    row_num = int(re.search(r"\d+", ref).group())
    for row_el in root.findall(f".//{_s('row')}"):
        if int(row_el.get("r", "0")) == row_num:
            cell = _find_cell_in_row(row_el, ref)
            if cell is not None:
                return cell.get("s")
    return None


def write_cell_xml(root: ET.Element, ref: str, value, style: str = None):
    """Write a value to a cell in the sheet XML tree.

    - str: inline string
    - int/float: numeric
    - datetime: numeric serial date
    - None: no-op
    """
    col_letter = re.match(r"^[A-Z]+", ref).group()
    row_num = int(re.search(r"\d+", ref).group())

    sheet_data = root.find(_s("sheetData"))
    if sheet_data is None:
        sheet_data = ET.SubElement(root, _s("sheetData"))

    row = _get_or_create_row(sheet_data, row_num)

    # Remove existing cell at this reference to avoid duplicates
    existing = _find_cell_in_row(row, ref)
    if existing is not None:
        row.remove(existing)

    cell = ET.Element(_s("c"))
    cell.set("r", ref)
    if style:
        cell.set("s", style)

    if isinstance(value, datetime):
        cell.append(_make_v(excel_serial_date(value)))
    elif isinstance(value, (int, float)):
        cell.append(_make_v(value))
    elif isinstance(value, str):
        cell.set("t", "inlineStr")
        is_el = ET.SubElement(cell, _s("is"))
        t_el = ET.SubElement(is_el, _s("t"))
        t_el.text = value
        t_el.set("xml:space", "preserve")

    _insert_cell_sorted(row, cell)


def _make_v(value) -> ET.Element:
    """Create a <v> element with a numeric value."""
    el = ET.Element(_s("v"))
    el.text = str(value)
    return el


class OoxmlWriter:
    """Direct OOXML writer that preserves all formatting by modifying XML."""

    def __init__(self, template_path: str):
        with open(template_path, "rb") as f:
            self._data = f.read()

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _read_zip(self) -> dict:
        """Read all files from the in-memory ZIP into a dict."""
        buf = BytesIO(self._data)
        with __import__("zipfile").ZipFile(buf, "r") as z:
            return {name: z.read(name) for name in z.namelist()}

    def _write_zip(self, files: dict):
        """Write a dict of {name: bytes} back to self._data."""
        buf = BytesIO()
        with __import__("zipfile").ZipFile(buf, "w", __import__("zipfile").ZIP_DEFLATED) as z:
            for name, data in files.items():
                z.writestr(name, data)
        self._data = buf.getvalue()

    def _resolve_sheet_path(self, files: dict, sheet_index: int) -> str:
        """Resolve sheet_index to a file path within the ZIP (e.g. 'xl/worksheets/sheet1.xml')."""
        wb_xml = files["xl/workbook.xml"]
        wb_root = ET.fromstring(wb_xml)

        sheets_el = wb_root.find(_s("sheets"))
        if sheets_el is None:
            raise ValueError("No sheets element in workbook.xml")
        sheet_list = sheets_el.findall(_s("sheet"))
        if sheet_index >= len(sheet_list):
            raise IndexError(f"Sheet index {sheet_index} out of range (max {len(sheet_list)-1})")

        sheet_el = sheet_list[sheet_index]
        rid = sheet_el.get(f"{{{NS_R}}}id") or sheet_el.get("r:id")
        if not rid:
            for k, v in sheet_el.attrib.items():
                if k.endswith("}id") or k == "id":
                    rid = v
                    break

        # Resolve relationship to get target path
        rels_xml = files.get("xl/_rels/workbook.xml.rels")
        target = None
        if rels_xml and rid:
            rels_root = ET.fromstring(rels_xml)
            for rel in rels_root:
                if rel.tag == f"{{{NS_RELS}}}Relationship" or rel.tag == "Relationship":
                    if rel.get("Id") == rid:
                        target = rel.get("Target")
                        break

        if target:
            return f"xl/{target}"
        return f"xl/worksheets/sheet{sheet_index + 1}.xml"

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def write_cells(self, sheet_index: int, cell_values: dict):
        """Write values to cells in a specific sheet (0-based index)."""
        files = self._read_zip()
        sheet_path = self._resolve_sheet_path(files, sheet_index)

        sheet_xml = files[sheet_path]
        sheet_root = ET.fromstring(sheet_xml)

        for ref, value in cell_values.items():
            existing_style = _get_existing_style(sheet_root, ref)
            write_cell_xml(sheet_root, ref, value, existing_style)

        files[sheet_path] = ET.tostring(sheet_root, encoding="UTF-8", xml_declaration=True)
        self._write_zip(files)

    def add_sheet_copy(self, source_sheet_index: int = 0) -> int:
        """Clone a sheet. Returns the index of the new sheet."""
        import zipfile

        files = self._read_zip()

        # Parse workbook.xml
        wb_root = ET.fromstring(files["xl/workbook.xml"])
        sheets_el = wb_root.find(_s("sheets"))
        sheet_list = sheets_el.findall(_s("sheet"))

        src_sheet = sheet_list[source_sheet_index]
        rid_src = src_sheet.get(f"{{{NS_R}}}id") or src_sheet.get("r:id")
        for k, v in src_sheet.attrib.items():
            if k.endswith("}id"):
                rid_src = v
                break

        # Resolve source sheet path
        rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
        src_target = f"worksheets/sheet{source_sheet_index + 1}.xml"
        if rid_src:
            for rel in rels_root:
                tag = rel.tag.split("}")[-1] if "}" in rel.tag else rel.tag
                if tag == "Relationship" and rel.get("Id") == rid_src:
                    src_target = rel.get("Target")
                    break

        src_key = f"xl/{src_target}"
        if src_key not in files:
            src_key = f"xl/worksheets/sheet{source_sheet_index + 1}.xml"

        # Generate new sheet file name
        new_num = len(sheet_list) + 1
        new_target = f"worksheets/sheet{new_num}.xml"
        new_key = f"xl/{new_target}"

        # Copy sheet XML
        files[new_key] = files[src_key]

        # Add relationship
        new_rid = f"rId{len(list(rels_root)) + 1}"
        rel_attrib = {
            "Id": new_rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            "Target": new_target,
        }
        ET.SubElement(rels_root, f"{{{NS_RELS}}}Relationship", rel_attrib)
        files["xl/_rels/workbook.xml.rels"] = ET.tostring(
            rels_root, encoding="UTF-8", xml_declaration=True
        )

        # Compute new sheetId (max existing + 1)
        max_id = 0
        for s in sheet_list:
            sid = s.get("sheetId")
            if sid:
                try:
                    max_id = max(max_id, int(sid))
                except ValueError:
                    pass

        # Add sheet to workbook.xml
        ET.SubElement(sheets_el, _s("sheet"), {
            "name": f"Sheet{new_num}",
            "sheetId": str(max_id + 1),
            f"{{{NS_R}}}id": new_rid,
        })
        files["xl/workbook.xml"] = ET.tostring(
            wb_root, encoding="UTF-8", xml_declaration=True
        )

        # Update [Content_Types].xml
        ct_root = ET.fromstring(files["[Content_Types].xml"])
        part_name = f"/xl/{new_target}"
        found = False
        for ov in ct_root:
            if ov.get("PartName") == part_name:
                found = True
                break
        if not found:
            ET.SubElement(ct_root, f"{{{NS_CT}}}Override", {
                "PartName": part_name,
                "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            })
        files["[Content_Types].xml"] = ET.tostring(
            ct_root, encoding="UTF-8", xml_declaration=True
        )

        self._write_zip(files)
        return len(sheet_list)

    def rename_sheet(self, sheet_index: int, new_name: str):
        """Rename a sheet."""
        files = self._read_zip()
        wb_root = ET.fromstring(files["xl/workbook.xml"])
        sheets_el = wb_root.find(_s("sheets"))
        sheet_list = sheets_el.findall(_s("sheet"))
        if sheet_index >= len(sheet_list):
            raise IndexError(f"Sheet index {sheet_index} out of range")
        sheet_list[sheet_index].set("name", new_name)
        files["xl/workbook.xml"] = ET.tostring(
            wb_root, encoding="UTF-8", xml_declaration=True
        )
        self._write_zip(files)

    def save(self, output_path: str):
        """Save to disk."""
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f:
            f.write(self._data)

    def close(self):
        """Release resources."""
        self._data = None


def fix_openpyxl_styles(output_path: str, template_path: str):
    """Fix cellXfs entries corrupted by openpyxl load-save cycle.

    openpyxl strips applyBorder, applyFont, applyNumberFormat, applyAlignment,
    applyFill, applyProtection attributes from cellXfs entries and may alter
    numFmtId values. This copies the complete <xf> elements from the template
    for matching indices, preserving all formatting metadata. Extra entries
    added by openpyxl for data cells are left unchanged.
    """
    from io import BytesIO
    import zipfile

    with zipfile.ZipFile(template_path, "r") as z:
        tmpl_styles = z.read("xl/styles.xml")
    with zipfile.ZipFile(output_path, "r") as z:
        gen_files = {name: z.read(name) for name in z.namelist()}

    tmpl_root = ET.fromstring(tmpl_styles)
    gen_root = ET.fromstring(gen_files["xl/styles.xml"])

    tmpl_cellxfs = tmpl_root.find(_s("cellXfs"))
    gen_cellxfs = gen_root.find(_s("cellXfs"))

    if tmpl_cellxfs is not None and gen_cellxfs is not None:
        tmpl_xf_list = list(tmpl_cellxfs)
        gen_xf_list = list(gen_cellxfs)

        # Replace template-origin entries with the full original <xf> element.
        # Use parse-serialize round-trip for deep copy (ET.insert moves, not copies).
        for i in range(len(tmpl_xf_list)):
            if i < len(gen_xf_list):
                gen_cellxfs.remove(gen_xf_list[i])
                xf_copy = ET.fromstring(ET.tostring(tmpl_xf_list[i]))
                gen_cellxfs.insert(i, xf_copy)

    gen_files["xl/styles.xml"] = ET.tostring(gen_root, encoding="UTF-8",
                                             xml_declaration=True)

    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in gen_files.items():
            z.writestr(name, data)

    with open(output_path, "wb") as f:
        f.write(buf.getvalue())
