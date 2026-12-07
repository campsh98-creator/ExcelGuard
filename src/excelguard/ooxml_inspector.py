"""Independent pure-Python OOXML (.xlsx / .xlsm) inspector."""

from __future__ import annotations

import hashlib
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from excelguard.models import (
    CellSnapshot,
    PivotDataField,
    PivotInspection,
    PivotPageField,
    WorkbookInspection,
)

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}
EXCEL_ERROR_TOKENS = (
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "#SPILL!",
    "#CALC!",
)

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def sha256_file(path: Path) -> str:
    """Compute hex SHA-256 digest of a file using chunked reads."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def is_ole2_encrypted(path: Path) -> bool:
    """Return True if the file starts with an OLE2 header (encrypted .xlsx or legacy .xls)."""
    try:
        with path.open("rb") as fh:
            header = fh.read(8)
        return header == OLE2_MAGIC
    except OSError:
        return False


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _resolve_rel_target(base_part: str, target: str) -> str:
    cleaned = target.lstrip("/")
    if target.startswith("/"):
        return cleaned
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, cleaned))


def _rels_path_for(part_path: str) -> str:
    dirname = posixpath.dirname(part_path)
    basename = posixpath.basename(part_path)
    if dirname:
        return f"{dirname}/_rels/{basename}.rels"
    return f"_rels/{basename}.rels"


def _read_rels(zf: zipfile.ZipFile, part_path: str) -> dict[str, tuple[str, str]]:
    """Return {rId: (rel_type, resolved_target)} for a given OOXML part."""
    rels_path = _rels_path_for(part_path)
    if rels_path not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rels_path))
    result: dict[str, tuple[str, str]] = {}
    for rel in root:
        if _local_name(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        if not rid or not target:
            continue
        if rel.attrib.get("TargetMode", "") == "External":
            result[rid] = (rtype, target)
        else:
            result[rid] = (rtype, _resolve_rel_target(part_path, target))
    return result


def _parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        parts: list[str] = []
        for elem in si.iter():
            if _local_name(elem.tag) == "t" and elem.text is not None:
                parts.append(elem.text)
        strings.append("".join(parts))
    return strings


def _coerce_numeric_or_str(raw: str) -> int | float | str:
    try:
        if "." in raw or "e" in raw.lower():
            return float(raw)
        return int(raw)
    except ValueError:
        return raw


def _parse_sheet_cells(
    xml_bytes: bytes, shared_strings: list[str]
) -> dict[str, CellSnapshot]:
    root = ET.fromstring(xml_bytes)
    cells: dict[str, CellSnapshot] = {}
    shared_formulas: dict[str, str] = {}

    for c_elem in root.iter(f"{{{NS_MAIN}}}c"):
        coord = c_elem.attrib.get("r", "")
        if not coord:
            continue
        ctype = c_elem.attrib.get("t")
        f_elem = c_elem.find(f"{{{NS_MAIN}}}f")
        v_elem = c_elem.find(f"{{{NS_MAIN}}}v")
        is_elem = c_elem.find(f"{{{NS_MAIN}}}is")

        formula: str | None = None
        if f_elem is not None:
            ftype = f_elem.attrib.get("t", "")
            si = f_elem.attrib.get("si", "")
            if f_elem.text is not None:
                formula = "=" + f_elem.text.lstrip("=")
                if ftype == "shared" and si:
                    shared_formulas[si] = formula
            elif ftype == "shared" and si in shared_formulas:
                # Marker indicating shared formula child; exact translated formula
                # is read from openpyxl in analyzer/validator when needed.
                formula = f"__SHARED__:{si}"

        value: object = None
        is_error = False
        if ctype == "s" and v_elem is not None and v_elem.text is not None:
            idx = int(v_elem.text)
            value = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
        elif ctype == "inlineStr" and is_elem is not None:
            value = "".join(
                elem.text or ""
                for elem in is_elem.iter()
                if _local_name(elem.tag) == "t"
            )
        elif ctype == "b" and v_elem is not None and v_elem.text is not None:
            value = v_elem.text == "1"
        elif ctype == "e" and v_elem is not None and v_elem.text is not None:
            value = v_elem.text
            is_error = True
        elif ctype == "str" and v_elem is not None:
            value = v_elem.text or ""
        elif v_elem is not None and v_elem.text is not None:
            value = _coerce_numeric_or_str(v_elem.text)

        if isinstance(value, str) and value.strip() in EXCEL_ERROR_TOKENS:
            is_error = True

        cells[coord] = CellSnapshot(
            coordinate=coord,
            value=value,
            formula=formula,
            cell_type=ctype,
            is_error=is_error,
        )
    return cells


def _shared_item_value(elem: ET.Element) -> str:
    tag = _local_name(elem.tag)
    if tag == "s":
        return elem.attrib.get("v", "")
    if tag == "n":
        return elem.attrib.get("v", "")
    if tag == "b":
        return "TRUE" if elem.attrib.get("v") == "1" else "FALSE"
    if tag == "d":
        return elem.attrib.get("v", "")
    if tag == "m":
        return "(blank)"
    if tag == "e":
        return elem.attrib.get("v", "#ERROR")
    return elem.attrib.get("v", "")


def _parse_pivot_tables(
    zf: zipfile.ZipFile,
    sheet_paths: dict[str, str],
) -> tuple[PivotInspection, ...]:
    names = set(zf.namelist())
    sheet_by_pivot: dict[str, str] = {}
    for sheet_name, sheet_part in sheet_paths.items():
        for _rid, (rtype, target) in _read_rels(zf, sheet_part).items():
            if "pivotTable" in rtype or target.startswith("xl/pivotTables/"):
                sheet_by_pivot[target] = sheet_name

    pivots: list[PivotInspection] = []
    for part in sorted(names):
        if not (part.startswith("xl/pivotTables/pivotTable") and part.endswith(".xml")):
            continue

        pt_root = ET.fromstring(zf.read(part))
        pt_name = pt_root.attrib.get("name", posixpath.basename(part))
        location_elem = pt_root.find(f"{{{NS_MAIN}}}location")
        location_ref = location_elem.attrib.get("ref", "") if location_elem is not None else ""

        cache_part = ""
        for _rid, (rtype, target) in _read_rels(zf, part).items():
            if "pivotCacheDefinition" in rtype or "pivotCacheDefinition" in target:
                cache_part = target
                break

        source_sheet = ""
        source_ref = ""
        cache_fields: list[tuple[str, list[str]]] = []
        if cache_part and cache_part in names:
            pc_root = ET.fromstring(zf.read(cache_part))
            cache_src = pc_root.find(f"{{{NS_MAIN}}}cacheSource")
            if cache_src is not None:
                ws_src = cache_src.find(f"{{{NS_MAIN}}}worksheetSource")
                if ws_src is not None:
                    source_sheet = ws_src.attrib.get("sheet", "")
                    source_ref = ws_src.attrib.get("ref", "") or ws_src.attrib.get("name", "")
            cf_container = pc_root.find(f"{{{NS_MAIN}}}cacheFields")
            if cf_container is not None:
                for cf in cf_container.findall(f"{{{NS_MAIN}}}cacheField"):
                    fname = cf.attrib.get("name", "")
                    shared_vals: list[str] = []
                    si_elem = cf.find(f"{{{NS_MAIN}}}sharedItems")
                    if si_elem is not None:
                        for child in si_elem:
                            shared_vals.append(_shared_item_value(child))
                    cache_fields.append((fname, shared_vals))

        # Parse pivotFields
        pivot_fields_data: list[tuple[str, list[str], list[str]]] = []
        pfs = pt_root.find(f"{{{NS_MAIN}}}pivotFields")
        if pfs is not None:
            for idx, pf in enumerate(pfs.findall(f"{{{NS_MAIN}}}pivotField")):
                fname = pf.attrib.get("name") or (
                    cache_fields[idx][0] if idx < len(cache_fields) else f"Field{idx}"
                )
                shared_vals = cache_fields[idx][1] if idx < len(cache_fields) else []
                visible: list[str] = []
                hidden: list[str] = []
                items_elem = pf.find(f"{{{NS_MAIN}}}items")
                if items_elem is not None:
                    for item in items_elem.findall(f"{{{NS_MAIN}}}item"):
                        if item.attrib.get("t"):
                            continue
                        x_str = item.attrib.get("x")
                        if x_str is None:
                            continue
                        x_idx = int(x_str)
                        label = (
                            shared_vals[x_idx]
                            if 0 <= x_idx < len(shared_vals)
                            else f"#{x_idx}"
                        )
                        if item.attrib.get("h") == "1":
                            hidden.append(label)
                        else:
                            visible.append(label)
                pivot_fields_data.append((fname, visible, hidden))

        page_fields: list[PivotPageField] = []
        pg_elem = pt_root.find(f"{{{NS_MAIN}}}pageFields")
        if pg_elem is not None:
            for pg in pg_elem.findall(f"{{{NS_MAIN}}}pageField"):
                fld_idx = int(pg.attrib.get("fld", "-1"))
                item_idx_raw = pg.attrib.get("item")
                fname, visible, hidden = (
                    pivot_fields_data[fld_idx]
                    if 0 <= fld_idx < len(pivot_fields_data)
                    else (pg.attrib.get("name", f"Field{fld_idx}"), [], [])
                )
                selected: str | None = None
                multi = False
                if item_idx_raw is not None and 0 <= fld_idx < len(cache_fields):
                    item_idx = int(item_idx_raw)
                    shared_vals = cache_fields[fld_idx][1]
                    if 0 <= item_idx < len(shared_vals):
                        selected = shared_vals[item_idx]
                elif len(visible) == 1 and hidden:
                    selected = visible[0]
                elif visible and hidden:
                    multi = True
                page_fields.append(
                    PivotPageField(
                        name=fname,
                        selected_item=selected,
                        multiple_items=multi,
                        items=tuple(visible),
                        hidden_items=tuple(hidden),
                    )
                )

        row_fields: list[str] = []
        rf_elem = pt_root.find(f"{{{NS_MAIN}}}rowFields")
        if rf_elem is not None:
            for f in rf_elem.findall(f"{{{NS_MAIN}}}field"):
                x = int(f.attrib.get("x", "-1"))
                if 0 <= x < len(pivot_fields_data):
                    row_fields.append(pivot_fields_data[x][0])
                elif x == -2:
                    row_fields.append("Values")

        col_fields: list[str] = []
        cf_elem = pt_root.find(f"{{{NS_MAIN}}}colFields")
        if cf_elem is not None:
            for f in cf_elem.findall(f"{{{NS_MAIN}}}field"):
                x = int(f.attrib.get("x", "-1"))
                if 0 <= x < len(pivot_fields_data):
                    col_fields.append(pivot_fields_data[x][0])
                elif x == -2:
                    col_fields.append("Values")

        data_fields: list[PivotDataField] = []
        df_elem = pt_root.find(f"{{{NS_MAIN}}}dataFields")
        if df_elem is not None:
            for df in df_elem.findall(f"{{{NS_MAIN}}}dataField"):
                data_fields.append(
                    PivotDataField(
                        name=df.attrib.get("name", ""),
                        subtotal=df.attrib.get("subtotal", "sum"),
                    )
                )

        pivots.append(
            PivotInspection(
                name=pt_name,
                target_sheet=sheet_by_pivot.get(part, ""),
                location_ref=location_ref,
                source_sheet=source_sheet,
                source_ref=source_ref,
                page_fields=tuple(page_fields),
                row_fields=tuple(row_fields),
                col_fields=tuple(col_fields),
                data_fields=tuple(data_fields),
                part_path=part,
                cache_part_path=cache_part,
            )
        )

    return tuple(pivots)


def inspect_workbook_ooxml(path: Path) -> WorkbookInspection:
    """Inspect a workbook strictly at OOXML/ZIP level without executing macros or Excel."""
    digest = sha256_file(path)
    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        return WorkbookInspection(
            path=path,
            sha256=digest,
            is_valid_zip=False,
            is_encrypted=is_ole2_encrypted(path),
            format_supported=False,
            error_message=f"Formato non supportato: '{ext or '(nessuna estensione)'}'.",
        )

    if is_ole2_encrypted(path):
        return WorkbookInspection(
            path=path,
            sha256=digest,
            is_valid_zip=False,
            is_encrypted=True,
            format_supported=True,
            error_message="File protetto da password/crittografia OLE2.",
        )

    try:
        with zipfile.ZipFile(path, "r") as zf:
            namelist = set(zf.namelist())
            if "[Content_Types].xml" not in namelist or "xl/workbook.xml" not in namelist:
                return WorkbookInspection(
                    path=path,
                    sha256=digest,
                    is_valid_zip=False,
                    is_encrypted=False,
                    format_supported=True,
                    error_message=(
                        "Archivio OOXML incompleto: manca [Content_Types].xml o xl/workbook.xml."
                    ),
                )

            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            wb_rels = _read_rels(zf, "xl/workbook.xml")

            sheets: list[str] = []
            sheet_paths: dict[str, str] = {}
            sheets_elem = wb_root.find(f"{{{NS_MAIN}}}sheets")
            if sheets_elem is not None:
                for sh in sheets_elem.findall(f"{{{NS_MAIN}}}sheet"):
                    sname = sh.attrib.get("name", "")
                    rid = sh.attrib.get(f"{{{NS_REL}}}id", "")
                    if sname:
                        sheets.append(sname)
                        if rid in wb_rels:
                            sheet_paths[sname] = wb_rels[rid][1]

            defined_names: dict[str, str] = {}
            dn_elem = wb_root.find(f"{{{NS_MAIN}}}definedNames")
            if dn_elem is not None:
                for dn in dn_elem.findall(f"{{{NS_MAIN}}}definedName"):
                    dname = dn.attrib.get("name", "")
                    if dname:
                        defined_names[dname] = (dn.text or "").strip()

            shared_strings = _parse_shared_strings(zf)
            cells_by_sheet: dict[str, dict[str, CellSnapshot]] = {}
            for sname, spath in sheet_paths.items():
                if spath in namelist:
                    cells_by_sheet[sname] = _parse_sheet_cells(zf.read(spath), shared_strings)
                else:
                    cells_by_sheet[sname] = {}

            external_links = tuple(
                sorted(
                    p
                    for p in namelist
                    if p.startswith("xl/externalLinks/") and p.endswith(".xml")
                )
            )
            chart_parts = tuple(
                sorted(p for p in namelist if p.startswith("xl/charts/") and p.endswith(".xml"))
            )
            drawing_parts = tuple(
                sorted(p for p in namelist if p.startswith("xl/drawings/") and p.endswith(".xml"))
            )
            table_parts = tuple(
                sorted(p for p in namelist if p.startswith("xl/tables/") and p.endswith(".xml"))
            )
            has_vba = "xl/vbaProject.bin" in namelist
            pivots = _parse_pivot_tables(zf, sheet_paths)

            return WorkbookInspection(
                path=path,
                sha256=digest,
                is_valid_zip=True,
                is_encrypted=False,
                format_supported=True,
                sheets=tuple(sheets),
                defined_names=defined_names,
                external_links=external_links,
                chart_parts=chart_parts,
                drawing_parts=drawing_parts,
                table_parts=table_parts,
                has_vba_macros=has_vba,
                pivots=pivots,
                cells=cells_by_sheet,
            )
    except (zipfile.BadZipFile, ET.ParseError, OSError, ValueError) as exc:
        return WorkbookInspection(
            path=path,
            sha256=digest,
            is_valid_zip=False,
            is_encrypted=False,
            format_supported=True,
            error_message=f"Workbook corrotto o XML non valido: {exc}",
        )
