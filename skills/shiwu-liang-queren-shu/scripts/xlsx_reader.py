"""Read saved XLSX facts using only the standard library; never recalculate.

Numeric values and numeric formula caches are Decimal-normalized strings (not
floats). Excel serial dates remain exact strings, explicitly marked ``date``
with ``date_storage`` and ``date_system`` metadata. No display formatting,
date-to-quantity conversion, model input, or merged-cell value fill is used.
``formula_cache_present`` distinguishes missing caches from cached zero and
cached empty text. Formula text is the literal OOXML expression; shared-formula
followers retain their empty expression plus the master's separate metadata.
"""

from copy import deepcopy
from decimal import Decimal, InvalidOperation
import hashlib
from io import BytesIO
from pathlib import Path
import posixpath
import re
from urllib.parse import unquote, urlsplit
import xml.etree.ElementTree as ET
import zipfile


class XlsxReadError(ValueError):
    """The input is not a supported, readable XLSX package."""


_MAX_ROW = 1048576
_MAX_COL = 16384
_ADDRESS = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_NUMERIC = re.compile(r"^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?$")
_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")
_DATE_IDS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))
_BUILTIN_FORMATS = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _children(node, name):
    return [c for c in node if _local(c.tag) == name] if node is not None else []


def _child(node, name):
    return next(iter(_children(node, name)), None)


def _attr(node, name):
    return next((v for k, v in node.attrib.items() if _local(k) == name), None)


def _decode_text(value):
    # Single pass: _x005F_x0041_ denotes the literal string _x0041_.
    value = _ESCAPE.sub(lambda m: chr(int(m.group(1), 16)), value)
    return value.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "surrogatepass")


def _rich_text(node):
    def walk(el):
        if _local(el.tag) in {"rPh", "phoneticPr"}:
            return ""
        if _local(el.tag) == "t":
            return el.text or ""
        return "".join(walk(c) for c in el)
    return _decode_text(walk(node))


def _address(value):
    value = str(value).upper()
    match = _ADDRESS.fullmatch(value)
    if not match:
        raise XlsxReadError(f"Invalid cell address: {value!r}")
    value = match.group(1) + match.group(2)
    col = 0
    for ch in match.group(1):
        col = col * 26 + ord(ch) - 64
    row = int(match.group(2))
    if row > _MAX_ROW or col > _MAX_COL:
        raise XlsxReadError(f"Cell address outside XLSX bounds: {value}")
    return value, row, col


def _column_name(col):
    letters = []
    while col:
        col, rem = divmod(col - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _range(value):
    parts = value.split(":")
    if len(parts) not in {1, 2}:
        raise XlsxReadError(f"Invalid cell range: {value!r}")
    first, r1, c1 = _address(parts[0])
    last, r2, c2 = _address(parts[-1])
    if r2 < r1 or c2 < c1:
        raise XlsxReadError(f"Reversed cell range: {value!r}")
    return f"{first}:{last}" if len(parts) == 2 else first, first, r1, c1, r2, c2


def _resolve_part(source, target):
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or uri.query or uri.fragment:
        raise XlsxReadError(f"Unsupported internal relationship target: {target!r}")
    target = unquote(uri.path)
    if "\\" in target:
        raise XlsxReadError("Backslash in package relationship target")
    path = target.lstrip("/") if target.startswith("/") else posixpath.join(posixpath.dirname(source), target)
    stack = []
    for part in path.split("/"):
        if part in {"", "."}:
            continue
        if part == "..":
            if not stack:
                raise XlsxReadError("Relationship escapes the package root")
            stack.pop()
        else:
            stack.append(part)
    if not stack:
        raise XlsxReadError("Empty package relationship target")
    return "/".join(stack)


def _read_xml(archive, part):
    try:
        return ET.fromstring(archive.read(part))
    except (KeyError, ET.ParseError, RuntimeError, zipfile.BadZipFile) as exc:
        raise XlsxReadError(f"Cannot read XML part {part}: {exc}") from exc


def _relationships(archive, source):
    part = (posixpath.join(posixpath.dirname(source), "_rels", posixpath.basename(source) + ".rels")
            if source else "_rels/.rels")
    if part not in archive.namelist():
        return {}
    result = {}
    for rel in _read_xml(archive, part):
        if _local(rel.tag) != "Relationship":
            continue
        identity = rel.get("Id")
        if not identity or identity in result:
            raise XlsxReadError(f"Missing or duplicate relationship ID in {part}")
        result[identity] = {"type": rel.get("Type", ""), "target": rel.get("Target", ""),
                            "external": rel.get("TargetMode", "").lower() == "external"}
    return result


def _related_part(rels, source, suffix, required=False):
    matches = [r for r in rels.values() if r["type"].endswith("/" + suffix)]
    if not matches:
        if required:
            raise XlsxReadError(f"Missing {suffix} relationship")
        return None
    if len(matches) != 1 or matches[0]["external"]:
        raise XlsxReadError(f"Invalid {suffix} relationship")
    return _resolve_part(source, matches[0]["target"])


def _issue(inventory, code, message, sheet=None, cell=None, part=None, severity="warning"):
    inventory["issues"].append({"code": code, "message": message, "severity": severity,
                                "sheet": sheet, "cell": cell, "part": part,
                                "location": {"sheet": sheet, "cell": cell, "part": part}})


def _styles(archive, part):
    if not part:
        return [{"num_fmt_id": 0, "number_format": "General", "builtin_date": False}]
    root = _read_xml(archive, part)
    custom = {int(n.get("numFmtId")): n.get("formatCode", "") for n in _children(_child(root, "numFmts"), "numFmt")}
    bases = _children(_child(root, "cellStyleXfs"), "xf")
    result = []
    for xf in _children(_child(root, "cellXfs"), "xf"):
        fmt = xf.get("numFmtId")
        if fmt is None:
            base = int(xf.get("xfId", "0"))
            fmt = bases[base].get("numFmtId", "0") if base < len(bases) else "0"
        identity = int(fmt)
        result.append({"num_fmt_id": identity,
                       "number_format": custom.get(identity, _BUILTIN_FORMATS.get(identity, f"builtin:{identity}")),
                       "builtin_date": identity in _DATE_IDS and identity not in custom})
    return result or [{"num_fmt_id": 0, "number_format": "General", "builtin_date": False}]


def _format_sections(code):
    sections, buf = [], []
    quote = False
    escaped = False
    for ch in code:
        if escaped:
            buf.append(ch)
            escaped = False
        elif ch == "\\":
            buf.append(ch)
            escaped = True
        elif ch == '"':
            quote = not quote
            buf.append(ch)
        elif ch == ";" and not quote:
            sections.append("".join(buf)); buf = []
        else:
            buf.append(ch)
    return sections + ["".join(buf)]


def _date_format(style, number):
    if style["builtin_date"]:
        return True, "duration" if style["num_fmt_id"] == 46 else "date_or_time"
    sections = _format_sections(style["number_format"])
    conditions = [re.search(r"\[(<=|>=|<>|=|<|>)(-?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?)\]", x) for x in sections[:3]]
    if any(conditions):
        selected = ""
        for section, cond in zip(sections[:3], conditions):
            if cond is None:
                selected = section; break
            op, val = cond.groups(); val = Decimal(val)
            if {"<": number < val, ">": number > val, "<=": number <= val,
                ">=": number >= val, "=": number == val, "<>": number != val}[op]:
                selected = section; break
    else:
        selected = sections[0] if number > 0 or len(sections) == 1 else sections[1 if number < 0 or len(sections) < 3 else 2]
    # Ignore escaped literals, quoted text, colors, conditions and locale IDs.
    clean = re.sub(r'"(?:[^"]|"")*"|\\.|_.|\*.', "", selected)
    elapsed = bool(re.search(r"\[(?:h+|m+|s+)\]", clean, re.I))
    clean = re.sub(r"\[[^\]]*\]", "", clean)
    return elapsed or bool(re.search(r"[ymdhs]", clean, re.I)), "duration" if elapsed else "date_or_time"


def _number(raw):
    if not _NUMERIC.fullmatch(raw.strip()):
        raise XlsxReadError(f"Invalid numeric value: {raw!r}")
    try:
        val = Decimal(raw.strip())
    except (InvalidOperation, ValueError) as exc:
        raise XlsxReadError(f"Invalid numeric value: {raw!r}") from exc
    if not val.is_finite() or abs(val.adjusted()) > 10000 or len(val.as_tuple().digits) > 10000:
        raise XlsxReadError("Invalid or excessive numeric value")
    return format(val, "f"), val


def _blank(address, present=False, number_format="General"):
    return {"address": address, "value": None, "data_type": "blank", "formula": None,
            "cached_value": None, "number_format": number_format, "merge_anchor": None,
            "present": present, "raw_value": None, "formula_cache_present": False,
            "formula_cache_status": "not_formula"}


def _effective_style(sheet, row, col, explicit=None):
    if explicit is not None:
        return int(explicit)
    if str(row) in sheet["row_styles"]:
        return sheet["row_styles"][str(row)]
    for band in reversed(sheet["column_styles"]):
        if band["min"] <= col <= band["max"]:
            return band["style"]
    return 0


def _merge_metadata(record, merges, row, col):
    for ref in merges:
        _, anchor, r1, c1, r2, c2 = _range(ref)
        if r1 <= row <= r2 and c1 <= col <= c2:
            record["merge_range"] = ref
            record["is_merge_anchor"] = (row, col) == (r1, c1)
            record["merge_anchor"] = None if record["is_merge_anchor"] else anchor
            break


def _read_cell(cell, address, sheet, inventory, strings, styles, date_system):
    _, row, col = _address(address)
    style_index = _effective_style(sheet, row, col, cell.get("s"))
    if style_index < 0 or style_index >= len(styles):
        raise XlsxReadError(f"Invalid style index at {sheet['name']}!{address}: {style_index}")
    style = styles[style_index]
    rec = _blank(address, True, style["number_format"])
    rec.update(style_index=style_index, num_fmt_id=style["num_fmt_id"], source_data_type=cell.get("t", "n"))
    value_node = _child(cell, "v")
    raw = value_node.text if value_node is not None else None
    rec["raw_value"] = raw
    formula_node = _child(cell, "f")
    is_formula = formula_node is not None
    if is_formula:
        rec["formula"] = formula_node.text or ""
        rec["formula_attributes"] = dict(formula_node.attrib)
    kind = cell.get("t", "n")
    cache_present = value_node is not None and (raw is not None or kind == "str")
    rec["formula_cache_present"] = is_formula and cache_present
    if is_formula and not cache_present:
        rec["formula_cache_status"] = "missing" if value_node is None else "empty_numeric_cache"
        _issue(inventory, "formula_missing_cache", "Formula has no readable saved cache; no recalculation performed.", sheet["name"], address, sheet["part"])
        return rec
    if is_formula:
        rec["formula_cache_status"] = "present"
    try:
        if kind == "inlineStr":
            inline = _child(cell, "is")
            if inline is not None:
                rec.update(value=_rich_text(inline), data_type="text")
        elif kind == "s":
            if raw is None:
                if value_node is not None:
                    raise XlsxReadError("Empty shared-string index")
            else:
                idx = int(raw)
                if idx < 0 or idx >= len(strings):
                    raise XlsxReadError(f"Shared-string index out of bounds: {idx}")
                rec.update(value=strings[idx], data_type="text")
        elif kind == "str":
            if value_node is not None:
                rec.update(value=_decode_text(raw or ""), data_type="text")
        elif kind == "b":
            if raw is not None:
                if raw not in {"0", "1", "true", "false"}:
                    raise XlsxReadError(f"Invalid boolean value: {raw!r}")
                rec.update(value="true" if raw in {"1", "true"} else "false", data_type="boolean")
        elif kind == "e":
            if raw is not None:
                rec.update(value=raw, data_type="error")
                _issue(inventory, "cell_error", f"Saved Excel error: {raw}", sheet["name"], address, sheet["part"], "error")
        elif kind == "d":
            if raw is not None:
                rec.update(value=raw, data_type="date", date_storage="iso8601", date_system=None)
        elif kind == "n":
            if raw is not None:
                text, dec = _number(raw)
                date, date_kind = _date_format(style, dec)
                rec.update(value=text, data_type="date" if date else "number")
                if date:
                    rec.update(date_storage="excel_serial", date_system=date_system, date_serial=text, date_kind=date_kind)
        else:
            raise XlsxReadError(f"Unsupported cell type: {kind}")
    except (XlsxReadError, ValueError) as exc:
        rec.update(value=raw, data_type="error", read_error=str(exc))
        _issue(inventory, "cell_parse_error", str(exc), sheet["name"], address, sheet["part"], "error")
    if is_formula:
        rec["cached_value"] = rec["value"]
    return rec


def inspect_xlsx(path):
    """Return a JSON-serializable inventory of the bytes actually saved in XLSX.

    Raises XlsxReadError for legacy XLS, invalid packages, and unreadable critical
    parts. Cell-local missing caches/errors are reported at their locations and
    do not make unrelated mapped fields fatal. Numeric dates preserve their
    serial value; consumers must check data_type before accepting quantities.
    """
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() != ".xlsx":
        raise XlsxReadError("Only .xlsx is supported; legacy .xls must be converted explicitly.")
    payload = path.read_bytes()
    inventory = {"path": str(path), "sha256": hashlib.sha256(payload).hexdigest(), "sheets": [], "issues": []}
    try:
        archive = zipfile.ZipFile(BytesIO(payload))
    except zipfile.BadZipFile as exc:
        raise XlsxReadError("Input is not an OOXML ZIP package") from exc
    with archive:
        members = archive.namelist()
        if len(members) != len(set(members)):
            raise XlsxReadError("Duplicate ZIP package part names are ambiguous")
        if "[Content_Types].xml" not in members:
            raise XlsxReadError("Missing OOXML content types")
        workbook_part = _related_part(_relationships(archive, ""), "", "officeDocument", required=True)
        workbook = _read_xml(archive, workbook_part)
        if _local(workbook.tag) != "workbook":
            raise XlsxReadError("Office document part is not a spreadsheet workbook")
        workbook_rels = _relationships(archive, workbook_part)
        strings_part = _related_part(workbook_rels, workbook_part, "sharedStrings")
        strings = [_rich_text(si) for si in _children(_read_xml(archive, strings_part), "si")] if strings_part else []
        styles_part = _related_part(workbook_rels, workbook_part, "styles")
        try:
            styles = _styles(archive, styles_part)
        except (TypeError, ValueError) as exc:
            raise XlsxReadError(f"Invalid stylesheet: {exc}") from exc
        props = _child(workbook, "workbookPr")
        date_system = "1904" if props is not None and props.get("date1904", "0").lower() in {"1", "true"} else "1900"
        inventory.update(date_system=date_system, workbook_part=workbook_part, styles=styles)
        names = set()
        for index, ws in enumerate(_children(_child(workbook, "sheets"), "sheet"), 1):
            name = ws.get("name")
            if not name or name.casefold() in names:
                raise XlsxReadError("Missing or duplicate sheet name")
            names.add(name.casefold())
            rel = workbook_rels.get(_attr(ws, "id"))
            if not rel or rel["external"] or not rel["type"].endswith("/worksheet"):
                raise XlsxReadError(f"Unsupported or missing worksheet relationship: {name}")
            part = _resolve_part(workbook_part, rel["target"])
            root = _read_xml(archive, part)
            if _local(root.tag) != "worksheet":
                raise XlsxReadError(f"Worksheet part has an invalid XML root: {part}")
            sheet = {"name": name, "index": index, "sheet_id": ws.get("sheetId"), "state": ws.get("state", "visible"),
                     "part": part, "max_row": 0, "max_column": 0, "cells": {}, "merges": [],
                     "column_styles": [], "row_styles": {}}
            inventory["sheets"].append(sheet)
            dimension = _child(root, "dimension")
            if dimension is not None and dimension.get("ref"):
                ref, _, _, _, r2, c2 = _range(dimension.get("ref"))
                sheet.update(dimension=ref, max_row=r2, max_column=c2)
            for band in _children(_child(root, "cols"), "col"):
                if band.get("style") is not None:
                    sheet["column_styles"].append({"min": int(band.get("min")), "max": int(band.get("max")), "style": int(band.get("style"))})
            for merge in _children(_child(root, "mergeCells"), "mergeCell"):
                ref, _, _, _, r2, c2 = _range(merge.get("ref", ""))
                sheet["merges"].append(ref)
                sheet["max_row"] = max(sheet["max_row"], r2)
                sheet["max_column"] = max(sheet["max_column"], c2)
            previous_row = 0
            shared_formulas = {}
            for row_node in _children(_child(root, "sheetData"), "row"):
                row_no = int(row_node.get("r", previous_row + 1))
                if not 1 <= row_no <= _MAX_ROW:
                    raise XlsxReadError(f"Invalid row number in {name}: {row_no}")
                previous_row = row_no
                sheet["max_row"] = max(sheet["max_row"], row_no)
                if row_node.get("s") is not None and row_node.get("customFormat", "0").lower() in {"1", "true"}:
                    sheet["row_styles"][str(row_no)] = int(row_node.get("s"))
                previous_col = 0
                for cell in _children(row_node, "c"):
                    address, actual_row, col = _address(cell.get("r", f"{_column_name(previous_col + 1)}{row_no}"))
                    if actual_row != row_no or address in sheet["cells"]:
                        raise XlsxReadError(f"Duplicate or inconsistent cell coordinate in {name}: {address}")
                    previous_col = col
                    rec = _read_cell(cell, address, sheet, inventory, strings, styles, date_system)
                    _merge_metadata(rec, sheet["merges"], actual_row, col)
                    sheet["cells"][address] = rec
                    sheet["max_column"] = max(sheet["max_column"], col)
                    attrs = rec.get("formula_attributes", {})
                    if attrs.get("t") == "shared" and rec["formula"]:
                        shared_formulas[attrs.get("si")] = {"anchor": address, "formula": rec["formula"], "ref": attrs.get("ref")}
            for rec in sheet["cells"].values():
                attrs = rec.get("formula_attributes", {})
                if attrs.get("t") == "shared":
                    master = shared_formulas.get(attrs.get("si"))
                    rec["shared_formula"] = dict(master) if master else None
                    if master is None:
                        _issue(inventory, "missing_shared_formula_master", "Shared formula has no saved master expression.", name, rec["address"], part)
    return inventory


def get_cell(inventory, sheet_name, address):
    """Return a copied saved cell or explicit blank; never fill merged values.

    A merge anchor has merge_anchor=None and is_merge_anchor=True. A covered
    cell has merge_anchor='A1', even when physically absent from sheetData.
    Unknown sheet names and invalid addresses raise instead of returning blank.
    """
    normalized, row, col = _address(address)
    sheet = next((s for s in inventory["sheets"] if s["name"] == sheet_name), None)
    if sheet is None:
        raise KeyError(f"Unknown worksheet: {sheet_name!r}")
    if normalized in sheet["cells"]:
        return deepcopy(sheet["cells"][normalized])
    style_index = _effective_style(sheet, row, col)
    styles = inventory.get("styles", [{"number_format": "General"}])
    if style_index < 0 or style_index >= len(styles):
        raise XlsxReadError(f"Invalid inherited style index at {sheet_name}!{normalized}")
    rec = _blank(normalized, number_format=styles[style_index]["number_format"])
    _merge_metadata(rec, sheet["merges"], row, col)
    return rec
