#!/usr/bin/env python3
"""Read actual DOCX/XLSX files using a reviewed layout, without a quantity model.

The layout supplies locations and identity metadata, never observed field values.
Only the Python standard library is required. See references/readback.md.
"""
from __future__ import annotations

import argparse
import ast
from collections import Counter
from decimal import Decimal, InvalidOperation, localcontext
import hashlib
import json
from pathlib import Path
import re
import sys

from docx_reader import inspect_docx
from xlsx_reader import inspect_xlsx, get_cell
from reconcile import ValidationError, OutputConflict, load_json, protect_inputs, require

LAYOUT_SCHEMA = "physical-materials-layout/1"
START = r"(?m)^[ \t]*名称\s*[：:]"
QUANTITY = r"(?:数量|测算量|甲方实发量|甲方收货量)\s*[：:]\s*(?P<qty>[0-9]+(?:\.[0-9]+)?)?\s*(?P<unit>[^\s\d.:：][^\r\n]*?)\s*$"
MATERIAL_FIELDS = {
    "name": {"pattern": r"(?s)^名称\s*[：:]\s*(.*?)\s*(?=\n\s*规格\s*[：:])"},
    "spec": {"pattern": r"(?s)规格\s*[：:]\s*(.*?)\s*(?=\n\s*(?:数量|测算量|甲方实发量|甲方收货量)\s*[：:])", "nullable": True},
    "qty": {"pattern": QUANTITY, "group": "qty", "nullable": True},
    "unit": {"pattern": QUANTITY, "group": "unit"},
}
WORK_FIELDS = {
    "name": {"pattern": r"^([^\r\n]+)"},
    "qty": {"pattern": QUANTITY, "group": "qty", "nullable": True},
    "unit": {"pattern": QUANTITY, "group": "unit"},
}


def normalize(value, mode="compact"):
    if value is None:
        return None
    require(isinstance(value, str), "field value must be text or null")
    require(mode in ("strip", "compact", "collapse_whitespace"), "unsupported text normalization")
    if mode == "compact":
        return re.sub(r"\s+", "", value)
    if mode == "collapse_whitespace":
        return " ".join(value.split())
    return value.strip()


def select(raw, rule, label, numeric=False, default=None):
    """Extract a captured string. No constants/default values/expected values."""
    rule = default if rule is None else rule
    require(isinstance(rule, dict), label + ": expected selector object")
    require(set(rule) <= {"pattern", "group", "match", "nullable", "normalize", "column"},
            label + ": unsupported selector key (literal values are forbidden)")
    text = "" if raw is None else raw
    require(isinstance(text, str), label + ": raw value is not text")
    selected, span = text, [0, len(text)]
    if "pattern" in rule:
        try:
            matches = list(re.finditer(rule["pattern"], text))
            index = rule.get("match")
            if index is None:
                require(len(matches) == 1, f"{label}: pattern matched {len(matches)} times, expected exactly one")
                match = matches[0]
            else:
                require(type(index) is int and 1 <= index <= len(matches), label + ": invalid match index")
                match = matches[index - 1]
            group = rule.get("group", 1)
            selected = match.group(group)
            span = list(match.span(group))
        except (re.error, IndexError, KeyError, TypeError) as exc:
            raise ValidationError(f"{label}: invalid selector: {exc}") from exc
    if selected is None or selected.strip() == "":
        require(rule.get("nullable") is True, label + ": unexpectedly blank field")
        value = None
    elif numeric:
        cleaned = selected.strip()
        require(bool(re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", cleaned)), label + ": invalid decimal quantity")
        value = cleaned
    else:
        value = normalize(selected, rule.get("normalize", "strip"))
    return value, {"raw": raw, "captured": selected, "span": span, "selector": rule}


def word_cell(inventory, source):
    require(isinstance(source, dict), "Word source must be an object")
    if "paragraph" in source:
        require(set(source) == {"paragraph"}, "paragraph source cannot also select a table")
        index = source["paragraph"]
        require(type(index) is int and 1 <= index <= len(inventory["body_paragraphs"]), "Word paragraph out of range")
        item = inventory["body_paragraphs"][index - 1]
        return item["text"] if isinstance(item, dict) else item
    require(set(source) == {"table", "row", "cell"}, "Word source requires physical table/row/cell")
    try:
        indexes = [source[x] for x in ("table", "row", "cell")]
        require(all(type(x) is int and x >= 1 for x in indexes), "Word indices start at 1")
        table = inventory["tables"][indexes[0] - 1]
        row = table["rows"][indexes[1] - 1]
        cell = row["cells"][indexes[2] - 1]
    except IndexError as exc:
        raise ValidationError(f"Word location does not exist: {source}") from exc
    require(cell.get("vmerge") != "continue", f"Word location is a merged continuation, not an independent value: {source}")
    return cell["text"]


def location_key(source):
    return tuple(source.get(x) for x in ("table", "row", "cell"))


def split_materials(text, start_pattern):
    starts = list(re.finditer(start_pattern, text))
    if not starts:
        return []
    require(not text[:starts[0].start()].strip(), "unparsed text before first material name")
    return [text[m.start():(starts[i + 1].start() if i + 1 < len(starts) else len(text))].strip()
            for i, m in enumerate(starts)]


def extract_word(inventory, config, evidence):
    require(not inventory.get("issues"), "DOCX inspection issues need resolution: " + json.dumps(inventory.get("issues"), ensure_ascii=False))
    table_rules = config.get("tables")
    require(isinstance(table_rules, list) and table_rules, "Word table coverage rules required")
    require(Counter(x.get("table") for x in table_rules) == Counter(x["index"] for x in inventory["tables"]),
            "all actual Word tables must have exactly one coverage rule")
    starts = config.get("material_start_pattern", START)
    qty_pattern = config.get("work_quantity_pattern", r"(?:数量|测算量)\s*[：:]")
    scanned_works, scanned_materials = [], []
    for rule in table_rules:
        table = inventory["tables"][rule["table"] - 1]
        for row in table["rows"]:
            for role, column in (("work", rule["work_cell"]), ("material", rule["material_cell"])):
                require(type(column) is int and column >= 1, "physical cell number must be positive")
                if len(row["cells"]) < column:
                    continue  # horizontally merged title/signature rows
                cell = row["cells"][column - 1]
                if cell.get("vmerge") == "continue":
                    require(not cell["text"].strip(), "merged continuation contains text that cannot be ignored")
                    continue
                loc = (rule["table"], row["index"], column)
                if role == "work":
                    occurrences = len(list(re.finditer(qty_pattern, cell["text"])))
                    require(occurrences <= 1, f"multiple work quantities at {loc}")
                    if occurrences:
                        scanned_works.append(loc)
                else:
                    blocks = split_materials(cell["text"], starts)
                    for n in range(1, len(blocks) + 1):
                        scanned_materials.append((*loc, n))
                    require(blocks or not re.search(qty_pattern, cell["text"]), f"material quantity without a material name at {loc}")
    works, materials, mapped_works, mapped_materials = [], [], [], []
    for role, records, defaults in (("works", config.get("works"), WORK_FIELDS), ("materials", config.get("materials"), MATERIAL_FIELDS)):
        require(isinstance(records, list), "Word " + role + " mapping must be an array")
        ids = set()
        for record in records:
            identity = record.get("id")
            require(isinstance(identity, str) and identity and identity not in ids, role + ": missing/duplicate id")
            ids.add(identity)
            source = record["source"]
            raw = word_cell(inventory, source)
            source_text = raw
            if role == "materials":
                blocks = split_materials(raw, starts)
                block = record.get("block")
                require(type(block) is int and 1 <= block <= len(blocks), f"material block not found: {identity}")
                raw = blocks[block - 1]
                mapped_materials.append((*location_key(source), block))
            else:
                mapped_works.append(location_key(source))
            result = {"id": identity, "text": source_text}
            rules = dict(defaults)
            rules.update(config.get("material_fields" if role == "materials" else "work_fields", {}))
            rules.update(record.get("fields", {}))
            for field in defaults:
                value, trace = select(raw, rules[field], f"Word {identity}.{field}", numeric=field == "qty")
                result[field] = value
                evidence.append({"role": "confirmation", "record": identity, "field": field,
                                 "source": source, "block": record.get("block"), **trace})
            if role == "materials":
                for field in ("work_ids", "kind", "scope_key"):
                    require(field in record, "material identity metadata missing: " + field)
                    result[field] = record[field]
                materials.append(result)
            else:
                works.append(result)
    require(Counter(mapped_works) == Counter(scanned_works), "Word coverage mismatch: missing, duplicate, or extra work rows")
    require(Counter(mapped_materials) == Counter(scanned_materials), "Word coverage mismatch: missing, duplicate, or extra material blocks")
    dates, blanks = {}, {}
    for category, destination in (("date_fields", dates), ("blank_fields", blanks)):
        for record in config.get(category, []):
            identity = record["id"]
            require(identity not in destination, "duplicate blank/date field id")
            raw = word_cell(inventory, record["source"])
            value, trace = select(raw, record.get("selector", {"nullable": True}), "Word " + identity)
            destination[identity] = value
            evidence.append({"role": "confirmation", "record": identity, "field": category, "source": record["source"], **trace})
            if category == "blank_fields":
                require(value is None or not value.strip(), "Word signature/blank field is not empty: " + identity)
    return {"works": works, "materials": materials, "date_fields": dates, "blank_fields": blanks}, {
        "work_rows": len(scanned_works), "material_blocks": len(scanned_materials),
        "blank_fields": len(blanks), "date_fields": len(dates), "all_tables_scanned": True}


CELL_REF = re.compile(r"\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)\Z")


def checked_cell(inventory, sheet, address):
    issues = [x for x in inventory.get("issues", [])
              if x.get("sheet") in (None, sheet) and x.get("cell") in (None, address)]
    require(not issues, f"XLSX issue at {sheet}!{address}: " + json.dumps(issues, ensure_ascii=False))
    cell = get_cell(inventory, sheet, address)
    require(not cell.get("merge_anchor"), f"checked cell is a merge continuation: {sheet}!{address}")
    return cell


def formula_value(inventory, sheet, address, stack=None):
    """Evaluate local + - * / expressions independently of the formula cache."""
    stack = set() if stack is None else stack
    require(address not in stack, "circular formula reference: " + address)
    cell = checked_cell(inventory, sheet, address)
    require(cell["data_type"] == "number", f"formula input is not a known numeric cell: {sheet}!{address}")
    value = Decimal(cell["value"])
    formula = cell.get("formula")
    if formula is None:
        return value
    require(cell.get("formula_cache_present", cell.get("cached_value") is not None), f"formula has no cached result: {address}; recalculate and save the workbook")
    formula = formula.lstrip("=")
    require(not re.search(r"[!:,\[\]]", formula), f"unsupported formula (only local arithmetic): {address}={formula}")
    tokens = {}
    def replace_ref(match):
        ref = match.group(0).replace("$", "").upper()
        name = "cell_" + str(len(tokens))
        tokens[name] = formula_value(inventory, sheet, ref, stack | {address})
        return name
    expression = re.sub(r"(?<![A-Za-z_])\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?![A-Za-z_0-9])", replace_ref, formula)
    try:
        node = ast.parse(expression, mode="eval").body
    except SyntaxError as exc:
        raise ValidationError(f"unsupported formula: {address}={formula}") from exc
    def evaluate(item):
        if isinstance(item, ast.Name) and item.id in tokens:
            return tokens[item.id]
        if isinstance(item, ast.Constant) and type(item.value) in (int, float):
            return Decimal(ast.get_source_segment(expression, item))
        if isinstance(item, ast.UnaryOp) and isinstance(item.op, (ast.UAdd, ast.USub)):
            return evaluate(item.operand) * (-1 if isinstance(item.op, ast.USub) else 1)
        if isinstance(item, ast.BinOp) and isinstance(item.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            left, right = evaluate(item.left), evaluate(item.right)
            if isinstance(item.op, ast.Add): return left + right
            if isinstance(item.op, ast.Sub): return left - right
            if isinstance(item.op, ast.Mult): return left * right
            require(right != 0, "division by zero in formula")
            return left / right
        raise ValidationError(f"unsupported formula: {address}={formula}")
    with localcontext() as context:
        context.prec = 50
        actual = evaluate(node)
    require(actual == value, f"stale or wrong formula cache: {sheet}!{address}: cached {value}, calculated {actual}")
    return actual


def extract_excel(inventory, config, evidence):
    sheet = config["sheet"]
    matches = [x for x in inventory["sheets"] if x["name"] == sheet]
    require(len(matches) == 1, "ledger sheet not found: " + sheet)
    fields = config["fields"]
    required = ("name", "spec", "unit", "in_qty", "out_qty", "in_date", "out_date")
    require(all(x in fields for x in required), "ledger field mapping incomplete")
    require(type(config.get("first_data_row")) is int and config["first_data_row"] >= 1, "ledger first_data_row required")
    skipped = config.get("skip_rows", {})
    require(isinstance(skipped, dict) and all(str(k).isdigit() and isinstance(v, str) and v.strip() for k, v in skipped.items()), "skip_rows requires a reason for each row")
    scope = config.get("scope_key")
    row_scopes = config.get("row_scopes", {})
    require(isinstance(scope, str) and scope, "ledger scope_key required")
    blank_columns = config.get("blank_columns", [])
    columns = set(blank_columns)
    for rule in fields.values():
        require(isinstance(rule, dict), "ledger field selectors must be objects")
        column = rule.get("column")
        require(isinstance(column, str) and bool(re.fullmatch(r"[A-Z]{1,3}", column)), "ledger column must be A1-style letters")
        columns.add(column)
    require(all(isinstance(x, str) and re.fullmatch(r"[A-Z]{1,3}", x) for x in blank_columns), "invalid blank column")
    rows, formula_checks = [], []
    for row_num in range(config["first_data_row"], matches[0]["max_row"] + 1):
        if str(row_num) in skipped:
            continue
        selected_cells = {column: checked_cell(inventory, sheet, f"{column}{row_num}") for column in columns}
        active = any(c.get("value") not in (None, "") or c.get("formula") is not None for c in selected_cells.values())
        if not active:
            continue
        record = {"scope_key": row_scopes.get(str(row_num), scope), "source_row": row_num}
        for field, rule in fields.items():
            address = f"{rule['column']}{row_num}"
            cell = selected_cells[rule["column"]]
            require(not cell.get("merge_anchor") or cell["merge_anchor"] == address, f"mapped cell is a merge continuation: {sheet}!{address}")
            require(cell["data_type"] != "error", f"Excel error in {sheet}!{address}: {cell.get('value')}")
            numeric = field in ("in_qty", "out_qty", "balance", "opening_qty")
            if cell.get("formula") is not None:
                require(numeric, f"formula in a nonnumeric field: {sheet}!{address}")
                calculated = formula_value(inventory, sheet, address)
                formula_checks.append({"cell": address, "formula": cell["formula"], "calculated": format(calculated, "f")})
            if numeric:
                require(cell["data_type"] in ("number", "blank"), f"quantity must be a numeric Excel cell, not text/date: {sheet}!{address}")
            raw = cell.get("value")
            if field in ("in_date", "out_date"):
                value, trace = raw, {"raw": raw, "captured": raw, "selector": rule}
            else:
                value, trace = select(raw, rule, f"Excel {sheet}!{address}.{field}", numeric=numeric)
            record[field] = value
            evidence.append({"role": "ledger", "record": row_num, "field": field, "source": {"sheet": sheet, "cell": address},
                             "data_type": cell["data_type"], "formula": cell.get("formula"), "cached_value": cell.get("cached_value"), **trace})
        for column in blank_columns:
            cell = selected_cells[column]
            require(cell.get("value") in (None, "") and cell.get("formula") is None, f"Excel confirmation/signature field is not empty: {sheet}!{column}{row_num}")
            evidence.append({"role": "ledger", "record": row_num, "field": "blank", "source": {"sheet": sheet, "cell": f"{column}{row_num}"}, "raw": cell.get("value")})
        if "balance" in fields:
            opening = record.get("opening_qty")
            if "opening_qty" not in fields:
                require(config.get("zero_opening_authorized") is True, "balance check needs opening_qty column or explicit zero opening basis")
                opening = "0"
            if any(x is None for x in (record["in_qty"], record["out_qty"], opening)):
                require(record["balance"] is None, "unknown quantities cannot produce a known balance")
            else:
                expected = Decimal(opening) + Decimal(record["in_qty"]) - Decimal(record["out_qty"])
                require(record["balance"] is not None and Decimal(record["balance"]) == expected, f"wrong balance at row {row_num}")
        rows.append(record)
    return {"rows": rows}, {"sheet": sheet, "rows": len(rows), "scanned_through_row": matches[0]["max_row"],
                            "skipped_rows": skipped, "formula_checks": formula_checks, "balance_checked": "balance" in fields,
                            "blank_columns": blank_columns,
                            "inspection_issues": inventory.get("issues", [])}


def inspect_files(word, excel):
    return {"schema_version": "physical-materials-inventory/1", "word": inspect_docx(word), "excel": inspect_xlsx(excel)}


def extract_files(word, excel, layout_path):
    """The model is intentionally not an argument of this function."""
    layout = load_json(layout_path)
    require(layout.get("schema_version") == LAYOUT_SCHEMA, "unsupported layout schema")
    normalization = layout.get("text_normalization", "strip")
    normalize("test", normalization)
    inventory = inspect_files(word, excel)
    evidence = []
    confirmation, wc = extract_word(inventory["word"], layout["word"], evidence)
    ledger, ec = extract_excel(inventory["excel"], layout["ledger"], evidence)
    for part, records in (("works", confirmation["works"]), ("materials", confirmation["materials"]), ("ledger", ledger["rows"])):
        for record in records:
            for field in ("name", "spec", "unit"):
                if field in record:
                    record[field] = normalize(record[field], normalization)
                    if field == "spec" and record[field] == "": record[field] = None
    return {"schema_version": "physical-materials-readback/1",
            "extraction": {"independent": True, "method": "readback.py: actual OOXML cells; no model input",
                           "reader": "physical-materials-office/1", "text_normalization": normalization,
                           "layout": {"path": str(Path(layout_path).resolve()), "sha256": hashlib.sha256(Path(layout_path).read_bytes()).hexdigest()},
                           "sources": {"confirmation": {"path": str(Path(word).resolve()), "sha256": inventory["word"]["sha256"]},
                                       "ledger": {"path": str(Path(excel).resolve()), "sha256": inventory["excel"]["sha256"]}}},
            "confirmation": confirmation, "ledger": ledger, "evidence": evidence,
            "coverage": {"word": wc, "ledger": ec},
            "limits": ["No OCR, binary DOC/XLS conversion, formula engine, or visual rendering.",
                       "Layout identity metadata and evidence applicability still need review.",
                       "Only the selected ledger sheet and mapped date/signature locations are verified."]}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("inspect", "extract"))
    parser.add_argument("--word", type=Path, required=True)
    parser.add_argument("--excel", type=Path, required=True)
    parser.add_argument("--layout", type=Path)
    parser.add_argument("--out", "--output", dest="out", type=Path, required=True)
    args = parser.parse_args(argv)
    unsafe = False
    try:
        protect_inputs(args.out, [args.word, args.excel] + ([args.layout] if args.layout else []))
        require(args.mode != "extract" or args.layout is not None, "extract requires --layout")
        result = inspect_files(args.word, args.excel) if args.mode == "inspect" else extract_files(args.word, args.excel, args.layout)
        code = 0
    except (ValidationError, ValueError, OSError, KeyError, TypeError, re.error, InvalidOperation) as exc:
        result = {"extraction_valid": False, "artifact_verified": False, "error": str(exc)}
        unsafe, code = isinstance(exc, OutputConflict), 2
    text = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
    if unsafe:
        print(text, file=sys.stderr, end="")
    else:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(text, encoding="utf-8")
    return code


if __name__ == "__main__":
    sys.exit(main())
