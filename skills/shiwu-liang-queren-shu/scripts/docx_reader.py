"""Read saved DOCX body tables without a model, expected values, or Office APIs.

Only standard-library ZIP/ElementTree parsing is used. No OCR, field refresh,
revision acceptance, merge-value propagation, or automatic quantity inference.
Callers must reject nonempty issues before treating extraction as complete.
"""
from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path, PurePosixPath
import zipfile
import zlib
import xml.etree.ElementTree as ET


WORD_NAMESPACES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
MAX_XML_BYTES = 32 * 1024 * 1024


def _invalid(reason):
    return ValueError(f"Cannot independently read this DOCX: {reason}. 请先用 Word/WPS 另存为未加密的 .docx 文件。")


def _xml(raw, label):
    if len(raw) > MAX_XML_BYTES:
        raise _invalid(f"{label} XML exceeds the supported size")
    # OOXML parts do not need DTDs. Also detect UTF-16/32 ASCII declarations.
    plain = raw.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in plain or b"<!ENTITY" in plain:
        raise _invalid(f"DTD/entity declarations in {label} are unsupported")
    try:
        return ET.fromstring(raw)
    except ET.ParseError as error:
        raise _invalid(f"invalid {label} XML: {error}") from error


def _main_document(blob):
    try:
        with zipfile.ZipFile(BytesIO(blob)) as archive:
            infos = archive.infolist()
            names = [item.filename for item in infos]
            if len(names) != len(set(names)):
                raise _invalid("ambiguous duplicate ZIP entries")
            if any(item.flag_bits & 1 for item in infos):
                raise _invalid("encrypted ZIP package")
            bad = archive.testzip()
            if bad is not None:
                raise _invalid(f"damaged ZIP member {bad}")
            if "[Content_Types].xml" not in names or "_rels/.rels" not in names:
                raise _invalid("not an Office Open XML document package")
            _xml(archive.read("[Content_Types].xml"), "content types")
            relationships = _xml(archive.read("_rels/.rels"), "package relationships")
            main = [r for r in relationships if r.tag == f"{{{REL_NS}}}Relationship"
                    and r.get("Type", "").endswith("/officeDocument")]
            if len(main) != 1 or main[0].get("TargetMode") == "External":
                raise _invalid("missing/ambiguous/internal officeDocument relationship")
            target = main[0].get("Target", "")
            part = PurePosixPath(target.lstrip("/"))
            if not target or "\\" in target or ".." in part.parts or ":" in target:
                raise _invalid("unsupported main-document relationship target")
            name = str(part)
            if name not in names:
                raise _invalid("main document part is missing")
            info = archive.getinfo(name)
            if info.file_size > MAX_XML_BYTES:
                raise _invalid("main document XML exceeds the supported size")
            return _xml(archive.read(name), "main document"), name
    except (zipfile.BadZipFile, zipfile.LargeZipFile, RuntimeError, NotImplementedError,
            OSError, EOFError, zlib.error) as error:
        raise _invalid(f"damaged, encrypted, or unsupported ZIP: {error}") from error


def inspect_docx(path):
    """Return literal top-level body table/cell text, merge metadata and issues.

    Table/row/cell indices are physical and one-based. body_paragraphs contains
    {index, text, paragraphs:[text]} for direct body paragraphs. Continuation
    cells keep their own text; merge_anchor is metadata, not copied content.
    Issues use {code, message, location}. An empty issues array is not visual QA.
    """
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() != ".docx":
        raise _invalid("only .docx is supported, not legacy .doc or other file types")
    try:
        blob = path.read_bytes()
    except OSError as error:
        raise _invalid(str(error)) from error
    if blob.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        raise _invalid("legacy binary Office file or encrypted Office package")
    document, main_part = _main_document(blob)
    namespace = document.tag[1:].split("}", 1)[0] if document.tag.startswith("{") else ""
    if namespace not in WORD_NAMESPACES or document.tag != f"{{{namespace}}}document":
        raise _invalid("main part is not a supported WordprocessingML document")
    w = "{" + namespace + "}"
    body = document.find(w + "body")
    if body is None:
        raise _invalid("Word body is missing")
    issues = []

    def issue(code, message, location):
        issues.append({"code": code, "message": message, "location": location})

    revisions = {w + s for s in ("ins", "del", "delText", "delInstrText", "moveFrom", "moveTo",
                                  "moveFromRangeStart", "moveToRangeStart",
                                  "pPrChange", "rPrChange", "tblPrChange", "tblGridChange",
                                  "trPrChange", "tcPrChange", "sectPrChange", "numberingChange",
                                  "cellIns", "cellDel", "cellMerge")}
    graphics = {w + s for s in ("drawing", "pict", "object")}

    def scan(node, location, table_depth=0, parent_tag=None):
        if node.tag in revisions:
            issue("unaccepted_revision", "修订尚未接受；保留插入文字、忽略删除文字，不可据此自动确认完整内容。", location)
        if node.tag in graphics:
            issue("embedded_content_unsupported", "图像、绘图或嵌入对象不做OCR/识别；其中的数据必须另行核读。", location)
        if node.tag == w + "tbl":
            if table_depth:
                issue("nested_table", "嵌套表格不进入顶层表格数组，也不混入外层单元格文字。", location)
            elif parent_tag != w + "body":
                issue("non_top_level_table", "正文包装元素内的表格不是直接顶层表格；未自动展开。", location)
            table_depth += 1
        if node.tag == w + "tr" and parent_tag != w + "tbl":
            issue("unsupported_wrapped_row", "包装元素内的表行未展开；不能忽略其中的工程或材料。", location)
        if node.tag == w + "tc" and parent_tag != w + "tr":
            issue("unsupported_wrapped_cell", "包装元素内的单元格未展开；需先核对并转换为普通表格结构。", location)
        if node.tag in {w + "altChunk", w + "subDoc", w + "txbxContent", w + "sym", w + "ruby",
                        "{" + MC_NS + "}AlternateContent"}:
            issue("unsupported_content", "此内容需要单独检查，读取器不推测其可见值。", location)
        if node.tag == w + "hMerge":
            issue("legacy_horizontal_merge", "旧式hMerge未转换为gridSpan；需先另存并检查合并结构。", location)
        counts = {}
        for child in node:
            local = child.tag.rsplit("}", 1)[-1]
            counts[local] = counts.get(local, 0) + 1
            scan(child, f"{location}/{local}[{counts[local]}]", table_depth, node.tag)

    scan(body, "body")
    skip_inline = {w + s for s in ("del", "moveFrom", "delText", "delInstrText", "instrText",
                                   "pPr", "rPr", "drawing", "pict", "object", "txbxContent",
                                   "sym", "ruby", "commentReference", "commentRangeStart", "commentRangeEnd")}
    skip_inline.add("{" + MC_NS + "}AlternateContent")

    def inline(node):
        if node.tag in skip_inline:
            return ""
        if node.tag == w + "t":
            return node.text or ""
        if node.tag == w + "tab":
            return "\t"
        if node.tag in (w + "br", w + "cr"):
            return "\n"
        if node.tag == w + "noBreakHyphen":
            return "\u2011"
        if node.tag == w + "softHyphen":
            return "\u00ad"
        return "".join(inline(child) for child in node)

    def cell_paragraphs(container):
        result = []
        for child in container:
            if child.tag == w + "p":
                result.append(inline(child))
            elif child.tag not in {w + "tbl", w + "tcPr", w + "del", w + "moveFrom"}:
                result.extend(cell_paragraphs(child))
        return result

    def integer_property(parent, property_name, default, minimum, location):
        element = parent.find(property_name) if parent is not None else None
        if element is None:
            return default
        try:
            value = int(element.get(w + "val", ""))
        except ValueError as error:
            raise _invalid(f"invalid integer property at {location}") from error
        if value < minimum:
            raise _invalid(f"invalid grid offset/span at {location}")
        return value

    tables = []
    for ti, table in enumerate(body.findall(w + "tbl"), 1):
        rows, active = [], {}
        for ri, row in enumerate(table.findall(w + "tr"), 1):
            before = integer_property(row.find(w + "trPr"), w + "gridBefore", 0, 0,
                                      f"table {ti} row {ri} gridBefore")
            column, cells, next_active = 1 + before, [], {}
            for ci, cell in enumerate(row.findall(w + "tc"), 1):
                location = f"table {ti} row {ri} cell {ci}"
                properties = cell.find(w + "tcPr")
                span = integer_property(properties, w + "gridSpan", 1, 1, location)
                merge = properties.find(w + "vMerge") if properties is not None else None
                vmerge = None if merge is None else merge.get(w + "val", "continue")
                if vmerge not in (None, "restart", "continue"):
                    raise _invalid(f"invalid vMerge value at {location}")
                paragraphs = cell_paragraphs(cell)
                record = {"index": ci, "text": "\n".join(paragraphs), "paragraphs": paragraphs,
                          "grid_column": column, "grid_span": span, "vmerge": vmerge}
                covered = list(range(column, column + span))
                anchor = None
                if vmerge == "restart":
                    anchor = {"row": ri, "cell": ci, "grid_column": column, "grid_span": span}
                elif vmerge == "continue":
                    candidates = [active.get(c) for c in covered]
                    first = candidates[0]
                    if (first is None or any(c != first for c in candidates) or
                            first["grid_column"] != column or first["grid_span"] != span):
                        issue("invalid_vertical_merge", "vMerge延续缺少同范围上一行锚点；不推测合并值。", location)
                    else:
                        anchor = first
                if anchor is not None:
                    record["merge_anchor"] = dict(anchor)
                    next_active.update({c: anchor for c in covered})
                cells.append(record)
                column += span
            rows.append({"index": ri, "cells": cells})
            active = next_active
        tables.append({"index": ti, "rows": rows})
    body_paragraphs = []
    for pi, paragraph in enumerate(body.findall(w + "p"), 1):
        value = inline(paragraph)
        body_paragraphs.append({"index": pi, "text": value, "paragraphs": [value]})
    for bi, block in enumerate(body, 1):
        if block.tag not in (w + "p", w + "tbl", w + "sectPr"):
            issue("unsupported_body_block", "正文直接子块未作为段落或顶层表格读取；需检查覆盖范围。", f"body child {bi}")
    visible = [p["text"] for p in body_paragraphs] + [c["text"] for t in tables for r in t["rows"] for c in r["cells"]]
    if any(i["code"] == "embedded_content_unsupported" for i in issues) and not any(x.strip() for x in visible):
        issue("image_only_body", "正文仅含图像/嵌入内容或无可读文字；本读取器不支持OCR。", "body")
    return {"path": str(path), "sha256": hashlib.sha256(blob).hexdigest(),
            "main_part": main_part, "tables": tables, "body_paragraphs": body_paragraphs,
            "issues": issues,
            "limitations": ["仅正文直接顶层表格和段落；页眉页脚、批注正文、脚注及图片内容不读取。",
                            "读取保存的文字/字段缓存，不刷新字段，不接受修订，不传播合并单元格值。",
                            "无图像OCR、模型输入、数量推断或排版验证。"]}
