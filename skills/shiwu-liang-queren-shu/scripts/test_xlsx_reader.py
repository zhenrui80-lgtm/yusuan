"""Synthetic OOXML package tests; no project values or external dependencies."""

import hashlib
from pathlib import Path
import tempfile
import unittest
from xml.sax.saxutils import escape, quoteattr
import zipfile

from xlsx_reader import XlsxReadError, get_cell, inspect_xlsx


NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
STRICT_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
STRICT_REL_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships"


def worksheet(rows="", *, extra="", dimension=None, namespace=NS):
    dim = f'<dimension ref={quoteattr(dimension)}/>' if dimension else ""
    return (f'<worksheet xmlns="{namespace}">{dim}{extra}'
            f'<sheetData>{rows}</sheetData></worksheet>')


def row(number, cells, attributes=""):
    return f'<row r="{number}" {attributes}>{cells}</row>'


def cell(address, value=None, *, kind=None, style=None, formula=None,
         formula_attributes="", empty_v=False):
    attrs = f'r="{address}"'
    if kind is not None:
        attrs += f' t="{kind}"'
    if style is not None:
        attrs += f' s="{style}"'
    f = (f'<f {formula_attributes}>{escape(formula)}</f>'
         if formula is not None else "")
    v = f'<v>{escape(str(value))}</v>' if value is not None else ("<v/>" if empty_v else "")
    return f'<c {attrs}>{f}{v}</c>'


def styles(formats=None, xfs=None, *, namespace=NS):
    formats = formats or {}
    num_formats = "".join(f'<numFmt numFmtId="{key}" formatCode={quoteattr(code)}/>'
                          for key, code in formats.items())
    xfs = [0] if xfs is None else xfs
    xf_xml = "".join(f'<xf numFmtId="{value}" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                     for value in xfs)
    return (f'<styleSheet xmlns="{namespace}"><numFmts count="{len(formats)}">{num_formats}</numFmts>'
            '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills>'
            '<borders count="1"><border/></borders><cellStyleXfs count="1">'
            '<xf numFmtId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(xfs)}">{xf_xml}</cellXfs></styleSheet>')


def package(path, sheets, *, style_xml=None, strings=None, date1904=False,
            workbook_part="xl/workbook.xml", workbook_target=None,
            namespace=NS, rel_namespace=REL_NS, changes=None):
    """Write a minimal real XLSX ZIP. Each sheet is (name, id, target, part, xml)."""
    workbook_target = workbook_part if workbook_target is None else workbook_target
    manifest = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                f'<Override PartName="/{workbook_part}" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                + "".join(f'<Override PartName="/{s[3]}" '
                          'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                          for s in sheets))
    workbook = (f'<workbook xmlns="{namespace}" xmlns:r="{rel_namespace}">'
                f'<workbookPr date1904="{1 if date1904 else 0}"/><sheets>'
                + "".join(f'<sheet name={quoteattr(s[0])} sheetId="{s[1]}" r:id="s{i}"/>'
                          for i, s in enumerate(sheets, 1)) + '</sheets></workbook>')
    rels = "".join(f'<Relationship Id="s{i}" Type="{rel_namespace}/worksheet" Target={quoteattr(s[2])}/>'
                   for i, s in enumerate(sheets, 1))
    parts = {"_rels/.rels": (f'<Relationships xmlns="{PKG_NS}"><Relationship Id="root" '
                             f'Type="{rel_namespace}/officeDocument" Target={quoteattr(workbook_target)}/></Relationships>'),
             workbook_part: workbook}
    if style_xml is not None:
        parts["xl/styles.xml"] = style_xml
        rels += f'<Relationship Id="styles" Type="{rel_namespace}/styles" Target="/xl/styles.xml"/>'
        manifest += '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    if strings is not None:
        parts["xl/sharedStrings.xml"] = f'<sst xmlns="{namespace}">{strings}</sst>'
        rels += f'<Relationship Id="strings" Type="{rel_namespace}/sharedStrings" Target="/xl/sharedStrings.xml"/>'
        manifest += '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    parts["[Content_Types].xml"] = manifest + '</Types>'
    wb = Path(workbook_part)
    rel_part = str(wb.parent / "_rels" / (wb.name + ".rels")).replace("\\", "/")
    parts[rel_part] = f'<Relationships xmlns="{PKG_NS}">{rels}</Relationships>'
    parts.update({s[3]: s[4] for s in sheets})
    for key, value in (changes or {}).items():
        if value is None:
            parts.pop(key, None)
        else:
            parts[key] = value
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for key, value in parts.items():
            archive.writestr(key, value.encode("utf-8"))
    return path


class XlsxReaderTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "synthetic.xlsx"

    def read(self, rows="", *, extra="", dimension=None, **kwargs):
        package(self.path, [("Ledger", 7, "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml",
                             worksheet(rows, extra=extra, dimension=dimension))], **kwargs)
        return inspect_xlsx(self.path)

    def test_shared_inline_rich_text_preserves_spaces_and_excludes_phonetics(self):
        strings = ('<si><t xml:space="preserve">  plain &amp; text  </t></si>'
                   '<si><r><t>Rich</t></r><r><rPr><b/></rPr><t> text</t></r>'
                   '<rPh sb="0" eb="1"><t>NOT CONTENT</t></rPh></si>'
                   '<si><t>_x005F_x0041_/_x0041_/_xD83D__xDE00_</t></si>')
        inline = ('<c r="D1" t="inlineStr"><is><r><t>Inline</t></r>'
                  '<r><t xml:space="preserve">\n  text </t></r></is></c>')
        inv = self.read(row(1, cell("A1", 0, kind="s") + cell("B1", 1, kind="s")
                            + cell("C1", 2, kind="s") + inline), strings=strings)
        expected = {"A1": "  plain & text  ", "B1": "Rich text", "C1": "_x0041_/A/😀",
                    "D1": "Inline\n  text "}
        for address, value in expected.items():
            with self.subTest(address=address):
                got = get_cell(inv, "Ledger", address)
                self.assertEqual((got["value"], got["data_type"]), (value, "text"))

    def test_exact_numeric_precision_scientific_zero_blank_and_empty_text(self):
        values = ["1.23456789012345678901234567890", "1.2300E+3", "2.500E-7", "0", "-0.00", "-123.400"]
        cells = "".join(cell(f"{chr(65 + i)}1", v) for i, v in enumerate(values))
        cells += cell("G1") + '<c r="H1" t="inlineStr"><is><t/></is></c>' + cell("I1", "", kind="str")
        inv = self.read(row(1, cells))
        expected = [values[0], "1230.0", "0.0000002500", "0", "-0.00", "-123.400"]
        for i, value in enumerate(expected):
            got = get_cell(inv, "Ledger", f"{chr(65 + i)}1")
            self.assertEqual(got["value"], value)
            self.assertIsInstance(got["value"], str)
            self.assertEqual(got["data_type"], "number")
        self.assertTrue(get_cell(inv, "Ledger", "G1")["present"])
        self.assertEqual(get_cell(inv, "Ledger", "G1")["data_type"], "blank")
        self.assertIsNone(get_cell(inv, "Ledger", "G1")["value"])
        self.assertFalse(get_cell(inv, "Ledger", "J1")["present"])
        for address in ("H1", "I1"):
            self.assertEqual(get_cell(inv, "Ledger", address)["value"], "")
            self.assertEqual(get_cell(inv, "Ledger", address)["data_type"], "text")

    def test_formula_caches_zero_empty_missing_error_and_no_recalculation(self):
        cells = (cell("A1", "9.2500", formula="1+1") + cell("B1", "0", formula="2-2")
                 + cell("C1", formula="SUM(Z1:Z9)") + cell("D1", formula="1+2", empty_v=True)
                 + cell("E1", "saved text", kind="str", formula='"text"')
                 + cell("F1", kind="str", formula='""', empty_v=True)
                 + cell("G1", "#DIV/0!", kind="e", formula="1/0")
                 + cell("H1", 1, kind="b", formula="1=1"))
        inv = self.read(row(1, cells))
        for address, value in {"A1": "9.2500", "B1": "0", "E1": "saved text", "F1": "", "G1": "#DIV/0!", "H1": "true"}.items():
            rec = get_cell(inv, "Ledger", address)
            self.assertEqual(rec["value"], value)
            self.assertEqual(rec["cached_value"], value)
            self.assertTrue(rec["formula_cache_present"])
        for address in ("C1", "D1"):
            rec = get_cell(inv, "Ledger", address)
            self.assertIsNone(rec["value"])
            self.assertIsNone(rec["cached_value"])
            self.assertFalse(rec["formula_cache_present"])
        self.assertEqual(get_cell(inv, "Ledger", "C1")["formula_cache_status"], "missing")
        self.assertEqual(get_cell(inv, "Ledger", "D1")["formula_cache_status"], "empty_numeric_cache")
        self.assertEqual(get_cell(inv, "Ledger", "G1")["data_type"], "error")
        self.assertEqual({issue["cell"] for issue in inv["issues"]}, {"C1", "D1", "G1"})
        for issue in inv["issues"]:
            self.assertEqual(issue["location"]["sheet"], "Ledger")
            self.assertTrue(issue["location"]["part"].endswith("sheet1.xml"))

    def test_shared_formula_follower_is_a_formula_without_invented_expression(self):
        inv = self.read(row(1, cell("A1", 2, formula="B1+1", formula_attributes='t="shared" si="4" ref="A1:A2"'))
                        + row(2, cell("A2", 3, formula="", formula_attributes='t="shared" si="4"')))
        rec = get_cell(inv, "Ledger", "A2")
        self.assertEqual(rec["formula"], "")
        self.assertEqual(rec["cached_value"], "3")
        self.assertTrue(rec["formula_cache_present"])
        self.assertEqual(rec["shared_formula"], {"anchor": "A1", "formula": "B1+1", "ref": "A1:A2"})

    def test_missing_shared_formula_master_is_localized(self):
        inv = self.read(row(1, cell("A1", 0, formula="", formula_attributes='t="shared" si="9"')))
        self.assertEqual(inv["issues"][0]["code"], "missing_shared_formula_master")
        self.assertEqual(inv["issues"][0]["cell"], "A1")

    def test_merge_nonanchor_not_backfilled_and_copied_records(self):
        inv = self.read(row(1, '<c r="A1" t="inlineStr"><is><t>heading</t></is></c>' + cell("B1")),
                        extra='<mergeCells count="1"><mergeCell ref="A1:C2"/></mergeCells>')
        anchor = get_cell(inv, "Ledger", "A1")
        self.assertIsNone(anchor["merge_anchor"])
        self.assertTrue(anchor["is_merge_anchor"])
        for address, present in [("B1", True), ("C2", False)]:
            rec = get_cell(inv, "Ledger", address)
            self.assertEqual(rec["merge_anchor"], "A1")
            self.assertIsNone(rec["value"])
            self.assertEqual(rec["present"], present)
        anchor["value"] = "altered only in returned copy"
        self.assertEqual(get_cell(inv, "Ledger", "a1")["value"], "heading")
        self.assertEqual(get_cell(inv, "Ledger", "$A$1")["value"], "heading")
        with self.assertRaises(KeyError):
            get_cell(inv, "Missing", "A1")
        for invalid in ("A0", "XFE1", "A1048577", "A1:B2", "$$A1", "A1$", ""):
            with self.subTest(address=invalid), self.assertRaises(XlsxReadError):
                get_cell(inv, "Ledger", invalid)

    def test_dates_keep_serial_and_system_including_excel_1900_leap_day(self):
        style = styles({164: 'yyyy-mm-dd"T"hh:mm:ss', 165: '[h]:mm:ss', 166: '0.00" m"',
                        167: r'0.00\m', 168: '[Red][>100]0.00;yyyy-mm-dd'},
                       [0, 14, 164, 165, 166, 167, 168])
        cells = (cell("A1", "60", style=1) + cell("B1", "45123.500000", style=2)
                 + cell("C1", "2.25", style=3) + cell("D1", "12.50", style=4)
                 + cell("E1", "12.50", style=5) + cell("F1", "125", style=6)
                 + cell("G1", "50", style=6) + cell("H1", "2025-04-06T12:30:00Z", kind="d")
                 + cell("I1", "60", style=1, formula="59+1"))
        for system in (False, True):
            inv = self.read(row(1, cells), style_xml=style, date1904=system)
            for address in ("A1", "B1", "C1", "G1", "I1"):
                rec = get_cell(inv, "Ledger", address)
                self.assertEqual(rec["data_type"], "date")
                self.assertEqual(rec["date_storage"], "excel_serial")
                self.assertEqual(rec["date_system"], "1904" if system else "1900")
            self.assertEqual(get_cell(inv, "Ledger", "A1")["value"], "60")
            self.assertEqual(get_cell(inv, "Ledger", "B1")["value"], "45123.500000")
            self.assertEqual(get_cell(inv, "Ledger", "C1")["date_kind"], "duration")
            for address in ("D1", "E1", "F1"):
                self.assertEqual(get_cell(inv, "Ledger", address)["data_type"], "number")
            self.assertEqual(get_cell(inv, "Ledger", "H1")["date_storage"], "iso8601")
            self.assertEqual(get_cell(inv, "Ledger", "I1")["cached_value"], "60")

    def test_row_column_and_explicit_cell_styles(self):
        inv = self.read(row(1, cell("A1", 123) + cell("B1", 123))
                        + row(2, cell("A2", 123) + cell("B2", 123, style=0), 's="1" customFormat="1"'),
                        extra='<cols><col min="2" max="3" style="1"/></cols>',
                        style_xml=styles(xfs=[0, 14]))
        self.assertEqual(get_cell(inv, "Ledger", "A1")["data_type"], "number")
        self.assertEqual(get_cell(inv, "Ledger", "B1")["data_type"], "date")
        self.assertEqual(get_cell(inv, "Ledger", "A2")["data_type"], "date")
        self.assertEqual(get_cell(inv, "Ledger", "B2")["data_type"], "number")
        rec = get_cell(inv, "Ledger", "C3")
        self.assertEqual(rec["number_format"], "mm-dd-yy")
        self.assertEqual(rec["data_type"], "blank")

    def test_sheet_order_absolute_nested_and_percent_encoded_relationships(self):
        package(self.path, [("Second identifier", 42, "/xl/worksheets/a%20b.xml", "xl/worksheets/a b.xml", worksheet(row(1, cell("A1", 1)))),
                            ("First identifier", 3, "../worksheets/c.xml", "xl/worksheets/c.xml", worksheet(row(1, cell("A1", 2))))],
                workbook_part="xl/books/book.xml", workbook_target="/xl/books/book.xml")
        inv = inspect_xlsx(self.path)
        self.assertEqual([s["index"] for s in inv["sheets"]], [1, 2])
        self.assertEqual([s["sheet_id"] for s in inv["sheets"]], ["42", "3"])
        self.assertEqual(get_cell(inv, "Second identifier", "A1")["value"], "1")
        self.assertEqual(get_cell(inv, "First identifier", "A1")["value"], "2")

    def test_strict_ooxml_namespace_and_derived_cell_coordinates(self):
        package(self.path, [("Strict", 1, "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml",
                             worksheet('<row><c><v>4</v></c><c><v>5</v></c></row>', namespace=STRICT_NS))],
                namespace=STRICT_NS, rel_namespace=STRICT_REL_NS)
        inv = inspect_xlsx(self.path)
        self.assertEqual(get_cell(inv, "Strict", "B1")["value"], "5")

    def test_extent_includes_dimension_styled_empty_row_and_merge(self):
        inv = self.read(row(2, cell("B2", 1)) + row(250, "", 's="0" customFormat="1"'),
                        dimension="A1:D100", extra='<mergeCells><mergeCell ref="F1:G2"/></mergeCells>')
        sheet = inv["sheets"][0]
        self.assertEqual((sheet["max_row"], sheet["max_column"]), (250, 7))
        self.assertEqual(list(sheet["cells"]), ["B2"])

    def test_boolean_and_parse_errors_are_not_numeric_zero(self):
        inv = self.read(row(1, cell("A1", 0, kind="b") + cell("B1", "#N/A", kind="e")
                            + cell("C1", "NaN") + cell("D1", 12, kind="s") + cell("E1", "potato", kind="b")
                            + cell("F1", "1_000")))
        self.assertEqual(get_cell(inv, "Ledger", "A1")["value"], "false")
        self.assertEqual(get_cell(inv, "Ledger", "A1")["data_type"], "boolean")
        for address in ("B1", "C1", "D1", "E1", "F1"):
            self.assertEqual(get_cell(inv, "Ledger", address)["data_type"], "error")
        self.assertEqual({issue["cell"] for issue in inv["issues"]}, {"B1", "C1", "D1", "E1", "F1"})

    def test_readonly_sha256_matches_saved_bytes(self):
        self.read(row(1, cell("A1", 10)))
        before = self.path.read_bytes()
        inv = inspect_xlsx(self.path)
        self.assertEqual(inv["sha256"], hashlib.sha256(before).hexdigest())
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual(inv["path"], str(self.path.resolve()))

    def test_legacy_non_zip_missing_parts_external_and_escape_rejected(self):
        self.path.with_suffix(".xls").write_bytes(b"legacy")
        with self.assertRaisesRegex(XlsxReadError, "Only .xlsx"):
            inspect_xlsx(self.path.with_suffix(".xls"))
        self.path.write_bytes(b"not a zip")
        with self.assertRaisesRegex(XlsxReadError, "ZIP"):
            inspect_xlsx(self.path)
        base_sheet = [("Ledger", 1, "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml", worksheet())]
        invalid_rels = (f'<Relationships xmlns="{PKG_NS}"><Relationship Id="s1" '
                        f'Type="{REL_NS}/worksheet" Target="https://example.invalid/external.xml" '
                        'TargetMode="External"/></Relationships>')
        for change in ({"_rels/.rels": None}, {"xl/worksheets/sheet1.xml": None},
                       {"xl/_rels/workbook.xml.rels": invalid_rels}):
            with self.subTest(change=list(change)):
                package(self.path, base_sheet, changes=change)
                with self.assertRaises(XlsxReadError):
                    inspect_xlsx(self.path)
        package(self.path, [("Ledger", 1, "../../outside.xml", "outside.xml", worksheet())])
        with self.assertRaisesRegex(XlsxReadError, "escapes"):
            inspect_xlsx(self.path)


if __name__ == "__main__":
    unittest.main()
