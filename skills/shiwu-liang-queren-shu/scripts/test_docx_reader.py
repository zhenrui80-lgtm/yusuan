"""Synthetic, real OOXML ZIP package tests; no private project fixtures."""
import base64
import hashlib
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile, ZIP_STORED

from docx_reader import inspect_docx


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def para(text=""):
    return f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"


def cell(text="", props="", contents=None):
    return f"<w:tc><w:tcPr>{props}</w:tcPr>{para(text) if contents is None else contents}</w:tc>"


def row(*cells, props=""):
    return f"<w:tr><w:trPr>{props}</w:trPr>{''.join(cells)}</w:tr>"


def table(*rows):
    return "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>" + "".join(rows) + "</w:tbl>"


class DocxReaderTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)

    def write(self, body, filename="fixture.docx", namespace=W, main_part="word/document.xml", extra=None):
        path = self.folder / filename
        doc = (f'<?xml version="1.0" encoding="UTF-8"?>'
               f'<w:document xmlns:w="{namespace}" xmlns:r="{R}" '
               'xmlns:v="urn:schemas-microsoft-com:vml" '
               'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
               f'<w:body>{body}<w:sectPr/></w:body></w:document>')
        content_types = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                         '<Default Extension="xml" ContentType="application/xml"/>'
                         '<Default Extension="png" ContentType="image/png"/>'
                         f'<Override PartName="/{main_part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                         '</Types>')
        rels = f'<Relationships xmlns="{REL}"><Relationship Id="rDoc" Type="{R}/officeDocument" Target="{main_part}"/></Relationships>'
        with ZipFile(path, "w", ZIP_STORED) as package:
            package.writestr("[Content_Types].xml", content_types)
            package.writestr("_rels/.rels", rels)
            package.writestr(main_part, doc)
            for name, data in (extra or {}).items():
                package.writestr(name, data)
        return path

    def first_cell(self, path):
        return inspect_docx(path)["tables"][0]["rows"][0]["cells"][0]

    def test_run_hyperlink_tabs_breaks_and_paragraphs(self):
        content = ('<w:p><w:r><w:t xml:space="preserve"> 数量：</w:t></w:r>'
                   '<w:r><w:t>12</w:t><w:tab/><w:t>m</w:t><w:br/><w:t>第二行</w:t><w:cr/></w:r>'
                   '<w:hyperlink r:id="link1"><w:r><w:t>链接文字</w:t></w:r></w:hyperlink></w:p>'
                   '<w:p><w:r><w:t>下一段</w:t></w:r></w:p>')
        path = self.write(table(row(cell(contents=content))), extra={
            "word/_rels/document.xml.rels": f'<Relationships xmlns="{REL}"><Relationship Id="link1" Type="{R}/hyperlink" Target="https://example.invalid/" TargetMode="External"/></Relationships>'})
        result = self.first_cell(path)
        self.assertEqual(result["paragraphs"], [" 数量：12\tm\n第二行\n链接文字", "下一段"])
        self.assertEqual(result["text"], " 数量：12\tm\n第二行\n链接文字\n下一段")
        self.assertEqual(inspect_docx(path)["issues"], [])

    def test_blank_quantity_and_empty_cell_are_not_inferred(self):
        path = self.write(table(row(cell("数量：　　kg"), cell(contents="<w:p/>"))))
        cells = inspect_docx(path)["tables"][0]["rows"][0]["cells"]
        self.assertEqual(cells[0]["text"], "数量：　　kg")
        self.assertEqual(cells[1]["paragraphs"], [""])
        self.assertEqual(cells[1]["text"], "")

    def test_grid_before_span_and_physical_cell_index(self):
        path = self.write(table(row(cell("A", '<w:gridSpan w:val="2"/>'), cell("B"), props='<w:gridBefore w:val="1"/>')))
        cells = inspect_docx(path)["tables"][0]["rows"][0]["cells"]
        self.assertEqual([(c["index"], c["grid_column"], c["grid_span"]) for c in cells], [(1, 2, 2), (2, 4, 1)])

    def test_vertical_merge_anchor_does_not_copy_quantity(self):
        restart = '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>'
        continuation = '<w:gridSpan w:val="2"/><w:vMerge/>'
        path = self.write(table(row(cell("数量：8个", restart), cell("x")), row(cell("", continuation), cell("y"))))
        result = inspect_docx(path)
        rows = result["tables"][0]["rows"]
        self.assertEqual(rows[0]["cells"][0]["vmerge"], "restart")
        continued = rows[1]["cells"][0]
        self.assertEqual(continued["vmerge"], "continue")
        self.assertEqual(continued["text"], "")
        self.assertEqual(continued["merge_anchor"], {"row": 1, "cell": 1, "grid_column": 1, "grid_span": 2})
        self.assertEqual(result["issues"], [])

    def test_orphan_vertical_merge_has_issue(self):
        path = self.write(table(row(cell("", '<w:vMerge/>'))))
        self.assertIn("invalid_vertical_merge", {x["code"] for x in inspect_docx(path)["issues"]})

    def test_mismatched_vertical_span_is_not_guessed(self):
        path = self.write(table(row(cell("A", '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')),
                                row(cell("", '<w:vMerge/>'), cell("B"))))
        result = inspect_docx(path)
        self.assertIn("invalid_vertical_merge", {x["code"] for x in result["issues"]})
        self.assertNotIn("merge_anchor", result["tables"][0]["rows"][1]["cells"][0])

    def test_comments_marks_are_ignored(self):
        content = ('<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>数量：8</w:t></w:r>'
                   '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>')
        path = self.write(table(row(cell(contents=content))))
        self.assertEqual(self.first_cell(path)["text"], "数量：8")
        self.assertEqual(inspect_docx(path)["issues"], [])

    def test_inserted_deleted_and_moved_revisions_are_flagged(self):
        content = ('<w:p><w:r><w:t>保留</w:t></w:r>'
                   '<w:del w:id="1"><w:r><w:delText>删除</w:delText><w:t>旧数</w:t></w:r></w:del>'
                   '<w:ins w:id="2"><w:r><w:t>新增</w:t></w:r></w:ins>'
                   '<w:moveFrom w:id="3"><w:r><w:t>移出</w:t></w:r></w:moveFrom>'
                   '<w:moveTo w:id="4"><w:r><w:t>移入</w:t></w:r></w:moveTo></w:p>')
        path = self.write(table(row(cell(contents=content))))
        result = inspect_docx(path)
        self.assertEqual(result["tables"][0]["rows"][0]["cells"][0]["text"], "保留新增移入")
        self.assertTrue(all(i["code"] == "unaccepted_revision" for i in result["issues"]))
        self.assertGreaterEqual(len(result["issues"]), 4)

    def test_nested_table_is_reported_and_not_flattened(self):
        nested = table(row(cell("内部数量999")))
        path = self.write(table(row(cell(contents=para("外部") + nested + para("尾段")))))
        result = inspect_docx(path)
        self.assertEqual(len(result["tables"]), 1)
        self.assertEqual(result["tables"][0]["rows"][0]["cells"][0]["text"], "外部\n尾段")
        self.assertIn("nested_table", {i["code"] for i in result["issues"]})

    def test_body_paragraphs_and_table_indexes(self):
        path = self.write(para("标题") + table(row(cell("第一表"))) + para("审核日期：") + table(row(cell("第二表"))))
        result = inspect_docx(path)
        self.assertEqual([t["index"] for t in result["tables"]], [1, 2])
        self.assertEqual(result["body_paragraphs"], [
            {"index": 1, "text": "标题", "paragraphs": ["标题"]},
            {"index": 2, "text": "审核日期：", "paragraphs": ["审核日期："]}])
        self.assertEqual(result["sha256"], hashlib.sha256(path.read_bytes()).hexdigest())
        self.assertEqual(result["path"], str(path.resolve()))

    def test_image_only_document_explicitly_unsupported(self):
        body = '<w:p><w:r><w:pict><v:shape id="picture1" style="width:1pt;height:1pt"><v:imagedata r:id="image1"/></v:shape></w:pict></w:r></w:p>'
        png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aF9sAAAAASUVORK5CYII=")
        path = self.write(body, extra={"word/media/image1.png": png,
                                      "word/_rels/document.xml.rels": f'<Relationships xmlns="{REL}"><Relationship Id="image1" Type="{R}/image" Target="media/image1.png"/></Relationships>'})
        result = inspect_docx(path)
        self.assertEqual(result["body_paragraphs"][0]["text"], "")
        self.assertTrue({"embedded_content_unsupported", "image_only_body"}.issubset({i["code"] for i in result["issues"]}))

    def test_wrapped_top_level_table_is_not_silently_ignored(self):
        path = self.write('<w:sdt><w:sdtContent>' + table(row(cell("包裹表"))) + '</w:sdtContent></w:sdt>')
        result = inspect_docx(path)
        self.assertEqual(result["tables"], [])
        self.assertTrue({"non_top_level_table", "unsupported_body_block"}.issubset({i["code"] for i in result["issues"]}))

    def test_content_control_wrapped_row_is_reported(self):
        wrapped_row = ('<w:sdt><w:sdtPr/><w:sdtContent>'
                       + row(cell("包裹作业"), cell("数量：7个"))
                       + '</w:sdtContent></w:sdt>')
        path = self.write(table(row(cell("普通作业"), cell("数量：3个")), wrapped_row))
        result = inspect_docx(path)
        self.assertIn("unsupported_wrapped_row", {i["code"] for i in result["issues"]})
        self.assertEqual(result["tables"][0]["rows"][0]["cells"][0]["text"], "普通作业")

    def test_content_control_wrapped_cell_is_reported(self):
        wrapped_cell = ('<w:sdt><w:sdtPr/><w:sdtContent>'
                        + cell("数量：7个") + '</w:sdtContent></w:sdt>')
        path = self.write(table(row(cell("普通作业"), wrapped_cell)))
        result = inspect_docx(path)
        self.assertIn("unsupported_wrapped_cell", {i["code"] for i in result["issues"]})
        self.assertEqual(result["tables"][0]["rows"][0]["cells"][0]["text"], "普通作业")

    def test_cell_content_controls_keep_text(self):
        content = '<w:sdt><w:sdtPr/><w:sdtContent>' + para("名称：阀门") + '</w:sdtContent></w:sdt>'
        path = self.write(table(row(cell(contents=content))))
        self.assertEqual(self.first_cell(path)["text"], "名称：阀门")

    def test_cached_field_text_not_instruction(self):
        content = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> = 1 + 1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        path = self.write(table(row(cell(contents=content))))
        self.assertEqual(self.first_cell(path)["text"], "2")

    def test_strict_namespace_and_custom_main_part(self):
        path = self.write(table(row(cell("严格格式"))), namespace="http://purl.oclc.org/ooxml/wordprocessingml/main", main_part="custom/main.xml")
        result = inspect_docx(path)
        self.assertEqual(result["main_part"], "custom/main.xml")
        self.assertEqual(result["tables"][0]["rows"][0]["cells"][0]["text"], "严格格式")

    def test_legacy_doc_and_encrypted_office_fail_closed(self):
        path = self.write(para("普通文字"), filename="legacy.doc")
        with self.assertRaisesRegex(ValueError, "另存为"):
            inspect_docx(path)
        path = self.folder / "encrypted.docx"
        path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"encrypted office fixture")
        with self.assertRaisesRegex(ValueError, "encrypted"):
            inspect_docx(path)

    def test_damaged_zip_and_crc_fail_closed(self):
        path = self.write(para("uniqueCRCtext"))
        raw = path.read_bytes()
        self.assertIn(b"uniqueCRCtext", raw)
        path.write_bytes(raw.replace(b"uniqueCRCtext", b"uniqueCRCfail", 1))
        with self.assertRaisesRegex(ValueError, "damaged ZIP"):
            inspect_docx(path)
        path.write_bytes(b"not a zip")
        with self.assertRaisesRegex(ValueError, "另存为"):
            inspect_docx(path)

    def test_encrypted_zip_flag_fail_closed(self):
        path = self.write(para("text"))
        data = bytearray(path.read_bytes())
        local = data.find(b"PK\x03\x04")
        central = data.find(b"PK\x01\x02")
        data[local + 6] |= 1
        data[central + 8] |= 1
        path.write_bytes(data)
        with self.assertRaisesRegex(ValueError, "encrypted ZIP"):
            inspect_docx(path)

    def test_wrong_zip_and_bad_xml_fail_closed(self):
        path = self.folder / "wrong.docx"
        with ZipFile(path, "w") as package:
            package.writestr("random.txt", "not OOXML")
        with self.assertRaisesRegex(ValueError, "另存为"):
            inspect_docx(path)
        path = self.write("<w:p>")
        with self.assertRaisesRegex(ValueError, "invalid main document XML"):
            inspect_docx(path)

    def test_invalid_grid_span_fail_closed(self):
        for value in ["0", "not-a-number"]:
            path = self.write(table(row(cell("bad", f'<w:gridSpan w:val="{value}"/>'))))
            with self.subTest(value=value), self.assertRaises(ValueError):
                inspect_docx(path)

    def test_doctype_is_not_processed(self):
        path = self.write(para("text"))
        with ZipFile(path) as package:
            parts = {n: package.read(n) for n in package.namelist()}
        original = parts["word/document.xml"].decode("utf8")
        parts["word/document.xml"] = original.replace('?>', '?><!DOCTYPE w:document [<!ENTITY custom "injected">]>', 1).encode("utf8")
        with ZipFile(path, "w") as package:
            for name, data in parts.items():
                package.writestr(name, data)
        with self.assertRaisesRegex(ValueError, "DTD/entity"):
            inspect_docx(path)


if __name__ == "__main__":
    unittest.main()
