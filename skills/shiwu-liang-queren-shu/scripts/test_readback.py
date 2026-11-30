"""Direct-file regression tests using synthetic, real Office ZIP packages.

The Office fixtures are literal observations, intentionally not generated from
the expected quantity model. No private project files or values are used.
"""

from copy import deepcopy
import hashlib
import inspect
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.sax.saxutils import escape
import zipfile

from readback import extract_files
from reconcile import ValidationError, reconcile, verify_readback
from test_reconcile import model as quantity_model
from test_xlsx_reader import cell as xcell, package, row as xrow, styles, worksheet


SCRIPT_DIR = Path(__file__).resolve().parent
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
WORK_TEXT = "成品安装\n做法：按图配置\n数量：8 套"
MATERIAL_TEXT = "名称：标准成品\n规格：规格A\n数量：8 个"


def word_cell(text):
    paragraphs = "".join('<w:p><w:r><w:t xml:space="preserve">' + escape(line)
                         + '</w:t></w:r></w:p>' for line in text.split("\n"))
    return '<w:tc><w:tcPr/>' + paragraphs + '</w:tc>'


def word_row(left, right):
    return '<w:tr>' + word_cell(left) + word_cell(right) + '</w:tr>'


def word_table(rows):
    return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>'
            + rows + '</w:tbl>')


def write_docx(path, body):
    parts = {
        '[Content_Types].xml': ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                                '<Default Extension="xml" ContentType="application/xml"/>'
                                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                                '</Types>'),
        '_rels/.rels': f'<Relationships xmlns="{P}"><Relationship Id="main" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/document.xml': f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}<w:sectPr/></w:body></w:document>',
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name, text in parts.items():
            archive.writestr(name, text.encode('utf-8'))


def inline(address, text):
    return f'<c r="{address}" t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def layout_fixture():
    return {
        'schema_version': 'physical-materials-layout/1',
        'text_normalization': 'strip',
        'word': {
            'tables': [{'table': 1, 'work_cell': 1, 'material_cell': 2}],
            'works': [{'id': 'W1', 'source': {'table': 1, 'row': 1, 'cell': 1}}],
            'materials': [{'id': 'M1', 'source': {'table': 1, 'row': 1, 'cell': 2}, 'block': 1,
                           'work_ids': ['W1'], 'kind': 'main', 'scope_key': 'zone-a'}],
            'date_fields': [{'id': 'date', 'source': {'table': 1, 'row': 2, 'cell': 1}}],
            'blank_fields': [{'id': 'signature', 'source': {'table': 1, 'row': 2, 'cell': 2}}],
        },
        'ledger': {
            'sheet': 'Ledger', 'first_data_row': 2, 'scope_key': 'zone-a',
            'zero_opening_authorized': True, 'blank_columns': ['I'],
            'fields': {
                'name': {'column': 'A'}, 'spec': {'column': 'B', 'nullable': True},
                'unit': {'column': 'C'}, 'in_qty': {'column': 'D', 'nullable': True},
                'out_qty': {'column': 'E', 'nullable': True},
                'in_date': {'column': 'F', 'nullable': True},
                'out_date': {'column': 'G', 'nullable': True},
                'balance': {'column': 'H', 'nullable': True},
            },
        },
    }


class DirectReadbackTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.word = self.folder / 'confirmation.docx'
        self.excel = self.folder / 'ledger.xlsx'
        self.layout_path = self.folder / 'layout.json'
        self.model_path = self.folder / 'expected.json'
        self.report_path = self.folder / 'report.json'
        self.readback_path = self.folder / 'observed.json'
        self.layout = layout_fixture()
        self.model = quantity_model()
        self.model['works'][0]['display_text'] = WORK_TEXT
        self.save_json(self.layout_path, self.layout)
        self.save_json(self.model_path, self.model)
        self.write_word()
        self.write_excel()

    def save_json(self, path, value):
        path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')

    def write_word(self, work=WORK_TEXT, material=MATERIAL_TEXT, date='', signature='', extra_rows='', extra_tables=''):
        write_docx(self.word, word_table(word_row(work, material) + word_row(date, signature) + extra_rows) + extra_tables)

    def ledger_row(self, number=2, name='标准成品', spec='规格A', quantity='8'):
        return ''.join([inline(f'A{number}', name), inline(f'B{number}', spec), inline(f'C{number}', '个'),
                        xcell(f'D{number}', quantity), xcell(f'E{number}', quantity),
                        xcell(f'F{number}'), xcell(f'G{number}'), xcell(f'H{number}', '0'), xcell(f'I{number}')])

    def write_excel(self, overrides=None, extra_rows='', extra_cells='', no_data=False, extra_xml=''):
        cells = {
            'A2': inline('A2', '标准成品'), 'B2': inline('B2', '规格A'), 'C2': inline('C2', '个'),
            'D2': xcell('D2', '8'), 'E2': xcell('E2', '8'), 'F2': xcell('F2'), 'G2': xcell('G2'),
            'H2': xcell('H2', '0'), 'I2': xcell('I2'),
        }
        cells.update(overrides or {})
        rows = xrow(1, inline('A1', '材料') + inline('B1', '规格') + inline('D1', '入库量'))
        if not no_data:
            rows += xrow(2, ''.join(cells.values()) + extra_cells)
        rows += extra_rows
        package(self.excel, [('Ledger', 19, '/xl/worksheets/sheet1.xml', 'xl/worksheets/sheet1.xml',
                              worksheet(rows, extra=extra_xml))], style_xml=styles(xfs=[0, 14]))

    def extracted(self):
        return extract_files(self.word, self.excel, self.layout_path)

    def verified(self):
        return verify_readback(reconcile(deepcopy(self.model)), self.extracted())

    def cli(self, *, report=None, observation=None, additional=()):
        command = [sys.executable, '-B', str(SCRIPT_DIR / 'reconcile.py'), str(self.model_path),
                   '--word', str(self.word), '--excel', str(self.excel), '--layout', str(self.layout_path),
                   '--out', str(self.report_path if report is None else report),
                   '--readback-output', str(self.readback_path if observation is None else observation)]
        return subprocess.run(command + list(additional), capture_output=True, text=True, encoding='utf-8', timeout=20)

    def standalone(self, mode='extract', output=None):
        return subprocess.run([sys.executable, '-B', str(SCRIPT_DIR / 'readback.py'), mode,
                               '--word', str(self.word), '--excel', str(self.excel),
                               '--layout', str(self.layout_path), '--out', str(output or self.readback_path)],
                              capture_output=True, text=True, encoding='utf-8', timeout=20)

    def test_01_direct_cli_success_reads_actual_files_and_records_hashes(self):
        before = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in (self.word, self.excel, self.model_path, self.layout_path)}
        result = self.cli()
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        report = json.loads(self.report_path.read_text(encoding='utf-8'))
        observed = json.loads(self.readback_path.read_text(encoding='utf-8'))
        self.assertTrue(report['artifact_verified'])
        self.assertTrue(report['readback_verified']['direct_file_extraction'])
        self.assertFalse(report['readback_verified']['independence_is_caller_assertion'])
        self.assertEqual(observed['confirmation']['materials'][0]['qty'], '8')
        self.assertEqual(observed['ledger']['rows'][0]['in_qty'], '8')
        self.assertEqual(observed['extraction']['sources']['confirmation']['sha256'], before[self.word])
        self.assertEqual(observed['extraction']['sources']['ledger']['sha256'], before[self.excel])
        self.assertEqual(before, {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in before})

    def test_02_extractor_has_no_model_input_and_does_not_replace_changed_word_quantity(self):
        self.assertEqual(list(inspect.signature(extract_files).parameters), ['word', 'excel', 'layout_path'])
        self.write_word(material=MATERIAL_TEXT.replace('8 个', '9 个'))
        observed = self.extracted()
        self.assertEqual(observed['confirmation']['materials'][0]['qty'], '9')
        self.assertEqual(self.model['materials'][0]['qty'], '8')
        with self.assertRaisesRegex(ValidationError, 'quantity mismatch'):
            verify_readback(reconcile(self.model), observed)
        self.layout['word']['materials'][0]['fields'] = {'qty': {'value': '8'}}
        self.save_json(self.layout_path, self.layout)
        with self.assertRaisesRegex(ValidationError, 'literal values are forbidden'):
            self.extracted()

    def test_03_changed_excel_quantity_is_observed_not_filled_from_word_or_model(self):
        self.write_excel({'D2': xcell('D2', 9), 'E2': xcell('E2', 9)})
        observed = self.extracted()
        self.assertEqual(observed['ledger']['rows'][0]['in_qty'], '9')
        self.assertEqual(observed['confirmation']['materials'][0]['qty'], '8')
        with self.assertRaisesRegex(ValidationError, 'quantity mismatch'):
            verify_readback(reconcile(self.model), observed)

    def test_04_word_specification_change_is_rejected(self):
        self.write_word(material=MATERIAL_TEXT.replace('规格A', '规格B'))
        self.assertEqual(self.extracted()['confirmation']['materials'][0]['spec'], '规格B')
        with self.assertRaisesRegex(ValidationError, 'spec mismatch'):
            self.verified()

    def test_05_excel_specification_change_is_rejected(self):
        self.write_excel({'B2': inline('B2', '规格B')})
        with self.assertRaisesRegex(ValidationError, 'aggregate|spec'):
            self.verified()

    def test_06_full_left_work_display_text_is_checked_even_when_name_and_quantity_match(self):
        self.write_word(work=WORK_TEXT.replace('按图配置', '改变施工做法'))
        observed = self.extracted()['confirmation']['works'][0]
        self.assertEqual((observed['name'], observed['qty']), ('成品安装', '8'))
        with self.assertRaisesRegex(ValidationError, 'full work text mismatch'):
            self.verified()

    def test_07_missing_or_duplicate_word_work_mapping_cannot_claim_coverage(self):
        for mode in ('missing', 'duplicate'):
            with self.subTest(mode=mode):
                layout = layout_fixture()
                layout['word']['works'] = [] if mode == 'missing' else layout['word']['works'] + [
                    {'id': 'W2', 'source': {'table': 1, 'row': 1, 'cell': 1}}]
                self.save_json(self.layout_path, layout)
                with self.assertRaisesRegex(ValidationError, 'coverage mismatch'):
                    self.extracted()

    def test_08_missing_or_duplicate_word_material_mapping_cannot_claim_coverage(self):
        for mode in ('missing', 'duplicate'):
            with self.subTest(mode=mode):
                layout = layout_fixture()
                if mode == 'missing':
                    layout['word']['materials'] = []
                else:
                    second = deepcopy(layout['word']['materials'][0]); second['id'] = 'M2'
                    layout['word']['materials'].append(second)
                self.save_json(self.layout_path, layout)
                with self.assertRaisesRegex(ValidationError, 'coverage mismatch'):
                    self.extracted()

    def test_09_extra_word_material_block_or_work_row_is_not_ignored(self):
        for role in ('material', 'work'):
            with self.subTest(role=role):
                if role == 'material':
                    self.write_word(material=MATERIAL_TEXT + '\n' + MATERIAL_TEXT)
                else:
                    self.write_word(extra_rows=word_row(WORK_TEXT, ''))
                with self.assertRaisesRegex(ValidationError, 'coverage mismatch'):
                    self.extracted()

    def test_10_every_actual_word_table_requires_exactly_one_coverage_rule(self):
        self.write_word(extra_tables=word_table(word_row(WORK_TEXT, MATERIAL_TEXT)))
        with self.assertRaisesRegex(ValidationError, 'all actual Word tables'):
            self.extracted()

    def test_11_excel_extra_material_and_duplicate_aggregate_rows_are_rejected(self):
        for name in ('另种成品', '标准成品'):
            with self.subTest(name=name):
                self.write_excel(extra_rows=xrow(5, self.ledger_row(5, name=name)))
                self.assertEqual(len(self.extracted()['ledger']['rows']), 2)
                with self.assertRaisesRegex(ValidationError, 'duplicate aggregate|missing/extra aggregate'):
                    self.verified()

    def test_12_missing_excel_material_row_is_rejected(self):
        self.write_excel(no_data=True)
        self.assertEqual(self.extracted()['ledger']['rows'], [])
        with self.assertRaisesRegex(ValidationError, 'missing/extra aggregate'):
            self.verified()

    def test_13_text_numeric_cells_are_not_accepted_as_actual_numeric_quantities(self):
        self.write_excel({'D2': inline('D2', '8')})
        with self.assertRaisesRegex(ValidationError, 'numeric Excel cell'):
            self.extracted()

    def test_14_date_formatted_serial_is_not_a_quantity_and_merge_is_not_backfilled(self):
        self.write_excel({'D2': xcell('D2', 8, style=1)})
        with self.assertRaisesRegex(ValidationError, 'numeric Excel cell'):
            self.extracted()
        self.write_excel(extra_xml='<mergeCells><mergeCell ref="D2:E2"/></mergeCells>')
        with self.assertRaisesRegex(ValidationError, 'merge continuation'):
            self.extracted()

    def test_15_blank_date_policy_is_enforced_for_word_and_excel(self):
        for role in ('word', 'excel'):
            with self.subTest(role=role):
                self.write_word(date='2025-01-02' if role == 'word' else '')
                self.write_excel({'F2': xcell('F2', 45659, style=1)} if role == 'excel' else {})
                with self.assertRaisesRegex(ValidationError, 'date.*blank|in_date.*blank'):
                    self.verified()

    def test_16_signature_fields_must_be_blank_in_both_files(self):
        for role in ('word', 'excel'):
            with self.subTest(role=role):
                self.write_word(signature='某签名' if role == 'word' else '')
                self.write_excel({'I2': inline('I2', '某签名')} if role == 'excel' else {})
                with self.assertRaisesRegex(ValidationError, 'signature|blank field'):
                    self.extracted()

    def test_17_missing_and_empty_numeric_formula_caches_are_rejected(self):
        for empty in (False, True):
            with self.subTest(empty_v=empty):
                self.write_excel({'D2': xcell('D2', formula='4+4', empty_v=empty)})
                with self.assertRaises(ValidationError):
                    self.extracted()

    def test_18_saved_formula_error_and_stale_numeric_cache_are_rejected(self):
        for replacement in (xcell('D2', '#DIV/0!', kind='e', formula='1/0'),
                            xcell('D2', 8, formula='4+5')):
            with self.subTest(cell=replacement):
                self.write_excel({'D2': replacement})
                with self.assertRaises(ValidationError):
                    self.extracted()

    def test_19_balance_requires_real_balance_even_for_a_correct_formula_cache(self):
        for replacement in (xcell('H2', 1), xcell('H2', 1, formula='D2-E2+1')):
            with self.subTest(cell=replacement):
                self.write_excel({'H2': replacement})
                with self.assertRaisesRegex(ValidationError, 'wrong balance'):
                    self.extracted()
        self.write_excel({'D2': xcell('D2', 8, formula='4+4'), 'H2': xcell('H2', 0, formula='D2-E2')})
        self.assertTrue(self.verified()['artifact_verified'])

    def test_20_unknown_quantities_remain_null_and_do_not_become_zero(self):
        self.write_word(material=MATERIAL_TEXT.replace('8 个', ' 个'))
        self.write_excel({'D2': xcell('D2'), 'E2': xcell('E2'), 'H2': xcell('H2')})
        observed = self.extracted()
        self.assertIsNone(observed['confirmation']['materials'][0]['qty'])
        self.assertIsNone(observed['ledger']['rows'][0]['in_qty'])
        self.assertIsNone(observed['ledger']['rows'][0]['balance'])
        with self.assertRaisesRegex(ValidationError, 'quantity mismatch'):
            verify_readback(reconcile(self.model), observed)
        self.model['materials'][0]['qty'] = None
        self.model['materials'][0]['pending_reason'] = '待核数量'
        report = verify_readback(reconcile(self.model), observed)
        self.assertTrue(report['artifact_verified'])
        self.assertFalse(report['complete'])

    def test_21_unrelated_missing_formula_cache_is_local_and_dependencies_are_checked(self):
        self.write_excel(extra_cells=xcell('Z2', formula='100+1'))
        self.assertTrue(self.verified()['artifact_verified'])
        self.write_excel({'D2': xcell('D2', 8, formula='Z2')}, extra_cells=xcell('Z2', formula='4+4'))
        with self.assertRaises(ValidationError):
            self.extracted()

    def test_22_direct_outputs_cannot_overwrite_inputs_or_each_other(self):
        inputs = (self.word, self.excel, self.model_path, self.layout_path)
        before = {p: p.read_bytes() for p in inputs}
        for source in inputs:
            for target in ('report', 'observation'):
                with self.subTest(source=source.name, output=target):
                    result = self.cli(**{target: source})
                    self.assertNotEqual(result.returncode, 0)
                    self.assertEqual(source.read_bytes(), before[source])
        self.report_path.write_text('existing report', encoding='utf-8')
        result = self.cli(observation=self.report_path)
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(self.report_path.read_text(encoding='utf-8'), 'existing report')

    def test_23_failed_new_extraction_invalidates_old_success_outputs(self):
        for mode in ('unreadable_office', 'invalid_model', 'invalid_mapping'):
            with self.subTest(mode=mode):
                self.write_word()
                self.save_json(self.model_path, self.model)
                self.save_json(self.layout_path, self.layout)
                self.assertEqual(self.cli().returncode, 0)
                previous = self.readback_path.read_bytes()
                if mode == 'unreadable_office':
                    self.word.write_bytes(b'not an office file')
                elif mode == 'invalid_model':
                    bad_model = deepcopy(self.model); bad_model['schema_version'] = 'invalid'
                    self.save_json(self.model_path, bad_model)
                else:
                    bad_layout = deepcopy(self.layout); bad_layout['word']['works'] = []
                    self.save_json(self.layout_path, bad_layout)
                result = self.cli()
                self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
                report = json.loads(self.report_path.read_text(encoding='utf-8'))
                self.assertFalse(report['artifact_verified'])
                if self.readback_path.exists():
                    failed = json.loads(self.readback_path.read_text(encoding='utf-8'))
                    self.assertIs(failed.get('extraction_valid'), False)
                    self.assertIs(failed.get('artifact_verified'), False)
                    self.assertIn('error', failed)
                    self.assertNotEqual(self.readback_path.read_bytes(), previous)

    def test_24_model_mismatch_retains_new_real_observations_not_previous_success(self):
        self.assertEqual(self.cli().returncode, 0)
        self.write_excel({'D2': xcell('D2', 9), 'E2': xcell('E2', 9)})
        self.assertNotEqual(self.cli().returncode, 0)
        report = json.loads(self.report_path.read_text(encoding='utf-8'))
        observed = json.loads(self.readback_path.read_text(encoding='utf-8'))
        self.assertFalse(report['artifact_verified'])
        self.assertEqual(observed['ledger']['rows'][0]['in_qty'], '9')
        self.assertEqual(observed['extraction']['sources']['ledger']['sha256'], hashlib.sha256(self.excel.read_bytes()).hexdigest())

    def test_25_standalone_readback_cli_inspect_extract_failure_and_output_protection(self):
        self.assertEqual(self.standalone('inspect').returncode, 0)
        self.assertEqual(json.loads(self.readback_path.read_text(encoding='utf-8'))['schema_version'], 'physical-materials-inventory/1')
        self.assertEqual(self.standalone('extract').returncode, 0)
        self.assertEqual(json.loads(self.readback_path.read_text(encoding='utf-8'))['confirmation']['materials'][0]['qty'], '8')
        original = self.word.read_bytes()
        self.assertNotEqual(self.standalone(output=self.word).returncode, 0)
        self.assertEqual(self.word.read_bytes(), original)
        self.write_excel({'D2': inline('D2', '8')})
        self.assertNotEqual(self.standalone().returncode, 0)
        failed = json.loads(self.readback_path.read_text(encoding='utf-8'))
        self.assertFalse(failed['extraction_valid'])
        self.assertFalse(failed['artifact_verified'])

    def test_26_merged_signature_from_header_and_formula_dependency_are_rejected(self):
        # The signer is in row 1, outside first_data_row=2. I2 has no saved
        # value, but belongs to the same visible merged signature cell.
        self.write_excel(extra_xml='<mergeCells><mergeCell ref="I1:I2"/></mergeCells>')
        with zipfile.ZipFile(self.excel, 'r') as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        part = 'xl/worksheets/sheet1.xml'
        xml = parts[part].decode('utf-8')
        xml = xml.replace('</row>', inline('I1', '某签名') + '</row>', 1)
        parts[part] = xml.encode('utf-8')
        with zipfile.ZipFile(self.excel, 'w', zipfile.ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        with self.assertRaisesRegex(ValidationError, 'merge continuation'):
            self.extracted()

        # A continuation with its own saved numeric value is still not an
        # independently addressable quantity. Its cache must not legitimize it.
        self.write_excel({'D2': xcell('D2', 8, formula='K2')},
                         extra_cells=xcell('J2', 100) + xcell('K2', 8),
                         extra_xml='<mergeCells><mergeCell ref="J2:K2"/></mergeCells>')
        with self.assertRaisesRegex(ValidationError, 'merge continuation'):
            self.extracted()


if __name__ == '__main__':
    unittest.main()
