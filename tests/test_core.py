import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from excel_combiner_core import combine, key


class ExcelCombinerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.template = self.root / 'template.xlsx'
        self.output = self.root / 'output.xlsx'
        self.write(self.template, [['SKU', 'Title']])

    def tearDown(self):
        self.tmp.cleanup()

    def write(self, path, rows, second_sheet=None):
        book = Workbook()
        sheet = book.active
        for row in rows:
            sheet.append(row)
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = 's'
        if second_sheet:
            extra = book.create_sheet('Ignored')
            for row in second_sheet:
                extra.append(row)
        book.save(path)
        book.close()

    def run_merge(self, **kwargs):
        return combine(self.root, self.template, self.output, **kwargs)

    def test_preserves_text_and_reorders_headers(self):
        self.write(self.root / 'input.xlsx', [[' title ', 'sku'], ['=1+1', '00123']])
        self.run_merge()
        book = load_workbook(self.output, data_only=False)
        self.assertEqual(book.active['A2'].value, '00123')
        self.assertEqual(book.active['B2'].value, '=1+1')
        self.assertEqual(book.active['B2'].data_type, 's')
        book.close()

    def test_zero_is_not_normalized_to_empty_header(self):
        self.assertEqual(key(0), '0')

    def test_rerun_excludes_output_and_template(self):
        self.write(self.root / 'input.xlsx', [['SKU', 'Title'], ['001', 'Test']])
        self.run_merge()
        result = self.run_merge(overwrite=True)
        self.assertEqual((result['files'], result['rows']), (1, 1))

    def test_mismatch_keeps_previous_output(self):
        self.write(self.root / 'input.xlsx', [['wrong'], ['data']])
        self.output.write_bytes(b'keep')
        with self.assertRaisesRegex(ValueError, 'Header mismatch'):
            self.run_merge(overwrite=True)
        self.assertEqual(self.output.read_bytes(), b'keep')

    def test_extra_columns_rejected(self):
        self.write(self.root / 'input.xlsx', [['SKU', 'Title', 'extra'], ['001', 'Test', 'important']])
        with self.assertRaisesRegex(ValueError, 'unexpected'):
            self.run_merge()
        self.assertFalse(self.output.exists())

    def test_data_beyond_declared_header_rejected(self):
        self.write(self.root / 'input.xlsx', [['SKU', 'Title'], ['001', 'Test', 'hidden']])
        with self.assertRaisesRegex(ValueError, 'beyond the header'):
            self.run_merge()
        self.assertFalse(self.output.exists())

    def test_duplicate_headers(self):
        self.write(self.root / 'input.xlsx', [['sku', 'SKU'], ['a', 'b']])
        with self.assertRaisesRegex(ValueError, 'unique'):
            self.run_merge()

    def test_empty_input(self):
        with self.assertRaisesRegex(ValueError, 'No input'):
            self.run_merge()

    def test_empty_rows(self):
        self.write(self.root / 'input.xlsx', [['SKU', 'Title']])
        with self.assertRaisesRegex(ValueError, 'no data'):
            self.run_merge()

    def test_corrupt_file(self):
        (self.root / 'broken.xlsx').write_bytes(b'bad')
        with self.assertRaisesRegex(ValueError, 'No output written'):
            self.run_merge()

    def test_template_cannot_be_overwritten(self):
        with self.assertRaisesRegex(ValueError, 'template'):
            combine(self.root, self.template, self.template, True)

    def test_large_batch(self):
        self.write(self.root / 'input.xlsx', [['SKU', 'Title']] + [[f'{i:05}', 'Product'] for i in range(10000)])
        self.assertEqual(self.run_merge()['rows'], 10000)

    def test_existing_output_protected(self):
        self.output.write_bytes(b'keep')
        with self.assertRaises(FileExistsError):
            self.run_merge()

    def test_only_first_worksheet_is_merged(self):
        self.write(
            self.root / 'input.xlsx', [['SKU', 'Title'], ['001', 'First']],
            second_sheet=[['SKU', 'Title'], ['002', 'Second']],
        )
        self.run_merge()
        book = load_workbook(self.output, read_only=True)
        values = list(book.active.values)
        book.close()
        self.assertEqual(values, [('SKU', 'Title'), ('001', 'First')])

    def test_progress_callback_reports_each_file(self):
        self.write(self.root / 'a.xlsx', [['SKU', 'Title'], ['001', 'A']])
        self.write(self.root / 'b.xlsx', [['SKU', 'Title'], ['002', 'B']])
        seen = []
        self.run_merge(progress=lambda current, total, name: seen.append((current, total, name)))
        self.assertEqual([item[:2] for item in seen], [(1, 2), (2, 2)])


if __name__ == '__main__':
    unittest.main()
