import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook
from excel_combiner_core import combine

class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
        self.template=self.root/'template.xlsx';self.output=self.root/'output.xlsx'
        self.write(self.template,[['SKU','Title']])
    def tearDown(self): self.tmp.cleanup()
    def write(self,path,rows):
        b=Workbook();s=b.active
        for row in rows:
            s.append(row)
            for c in s[s.max_row]:
                if isinstance(c.value,str): c.data_type='s'
        b.save(path);b.close()
    def run_merge(self,**kw): return combine(self.root,self.template,self.output,**kw)
    def test_preserves_text_and_reorders_headers(self):
        self.write(self.root/'input.xlsx',[[' title ','sku'],['=1+1','00123']])
        self.run_merge();b=load_workbook(self.output)
        self.assertEqual(b.active['A2'].value,'00123');self.assertEqual(b.active['B2'].data_type,'s');b.close()
    def test_rerun_excludes_output_and_template(self):
        self.write(self.root/'input.xlsx',[['SKU','Title'],['001','Test']])
        self.run_merge();r=self.run_merge(overwrite=True)
        self.assertEqual((r['files'],r['rows']),(1,1))
    def test_mismatch_keeps_previous_output(self):
        self.write(self.root/'input.xlsx',[['wrong'],['data']]);self.output.write_bytes(b'keep')
        with self.assertRaisesRegex(ValueError,'Header mismatch'): self.run_merge(overwrite=True)
        self.assertEqual(self.output.read_bytes(),b'keep')
    def test_extra_columns_rejected(self):
        self.write(self.root/'input.xlsx',[['SKU','Title','extra'],['001','Test','important']])
        with self.assertRaisesRegex(ValueError,'unexpected'): self.run_merge()
        self.assertFalse(self.output.exists())
    def test_duplicate_headers(self):
        self.write(self.root/'input.xlsx',[['sku','SKU'],['a','b']])
        with self.assertRaisesRegex(ValueError,'unique'): self.run_merge()
    def test_empty_input(self):
        with self.assertRaisesRegex(ValueError,'No input'): self.run_merge()
    def test_empty_rows(self):
        self.write(self.root/'input.xlsx',[['SKU','Title']])
        with self.assertRaisesRegex(ValueError,'no data'): self.run_merge()
    def test_corrupt_file(self):
        (self.root/'broken.xlsx').write_bytes(b'bad')
        with self.assertRaisesRegex(ValueError,'No output written'): self.run_merge()
    def test_template_cannot_be_overwritten(self):
        with self.assertRaisesRegex(ValueError,'template'): combine(self.root,self.template,self.template,True)
    def test_large_batch(self):
        self.write(self.root/'input.xlsx',[['SKU','Title']]+[[f'{i:05}','Product'] for i in range(10000)])
        self.assertEqual(self.run_merge()['rows'],10000)
    def test_existing_output_protected(self):
        self.output.write_bytes(b'keep')
        with self.assertRaises(FileExistsError): self.run_merge()

if __name__=='__main__': unittest.main()
