from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]


class Reports(unittest.TestCase):
    def test_cli(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(d)/'demo.xlsx'
            wb = Workbook()
            wb.active.append(['کد کالا','نام کالا','تاریخ شروع','سالم','ضایعات','مرکز کاری'])
            wb.active.append(['001','Test','1405/01/01',100,4,'A'])
            wb.active.append(['001','Test','1404/01/01',900,6,'A'])
            wb.save(src)
            original = src.read_bytes()
            for ext in ('xlsm','xlsx'):
                dest = src.with_name('report.'+ext)
                subprocess.run([sys.executable, str(ROOT/'weekly_matrix.py'), str(src), '--year','1405','--output',str(dest)], check=True, stdout=subprocess.PIPE)
                with ZipFile(dest) as z:
                    self.assertIsNone(z.testzip())
                    self.assertEqual('xl/vbaProject.bin' in z.namelist(), ext=='xlsm')
                    for i in (1,3):
                        self.assertIn(b'slicerCacheHideItemsWithNoData', z.read(f'xl/slicerCaches/slicerCache{i}.xml'))
                out = load_workbook(dest, read_only=True)
                try:
                    sheet = out['ماهانه - سالم و ضایعات']
                    self.assertEqual([sheet[p].value for p in ('A3','E3','E4','F3')], ['001',100,4,0])
                finally:
                    out.close()
            self.assertEqual(original,src.read_bytes())
