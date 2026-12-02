import math
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook
from pipeline.fx import parse_rates, validate_rates


class FxTests(unittest.TestCase):
    def workbook(self, root, tabs):
        path=Path(root)/'Taux.xlsx'; book=Workbook(); book.remove(book.active)
        for name, rates in tabs:
            sh=book.create_sheet(name); sh['F2']='TC'; sh['E2']='TM'
            for i,(currency,value) in enumerate(rates.items(),4):
                sh.cell(i,2,currency); sh.cell(i,6,value); sh.cell(i,5,999)
        book.save(path);book.close();return path

    def test_selects_current_closing_month_and_tc_not_tm(self):
        with tempfile.TemporaryDirectory() as root:
            path=self.workbook(root,[('2026.06',{'GBP':.8}),('2026.09',{'GBP':.9})])
            self.assertEqual(parse_rates(path,'2026Q3'),{'GBP':.9,'EUR':1})

    def test_october_is_neither_q2_nor_q3(self):
        with tempfile.TemporaryDirectory() as root:
            path=self.workbook(root,[('2026.10',{'GBP':.9})])
            for period in ('2026Q2','2026Q3'):
                with self.assertRaisesRegex(ValueError,'2026-10'):parse_rates(path,period)

    def test_undated_requires_explicit_date(self):
        with tempfile.TemporaryDirectory() as root:
            path=self.workbook(root,[('Sheet1',{'GBP':.9})])
            with self.assertRaisesRegex(ValueError,'undated'):parse_rates(path,'2026Q3')
            self.assertEqual(parse_rates(path,'2026Q3',{'date_override':'2026-09-30'})['GBP'],.9)

    def test_config_date_cannot_override_dated_wrong_month(self):
        with tempfile.TemporaryDirectory() as root:
            path=self.workbook(root,[('2026.10',{'GBP':.9})])
            with self.assertRaises(ValueError):parse_rates(path,'2026Q3',{'date_override':'2026-09-30'})

    def test_duplicate_currency_rejected(self):
        with tempfile.TemporaryDirectory() as root:
            path=Path(root)/'Taux.xlsx';book=Workbook();sh=book.active;sh.title='2026.09'
            sh['F2']='TC';sh['B4']='GBP';sh['F4']=.9;sh['B5']='GBP';sh['F5']=.8
            book.save(path);book.close()
            with self.assertRaisesRegex(ValueError,'duplicate'):parse_rates(path,'2026Q3')

    def test_bad_numeric_rates_rejected(self):
        for value in (0,-1,None,True,float('nan'),float('inf')):
            with self.assertRaises(ValueError):validate_rates({'GBP':value})
        with self.assertRaises(ValueError):validate_rates({'EUR':2})

    def test_french_decimal_and_fixed_eur(self):
        self.assertEqual(validate_rates({'ZAR':'20,1234'}),{'ZAR':20.1234,'EUR':1})


if __name__=='__main__':unittest.main()
