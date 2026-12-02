"""Synthetic inputs verify calculation logic, not the truncated sample totals."""
from datetime import datetime
import json
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook

from pipeline.extract import extract_quarter, load_extraction_config
from positive_balance_kpi.mixed import process_file
from positive_balance_kpi.nordics import calculate_nordics


def standard(path, rows):
    workbook=Workbook();sheet=workbook.active;sheet.title='Base'
    sheet.append(['Amount','Date of positive balance','Decision Status'])
    for row in rows:sheet.append(row)
    workbook.save(path)


def nordics(path, rows, far_row=False, formula_eur=False, omit_eur=False):
    workbook=Workbook();sheet=workbook.active;sheet.title='Base'
    names=['Amount in euro','Date of positive balance','Decision status','Country','Amount in local currency']
    if omit_eur:names=names[1:]
    for col,name in enumerate(names,1):sheet.cell(4,col,name)
    for i,record in enumerate(rows,5):
        record=list(record)
        if formula_eur:record[0]='=Parameters!B1*E'+str(i)
        if omit_eur:record=record[1:]
        target=16639 if far_row and i==5+len(rows)-1 else i
        for col,value in enumerate(record,1):sheet.cell(target,col,value)
    workbook.save(path)


def options(profile, year=2027):
    return {'profile':profile,'reporting_date':f'{year}-06-30','stock_year':year,
            'currency':'EUR','country':profile.title(),'amount_unit':'units',
            'calculation_mode':'dynamic_all_rows','derive_eur_from_local':True}


class ExtractionTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
    def tearDown(self):self.tmp.cleanup()

    def test_base_only_standard_extends_new_year_keeps_old_vintages(self):
        path=self.root/'BELGIUM.xlsx'
        standard(path,[(100,datetime(2027,1,1),None),(40,datetime(2026,5,1),'Refund_A'),(20,datetime(2018,5,1),None)])
        report=process_file(path,folder='base',options=options('belgium'))
        cells=report['source_sheets']['KPI_3']['cells']
        self.assertEqual(cells['B14']['value'],2018)
        self.assertEqual(cells['D14']['value'],20)
        self.assertEqual(cells['B23']['value'],2027)
        self.assertEqual(cells['D23']['value'],100)
        self.assertEqual(cells['D24']['value'],160)
        self.assertEqual(cells['C24']['value'],3)
        self.assertTrue(any(r['label']==2027 for r in report['kpis']['KPI_3']['sections']['balances_by_positive_balance_date']['rows']))

    def test_austria_base_does_not_invent_independent_kpi3(self):
        path=self.root/'AUSTRIA.xlsx';standard(path,[(100,datetime(2026,5,1),None)])
        report=process_file(path,folder='base',options=options('austria',2026))
        self.assertIsNone(report['source_sheets']['KPI_3']['cells']['D11']['value'])
        self.assertEqual(report['quality']['status'],'partial')

    def test_missing_uk_rules_are_actionable_and_not_substituted(self):
        folder=self.root/'Q2_2026'/'Base';folder.mkdir(parents=True)
        standard(folder/'UK.xlsx',[(100,datetime(2026,5,1),None)])
        config=load_extraction_config();config['fx']={'EUR':1,'GBP':.86}
        result=extract_quarter(folder.parent,'2026Q2',config)
        self.assertEqual(len(result['errors']),1)
        self.assertIn('freeze_profile.py',result['errors'][0]['message'])
        self.assertFalse(result['reports'])

    def test_nordics_all_rows_and_base_only_formula_eur(self):
        path=self.root/'NORDICS.xlsx'
        rows=[(20,datetime(2026,1,5),None,'Denmark',200),(30,datetime(2026,2,5),None,'Denmark',300)]
        nordics(path,rows,far_row=True,formula_eur=True)
        params=options('nordics',2026)
        result=calculate_nordics(path,params,fx_rates={'DKK':.1,'NOK':.1,'SEK':.1})
        self.assertEqual(result['source']['statistics']['derived_eur_amounts'],2)
        self.assertEqual(result['sheets']['DEN_KPI_1']['cells']['B14']['value'],500)
        self.assertEqual(result['sheets']['KPI_1']['cells']['B14']['value'],50)
        self.assertTrue(any(i['code']=='DYNAMIC_ALL_BASE_ROWS' for i in result['issues']))
        # Source-compatible mode still excludes physical rows beyond 16638.
        nordics(path,rows,far_row=True)
        params['calculation_mode']='source_compatible'
        old=calculate_nordics(path,params,fx_rates={'DKK':.1,'NOK':.1,'SEK':.1})
        self.assertEqual(old['sheets']['DEN_KPI_1']['cells']['B14']['value'],200)
        self.assertEqual(old['sheets']['KPI_1']['cells']['B14']['value'],20)

    def test_nordics_2027_calendars_keep_2018_and_add_2027(self):
        path=self.root/'NORDICS.xlsx'
        nordics(path,[(20,datetime(2018,5,1),None,'Denmark',200),
                      (30,datetime(2027,2,1),None,'Denmark',300)],omit_eur=True)
        result=calculate_nordics(path,options('nordics'),fx_rates={'DKK':.1,'NOK':.1,'SEK':.1})
        cells=result['sheets']['DEN_KPI_3']['cells']
        self.assertEqual(cells['B14']['value'],2018)
        self.assertEqual(cells['D14']['value'],200)
        self.assertEqual(cells['B23']['value'],2027)
        self.assertEqual(cells['D23']['value'],300)
        self.assertEqual(cells['D24']['value'],500)
        self.assertEqual(result['sheets']['DEN_KPI_1']['cells']['A13']['value'],2027)
        self.assertEqual(result['sheets']['DEN_KPI_1']['cells']['B13']['value'],300)
        self.assertEqual(result['sheets']['DEN_KPI_2']['cells']['G35']['value'],300)
        self.assertEqual(result['sheets']['DEN_KPI_3']['cells']['D11']['value'],500)

    def test_wrong_quarter_fx_and_duplicate_country_are_explicit_errors(self):
        folder=self.root/'Q2_2026';folder.mkdir()
        standard(folder/'Belgium.xlsx',[(100,datetime(2026,5,1),None)])
        standard(folder/'Belgique.xlsx',[(100,datetime(2026,5,1),None)])
        book=Workbook();s=book.active;s.title='2026.10';s['B2']='Currency';s['F2']='TC';s['B4']='GBP';s['F4']=.85;book.save(folder/'Taux.xlsx')
        result=extract_quarter(folder,'2026Q2')
        self.assertTrue(any(i['code']=='FX_ERROR' for i in result['errors']))
        self.assertTrue(any('Duplicate input' in i['message'] for i in result['errors']))
        self.assertEqual(next(f for f in result['files'] if f['route']=='fx')['status'],'error')

    def test_unknown_period_and_nonfinite_fx_are_rejected(self):
        with self.assertRaises(ValueError):extract_quarter(self.root,'2026Q5')
        config=load_extraction_config();config['fx']={'GBP':float('nan')}
        with self.assertRaises(ValueError):extract_quarter(self.root,'2026Q2',config)


if __name__=='__main__':unittest.main()
