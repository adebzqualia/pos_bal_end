"""History-to-editable-input mapping tests; no real customer rows required."""
from copy import deepcopy
from pathlib import Path
import sys
import tempfile
import unittest

import openpyxl

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from pipeline.report import generate_report,prepare_inputs,_group_vintages


def entity(currency='EUR'):
    return {'currency':currency,'stock':{'total':{'pending':100,'held':20,'total':120},
        'vintages':[{'label':'<2025','pending':30,'held':5,'total':35},
                    {'label':'2025','pending':30,'held':5,'total':35},
                    {'label':'2026','pending':40,'held':10,'total':50}]},
        'flows':[{'month':f'2026-{month:02d}','amount':month*100,'count':month*10,
                  'processed':month*80,'processed_count':month*8,'refund':month*80,
                  'unreachable':0,'false_positive':0,'authority_refund':0,'other':0}
                 for month in range(1,10)],
        'distributions':{'bands':{'threshold_currency':currency,
            'rows':[{'label':'0 - 1','count':4,'amount':2},
                    {'label':'> 1 000','count':1,'amount':2000}],
            'total':{'count':5,'amount':2002}},
            'vintages':{'complete':True,'rows':[{'label':'2026','count':5,'amount':2002}],
                        'total':{'count':5,'amount':2002}}},
        'comments':['Example source note']}


def history():
    return {'snapshots':{p:{'period':p,'fx':{'EUR':1,'GBP':2,'ZAR':10,'BRL':5,'DKK':7,'NOK':11,'SEK':10},
        'countries':{'FR':entity(),'DE':entity(),'AT':entity(),'UK':entity('GBP')}}
        for p in ('2026Q2','2026Q3')}}


class MappingTests(unittest.TestCase):
    def test_current_rates_only_and_unchanged_history(self):
        data=history();data['snapshots']['2026Q2']['fx']['GBP']=99
        before=deepcopy(data)
        config,seed,issues=prepare_inputs(data,'2026Q3')
        self.assertEqual(seed['Taux','GBP','rate'],2)
        self.assertEqual(seed['Stock','2026Q2','UK','TOTAL','pending'],100)
        self.assertEqual(seed['Stock','2026Q3','UK','TOTAL','pending'],100)
        self.assertEqual(data,before)

    def test_zero_and_missing_remain_distinct(self):
        data=history();stock=data['snapshots']['2026Q3']['countries']['FR']['stock']['total']
        stock['pending']=0;stock['held']=None
        _,seed,_=prepare_inputs(data,'2026Q3')
        self.assertEqual(seed['Stock','2026Q3','FR','TOTAL','pending'],0)
        self.assertNotIn(('Stock','2026Q3','FR','TOTAL','held'),seed)
        self.assertEqual(seed['Stock','2026Q3','FR','TOTAL','reported_total'],120)

    def test_ambiguous_uk_bands_do_not_become_local(self):
        data=history()
        data['snapshots']['2026Q3']['countries']['UK']['distributions']['bands']['threshold_currency']='unconfirmed_source_EUR'
        _,seed,issues=prepare_inputs(data,'2026Q3')
        self.assertFalse(any(k[:4]==('Repartition stock','2026Q3','UK','bands') for k in seed))
        self.assertTrue(any(x['country']=='UK' and 'not confirmed' in x['message'] for x in issues))

    def test_whole_vintage_bucket_merges_but_never_splits(self):
        warnings=[]
        rows=[{'label':'<2019','amount':100,'count':3},{'label':'2026','amount':20,'count':1}]
        actual=_group_vintages(rows,['<2018','2018','2019','2026'],('amount','count'),True,warnings.append)
        self.assertIsNone(actual['<2018']['amount'])
        self.assertIsNone(actual['2018']['count'])
        self.assertEqual(actual['2019']['amount'],0)
        self.assertEqual(actual['2026']['amount'],20)
        self.assertEqual(len(warnings),1)

    def test_duplicate_flow_rejected(self):
        data=history();flows=data['snapshots']['2026Q3']['countries']['FR']['flows']
        flows.append(deepcopy(flows[-1]))
        with self.assertRaisesRegex(ValueError,'Duplicate monthly flow'):
            prepare_inputs(data,'2026Q3')

    def test_complete_stock_total_does_not_invent_pending_zeros(self):
        warnings=[]
        rows=[{'label':'2026','total':100,'pending':None,'held':None}]
        actual=_group_vintages(rows,['<2025','2025','2026'],('total','pending','held'),True,warnings.append)
        self.assertEqual(actual['2025']['total'],0)
        self.assertIsNone(actual['2025']['pending'])
        self.assertIsNone(actual['2025']['held'])

    def test_historical_buckets_keep_source_labels(self):
        data=history()
        data['snapshots']['2026Q3']['countries']['FR']['distributions']['vintages']['rows']=[
            {'label':'<2019','count':3,'amount':500},{'label':'2026','count':2,'amount':1502}]
        config,seed,issues=prepare_inputs(data,'2026Q3')
        country=next(c for c in config['countries'] if c['id']=='FR')
        self.assertEqual(country['vintage_labels'],['<2019','2026'])
        self.assertEqual(seed['Repartition stock','2026Q3','FR','vintages','<2019','amount'],500)

    def test_currency_changes_do_not_relabel_prior_values(self):
        data=history();data['snapshots']['2026Q2']['countries']['UK']['currency']='EUR'
        _,seed,issues=prepare_inputs(data,'2026Q3')
        self.assertNotIn(('Stock','2026Q2','UK','TOTAL','pending'),seed)
        self.assertTrue(any('differs between snapshots' in v['message'] for v in issues))

    def test_months_use_snapshot_not_just_month(self):
        data=history()
        for p in ('2026Q2','2026Q3'):
            flow=next(x for x in data['snapshots'][p]['countries']['FR']['flows'] if x['month']=='2026-06')
            flow['processed']=100 if p=='2026Q2' else 500
        _,seed,_=prepare_inputs(data,'2026Q3')
        self.assertEqual(seed['Flux','2026Q2','FR','2026-06','processed'],100)
        self.assertEqual(seed['Flux','2026Q3','FR','2026-06','processed'],500)
        self.assertNotIn(('Flux','2026Q3','FR','2026-03','amount'),seed)


class FilledWorkbookTests(unittest.TestCase):
    def test_inputs_stay_editable_and_charts_preserved(self):
        data=history()
        data['snapshots']['2026Q2']['countries']['FR']['historical_metrics']={'oldest_amount':.94}
        with tempfile.TemporaryDirectory() as tmp:
            result=generate_report(data,'2026Q3',Path(tmp)/'report.xlsx')
            book=openpyxl.load_workbook(result['path'])
            mapping={tuple(row['key']):row for row in result['mapping']['inputs'] if row['key']}
            key=('Stock','2026Q3','FR','TOTAL','pending')
            item=mapping[key];cell=book[item['sheet']][item['cell']]
            self.assertEqual(cell.value,100)
            self.assertFalse(cell.protection.locked)
            self.assertEqual(sum(len(s._charts) for s in book),21)
            self.assertEqual(book['CORE Stock']['K11'].data_type,'f')
            self.assertIn('Historical indicators',book.sheetnames)
            self.assertIn(book.calculation.calcMode,(None,'auto'))
            self.assertTrue(book.calculation.fullCalcOnLoad)
            book.close()


if __name__=='__main__':
    unittest.main()
