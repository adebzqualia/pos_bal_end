"""Independent mapping checks with small source-shaped KPI fixtures."""
import copy
import unittest

from pipeline.legacy import migrate_history
from pipeline.normalize import normalize_reports


def metric(value, currency='EUR', kind='amount', scale=1, status='reported'):
    return {'value':value,'status':status,'unit':{'kind':kind,'currency':currency,'scale':scale},'source_address':'KPI_2!B10'}


def report(entity='Belgium',currency='EUR'):
    def row(id,label,value):
        return {'id':id,'label':label,'kind':'detail','values':{'total':metric(value,currency),'2026-06':metric(value,currency)}}
    rows=[row('stock_amount','Stock',100),row('processed_amount','Processed',70),
          row('remaining_amount','Expected amount',30),row('processed_category_1_amount','With client refund:',50),
          row('processed_category_2_amount','With public authorities refund:',15),
          row('processed_category_3_amount','Without refund:',5)]
    return {'entity':entity,'currency':currency,'amount_scale':1,'reporting_date':'2026-06-30',
            'kpis':{'KPI_1':{'sections':{'arbitrary_saved_data':{'extra':123}}},
                    'KPI_2':{'sections':{'efficiency_by_vintage':{'columns':[{'id':'total','label':'Total'}],'rows':rows},
                            'efficiency_by_month':{'columns':[{'id':'2026-06','period':{'month':'2026-06'}}],
                            'rows':rows+[row('new_amount','Incoming',100),row('new_count','Contracts',10),row('processed_count','Processed count',7)]}}}},
            'additional_reports':[], 'additional_sections':[{'important_source_detail':99}]}


class NormalizeTests(unittest.TestCase):
    def test_belgium_retains_authority_refunds_not_all_processed(self):
        source=report(); snapshot=normalize_reports([source],'2026Q2',{'EUR':1})
        e=snapshot['countries']['BE']; self.assertEqual(e['stock']['total']['total'],45)
        self.assertEqual(e['stock']['total']['held'],15)
        self.assertEqual(e['flows'][0]['authority_refund'],15)
        self.assertEqual(e['flows'][0]['unreachable'],5)
        self.assertEqual(snapshot['raw_reports'],[source])

    def test_standard_retains_unreachable(self):
        e=normalize_reports([report('France')],'2026Q2',{})['countries']['FR']
        self.assertEqual(e['stock']['total']['total'],35)

    def test_missing_present_category_is_not_zero(self):
        r=report();r['kpis']['KPI_2']['sections']['efficiency_by_vintage']['rows'][-2]['values']['total']=metric(None,status='unavailable')
        e=normalize_reports([r],'2026Q2',{})['countries']['BE']
        self.assertIsNone(e['stock']['total']['held']);self.assertIsNone(e['stock']['total']['total'])
        self.assertEqual(e['stock']['total']['pending'],30)

    def test_explicit_zero_survives(self):
        r=report();r['kpis']['KPI_2']['sections']['efficiency_by_vintage']['rows'][-2]['values']['total']=metric(0)
        e=normalize_reports([r],'2026Q2',{})['countries']['BE']
        self.assertEqual(e['stock']['total']['held'],0)
        self.assertEqual(e['stock']['total']['total'],30)

    def test_metric_scale_is_applied_once(self):
        r=report();r['amount_scale']=1000
        s=r['kpis']['KPI_2']['sections']['efficiency_by_vintage']
        s['rows'][2]['values']['total']=metric(2,scale=1000)
        e=normalize_reports([r],'2026Q2',{})['countries']['BE']
        self.assertEqual(e['stock']['total']['pending'],2000)
        self.assertEqual(e['stock']['total']['held'],15)

    def test_metric_currency_is_converted_to_canonical_local_units(self):
        r=report('UK','GBP')
        r['kpis']['KPI_2']['sections']['efficiency_by_vintage']['rows'][2]['values']['total']=metric(20,'EUR')
        e=normalize_reports([r],'2026Q2',{'GBP':.85})['countries']['UK']
        self.assertEqual(e['stock']['total']['pending'],17)
        missing=normalize_reports([r],'2026Q2',{})['countries']['UK']
        self.assertIsNone(missing['stock']['total']['pending'])
        self.assertTrue(any('Missing FX' in issue for issue in missing['issues']))

    def test_unknown_category_is_not_silently_zeroed(self):
        r=report();r['kpis']['KPI_2']['sections']['efficiency_by_vintage']['rows'][-1]['label']='An unrecognized processing rule'
        e=normalize_reports([r],'2026Q2',{})['countries']['BE']
        self.assertIsNone(e['stock']['total']['categories']['other'])
        self.assertTrue(any('Unmapped' in issue for issue in e['issues']))

    def test_explicit_cst_is_separate_and_zero_is_valid(self):
        r=report('Denmark','DKK');r['cst']=0
        e=normalize_reports([r],'2026Q2',{'DKK':7.5})['countries']['DK']
        self.assertEqual(e['cst'],0)
        self.assertEqual(e['stock']['total']['total'],30)

    def test_distribution_source_total_and_currency_are_preserved(self):
        r=report('UK','GBP')
        rows=[{'id':'band_0_1','kind':'detail','label':'0 - 1 EUR','values':{'count':metric(2,kind='count'),'amount':metric(10,'GBP')}},
              {'id':'total','kind':'total','label':'Total','values':{'count':metric(2,kind='count'),'amount':metric(12,'GBP')}}]
        r['kpis']['KPI_3']={'sections':{'balances_by_amount':{'rows':rows,'columns':[]}}}
        e=normalize_reports([r],'2026Q2',{'GBP':.85})['countries']['UK']
        bands=e['distributions']['bands']
        self.assertEqual(bands['total']['amount'],12)
        self.assertEqual(bands['rows'][0]['amount'],10)
        self.assertEqual(bands['threshold_currency'],'EUR')
        self.assertFalse(bands['complete'])

    def test_duplicate_and_wrong_date_rejected(self):
        with self.assertRaises(ValueError):normalize_reports([report(),report()],'2026Q2',{})
        with self.assertRaises(ValueError):normalize_reports([report()],'2026Q3',{})

    def test_nordic_parent_not_double_counted(self):
        parent=report('Nordics')
        parent['additional_reports']=[report('Denmark','DKK'),report('Norway','NOK'),report('Sweden','SEK')]
        s=normalize_reports([parent],'2026Q2',{'DKK':7.5,'NOK':10,'SEK':11})
        self.assertEqual(set(s['countries']),{'DK','NO','SE'})
        self.assertEqual(s['countries']['DK']['stock']['total']['held'],0)
        self.assertEqual(s['countries']['DK']['flows'][0]['other'],5)
        self.assertIsNone(s['countries']['DK']['cst'])

    def test_prior_romania_additional_report_is_not_current(self):
        r=report('Romania'); prior=report('Romania');prior['reporting_date']='2025-12-31';r['additional_reports']=[prior]
        s=normalize_reports([r],'2026Q2',{})
        self.assertEqual(set(s['countries']),{'RO'})
        self.assertEqual(s['raw_reports'][0]['additional_reports'][0]['reporting_date'],'2025-12-31')

    def test_brazil_total_does_not_invent_pending(self):
        r={'source_format':'brazil','entity':'Brazil','currency':'BRL','reporting_date':'2026-06-30',
           'stock_total':{'amount':100,'count':4},'stock_vintages':[{'vintage':'2026','amount':100,'count':4}],
           'calendar_movements':[{'month':'2026-06','in':7,'out':2,'in_count':1}]}
        e=normalize_reports([r],'2026Q2',{'BRL':5})['countries']['BR']
        self.assertEqual(e['stock']['total']['total'],100)
        self.assertIsNone(e['stock']['total']['pending'])
        self.assertEqual(e['movements'][0]['in'],7)


class LegacyTests(unittest.TestCase):
    def history(self, rate=None):
        e={'id':'UK','name':'UK','currency':'GBP','processed_fields':[],
           'stock':[],'flows':[],'historical_metrics':{'identified_eur':100,'oldest_amount':.9,'oldest_count':.8},
           'historical_vintages':[{'vintage':'2025','identified_eur':100,'remaining_eur':None}],
           'stock_bins':[],'stock_vintages':[]}
        fx=[{'currency':'EUR','rate':1}]+([{'currency':'GBP','rate':rate}] if rate else [])
        return {'schema_version':1,'snapshots':{'2026Q1':{'period':'2026Q1','entities':[e],'fx':fx}}}

    def test_missing_original_fx_does_not_manufacture_local_amount(self):
        old=self.history();new=migrate_history(old);s=new['snapshots']['2026Q1'];e=s['countries']['UK']
        self.assertIsNone(e['stock']['total']['total'])
        self.assertEqual(e['historical_metrics']['identified_eur'],100)
        self.assertEqual(e['historical_metrics']['oldest_amount'],.9)
        self.assertEqual(s['legacy_source'],old['snapshots']['2026Q1'])
        self.assertTrue(e['issues'])

    def test_back_conversion_uses_original_fx(self):
        e=migrate_history(self.history(.85))['snapshots']['2026Q1']['countries']['UK']
        self.assertEqual(e['stock']['total']['total'],85)

    def test_source_remaining_and_belgium_addback_preserved(self):
        h=self.history();e=h['snapshots']['2026Q1']['entities'][0]
        e.update(id='BE',name='Belgium',currency='EUR',stock_basis='source_remaining',use_source_stock_totals=True,
                 processed_fields=['refund','authority_refund','unreachable'],identified_addback_fields=['authority_refund'],
                 stock=[{'vintage':'2026','total':100,'refund':70,'authority_refund':5,'unreachable':0,'remaining_source':25}],
                 stock_totals={'total':100,'refund':70,'authority_refund':5,'unreachable':0,'remaining_source':25})
        result=migrate_history(h)['snapshots']['2026Q1']['countries']['BE']
        self.assertEqual(result['stock']['total']['total'],30)
        self.assertEqual(result['stock']['total']['pending'],25)

    def test_migration_does_not_mutate_source(self):
        old=self.history(.85);before=copy.deepcopy(old);migrate_history(old);self.assertEqual(old,before)


if __name__=='__main__':unittest.main()
