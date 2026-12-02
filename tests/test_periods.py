"""Quarter boundaries and snapshot identity in generated editable workbooks."""
from datetime import datetime
from pathlib import Path
import sys
import tempfile
import unittest

import openpyxl

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from pipeline.periods import canonical,closing_date,folder_name,previous
from pipeline.report import generate_report
from report.template import months


def snapshot(period, amount):
    year=int(period[:4])
    return {'period':period,'date':closing_date(period).isoformat(),'fx':{'EUR':1},
        'countries':{'FR':{'currency':'EUR',
            'stock':{'total':{'pending':amount,'held':0,'total':amount},
                'vintages':[{'label':str(year),'pending':amount,'held':0,'total':amount}],
                'vintages_complete':True},
            'flows':[{'month':month.strftime('%Y-%m'),'amount':amount,'count':10,
                'processed':amount/2,'processed_count':5,'refund':amount/2,
                'unreachable':0,'false_positive':0,'authority_refund':0,'other':0}
                for month in months(period)],
            'distributions':{'bands':{'rows':[],'total':{'count':10,'amount':amount},'threshold_currency':'EUR'},
                'vintages':{'rows':[{'label':str(year),'count':10,'amount':amount}],
                    'total':{'count':10,'amount':amount},'complete':True}},
            'comments':[]}}}


class PeriodBoundaryTests(unittest.TestCase):
    def test_quarter_name_and_previous_period(self):
        for quarter in range(1,5):
            period=f'2027Q{quarter}'
            self.assertEqual(canonical(f'Q{quarter}_2027'),period)
            self.assertEqual(folder_name(period),f'Q{quarter}_2027')
            self.assertEqual(previous(period),'2026Q4' if quarter==1 else f'2027Q{quarter-1}')
            self.assertEqual(closing_date(period).isoformat(),['2027-03-31','2027-06-30','2027-09-30','2027-12-31'][quarter-1])

    def test_q1_six_month_windows_cross_year_without_overlap_confusion(self):
        self.assertEqual([x.strftime('%Y-%m') for x in months('2027Q1')],
                         ['2026-10','2026-11','2026-12','2027-01','2027-02','2027-03'])
        self.assertEqual([x.strftime('%Y-%m') for x in months('2026Q4')],
                         ['2026-07','2026-08','2026-09','2026-10','2026-11','2026-12'])
        self.assertEqual(months('2028Q1')[4],datetime(2028,2,1))

    def test_all_generated_quarters_select_their_own_snapshots(self):
        with tempfile.TemporaryDirectory() as tmp:
            for quarter in range(1,5):
                with self.subTest(quarter=quarter):
                    period=f'2027Q{quarter}'; prior=previous(period)
                    history={'schema_version':2,'snapshots':{prior:snapshot(prior,200),period:snapshot(period,100)}}
                    result=generate_report(history,period,Path(tmp)/f'{period}.xlsx')
                    mapping={tuple(row['key']):row for row in result['mapping']['inputs'] if row['key']}
                    book=openpyxl.load_workbook(result['path'])
                    self.assertEqual({row[0].value for row in book['Stock'].iter_rows(min_row=6)},{prior,period})
                    self.assertEqual(book['Taux']['A6'].value,period)
                    self.assertEqual(book['Taux']['C6'].value.date(),closing_date(period))
                    for p,expected in [(prior,200),(period,100)]:
                        key=('Stock',p,'FR','TOTAL','pending'); item=mapping[key]
                        self.assertEqual(book[item['sheet']][item['cell']].value,expected)
                        actual=[row[4].value.strftime('%Y-%m') for row in book['Flux'].iter_rows(min_row=6)
                                if row[0].value==p and row[1].value=='FR']
                        self.assertEqual(actual,[month.strftime('%Y-%m') for month in months(p)])
                        for month in actual:
                            key=('Flux',p,'FR',month,'amount'); item=mapping[key]
                            self.assertEqual(book[item['sheet']][item['cell']].value,expected)
                    labels={row[0].value for row in book['Repartition stock'].iter_rows(min_row=6)}
                    self.assertEqual(labels,{period})
                    self.assertEqual(book['FR France']['X2'].value,closing_date(period).strftime('%d/%m/%Y'))
                    book.close()


if __name__=='__main__':
    unittest.main()
