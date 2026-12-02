"""Generate the formula-linked report, optionally seeded from normalized history."""
from __future__ import annotations

import calendar
import json
import math
from datetime import datetime
from pathlib import Path

import xlsxwriter

from .formulas import ref, link, total, divide, difference
from xlsxwriter.utility import xl_rowcol_to_cell

DEFAULT_BANDS = ['0 - 1', '1 - 10', '10 - 100', '100 - 1 000', '> 1 000']


def load_config(path=None):
    path = Path(path) if path else Path(__file__).with_name('config.json')
    config = json.loads(path.read_text(encoding='utf-8'))
    if not 1 <= config.get('detail_years', 9) <= 9:
        raise ValueError('detail_years must be between 1 and 9 to fit the country pages.')
    if not isinstance(config.get('amount_tolerance', 1), (int, float)) or config.get('amount_tolerance', 1) < 0:
        raise ValueError('amount_tolerance must be non-negative.')
    ids, names = set(), set()
    for c in config['countries']:
        if c['id'] in ids or c['name'] in names:
            raise ValueError('Country IDs and names must be unique.')
        if c['group'] not in ('core', 'noncore') or len(c['currency']) != 3 or not c['currency'].isalpha():
            raise ValueError(f'Invalid country configuration: {c["id"]}')
        sheet = f'{c["id"]} {c["name"]}'
        if len(sheet) > 31 or any(x in sheet for x in '[]:*?/\\'):
            raise ValueError(f'Invalid Excel sheet name: {sheet}')
        ids.add(c['id']); names.add(c['name'])
        c.setdefault('bands', DEFAULT_BANDS.copy())
        c.setdefault('band_currency', c['currency'])
        c.setdefault('cst', False)
        c.setdefault('stock_only', False)
        c.setdefault('supplement', False)
        if len(c['bands']) > 6 or len(set(c['bands'])) != len(c['bands']):
            raise ValueError('Use at most six distinct amount bands per country.')
    if not {'DE', 'AT', 'BR', 'UK', 'ZA'}.issubset(ids):
        raise ValueError('The supplied layout requires DE, AT, BR, UK and ZA.')
    return config


def validate_period(year, quarter):
    if isinstance(year, bool) or not isinstance(year, int) or not 2000 <= year <= 2100:
        raise ValueError('Year must be an integer between 2000 and 2100.')
    if isinstance(quarter, bool) or not isinstance(quarter, int) or quarter not in (1, 2, 3, 4):
        raise ValueError('Quarter must be 1, 2, 3 or 4.')


def months(period):
    year, quarter = int(period[:4]), int(period[-1])
    last = year * 12 + quarter * 3 - 1
    return [datetime(i // 12, i % 12 + 1, 1) for i in range(last - 5, last + 1)]


class Template:
    def __init__(self, path, year, quarter, config, seed=None):
        self.year, self.quarter, self.config = year, quarter, config
        self.period = f'{year}Q{quarter}'
        self.previous = f'{year}Q{quarter-1}' if quarter > 1 else f'{year-1}Q4'
        self.periods = [self.previous, self.period]
        self.end = datetime(year, quarter*3, calendar.monthrange(year, quarter*3)[1])
        self.vintages = [f'<{year-1}', str(year-1), str(year)]
        self.countries = config['countries']
        self.seed = seed or {}
        self.input_mapping = []
        self.reported_refs = {}
        self.book = xlsxwriter.Workbook(path, {'strings_to_formulas': False, 'strings_to_urls': False})
        self.book.set_calc_mode('auto')
        self.book.set_properties({'title': f'Positive Balance {self.period}', 'comments': 'Editable quarterly report'})
        outputs = ['Global', 'CORE Stock', 'CORE Flows', 'NON CORE Stock']
        outputs += [f'{c["id"]} {c["name"]}' for c in self.countries]
        outputs += ['UK ZA Amount bands']
        inputs = ['Edit guide', 'Taux', 'Stock', 'Flux', 'Repartition stock', 'Other inputs', 'Comments', 'Flow averages', 'Checks', 'GraphData']
        if any(key[0] == 'Historical indicators' for key in self.seed):
            inputs.insert(-3, 'Historical indicators')
        self.sheets = {name: self.book.add_worksheet(name) for name in outputs + inputs}
        base = {'font_name': 'Arial', 'font_size': 10, 'valign': 'vcenter'}
        self.f = {k: self.book.add_format({**base, **v}) for k, v in {
            'text': {}, 'title': {'font_size': 18, 'bold': True, 'font_color': '00627A'},
            'note': {'font_color': '526269', 'text_wrap': True, 'valign': 'top'},
            'header': {'bold': True, 'bg_color': '00627A', 'font_color': 'FFFFFF', 'text_wrap': True},
            'input': {'bg_color': 'FFF2CC', 'font_color': '1848A0', 'locked': False, 'num_format': '#,##0.00;(#,##0.00);0'},
            'integer': {'bg_color': 'FFF2CC', 'font_color': '1848A0', 'locked': False, 'num_format': '#,##0'},
            'rate': {'bg_color': 'FFF2CC', 'font_color': '1848A0', 'locked': False, 'num_format': '0.000000'},
            'input_pct': {'bg_color': 'FFF2CC', 'font_color': '1848A0', 'locked': False, 'num_format': '0.0%'},
            'comment': {'bg_color': 'FFF2CC', 'font_color': '1848A0', 'locked': False, 'text_wrap': True, 'valign': 'top'},
            'calc': {'font_color': '17613A', 'num_format': '#,##0.00;(#,##0.00);0'},
            'pct': {'font_color': '17613A', 'num_format': '0.0%'},
            'date': {'num_format': 'dd/mm/yyyy'}, 'month': {'num_format': 'mmm-yy'},
            'fixed': {'bg_color': 'F2F2F2', 'font_color': '666666', 'num_format': '#,##0'},
            'alert': {'bg_color': 'FCE4D6', 'font_color': '9C0006'},
        }.items()}
        self.fx, self.stock, self.flow, self.metrics = {}, {}, {}, {}
        self.distributions, self.dist_total, self.cst, self.movements, self.comments = {}, {}, {}, {}, {}
        self.checks = []

    months = staticmethod(months)

    def table(self, name, title, headers, note, widths=None):
        sh = self.sheets[name]
        sh.hide_gridlines(2); sh.freeze_panes(5, min(3, len(headers)-1)); sh.set_zoom(85)
        sh.set_tab_color('D6AA36')
        sh.merge_range(0, 0, 1, max(5, len(headers)-1), title, self.f['title'])
        sh.merge_range(2, 0, 3, max(5, len(headers)-1), note, self.f['note'])
        for i, header in enumerate(headers):
            sh.write(4, i, header, self.f['header'])
            sh.set_column(i, i, (widths or [18]*len(headers))[i])
        sh.set_row(4, 32)
        return sh

    def finish(self, name, end, cols):
        sh = self.sheets[name]
        if end > 5:
            sh.autofilter(4, 0, end-1, cols-1)
        sh.protect('', {'autofilter': True, 'select_locked_cells': True, 'select_unlocked_cells': True})

    def input(self, name, row, col, kind='input', key=None):
        sh = self.sheets[name]
        value = self.seed.get(key) if key else None
        if value is not None:
            if kind == 'comment':
                if not isinstance(value, str):
                    raise ValueError(f'Comment must be text: {key}')
                sh.write_string(row, col, value, self.f[kind])
            else:
                if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
                    raise ValueError(f'Input must be a finite number or null: {key}')
                sh.write_number(row, col, value, self.f[kind])
        else:
            sh.write_blank(row, col, None, self.f[kind])
        self.input_mapping.append({'key':list(key) if key else None,'sheet':name,
                                   'cell':xl_rowcol_to_cell(row,col),'value':value})
        if kind != 'comment':
            sh.data_validation(row, col, row, col, {'validate': 'integer' if kind=='integer' else 'decimal',
                'criteria': '>' if kind=='rate' else '>=', 'value': 0, 'ignore_blank': True,
                'error_title': 'Invalid value', 'error_message': 'Enter a non-negative number (a strictly positive rate). Leave blank if unknown.'})
        return link(ref(name, row, col))

    def calc(self, name, row, col, expr, kind='calc'):
        self.sheets[name].write_formula(row, col, '=' + expr.lstrip('='), self.f[kind], '')
        return ref(name, row, col)

    def complete(self, period, country, description, refs):
        args = ','.join(refs)
        if refs:
            expr = f'IF(COUNT({args})={len(refs)},"OK","MISSING")'
            self.checks.append((period, country, description, expr))

    def reconcile(self, period, country, description, a, b, tolerance=None):
        tol = self.config.get('amount_tolerance', 1) if tolerance is None else tolerance
        expr = f'IF(COUNT({a},{b})<>2,"MISSING",IF(ABS(({a})-({b}))<={tol},"OK","REVIEW"))'
        self.checks.append((period, country, description, expr))

    def rates(self):
        sh = self.table('Taux', 'Current-quarter exchange rates',
            ['Reporting quarter', 'Currency', 'Closing date', 'Local units per EUR'],
            'Fill the yellow cells. EUR amount = local amount / rate. BOTH quarters use the CURRENT-quarter rates.', [20,14,20,26])
        for row, currency in enumerate(sorted({c['currency'] for c in self.countries} | {'EUR'}), 5):
            sh.write_row(row, 0, [self.period, currency])
            sh.write_datetime(row, 2, self.end, self.f['date'])
            if currency == 'EUR':
                sh.write(row, 3, 1, self.f['fixed']); expr = ref('Taux', row, 3)
            else:
                raw = ref('Taux', row, 3)
                self.input('Taux', row, 3, 'rate', ('Taux',currency,'rate'))
                expr = f'IF(ISNUMBER({raw}),IF({raw}>0,{raw},""),"")'
                self.checks.append((self.period, currency, 'Closing exchange rate', f'IF(ISNUMBER({raw}),IF({raw}>0,"OK","REVIEW"),"MISSING")'))
            self.fx[currency] = expr
        self.finish('Taux', row+1, 4)

    def stocks(self):
        headers = ['Period', 'Code', 'Country', 'Currency', 'Vintage', 'To process local', 'Processed balances held local',
                   'Total stock local', 'Held balance rule', 'To process EUR', 'Total stock EUR', 'Reported total fallback']
        sh = self.table('Stock', 'Stock totals and current-quarter vintages', headers,
            'TOTAL and vintage inputs are independent. KPI_2: total stock = to process + held balances (Belgium: authority refunds). Stock-only countries: enter total directly. CST stays separate.',
            [14,9,20,11,15,21,27,23,30,21,23,27])
        row = 5
        for p in self.periods:
            for c in self.countries:
                labels = ['TOTAL'] + (self.vintages if p == self.period else [])
                for label in labels:
                    sh.write_row(row, 0, [p,c['id'],c['name'],c['currency'],label])
                    pending = self.input('Stock', row, 5, key=('Stock',p,c['id'],label,'pending'))
                    if c['stock_only']:
                        held = '""'
                        sh.write_blank(row, 6, None, self.f['fixed'])
                        amount = self.input('Stock', row, 7, key=('Stock',p,c['id'],label,'total'))
                        required = [amount]
                    else:
                        if c['cst']:
                            sh.write(row, 6, 0, self.f['fixed']); held = ref('Stock',row,6)
                        else:
                            held = self.input('Stock', row, 6, key=('Stock',p,c['id'],label,'held'))
                        fallback=self.input('Stock',row,11,key=('Stock',p,c['id'],label,'reported_total'))
                        calculated=total([pending,held])
                        amount = self.calc('Stock', row, 7, f'IF(ISNUMBER({calculated}),{calculated},{fallback})')
                        required = [pending,held]
                    sh.write(row, 8, c['held_rule'], self.f['note'])
                    eur_pending = self.calc('Stock', row, 9, divide(pending,self.fx[c['currency']]))
                    eur_total = self.calc('Stock', row, 10, divide(amount,self.fx[c['currency']]))
                    self.stock[p,c['id'],label] = dict(pending=pending,held=held,total=amount,pending_eur=eur_pending,total_eur=eur_total)
                    self.complete(p,c['name'],f'Stock {label}: required inputs',required)
                    row += 1
                if p == self.period:
                    fields = ['total'] if c['stock_only'] else ['pending','held','total']
                    for field in fields:
                        self.reconcile(p,c['name'],f'Stock vintages vs TOTAL: {field}',
                            total(self.stock[p,c['id'],v][field] for v in self.vintages),self.stock[p,c['id'],'TOTAL'][field])
        self.finish('Stock',row,len(headers))

    def flows(self):
        headers = ['Period','Code','Country','Currency','Cohort month','Incoming amount','Incoming contracts','Processed amount','Processed contracts',
                   'Client refund','Unreachable','False positive','Authority refund','Other processing','To process','Incoming EUR','Processed EUR','Efficiency amount','Efficiency number']
        sh = self.table('Flux','Monthly new flows and treatment',headers,
            'Six months for EACH reporting snapshot, oldest first. Enter zeros for genuinely absent categories. Prior/current observations of the same month can differ. Average = all six incoming amounts / 6.',
            [14,9,20,11,17]+[21]*14)
        row = 5
        for p in self.periods:
            for c in self.countries:
                if not c['flow']: continue
                records=[]
                for month in months(p):
                    sh.write_row(row,0,[p,c['id'],c['name'],c['currency']]); sh.write_datetime(row,4,month,self.f['month'])
                    fields = ['amount','count','processed','processed_count','refund','unreachable','false_positive','authority_refund','other']
                    r={k:self.input('Flux',row,col,'integer' if k in ('count','processed_count') else 'input',
                                   ('Flux',p,c['id'],month.strftime('%Y-%m'),k)) for col,k in enumerate(fields,5)}
                    r['month']=month
                    r['pending']=self.calc('Flux',row,14,difference(r['amount'],r['processed']))
                    r['amount_eur']=self.calc('Flux',row,15,divide(r['amount'],self.fx[c['currency']]))
                    r['processed_eur']=self.calc('Flux',row,16,divide(r['processed'],self.fx[c['currency']]))
                    r['eff_amount']=self.calc('Flux',row,17,divide(r['processed'],r['amount']),'pct')
                    r['eff_count']=self.calc('Flux',row,18,divide(r['processed_count'],r['count']),'pct')
                    records.append(r)
                    label=month.strftime('%b-%Y')
                    self.complete(p,c['name'],f'{label}: monthly inputs',[r[k] for k in fields])
                    self.reconcile(p,c['name'],f'{label}: categories vs processed',total(r[k] for k in fields[4:]),r['processed'])
                    for a,b,unit in [('processed','amount','amount'),('processed_count','count','contracts')]:
                        self.checks.append((p,c['name'],f'{label}: processed <= incoming {unit}',
                            f'IF(COUNT({r[a]},{r[b]})<>2,"MISSING",IF(AND({r[a]}>=0,{r[a]}<={r[b]}),"OK","REVIEW"))'))
                    row+=1
                self.flow[p,c['id']]=records
        self.finish('Flux',row,len(headers))

    def breakdowns(self):
        sh=self.table('Repartition stock','KPI_3 stock breakdowns',
            ['Period','Code','Country','Amount currency','Distribution','Band / vintage','Contracts','Amount local','Band thresholds in'],
            'Enter CURRENT-quarter detail and reported TOTAL for each distribution. KPI_3 remains independent of KPI_2. Amounts always local. UK/ZA: classify into local-currency bands, never relabel existing EUR bands.',
            [14,9,20,18,18,22,17,23,23])
        firstyear=self.year-self.config.get('detail_years',9)+1
        vintage_labels=[f'<{firstyear}']+[str(y) for y in range(firstyear,self.year+1)]
        row=5
        for c in self.countries:
            for kind,labels in [('bands',c['bands']),('vintages',c.get('vintage_labels',vintage_labels))]:
                records=[]
                if not labels:
                    self.distributions[c['id'],kind]=records
                    self.dist_total[c['id'],kind]={'count':'""','amount':'""'}
                    continue
                for label in list(labels)+['TOTAL']:
                    sh.write_row(row,0,[self.period,c['id'],c['name'],c['currency'],kind,label])
                    count=self.input('Repartition stock',row,6,'integer',('Repartition stock',self.period,c['id'],kind,label,'count'))
                    amount=self.input('Repartition stock',row,7,key=('Repartition stock',self.period,c['id'],kind,label,'amount'))
                    sh.write(row,8,c['band_currency'] if kind=='bands' else '')
                    record=dict(label=label,count=count,amount=amount)
                    self.complete(self.period,c['name'],f'KPI_3 {kind} {label}',[count,amount])
                    if label=='TOTAL': self.dist_total[c['id'],kind]=record
                    else: records.append(record)
                    row+=1
                self.distributions[c['id'],kind]=records
                for field in ('count','amount'):
                    self.reconcile(self.period,c['name'],f'KPI_3 {kind}: detail vs total {field}',
                        total(r[field] for r in records),self.dist_total[c['id'],kind][field],0 if field=='count' else None)
            if c['bands']:
                for field in ('count','amount'):
                    self.reconcile(self.period,c['name'],f'KPI_3 bands vs vintages: {field}',
                        self.dist_total[c['id'],'bands'][field],self.dist_total[c['id'],'vintages'][field],0 if field=='count' else None)
            self.reconcile(self.period,c['name'],'KPI_3 vs total stock (review scope if different)',
                self.dist_total[c['id'],'vintages']['amount'],self.stock[self.period,c['id'],'TOTAL']['total'])
        self.finish('Repartition stock',row,9)

    def others(self):
        sh=self.table('Other inputs','Nordic CST and Brazil IN / OUT',
            ['Period','Code','Country','Currency','Item / month','CST or IN local','OUT local','IN contracts','CST in EUR'],
            'CST is excluded from stock totals. Brazil IN / OUT are calendar movements, not cohort treatment. IN feeds both the chart and average; OUT is a positive amount. IN contracts are optional.',
            [14,9,20,11,19,24,23,19,23])
        row=5
        for p in self.periods:
            for c in self.countries:
                if c['cst']:
                    sh.write_row(row,0,[p,c['id'],c['name'],c['currency'],'CST'])
                    amount=self.input('Other inputs',row,5,key=('Other inputs',p,c['id'],'CST','amount'))
                    self.cst[p,c['id']]=self.calc('Other inputs',row,8,divide(amount,self.fx[c['currency']]))
                    self.complete(p,c['name'],'CST balance',[amount]);row+=1
                if c['id']=='BR':
                    records=[]
                    for month in months(p):
                        sh.write_row(row,0,[p,c['id'],c['name'],c['currency']]);sh.write_datetime(row,4,month,self.f['month'])
                        records.append({'month':month,
                            'in':self.input('Other inputs',row,5,key=('Other inputs',p,c['id'],month.strftime('%Y-%m'),'in')),
                            'out':self.input('Other inputs',row,6,key=('Other inputs',p,c['id'],month.strftime('%Y-%m'),'out')),
                            'count':self.input('Other inputs',row,7,'integer',('Other inputs',p,c['id'],month.strftime('%Y-%m'),'count'))})
                        self.complete(p,c['name'],f'{month:%b-%Y}: IN / OUT',[records[-1]['in'],records[-1]['out']]);row+=1
                    self.movements[p,'BR']=records
        self.finish('Other inputs',row,9)

    def averages(self):
        headers=['Period','Code','Country','Currency','First month','Last month','Months required','Months filled','Six-month incoming','Monthly average local','FX','Monthly average EUR','Incoming contracts','Average per contract','M-5 efficiency amount','M-5 efficiency number']
        sh=self.table('Flow averages','Calculation of new monthly flow averages',headers,
            'Average = six monthly incoming amounts / 6; a missing month leaves the average blank. Actual zero months count. M-5 efficiency uses the oldest cohort. Brazil uses calendar IN.',
            [14,9,20,11,17,17,16,16,24,24,17,24,23,23,24,24])
        row=5
        for p in self.periods:
            for c in self.countries:
                if not c['flow'] and c['id']!='BR':
                    self.metrics[p,c['id']]={k:'""' for k in ('avg_local','avg_eur','avg_contract','eff_amount','eff_count','sum_amount','sum_count')}
                    continue
                records=self.flow.get((p,c['id']),self.movements.get((p,c['id'])))
                key='amount' if c['flow'] else 'in'
                amounts=[r[key] for r in records]; counts=[r['count'] for r in records]
                sh.write_row(row,0,[p,c['id'],c['name'],c['currency']])
                sh.write_datetime(row,4,months(p)[0],self.f['month']);sh.write_datetime(row,5,months(p)[-1],self.f['month'])
                sh.write(row,6,6,self.f['fixed'])
                self.calc('Flow averages',row,7,f'COUNT({",".join(amounts)})')
                m={}
                m['sum_amount']=self.calc('Flow averages',row,8,total(amounts))
                calculated=divide(m['sum_amount'],'6')
                reported=self.reported_refs.get((p,c['id'],'average_local'),'""')
                m['avg_local']=self.calc('Flow averages',row,9,f'IF(ISNUMBER({calculated}),{calculated},{reported})')
                fx=self.calc('Flow averages',row,10,self.fx[c['currency']])
                m['avg_eur']=self.calc('Flow averages',row,11,divide(m['avg_local'],fx))
                m['sum_count']=self.calc('Flow averages',row,12,total(counts))
                m['avg_contract']=self.calc('Flow averages',row,13,divide(m['sum_amount'],m['sum_count']))
                for i,k in enumerate(('eff_amount','eff_count'),14):
                    calculated=records[0][k] if c['flow'] else '""'
                    reported=self.reported_refs.get((p,c['id'],k),'""')
                    m[k]=self.calc('Flow averages',row,i,f'IF(ISNUMBER({calculated}),{calculated},{reported})','pct')
                self.metrics[p,c['id']]=m;row+=1
        self.finish('Flow averages',row,len(headers))

    def notes_and_checks(self):
        sh=self.table('Comments','Manual presentation comments',['Code / group','Country / group','Comment'],
            'Optional qualitative notes. Numerical captions in the report update automatically. Keep notes short enough to fit their presentation box.',[18,25,105])
        items=[(c['id'],c['name']) for c in self.countries]+[('CORE','CORE countries'),('NONCORE','NON CORE countries'),('GLOBAL','Global')]
        for row,(code,name) in enumerate(items,5):
            sh.write_row(row,0,[code,name]);self.input('Comments',row,2,'comment',('Comments',code,'text'));sh.set_row(row,62)
            raw=ref('Comments',row,2);self.comments[code]=f'IF({raw}="","",{raw})'
            sh.data_validation(row,2,row,2,{'validate':'length','criteria':'<=','value':350,'error_message':'Keep slide comments to 350 characters or less.'})
        self.finish('Comments',row+1,3)
        sh=self.table('Checks','Completeness and reconciliation',['Period','Country','Check','Result'],
            'MISSING: enter the required cells. REVIEW: inspect the difference or scope. Amount tolerance is '+str(self.config.get('amount_tolerance',1))+' local unit(s); contract counts must match exactly.',[16,22,75,18])
        for row,(p,c,label,expr) in enumerate(self.checks,5):
            sh.write_row(row,0,[p,c,label]);self.calc('Checks',row,3,expr,'text')
        sh.conditional_format(5,3,row,3,{'type':'text','criteria':'containing','value':'MISSING','format':self.f['alert']})
        sh.conditional_format(5,3,row,3,{'type':'text','criteria':'containing','value':'REVIEW','format':self.f['alert']})
        self.finish('Checks',row+1,4)

    def guide(self):
        sh=self.sheets['Edit guide'];sh.hide_gridlines(2);sh.set_column('A:A',3);sh.set_column('B:B',27);sh.set_column('C:H',16)
        sh.merge_range('B2:H3',f'Review and edit the {self.period} report',self.f['title'])
        instructions=[
            ('1. Exchange rates','Taux: enter current-quarter local units for 1 EUR. Example: GBP 0.85 means GBP 850 = EUR 1,000. The same rate translates both quarters.'),
            ('2. Stock','Stock: enter '+self.previous+' TOTAL and '+self.period+' TOTAL plus three vintage buckets. TOTAL drives tables; vintages drive charts. Enter all amounts in local currency.'),
            ('Held balances','Standard: customer-not-reachable balances. Belgium: public-authorities refunds. Nordics: held = 0; CST is entered separately. Brazil/Romania: enter total stock directly; pending is optional.'),
            ('3. Monthly flows','Flux: enter the six dated months for each snapshot. Categories must sum to processed amount. Enter 0 for absent categories. Incoming totals and processed totals are independent source values.'),
            ('4. Stock breakdowns','Repartition stock: enter KPI_3 amount-band and vintage counts/amounts and each reported TOTAL. These are independent of KPI_2; explain differences in Comments. All figures are local amounts.'),
            ('Band thresholds','Bands are labelled in their stated threshold currency. Use lower-exclusive, upper-inclusive intervals (0 < x <= 1, 1 < x <= 10, etc.). UK/ZA supplementary bands are GBP/ZAR. Nordic thresholds remain EUR; amounts are local.'),
            ('Historical vintages','Source vintage labels are retained when they fit the country page; longer histories use recent calendar years plus an older bucket. Aggregated historical buckets are never split into invented yearly values. Consolidated stock uses '+', '.join(self.vintages)+'.'),
            ('5. Other inputs','Other inputs: Nordic CST balances for both quarters; Brazil monthly IN and OUT. Do not treat OUT as cohort processing or deduct it from incoming flow averages.'),
            ('6. Comments and checks','Add short qualitative notes in Comments. Review Checks for missing values and reconciliation differences. Numeric captions round for slides; tables retain exact amounts.'),
            ('How it updates','Excel recalculates formulas and native charts when you edit yellow cells. Use automatic calculation. No Python rerun is needed after filling. Inputs are protected against accidental row movement; protection has no password.'),
            ('Blank versus zero','Available history values have been copied to editable yellow cells. Blank means unavailable; numeric 0 means confirmed zero. Aggregates stay blank until their required values are supplied. Reported historical indicators, where present, stay separate from monthly details.'),
            ('Next quarter','Run the project for the next period after adding its country files. The JSON history supplies earlier quarters. Manual Excel changes update this workbook only; they do not automatically modify JSON history or the country source files.'),
        ]
        for i,(label,note) in enumerate(instructions,5):
            sh.write(i,1,label,self.f['header']);sh.merge_range(i,2,i,7,note,self.f['note']);sh.set_row(i,55)
        sh.set_landscape();sh.fit_to_pages(1,1);sh.print_area(0,0,18,7)
        sh.protect()

    def build(self):
        from .pages import build_pages
        self.rates();self.stocks();self.flows();self.breakdowns();self.others();self.historical_indicators();self.averages();self.notes_and_checks();self.guide()
        build_pages(self)
        self.sheets['GraphData'].hide()
        self.sheets['Global'].activate()
        self.book.close()

    def historical_indicators(self):
        """Retain reported aggregates when the original six monthly values are absent."""
        name='Historical indicators'
        if name not in self.sheets:
            return
        sh=self.table(name,'Reported historical indicators',
            ['Period','Code','Country','Currency','Monthly average local','M-5 efficiency amount','M-5 efficiency number'],
            'Source-reported aggregates are used only when their monthly calculation is unavailable. These values do not create missing monthly flows. Combined-country efficiency still requires weighted source components.',
            [14,9,20,11,26,26,26])
        row=5
        for p in self.periods:
            for c in self.countries:
                keys=[(name,p,c['id'],field) for field in ('average_local','eff_amount','eff_count')]
                if not any(key in self.seed for key in keys):
                    continue
                sh.write_row(row,0,[p,c['id'],c['name'],c['currency']])
                for col,key in enumerate(keys,4):
                    value=self.input(name,row,col,'input_pct' if col>4 else 'input',key=key)
                    self.reported_refs[p,c['id'],key[-1]]=value
                    if col>4:
                        sh.data_validation(row,col,row,col,{'validate':'decimal','criteria':'between','minimum':0,'maximum':1,'ignore_blank':True})
                row+=1
        self.finish(name,row,7)


def generate_template(year, quarter, output, config_path=None):
    """Create one new workbook. Callers must choose whether overwriting is allowed."""
    validate_period(year,quarter)
    config=load_config(config_path)
    output=Path(output)
    if output.suffix.lower()!='.xlsx': raise ValueError('Output must end in .xlsx.')
    output.parent.mkdir(parents=True,exist_ok=True)
    Template(str(output),year,quarter,config).build()
    return output.resolve()
