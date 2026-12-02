"""Map the supplied extractor's uniform KPI sections to reporting inputs.

All canonical amounts are local currency units. The complete extractor output
is retained once on each snapshot, so unused KPI_1/additional tables are not lost.
"""
from __future__ import annotations

import calendar
from copy import deepcopy
from datetime import date
import math
import re
import unicodedata

COUNTRIES = {
    'ES': ('Spain', 'EUR'), 'DE': ('Germany', 'EUR'), 'AT': ('Austria', 'EUR'),
    'BE': ('Belgium', 'EUR'), 'IT': ('Italy', 'EUR'), 'PT': ('Portugal', 'EUR'),
    'FR': ('France', 'EUR'), 'UK': ('UK', 'GBP'), 'ZA': ('South Africa', 'ZAR'),
    'RO': ('Romania', 'EUR'), 'BR': ('Brazil', 'BRL'), 'DK': ('Denmark', 'DKK'),
    'NO': ('Norway', 'NOK'), 'SE': ('Sweden', 'SEK'),
}
CATEGORIES = ('refund', 'unreachable', 'false_positive', 'authority_refund', 'other')
NORDICS = {'DK', 'NO', 'SE'}
DEFAULT_BANDS = ['0 - 1', '1 - 10', '10 - 100', '100 - 1 000', '> 1 000']


def number(value):
    return value if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value) else None


def complete_sum(values):
    values = list(values)
    return sum(values) if values and all(number(x) is not None for x in values) else None


def subtract(a, b):
    return a - b if number(a) is not None and number(b) is not None else None


def normalized_text(value):
    return re.sub(r'[^a-z0-9]+', ' ', unicodedata.normalize('NFKD', str(value)).encode('ascii', 'ignore').decode().lower()).strip()


def country_id(name):
    text = normalized_text(name)
    aliases = {'united kingdom': 'UK', 'great britain': 'UK', 'rcs': 'ZA', 'southafrica': 'ZA',
               'danemark': 'DK', 'den': 'DK', 'swe': 'SE', 'nor': 'NO', 'brazil brl': 'BR'}
    aliases.update({normalized_text(k): k for k in COUNTRIES})
    aliases.update({normalized_text(v[0]): k for k, v in COUNTRIES.items()})
    if text not in aliases:
        raise ValueError(f'Unrecognized country {name!r}; configure an explicit country name.')
    return aliases[text]


def period_end(period):
    if not re.fullmatch(r'20\d{2}Q[1-4]', period):
        raise ValueError(f'Invalid canonical period: {period!r}')
    year, month = int(period[:4]), int(period[-1]) * 3
    return date(year, month, calendar.monthrange(year, month)[1]).isoformat()


def clean_label(label):
    text = str(label).strip().replace('\u00a0', ' ')
    if re.fullmatch(r'\d{4}(?:\.0)?', text):
        return str(int(float(text)))
    if text.startswith('<'):
        return '<' + re.sub(r'\s', '', text[1:])
    return text


def band_label(label):
    text = str(label).replace('\u00a0', ' ').strip()
    text = re.sub(r'(EUR|GBP|ZAR|BRL|DKK|NOK|SEK|Kr|€|£|\uFFFD)', '', text, flags=re.I).strip()
    text = re.sub(r'\s+', ' ', text)
    if text.startswith('>'):
        return '> ' + text[1:].strip()
    return re.sub(r'\s*[-–]\s*', ' - ', text)


def new_country(code, currency=None):
    name, default_currency = COUNTRIES[code]
    return {'id': code, 'name': name, 'currency': currency or default_currency,
            'stock': {'total': {'pending': None, 'held': None, 'total': None}, 'vintages': []},
            'flows': [], 'distributions': {
                'bands': {'rows': [], 'total': {'count': None, 'amount': None}, 'threshold_currency': currency or default_currency, 'complete': False},
                'vintages': {'rows': [], 'total': {'count': None, 'amount': None}, 'complete': False}},
            'cst': None, 'movements': [], 'comments': [], 'historical_metrics': {}, 'issues': []}


def distribution_complete(rows, reported):
    """Positive balances are exhausted only when both controls reconcile."""
    for field, tolerance in [('count', 0), ('amount', 1)]:
        actual = complete_sum(r.get(field) for r in rows)
        target = number(reported.get(field))
        if actual is None or target is None or abs(actual - target) > tolerance:
            return False
    return True


class ReportMapper:
    def __init__(self, report, code, fx, nordic=False):
        self.report, self.code, self.fx, self.nordic = report, code, fx, nordic
        self.currency = report.get('currency') or COUNTRIES[code][1]
        self.entity = new_country(code, self.currency)

    def value(self, metric, amount=False):
        if not isinstance(metric, dict):
            return number(metric)
        if metric.get('status') in ('not_reported', 'unavailable', 'undefined', 'error'):
            return None
        value = number(metric.get('value'))
        if value is None or not amount:
            return value
        unit = metric.get('unit', {})
        scale = number(unit.get('scale', self.report.get('amount_scale', 1)))
        if scale is None or scale <= 0:
            raise ValueError(f'{self.code}: invalid monetary scale in {metric.get("source_address")}')
        value *= scale
        source_currency = unit.get('currency', self.currency)
        if source_currency != self.currency:
            source_rate = self.fx.get(source_currency, 1 if source_currency == 'EUR' else None)
            target_rate = self.fx.get(self.currency, 1 if self.currency == 'EUR' else None)
            if number(source_rate) is None or number(target_rate) is None or source_rate <= 0 or target_rate <= 0:
                self.entity['issues'].append(f'Missing FX to convert {source_currency} to {self.currency}: {metric.get("source_address", "")}')
                return None
            value = value / source_rate * target_rate
        return value

    def section(self, kpi, name):
        return self.report.get('kpis', {}).get(kpi, {}).get('sections', {}).get(name, {})

    def categories(self, rows):
        result = {k: [] for k in CATEGORIES}
        result['_unmapped'] = []
        for row in rows:
            if not row.get('id', '').startswith('processed_category_'):
                continue  # Nordic additional_* rows are subcategories, not new totals.
            label = normalized_text(row.get('label', ''))
            if 'client refund' in label or 'customer refund' in label:
                key = 'refund'
            elif 'public authorit' in label or 'authority' in label:
                key = 'authority_refund'
            elif 'false positive' in label:
                key = 'false_positive'
            elif 'without refund' in label or 'not reachable' in label:
                key = 'other' if self.code in NORDICS else 'unreachable'
            else:
                self.entity['issues'].append(f'Unmapped processed category: {row.get("label")}')
                result['_unmapped'].append(row)
                continue
            result[key].append(row)
        return result

    def mapped_categories(self, categories, column):
        # A category absent from a reported table is structurally inapplicable;
        # a present row with an unavailable metric remains unknown.
        values = {key: complete_sum(self.value(r.get('values', {}).get(column), True) for r in categories[key]) if categories[key] else 0
                  for key in CATEGORIES}
        if categories['_unmapped']:
            values['other'] = None
        return values

    def stock(self):
        s = self.section('KPI_2', 'efficiency_by_vintage')
        rows = {r['id']: r for r in s.get('rows', [])}
        if not rows:
            return
        categories = self.categories(s['rows'])
        for column in s.get('columns', []):
            col = column['id']
            vals = {key: self.value(row.get('values', {}).get(col), True) for key, row in rows.items()}
            cat = self.mapped_categories(categories, col)
            pending = vals.get('remaining_amount')
            # Use source remaining when reported, including explicit null.
            if 'remaining_amount' not in rows:
                pending = subtract(vals.get('stock_amount'), vals.get('processed_amount'))
            held = 0 if self.code in NORDICS else cat['authority_refund'] if self.code == 'BE' else cat['unreachable']
            record = {'pending': pending, 'held': held, 'total': complete_sum([pending, held]),
                      'gross': vals.get('stock_amount'), 'processed': vals.get('processed_amount'), 'categories': cat}
            if col == 'total':
                self.entity['stock']['total'] = record
            else:
                record['label'] = clean_label(column.get('label', col))
                self.entity['stock']['vintages'].append(record)
        detail = complete_sum(r['total'] for r in self.entity['stock']['vintages'])
        reported = self.entity['stock']['total']['total']
        self.entity['stock']['vintages_complete'] = detail is not None and number(reported) is not None and abs(detail-reported)<=1

    def flows(self):
        s = self.section('KPI_2', 'efficiency_by_month')
        rows = {r['id']: r for r in s.get('rows', [])}
        if not rows:
            return
        categories = self.categories(s['rows'])
        mapping = {'amount': 'new_amount', 'count': 'new_count', 'processed': 'processed_amount',
                   'processed_count': 'processed_count', 'eff_amount': 'processing_amount_rate',
                   'eff_count': 'processing_count_rate'}
        for column in s.get('columns', []):
            col = column['id']
            month = column.get('period', {}).get('month', col)
            if not re.fullmatch(r'\d{4}-\d{2}', str(month)):
                continue
            record = {'month': month}
            for key, source in mapping.items():
                record[key] = self.value(rows.get(source, {}).get('values', {}).get(col), key in ('amount','processed'))
            record.update(self.mapped_categories(categories, col))
            self.entity['flows'].append(record)
        self.entity['flows'].sort(key=lambda r:r['month'])

    def distributions(self):
        for kind, section in [('bands','balances_by_amount'),('vintages','balances_by_positive_balance_date')]:
            s = self.section('KPI_3', section)
            target = self.entity['distributions'][kind]
            source_rows = s.get('rows', [])
            for source in source_rows:
                if source.get('kind') == 'heading': continue
                record = {k:self.value(source.get('values', {}).get(k), k=='amount') for k in ('count','amount')}
                if source.get('kind') == 'total' or source.get('id')=='total':
                    target['total'] = record
                else:
                    label = source.get('label', source.get('id'))
                    record['label'] = band_label(label) if kind=='bands' else clean_label(label)
                    record['source_label'] = str(label)
                    target['rows'].append(record)
            if kind=='bands':
                labels = ' '.join(str(r.get('label','')) for r in source_rows)
                if self.nordic and len(target['rows'])==5:
                    # Supplied Nordic formulas use EUR-equivalent thresholds,
                    # although their display labels round these into local units.
                    for row, label in zip(target['rows'],DEFAULT_BANDS): row['label'] = label
                    target['threshold_currency'] = 'EUR'
                elif '€' in labels or re.search(r'\bEUR\b', labels, re.I) or '\ufffd' in labels:
                    target['threshold_currency'] = 'EUR'
                else:
                    target['threshold_currency'] = self.currency
                if self.code in ('UK','ZA') and target['threshold_currency'] != self.currency:
                    target['quality'] = 'source thresholds are not local-currency bands'
                    self.entity['issues'].append('KPI_3 source bands are not confirmed local-currency thresholds; supplemental local bands remain unfilled.')
            target['complete'] = distribution_complete(target['rows'],target['total'])
        if self.code=='RO' and not self.entity['stock']['vintages']:
            dist=self.entity['distributions']['vintages']
            self.entity['stock']['total']={'pending':None,'held':None,'total':dist['total']['amount']}
            self.entity['stock']['vintages']=[{'label':r['label'],'pending':None,'held':None,'total':r['amount']} for r in dist['rows']]
            self.entity['stock']['vintages_complete']=dist['complete']

    def run(self):
        self.stock(); self.flows(); self.distributions()
        if 'cst' in self.report:
            if self.report['cst'] is not None and number(self.report['cst']) is None:
                raise ValueError(f'{self.code}: explicit CST must be a local-currency number or null.')
            self.entity['cst'] = number(self.report['cst'])
        self.entity['source'] = deepcopy(self.report.get('source', {}))
        self.entity['quality'] = deepcopy(self.report.get('quality', {}))
        return self.entity


def brazil_country(report):
    e=new_country('BR',report.get('currency','BRL'))
    e['stock']['total']={'pending':None,'held':None,'total':report.get('stock_total',{}).get('amount')}
    rows=[{'label':clean_label(r['vintage']),'count':number(r.get('count')),'amount':number(r.get('amount'))} for r in report.get('stock_vintages',[])]
    e['stock']['vintages']=[{'label':r['label'],'pending':None,'held':None,'total':r['amount']} for r in rows]
    reported=deepcopy(report.get('stock_vintages_total',report.get('stock_total',{})))
    e['distributions']['vintages']={'rows':rows,'total':reported,'complete':distribution_complete(rows,reported)}
    e['stock']['vintages_complete']=e['distributions']['vintages']['complete']
    e['movements']=[{'month':r['month'],'in':number(r.get('in')),'out':number(r.get('out')),
                     'count':number(r.get('in_count')),'out_count':number(r.get('out_count')),
                     'closing_stock':number(r.get('closing_stock'))} for r in report.get('calendar_movements',[])]
    e['source']=deepcopy(report.get('source',{})); e['quality']=deepcopy(report.get('quality',{}))
    return e


def normalize_reports(reports, period, fx):
    """Normalize one extraction run; do not merge it with existing history here."""
    end=period_end(period)
    rates={k:number(v) for k,v in fx.items()}
    rates.setdefault('EUR',1)
    if any(v is None or v<=0 for v in rates.values()): raise ValueError('FX rates must be positive finite numbers.')
    if rates['EUR']!=1: raise ValueError('EUR identity exchange rate must equal 1.')
    result={'period':period,'date':end,'countries':{},'fx':rates,'raw_reports':deepcopy(reports),'issues':[]}
    selected=[]
    for parent in reports:
        if parent.get('canonical_country'):
            selected.append((parent,None,False));continue
        if normalized_text(parent.get('entity',''))=='nordics':
            children=parent.get('additional_reports',[])
            selected.extend((r,parent,True) for r in children if country_id(r['entity']) in NORDICS)
            if len(children)!=3: result['issues'].append('Nordics: expected Denmark, Norway and Sweden country reports.')
        else:
            # Additional Romania reports describe other dates. Retained raw,
            # never substituted into the current snapshot or counted twice.
            selected.append((parent,None,False))
    for report,parent,nordic in selected:
        reported_date=str(report.get('reporting_date',''))[:10]
        if reported_date and reported_date!=end:
            raise ValueError(f'{report.get("entity")}: source date {reported_date} differs from requested {end}.')
        if report.get('canonical_country'):
            e=deepcopy(report['canonical_country'])
        elif report.get('source_format')=='brazil':
            e=brazil_country(report)
        else:
            code=country_id(report['entity'])
            enriched=deepcopy(report)
            if parent:
                enriched.setdefault('source',parent.get('source',{}))
                enriched.setdefault('quality',parent.get('quality',{}))
            e=ReportMapper(enriched,code,rates,nordic).run()
        if e['id'] in result['countries']:
            raise ValueError(f'Duplicate current-period country {e["id"]}; refusing double counting.')
        result['countries'][e['id']]=e
        result['issues'].extend(f'{e["id"]}: {issue}' for issue in e.get('issues',[]))
    return result
