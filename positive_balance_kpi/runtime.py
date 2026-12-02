"""Explicit, audited technical extensions of the supplied 2026 profiles.

Business predicates (statuses, date inclusivity and amount-band boundaries) are
preserved. Historical vintage labels are never relabelled as another year.
"""
from copy import deepcopy
from datetime import datetime
import calendar
import re

from openpyxl.formula.translate import Translator
from openpyxl.utils.datetime import from_excel, to_excel


def _row(address):
    return int(re.search(r'\d+$', address)[0])


def _translate_rule(value, mapping):
    if isinstance(value, dict):
        return {key: mapping.get(item, item) if key == 'cell' else _translate_rule(item, mapping)
                for key, item in value.items()}
    if isinstance(value, list):
        return [_translate_rule(item, mapping) for item in value]
    return value


def _extend_vintages(spec, year, nordics=False):
    """Append vintages to the source date table and extend its existing total."""
    extended = []
    for name, sheet in spec['sheets'].items():
        if not name.endswith('KPI_3'):
            continue
        cells = sheet['cells']
        years = [(int(c['source_literal']), _row(a)) for a, c in cells.items()
                 if re.fullmatch(r'B\d+', a) and isinstance(c.get('source_literal'), (int, float))
                 and 1900 <= c['source_literal'] <= 2099 and int(c['source_literal']) == c['source_literal']]
        if not years:
            continue
        last_year, last_row = max(years)
        if year <= last_year:
            continue
        extra, total_row = year-last_year, last_row+1
        # The supplied layouts have the total immediately after the final year.
        if 'total' not in str(cells.get(f'B{total_row}', {}).get('source_literal', '')).lower():
            raise ValueError(f'{name}: cannot safely extend an unrecognized vintage total layout')
        first_row = min(r for _, r in years)-1  # includes the existing <2018 row
        mapping = {}
        for address in list(cells):
            if _row(address) >= total_row:
                new_address = re.sub(r'\d+$', str(_row(address)+extra), address)
                mapping[f'{name}!{address}'] = f'{name}!{new_address}'
        for address in sorted(list(cells), key=_row, reverse=True):
            key = f'{name}!{address}'
            if key in mapping:
                item = cells.pop(address)
                cells[mapping[key].split('!')[-1]] = _translate_rule(item, mapping)
        # Translate existing references before inserting new rows at addresses
        # formerly occupied by totals; those new cohort references must not move.
        for other in spec['sheets'].values():
            for item in other['cells'].values():
                if 'rule' in item: item['rule'] = _translate_rule(item['rule'], mapping)
        for new_year in range(last_year+1, year+1):
            new_row = last_row+new_year-last_year
            row_map = {f'{name}!{col}{last_row}': f'{name}!{col}{new_row}' for col in 'ABCD'}
            for col in 'BCD':
                original, target = f'{col}{last_row}', f'{col}{new_row}'
                item = _translate_rule(deepcopy(cells[original]), row_map)
                if col == 'B':
                    item['source_literal'] = new_year
                    if 'rule' in item: item['rule'] = {'op': 'literal', 'value': new_year}
                elif item.get('source_formula'):
                    if nordics:
                        # The Nordic final-year formulas use exact DATE bounds.
                        # Preserve their < versus <= operators, including quirks.
                        item['source_formula'] = re.sub(r'\bDATE\('+str(last_year)+r',',
                                                       f'DATE({new_year},', item['source_formula'])
                    else:
                        item['source_formula'] = Translator(item['source_formula'], origin=original).translate_formula(target)
                if nordics and col in 'CD': item['runtime_kind'] = 'count' if col == 'C' else 'amount'
                cells[target] = item
        for col in 'CD':
            target = f'{col}{total_row+extra}'
            item = cells[target]
            if item.get('rule', {}).get('op') != 'manual' and item.get('input') != 'manual':
                item['source_formula'] = f'=SUM({col}{first_row}:{col}{last_row+extra})'
                item['dependencies'] = [f'{col}{first_row}:{col}{last_row+extra}']
                if 'rule' in item:
                    item['rule'] = {'op': 'sum', 'args': [{'op':'ref','cell':f'{name}!{col}{r}'}
                                                       for r in range(first_row,last_row+extra+1)]}
            if nordics: item['runtime_kind'] = 'count' if col == 'C' else 'amount'
        if isinstance(sheet.get('bounds'), list):
            sheet['bounds'][3 if len(sheet['bounds']) == 4 else 0] += extra
        if name == 'KPI_3' and 'kpi3_layout' in spec: spec['kpi3_layout']['date_total_row'] += extra
        definitions = spec.get('manual_input_definitions', {})
        for old, new in sorted(mapping.items(), key=lambda p:_row(p[0]), reverse=True):
            if old in definitions: definitions[new] = definitions.pop(old)
        for address, item in cells.items():
            if item.get('rule', {}).get('op') == 'manual':
                key = name+'!'+address
                if key not in definitions:
                    definitions[key] = {'unit':item.get('unit'), 'reason':'manual_value_not_derivable_from_Base',
                                        'reference_value_is_not_a_runtime_default': True}
        extended.append({'sheet':name,'added_years':list(range(last_year+1,year+1))})
    # Derive the manual map from the effective rules, not old total row addresses.
    if not nordics:
        spec['manual_cells'] = sorted(name+'!'+a for name, sh in spec['sheets'].items()
                                      for a,c in sh['cells'].items() if c.get('rule',{}).get('op')=='manual')
        spec['source_formulas'] = {name+'!'+a:c['source_formula'] for name,sh in spec['sheets'].items()
                                   for a,c in sh['cells'].items() if c.get('source_formula')}
    return extended


def adapt_standard(spec, year):
    spec = deepcopy(spec)
    extended = _extend_vintages(spec, year)
    if extended:
        spec.setdefault('issues', []).append({'code':'DYNAMIC_VINTAGE_EXTENSION','severity':'info',
            'message':'New vintage years appended; existing historical years and source predicates retained.',
            'extensions':extended})
    return spec


def _shift_date(value, delta):
    target = value.year+delta
    # Month-end FX dates follow the target calendar (including leap February).
    day = calendar.monthrange(target,value.month)[1] if value.day == calendar.monthrange(value.year,value.month)[1] else value.day
    return value.replace(year=target,day=day)


def adapt_nordics(spec, year):
    """Roll the stock calendar, keeping each historical KPI_3 cohort intact."""
    spec = deepcopy(spec)
    delta = year-2026
    parameters = spec['sheets']['Parameters']['cells']
    from .nordics import _Evaluator
    original_calendar = _Evaluator(spec, {'reporting_date':datetime(2026,6,30),'country':'Nordics'}, None, {}, {})
    # Freeze all original KPI_3 date criteria as their actual calendar dates
    # before rolling Parameters I/J for the current/previous stock-year tables.
    for name, sheet in spec['sheets'].items():
        if not name.endswith('KPI_3'): continue
        for item in sheet['cells'].values():
            if not item.get('source_formula'): continue
            def bound(match):
                cell = parameters[match[1].replace('$','')]
                raw = original_calendar.cell('Parameters',match[1].replace('$',''))
                value = from_excel(float(raw))
                return f'DATE({value.year},{value.month},{value.day})'
            item['source_formula'] = re.sub(r'Parameters!(\$?[IJ]\$?\d+)\b', bound, item['source_formula'])
    if delta:
        for address, item in parameters.items():
            if item.get('input') == 'fx_rate':
                item['lookup_date'] = _shift_date(datetime.fromisoformat(item['lookup_date']),delta).isoformat()
            elif re.fullmatch(r'[AIJ]\d+', address) and 'source_literal' in item:
                raw = item['source_literal']
                if item.get('source_type')=='d':
                    value=datetime.fromisoformat(raw)
                    # Preserve older historical dates; stock criteria need the
                    # source's 2023+ windows, FX column A needs both active years.
                    if address.startswith('A') or value.year>=2023: item['source_literal']=_shift_date(value,delta).isoformat()
                elif address.startswith('J') and isinstance(raw,(int,float)) and raw>40000:
                    value=from_excel(raw)
                    if value.year>=2023:item['source_literal']=to_excel(_shift_date(value,delta))
        for name,sheet in spec['sheets'].items():
            if name.endswith('KPI_1'):
                for a,y in (('A12',year-1),('A13',year)):
                    sheet['cells'][a]['source_literal']=y
            if name.endswith(('KPI_1','KPI_2')):
                for item in sheet['cells'].values():
                    if item.get('source_formula'):
                        item['source_formula']=re.sub(r'\bDATE\((202[3-6]),',lambda m:f'DATE({int(m[1])+delta},',item['source_formula'])
    extended=_extend_vintages(spec,year,nordics=True)
    spec['runtime_calendar']={'stock_year':year,'added_vintages':extended,'historical_vintages_preserved':True}
    return spec
