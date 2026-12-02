"""One-time migration of the earlier reporting history, without changing facts."""
from __future__ import annotations

from copy import deepcopy

from .normalize import (CATEGORIES, NORDICS, band_label, clean_label, complete_sum,
                        distribution_complete, new_country, number, period_end, subtract)


def local_or_eur(record, local, eur, rate):
    value = number(record.get(local))
    if value is not None:
        return value
    euros = number(record.get(eur))
    return euros * rate if euros is not None and rate is not None else None


def legacy_stock_record(entity, record):
    active = entity.get('processed_fields', [])
    if entity.get('stock_basis') == 'source_remaining':
        pending = number(record.get('remaining_source'))
    else:
        processed = number(record.get('processed_source'))
        if processed is None:
            processed = complete_sum(number(record.get(k)) for k in active)
        pending = subtract(number(record.get('total')), processed)
    retained = entity.get('identified_addback_fields', ['unreachable'] if 'unreachable' in active else [])
    held = complete_sum(number(record.get(k)) for k in retained) if retained else 0
    return {'pending': pending, 'held': held, 'total': complete_sum([pending, held]),
            'gross': number(record.get('total')), 'processed': number(record.get('processed_source'))}


def migrate_country(source, snapshot):
    code = source['id']
    e = new_country(code, source['currency'])
    rate = snapshot['fx'].get(e['currency'])
    hm = deepcopy(source.get('historical_metrics', {}))
    e['historical_metrics'] = hm
    if 'monthly_average' in hm:
        hm['monthly_average_eur'] = hm['monthly_average']
        hm['monthly_average_local'] = local_or_eur(hm, 'monthly_average_local', 'monthly_average', rate)
    e['source'] = source.get('source', 'Migrated previous reporting history')
    e['quality'] = {'origin': 'legacy_history', 'historical_source_preserved': True}
    e['comments'] = deepcopy(source.get('comments', []))
    if isinstance(e['comments'], str): e['comments'] = [e['comments']]

    records = source.get('stock', [])
    if records:
        e['stock']['vintages'] = [{**legacy_stock_record(source, r), 'label': clean_label(r['vintage'])} for r in records]
        if source.get('use_source_stock_totals') and source.get('stock_totals'):
            e['stock']['total'] = legacy_stock_record(source, source['stock_totals'])
        else:
            e['stock']['total'] = {field: complete_sum(r.get(field) for r in e['stock']['vintages']) for field in ('pending','held','total')}
    else:
        pending = local_or_eur(hm,'remaining','remaining_eur',rate)
        amount = local_or_eur(hm,'identified','identified_eur',rate)
        held = subtract(amount,pending)
        e['stock']['total'] = {'pending':pending,'held':held,'total':amount}
        for r in source.get('historical_vintages', []):
            pending = local_or_eur(r,'remaining','remaining_eur',rate)
            amount = local_or_eur(r,'identified','identified_eur',rate)
            e['stock']['vintages'].append({'label':clean_label(r['vintage']), 'pending':pending,
                                            'held':subtract(amount,pending),'total':amount})
        if not e['stock']['vintages'] and source.get('profile') in ('brazil','romania','stock_only'):
            for r in source.get('stock_origin') or source.get('stock_vintages', []):
                # This source is a reported stock total, not proof of pending.
                e['stock']['vintages'].append({'label':clean_label(r['vintage']), 'pending':None,
                                                'held':None,'total':number(r.get('amount'))})
        if rate is None and any(number(v) is not None for k,v in hm.items() if k.endswith('_eur')):
            e['issues'].append('Historical amounts are EUR-only and the original-quarter FX is absent; local/current-FX comparisons remain unavailable.')
    total = e['stock']['total']['total']
    detail = complete_sum(r['total'] for r in e['stock']['vintages'])
    e['stock']['vintages_complete'] = total is not None and detail is not None and abs(total-detail)<=1

    active = source.get('processed_fields', [])
    for r in source.get('flows', []):
        record = {'month':r['month'],'amount':number(r.get('amount')),'count':number(r.get('count')),
                  'processed_count':number(r.get('processed_count'))}
        record['processed'] = (number(r.get('processed_amount')) if source.get('flow_basis')=='source_processed'
                               else complete_sum(number(r.get(k)) for k in active))
        for field in CATEGORIES:
            oldkey = 'other_without_refund' if field=='other' else field
            record[field] = number(r.get(oldkey)) if oldkey in active else 0
        for key, old in [('eff_amount','efficiency_amount'),('eff_count','efficiency_count')]:
            if old in r: record[key] = number(r[old])
        e['flows'].append(record)
    observed = {r['month'] for r in e['flows']}
    for r in source.get('historical_flows', []):
        if r['month'] in observed: continue
        record = {'month':r['month'],'amount':local_or_eur(r,'amount','amount_eur',rate),
                  'processed':local_or_eur(r,'processed_amount','processed_eur',rate),
                  'count':number(r.get('count')),'processed_count':number(r.get('processed_count')),
                  'eff_amount':number(r.get('efficiency_amount')), 'eff_count':number(r.get('efficiency_count'))}
        record.update({field:None for field in CATEGORIES})
        e['flows'].append(record)
    e['flows'].sort(key=lambda r:r['month'])

    for kind, field, label in [('bands','stock_bins','band'),('vintages','stock_vintages','vintage')]:
        rows = [{'label':band_label(r[label]) if kind=='bands' else clean_label(r[label]),
                 'count':number(r.get('count')),'amount':number(r.get('amount'))}
                for r in source.get(field, [])]
        reported = source.get(field+'_totals', {})
        totals = {key:number(reported.get(key)) for key in ('count','amount')}
        for key in totals:
            if totals[key] is None: totals[key] = complete_sum(r[key] for r in rows)
        dist = {'rows':rows,'total':totals,'complete':distribution_complete(rows,totals)}
        if kind=='bands':
            dist['threshold_currency'] = 'EUR' if code in NORDICS else e['currency']
            if code in ('UK','ZA'):
                # Earlier report explicitly recorded unconfirmed EUR-labelled
                # thresholds; converting aggregate amounts cannot re-bin cases.
                dist['threshold_currency'] = 'EUR'
                dist['usable'] = False
                dist['quality'] = 'Historical source amount bands are not confirmed local-currency bands.'
                e['issues'].append('Historical UK/ZA amount bands retained but not relabelled as local-currency bands.')
        e['distributions'][kind]=dist

    for r in source.get('calendar_movements', []):
        if isinstance(r,dict):
            e['movements'].append(deepcopy(r))
        else:
            padded=list(r)+[None]*6
            e['movements'].append({'month':padded[0],'in':number(padded[1]),'out':number(padded[2]),
                                   'count':number(padded[3]),'out_count':number(padded[4]),'closing_stock':number(padded[5])})
    cst=source.get('cst') or {}
    e['cst']=local_or_eur(cst,'amount','amount_eur',rate)
    if code in NORDICS and e['cst'] is None:
        e['issues'].append('CST balance was not present in the previous JSON history.')
    if source.get('confirmed_zero_stock'):
        e['confirmed_zero_stock']=True
        e['confirmation_reason']=source.get('confirmation_reason','Reporting owner confirmed zero stock.')
        e['stock']['vintages_complete']=True
        for dist in e['distributions'].values(): dist['complete']=True
    return e


def migrate_history(oldhistory):
    """Return a new v2 store. Preserve old snapshots verbatim under legacy_source."""
    if oldhistory.get('schema_version') == 2:
        return deepcopy(oldhistory)
    if not isinstance(oldhistory.get('snapshots'),dict):
        raise ValueError('Expected previous reporting history with snapshots by quarter.')
    result={'schema_version':2,'snapshots':{},'migration':{'source_schema_version':oldhistory.get('schema_version'),
            'policy':'Source snapshots retained verbatim; EUR-only values are not back-converted without original FX.'}}
    for period, original in oldhistory['snapshots'].items():
        rates={}
        for r in original.get('fx',[]):
            if r['currency'] in rates: raise ValueError(f'{period}: duplicate original FX currency {r["currency"]}')
            if number(r.get('rate')) is not None: rates[r['currency']]=number(r['rate'])
        rates.setdefault('EUR',1)
        if any(v<=0 for v in rates.values()): raise ValueError(f'{period}: non-positive original FX rate.')
        if rates['EUR']!=1: raise ValueError(f'{period}: EUR identity rate must equal 1.')
        snapshot={'period':period,'date':period_end(period),'fx':rates,'countries':{},'raw_reports':[],
                  'legacy_source':deepcopy(original),'issues':deepcopy(original.get('issues',[]))}
        for source in original.get('entities',[]):
            e=migrate_country(source,snapshot)
            if e['id'] in snapshot['countries']: raise ValueError(f'{period}: duplicate legacy country {e["id"]}')
            snapshot['countries'][e['id']]=e
            snapshot['issues'].extend(f'{e["id"]}: {text}' for text in e['issues'])
        result['snapshots'][period]=snapshot
    return result
