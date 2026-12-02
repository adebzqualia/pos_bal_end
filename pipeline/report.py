"""Copy normalized history into editable inputs; Excel owns presentation formulas."""
from __future__ import annotations

from copy import deepcopy
from datetime import datetime
import json
import math
from pathlib import Path
import re

from report.template import Template, load_config, months, validate_period


def number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def _period(period):
    match=re.fullmatch(r'(\d{4})Q([1-4])',str(period))
    if not match:
        raise ValueError('Period must use YYYYQ1–YYYYQ4, for example 2026Q3.')
    year,quarter=map(int,match.groups())
    validate_period(year,quarter)
    return year,quarter


def _label(value):
    """Normalize cosmetic band differences without changing the thresholds."""
    value=str(value).replace('\u00a0',' ').replace('–','-').replace('—','-')
    value=re.sub(r'\b(?:EUR|GBP|ZAR|BRL|DKK|NOK|SEK|RON)\b','',value,flags=re.I)
    return re.sub(r'\s+','',value.replace('€','').replace('£','')).lower()


def _group_vintages(rows, labels, fields, complete, issue):
    """Merge only whole source buckets; never split an aggregated historical bin."""
    cutoff=int(labels[0].lstrip('<'))
    grouped={label:[] for label in labels}
    uncertain=set()
    for row in rows:
        raw=str(row.get('label','')).replace(' ','')
        if raw.upper()=='TOTAL':
            continue
        if re.fullmatch(r'\d{4}',raw):
            year=int(raw)
            label=labels[0] if year<cutoff else str(year)
            if label not in grouped:
                issue(f'Vintage {raw} is outside the reporting window; its amount remains in JSON.')
                continue
        elif re.fullmatch(r'<\d{4}',raw):
            source_cutoff=int(raw[1:])
            if source_cutoff>cutoff:
                uncertain.update([labels[0]]+[x for x in labels[1:] if int(x)<source_cutoff])
                issue(f'Cannot split source vintage {raw} into {labels[0]} and individual years. Affected cells stay blank.')
                continue
            label=labels[0]
        else:
            issue(f'Unrecognized vintage {raw!r}; its data remains in JSON.')
            uncertain.update(labels)
            continue
        grouped[label].append(row)
    result={}
    for label,records in grouped.items():
        result[label]={}
        for field in fields:
            values=[r.get(field) for r in records]
            field_complete=complete and bool(rows) and all(number(r.get(field)) for r in rows)
            result[label][field]=(sum(values) if records and all(number(v) for v in values) else
                                  0 if field_complete and not records else None)
            if label in uncertain:
                result[label][field]=None
    return result


def prepare_inputs(history, period, config_path=None):
    """Return renderer configuration, semantic input values and non-destructive issues."""
    year,quarter=_period(period)
    previous=f'{year}Q{quarter-1}' if quarter>1 else f'{year-1}Q4'
    snapshots=history.get('snapshots',{})
    if period not in snapshots:
        raise ValueError(f'No snapshot for {period}. Extract this quarter first.')
    config=deepcopy(load_config(config_path))
    seed={}
    issues=[]
    current=snapshots[period]
    def problem(p,code,message):
        issues.append({'period':p,'country':code,'message':message})
    for p in (previous,period):
        for issue in snapshots.get(p,{}).get('issues',[]):
            issues.append({'period':p,'country':'','origin':'history',
                           'message':issue if isinstance(issue,str) else json.dumps(issue,ensure_ascii=False)})
    def put(key,value):
        if value is not None:
            if not number(value) and key[0]!='Comments':
                problem(key[1] if len(key)>1 else period,'',f'Non-numeric input at {key}; left blank.')
                return
            seed[key]=value
    fx=current.get('fx',{})
    for currency,rate in fx.items():
        if isinstance(rate,dict):
            rate=rate.get('rate')
        if currency!='EUR' and number(rate) and rate>0:
            put(('Taux',currency,'rate'),rate)
        elif currency!='EUR':
            problem(period,currency,'Current-quarter exchange rate is missing or invalid.')
    if previous not in snapshots:
        problem(previous,'','Previous-quarter snapshot is absent. Comparison cells stay blank.')
    current_countries=current.get('countries',{})
    for country in config['countries']:
        code=country['id']
        entity=current_countries.get(code,{})
        if entity.get('currency'):
            country['currency']=entity['currency']
        if country['currency']!='EUR' and not number(seed.get(('Taux',country['currency'],'rate'))):
            problem(period,code,'No valid current-quarter FX rate; EUR comparisons remain blank.')
        # Preserve source band granularity, including the German split or a
        # reported combined 100–1,000 interval. Never invent sub-band values.
        dist=entity.get('distributions',{}).get('bands',{})
        source_basis=dist.get('threshold_currency')
        source_rows=dist.get('rows',[])
        trusted_basis=source_basis in ('EUR','GBP','ZAR','BRL','DKK','NOK','SEK','RON')
        bands_usable=dist.get('usable',True) and (not country['supplement'] or
            (trusted_basis and source_basis==country['currency']))
        if source_rows and bands_usable:
            labels=[str(row.get('label','')) for row in source_rows]
            if len(labels)<=6 and len({_label(v) for v in labels})==len(labels):
                country['bands']=labels
                if trusted_basis:
                    country['band_currency']=source_basis
            else:
                problem(period,code,'Amount-band rows exceed the template capacity or contain duplicate labels; left blank.')
                bands_usable=False
        if source_rows and not bands_usable:
            problem(period,code,'Source amount bands are not confirmed in the required local currency or are unusable. Local supplement stays blank; original rows remain in history.')
        vintage_rows=entity.get('distributions',{}).get('vintages',{}).get('rows',[])
        source_vintages=[str(row.get('label','')).replace(' ','') for row in vintage_rows]
        if (source_vintages and len(source_vintages)<=10 and len(set(source_vintages))==len(source_vintages)
                and all(re.fullmatch(r'<?\d{4}',label) for label in source_vintages)):
            # A reported '<2019' bucket cannot be split into '<2018' and 2018.
            # Keep source labels when they fit the existing page instead.
            country['vintage_labels']=sorted(source_vintages,key=lambda label:(int(label.lstrip('<')),not label.startswith('<')))
        for p in (previous,period):
            snapshot=snapshots.get(p,{})
            e=snapshot.get('countries',{}).get(code)
            if not e:
                problem(p,code,'Country data is absent; editable cells stay blank.')
                continue
            if e.get('currency') and e['currency']!=country['currency']:
                problem(p,code,'Country currency differs between snapshots. Earlier local amounts cannot be reinterpreted in the new currency.')
                continue
            stock=e.get('stock',{})
            records={'TOTAL':stock.get('total',{})}
            if p==period:
                labels=[f'<{year-1}',str(year-1),str(year)]
                records.update(_group_vintages(stock.get('vintages',[]),labels,
                    ('pending','held','total'),stock.get('vintages_complete',False),
                    lambda msg:problem(p,code,msg)))
            for label,row in records.items():
                for field in ('pending','held','total'):
                    put(('Stock',p,code,label,field),row.get(field))
                if not country['stock_only'] and number(row.get('total')) and not all(number(row.get(k)) for k in ('pending','held')):
                    put(('Stock',p,code,label,'reported_total'),row['total'])
            seen=set()
            validmonths={x.strftime('%Y-%m') for x in months(p)}
            for flow in e.get('flows',[]):
                month=str(flow.get('month',''))[:7]
                if month not in validmonths:
                    continue
                if month in seen:
                    raise ValueError(f'Duplicate monthly flow: {p}/{code}/{month}')
                seen.add(month)
                for field in ('amount','count','processed','processed_count','refund','unreachable','false_positive','authority_refund','other'):
                    put(('Flux',p,code,month,field),flow.get(field))
            hm=e.get('historical_metrics',{})
            for key,source in [('average_local','monthly_average_local'),('eff_amount','oldest_amount'),('eff_count','oldest_count')]:
                put(('Historical indicators',p,code,key),hm.get(source))
            oldest=min(validmonths)
            flow=next((x for x in e.get('flows',[]) if str(x.get('month',''))[:7]==oldest),{})
            for field in ('eff_amount','eff_count'):
                if number(flow.get(field)):
                    put(('Historical indicators',p,code,field),flow[field])
            if country['cst']:
                value=e.get('cst')
                if isinstance(value,dict): value=value.get('amount')
                put(('Other inputs',p,code,'CST','amount'),value)
            if code=='BR':
                seen=set()
                for move in e.get('movements',[]):
                    month=str(move.get('month',''))[:7]
                    if month not in validmonths:
                        continue
                    if month in seen:
                        raise ValueError(f'Duplicate Brazil movement: {p}/{month}')
                    seen.add(month)
                    for field in ('in','out','count'):
                        put(('Other inputs',p,code,month,field),move.get(field))
        for kind in ('bands','vintages'):
            distribution=entity.get('distributions',{}).get(kind,{})
            if kind=='bands':
                if not bands_usable:
                    continue
                mapping={_label(x['label']):x for x in distribution.get('rows',[])}
                rows={label:mapping.get(_label(label),{}) for label in country['bands']}
            else:
                if 'vintage_labels' in country:
                    source={str(r.get('label','')).replace(' ',''):r for r in distribution.get('rows',[])}
                    rows={label:source[label] for label in country['vintage_labels']}
                else:
                    firstyear=year-config.get('detail_years',9)+1
                    labels=[f'<{firstyear}']+[str(y) for y in range(firstyear,year+1)]
                    rows=_group_vintages(distribution.get('rows',[]),labels,('count','amount'),
                        distribution.get('complete',False),lambda msg:problem(period,code,msg))
            rows['TOTAL']=distribution.get('total',{})
            for label,row in rows.items():
                for field in ('count','amount'):
                    put(('Repartition stock',period,code,kind,label,field),row.get(field))
        comments=entity.get('comments',[])
        if isinstance(comments,str): comments=[comments]
        text='\n'.join(str(v) for v in comments if v)
        if text:
            # Preserve the full original text in history; slide notes have a
            # bounded area, so overflow is explicit in the mapping issues.
            if len(text)>350:
                problem(period,code,'Comments exceed slide capacity; the first 347 characters are shown. Full comments remain in history.')
                text=text[:347]+'...'
            seed['Comments',code,'text']=text
    return config,seed,issues


def generate_report(history, period, output, config_path=None):
    """Generate an editable workbook and an auditable JSON-to-cell mapping."""
    if isinstance(history,(str,Path)):
        history=json.loads(Path(history).read_text(encoding='utf-8'))
    config,seed,issues=prepare_inputs(history,period,config_path)
    year,quarter=_period(period)
    output=Path(output)
    if output.suffix.lower()!='.xlsx':
        raise ValueError('Report output must end in .xlsx.')
    output.parent.mkdir(parents=True,exist_ok=True)
    template=Template(str(output),year,quarter,config,seed)
    template.build()
    used={tuple(item['key']) for item in template.input_mapping if item['key']}
    mapping={'period':period,'inputs':template.input_mapping,
        'not_used':[{"key":list(key),"value":value} for key,value in seed.items() if key not in used],
        'filled_count':sum(item['value'] is not None for item in template.input_mapping),
        'empty_count':sum(item['value'] is None for item in template.input_mapping)}
    return {'path':str(output.resolve()),'mapping':mapping,'issues':issues}
