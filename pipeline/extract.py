"""Step 1: extract a quarter with the supplied Base calculator and KPI reader.

The engine's complete source-cell maps are retained. Nothing is silently filled
from another quarter, guessed from a formula cache, or written into input files.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date
from hashlib import sha256
import calendar
import json
from pathlib import Path
import re

from positive_balance_kpi.mixed import process_file
from positive_balance_kpi.workbook import read_workbook


ROOT=Path(__file__).resolve().parents[1]
EXTENSIONS={'.xlsx','.xlsm','.xlsb'}


def _hash(path):
    digest=sha256()
    with path.open('rb') as stream:
        for chunk in iter(lambda:stream.read(1024*1024),b''):digest.update(chunk)
    return digest.hexdigest()


def load_extraction_config(path=None):
    path=Path(path) if path else ROOT/'config/extraction.json'
    value=json.loads(path.read_text(encoding='utf-8-sig'))
    value['_directory']=str(path.resolve().parent)
    return value


def _period(period):
    if not re.fullmatch(r'20\d{2}Q[1-4]',period):raise ValueError('Period must be YYYYQ1 through YYYYQ4.')
    year,quarter=int(period[:4]),int(period[-1])
    return year, date(year,quarter*3,calendar.monthrange(year,quarter*3)[1]).isoformat()


def _stem(value):
    value=re.sub(r'Q[1-4][ _-]*20\d{2}|20\d{2}[ _-]*Q[1-4]','',value.upper())
    return re.sub(r'[^A-Z0-9]+',' ',value).strip()


def _country(path, countries):
    text=_stem(path.stem)
    matches=[c for c in countries if any(text==_stem(a) or text.startswith(_stem(a)+' ') for a in c['aliases'])]
    if len(matches)!=1:raise ValueError(f'{path.name}: expected one country alias, found {len(matches)}. Add the exact filename to quarter config files with country_id.')
    return matches[0]


def _config_layers(config, quarter):
    defaults={**config.get('defaults',{}),**quarter.get('defaults',{})}
    files={**config.get('files',{}),**quarter.get('files',{})}
    return defaults,files


def extract_quarter(input_dir, period, config=None):
    """Return reports, local-per-EUR FX, issues and explicit per-file failures.

    Quarter config.json accepts defaults, files, fx and sample_data. Per-file
    options are the supplied converter options plus country_id. Paths are
    relative to the quarter folder, using '/'. No history is updated here.
    """
    from .fx import parse_rates,validate_rates
    from .brazil import read_brazil
    config=deepcopy(config) if config is not None else load_extraction_config()
    root=Path(input_dir).resolve()
    if not root.is_dir():raise ValueError(f'Quarter folder does not exist: {root}')
    year,closing=_period(period)
    folder_match=re.fullmatch(r'Q([1-4])[_ -]?(20\d{2})|(20\d{2})[_ -]?Q([1-4])',root.name,re.I)
    if folder_match:
        q,y,y2,q2=folder_match.groups()
        if f'{y or y2}Q{q or q2}'!=period:raise ValueError(f'Folder {root.name} does not match requested {period}.')
    quarter_path=root/'config.json'
    quarter=json.loads(quarter_path.read_text(encoding='utf-8-sig')) if quarter_path.is_file() else {}
    unknown=set(quarter)-{'defaults','files','fx','fx_options','sample_data','notes'}
    if unknown:raise ValueError('Unknown quarter configuration keys: '+', '.join(sorted(unknown)))
    defaults,overrides=_config_layers(config,quarter)
    payload={'period':period,'date':closing,'reports':[],'fx':{'EUR':1.0},'issues':[],'files':[],'errors':[],
             'sample_data':bool(quarter.get('sample_data',config.get('sample_data',False)))}
    paths=sorted(p for p in root.rglob('*') if p.is_file() and p.suffix.lower() in EXTENSIONS and not p.name.startswith('~$'))
    rates=[];country_paths=[]
    for path in paths:
        alias=_stem(path.stem)
        if any(alias==_stem(n) or alias.startswith(_stem(n)+' ') for n in config.get('fx_filenames',['taux'])):rates.append(path)
        else:country_paths.append(path)
    explicit_fx=quarter.get('fx',config.get('fx'))
    if explicit_fx is not None:
        if not isinstance(explicit_fx,dict):raise ValueError('fx must map currency codes to local units per EUR.')
        payload['fx'].update(validate_rates(explicit_fx))
        payload['issues'].append({'code':'EXPLICIT_FX','severity':'info','message':'Exchange rates supplied explicitly in configuration; workbook rates are not substituted.'})
    elif len(rates)==1:
        try:
            payload['fx'].update(parse_rates(rates[0],period,options={**config.get('fx_options',{}),**quarter.get('fx_options',{})}))
        except Exception as exc:
            payload['errors'].append({'file':rates[0].name,'code':'FX_ERROR','message':str(exc)})
    elif len(rates)>1:
        payload['errors'].append({'code':'AMBIGUOUS_FX','message':'More than one exchange-rate file found. Keep one current-quarter Taux.xlsx or configure fx explicitly.'})
    else:
        payload['issues'].append({'code':'MISSING_FX','severity':'warning','message':'No Taux.xlsx found. Non-EUR conversions require current-quarter exchange rates.'})
    for path in rates:
        evidence={}
        if explicit_fx is not None:
            try:
                parse_rates(path,period,options={**config.get('fx_options',{}),**quarter.get('fx_options',{})})
                evidence['workbook_date_check']='Matches requested quarter; rates ignored because configuration is explicit.'
            except Exception as exc:
                evidence['workbook_date_check']=str(exc)
        payload['files'].append({'path':path.relative_to(root).as_posix(),'sha256':_hash(path),'route':'fx',
            'status':'ignored_explicit_fx' if explicit_fx is not None else 'error' if any(i.get('code') in {'FX_ERROR','AMBIGUOUS_FX'} for i in payload['errors']) else 'used',
            'required_date':closing,'fx_options':{**config.get('fx_options',{}),**quarter.get('fx_options',{})},**evidence})
    relative_names={p.relative_to(root).as_posix() for p in country_paths}
    unused=set(overrides)-relative_names
    if unused:raise ValueError('Quarter files configuration refers to absent files: '+', '.join(sorted(unused)))
    seen=set()
    for path in country_paths:
        relative=path.relative_to(root).as_posix()
        record={'path':relative,'sha256':_hash(path)}
        try:
            per_file=deepcopy(overrides.get(relative,{}))
            cst=per_file.pop('cst',None)
            country_id=per_file.pop('country_id',None)
            if country_id is not None:
                selected=[c for c in config['countries'] if c['id']==country_id]
                if len(selected)!=1:raise ValueError(f'Unknown configured country_id {country_id!r}')
                country=selected[0]
            else:country=_country(path,config['countries'])
            if country['id'] in seen:raise ValueError(f'Duplicate input for {country["country"]}; use one workbook per reporting unit.')
            seen.add(country['id'])
            record.update(country_id=country['id'],route=country['route'],profile=per_file.get('profile',country.get('profile')))
            folder_parts={p.casefold() for p in Path(relative).parts[:-1]}
            if 'base' in folder_parts and country['route']!='base':
                raise ValueError(f'{country["country"]} uses independent KPI sheets; move it outside Base or update its configured route.')
            if folder_parts & {'non_base','nonbase','non-base'} and country['route']=='base':
                raise ValueError(f'{country["country"]} requires Base calculation; put it in Base.')
            if path.suffix.lower()=='.xlsb':
                if country['id']!='BR':raise ValueError('.xlsb is supported only for the configured Brazil layout.')
                report=read_brazil(path,period,config['brazil'])
            else:
                if country['id']=='BR':raise ValueError('Brazil adapter expects the supplied .xlsb format.')
                options={**defaults,'country':country['country'],'currency':country['currency'],
                         'reporting_date':closing,'stock_year':year}
                if country.get('profile'):options['profile']=country['profile']
                for key,value in per_file.items():
                    if key in {'manual_inputs','column_map','fx_rates'}:options[key]={**options.get(key,{}),**value}
                    else:options[key]=value
                if options.get('reporting_date')!=closing or options.get('stock_year')!=year:
                    raise ValueError('Per-file date/year must match the requested reporting quarter.')
                if country['route']=='base':
                    snapshot=read_workbook(path)
                    only_base=not snapshot['classification']['per_sheet']
                    if only_base and not options.get('profile'):
                        raise ValueError(f'{country["country"]} Base-only rules are not supplied. Freeze its full original workbook with freeze_profile.py, then configure profile to the saved JSON. Another country\'s rules are never substituted.')
                    if not options.get('profile'):options['profile']='auto'
                    if options.get('profile')=='nordics':
                        if year!=2026 and options.get('calculation_mode','source_compatible')=='source_compatible':
                            raise ValueError('The supplied Nordic rules have a fixed 2026 calendar. Provide a reviewed profile/calendar update before calculating another year; results have not been relabelled.')
                        options['fx_rates']={currency:1/rate for currency,rate in payload['fx'].items() if currency in {'DKK','NOK','SEK'}} | options.get('fx_rates',{})
                    elif options.get('profile')!='auto' and not str(options['profile']).lower().endswith('.json') and year!=2026 and options.get('calculation_mode','source_compatible')=='source_compatible':
                        raise ValueError('The supplied audited profile has fixed KPI_3 calendar years ending in 2026. Supply an updated frozen profile for another year rather than silently dropping newer balances.')
                profile=options.get('profile')
                if isinstance(profile,str) and profile.lower().endswith('.json'):
                    profile_path=Path(profile)
                    if not profile_path.is_absolute():profile_path=(root if 'profile' in per_file else Path(config.get('_directory',ROOT/'config')))/profile_path
                    options['profile']=str(profile_path.resolve())
                report=process_file(path,folder=country['route'],options=options,relative_input=relative)
            if cst is not None:
                if country['id']=='NORDICS':
                    if not isinstance(cst,dict) or set(cst)-{'DK','NO','SE'}:raise ValueError('Nordics cst must map DK/NO/SE to explicit local amounts.')
                    import math
                    if any(isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v) for v in cst.values()):raise ValueError('CST amounts must be finite numbers in local currency.')
                    names={'Denmark':'DK','Norway':'NO','Sweden':'SE'}
                    for child in report.get('additional_reports',[]):
                        code=names.get(child.get('entity'))
                        if code in cst:child['cst']=cst[code]
                else:
                    import math
                    if isinstance(cst,bool) or not isinstance(cst,(int,float)) or not math.isfinite(cst):raise ValueError('CST must be a finite local-currency number.')
                    report['cst']=cst
            report.setdefault('source',{})['country_id']=country['id']
            report['source']['relative_path']=relative
            report['source']['sample_data']=payload['sample_data']
            record['status']=report.get('quality',{}).get('status','complete')
            payload['reports'].append(report)
            for issue in report.get('quality',{}).get('issues',[]):payload['issues'].append({'file':relative,**issue})
        except Exception as exc:
            record.update(status='error',error=str(exc))
            payload['errors'].append({'file':relative,'code':'EXTRACTION_ERROR','type':type(exc).__name__,'message':str(exc)})
        payload['files'].append(record)
    if not country_paths:payload['errors'].append({'code':'NO_COUNTRY_FILES','message':'No country workbooks found.'})
    missing=[c['id'] for c in config['countries'] if c['id'] not in seen]
    if missing:payload['issues'].append({'code':'COUNTRIES_NOT_SUPPLIED','severity':'warning','countries':missing,'message':'These reporting units were not supplied: '+', '.join(missing)})
    return payload
