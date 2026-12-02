"""One JSON history, atomic writes, immutable backups and same-period updates."""
from contextlib import contextmanager
from copy import deepcopy
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import tempfile

from .periods import canonical, closing_date


def read_json(path):
    with Path(path).open(encoding='utf-8-sig') as file:
        return json.load(file)


def json_bytes(value):
    return (json.dumps(value,ensure_ascii=False,indent=2,allow_nan=False)+'\n').encode('utf-8')


def write_json(path, value):
    """Only replace the destination after the complete file has been flushed."""
    path=Path(path); path.parent.mkdir(parents=True,exist_ok=True)
    payload=json_bytes(value)
    fd,tmp=tempfile.mkstemp(prefix='.'+path.name+'.',suffix='.tmp',dir=path.parent)
    try:
        with os.fdopen(fd,'wb') as file:
            file.write(payload); file.flush(); os.fsync(file.fileno())
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)


def load_history(path):
    if not Path(path).exists(): return {'schema_version':2,'snapshots':{}}
    history=read_json(path)
    if history.get('schema_version')!=2 or not isinstance(history.get('snapshots'),dict):
        raise ValueError('History must use schema_version 2. Run migrate_history.py for the earlier history format.')
    return history


@contextmanager
def history_lock(path):
    path=Path(path); path.parent.mkdir(parents=True,exist_ok=True)
    lock=path.with_suffix(path.suffix+'.lock')
    try:
        fd=os.open(lock,os.O_CREAT|os.O_EXCL|os.O_WRONLY)
    except FileExistsError as exc:
        raise ValueError(f'Another run is using {path.name}. If a previous run crashed, remove {lock.name} only after checking no run is active.') from exc
    try:
        with os.fdopen(fd,'w') as stream: stream.write(str(os.getpid()))
        yield
    finally:
        lock.unlink(missing_ok=True)


def merge_snapshot(history, snapshot):
    """Replace each imported country atomically, never mix its old/new fields.

    Absent countries may be retained ONLY from the SAME reporting quarter.
    The immediately preceding quarter is never used as a current-country fill.
    """
    period=canonical(snapshot['period'])
    if snapshot.get('date')!=closing_date(period).isoformat():
        raise ValueError('Snapshot date and quarter disagree.')
    if not isinstance(snapshot.get('countries'),dict) or not snapshot['countries']:
        raise ValueError('No countries extracted; the history was not changed.')
    result=deepcopy(history)
    old=result['snapshots'].get(period,{})
    new=deepcopy(snapshot)
    retained=sorted(set(old.get('countries',{}))-set(new['countries']))
    for code in retained:
        new['countries'][code]=deepcopy(old['countries'][code])
    oldfx=old.get('fx',{}); newfx=new.get('fx',{})
    retainedfx=sorted(set(oldfx)-set(newfx))
    new['fx']={**oldfx,**newfx}
    if retained:
        new['retained_history_countries']=retained
        new.setdefault('issues',[]).append({'severity':'warning','code':'SAME_QUARTER_HISTORY_RETAINED',
            'message':'No new file for '+', '.join(retained)+'. Existing values from '+period+' were retained; no prior-quarter values were carried forward.'})
        # Preserve the source package behind retained countries, without making
        # it a second set of reportable country figures.
        # A partial reimport must not erase the evidence already retained by
        # an earlier partial import. Deduplicate against the current package.
        current={json_bytes(r) for r in new.get('raw_reports',[])}
        evidence=[]
        for report in old.get('retained_source_reports',[])+old.get('raw_reports',[]):
            key=json_bytes(report)
            if key not in current:
                evidence.append(deepcopy(report)); current.add(key)
        new['retained_source_reports']=evidence
    if retainedfx:
        new['retained_history_fx']=retainedfx
    if old.get('legacy_source') is not None:
        new['legacy_source']=deepcopy(old['legacy_source'])
    result['snapshots'][period]=new
    return result


def save_history(path, history):
    path=Path(path)
    payload=json_bytes(history)
    if path.exists():
        previous=path.read_bytes()
        if previous==payload: return {'changed':False,'backup':None}
        digest=hashlib.sha256(previous).hexdigest()[:12]
        timestamp=datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S%fZ')
        backup=path.parent/'versions'/f'history_{timestamp}_{digest}.json'
        backup.parent.mkdir(parents=True,exist_ok=True)
        backup.write_bytes(previous)
    else: backup=None
    write_json(path,history)
    return {'changed':True,'backup':str(backup) if backup else None}
