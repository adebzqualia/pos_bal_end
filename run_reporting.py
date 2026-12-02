"""One command: country workbooks -> JSON history -> editable Excel report."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

from pipeline.history import history_lock, load_history, merge_snapshot, read_json, save_history, write_json
from pipeline.periods import canonical, folder_name

ROOT=Path(__file__).resolve().parent


def ask_period(year=None, quarter=None):
    while year is None:
        raw=input('Reporting year (for example 2026): ').strip()
        if raw.isdigit() and 2000<=int(raw)<=2099: year=int(raw)
        else: print('Enter a year from 2000 to 2099.')
    while quarter is None:
        raw=input('Quarter (Q1, Q2, Q3 or Q4): ').strip().upper().removeprefix('Q')
        if raw in {'1','2','3','4'}: quarter=int(raw)
        else: print('Enter Q1, Q2, Q3 or Q4.')
    return canonical(f'{year}Q{quarter}')


def available_output(path):
    path=Path(path)
    if not path.exists(): return path
    i=2
    while path.with_name(f'{path.stem}_{i}{path.suffix}').exists(): i+=1
    return path.with_name(f'{path.stem}_{i}{path.suffix}')


def run(args):
    from pipeline.extract import extract_quarter, load_extraction_config
    from pipeline.normalize import normalize_reports
    from pipeline.report import generate_report

    if args.period:
        period=canonical(args.period)
    elif args.input and args.year is None and args.quarter is None:
        period=canonical(args.input.name)
    else:
        period=ask_period(args.year,args.quarter)
    if args.input:
        try: folder_period=canonical(args.input.name)
        except ValueError: folder_period=None
        if folder_period and folder_period!=period:
            raise ValueError(f'Input folder {folder_period} does not match requested {period}.')
    source=args.input or ROOT/'inputs'/folder_name(period)
    history_path=(args.history or ROOT/'data/history.json').resolve()
    work=(args.work or ROOT/'work')/period
    work.mkdir(parents=True,exist_ok=True)
    config=load_extraction_config(args.config) if args.config else None
    files=list(source.rglob('*.xlsx'))+list(source.rglob('*.xlsm'))+list(source.rglob('*.xlsb')) if source.exists() else []
    default_name=f'{"SAMPLE_" if args.sample else ""}Positive_Balance_{period}.xlsx'
    output=args.output or available_output(ROOT/'reports'/default_name)
    if args.step!='extract':
        if output.exists() and not args.overwrite:
            raise ValueError(f'{output} already exists. Choose another name or add --overwrite.')
        if output.resolve()==history_path or output.suffix.lower()!='.xlsx':
            raise ValueError('Choose an .xlsx output file distinct from the history.')
        if output.resolve().is_relative_to(source.resolve()):
            raise ValueError('Save the report outside the input folder to protect country source files and prevent accidental reimport.')
    extracted=False
    with history_lock(history_path):
        history=load_history(history_path)
        should_extract=args.step!='report' and any(not p.name.startswith('~$') for p in files)
        if args.step=='extract' and not should_extract:
            raise ValueError(f'No country files found in {source}.')
        if should_extract:
            print(f'1/2 Extracting {period}: {source}')
            batch=extract_quarter(source,period,config)
            write_json(work/'extraction.json',batch)
            if batch.get('sample_data') and not args.sample:
                raise ValueError('This folder is marked sample_data. Run with --sample to keep truncated test figures out of the main history.')
            errors=batch.get('errors',[])
            if errors and not args.allow_partial:
                print(f'Extraction found {len(errors)} error(s). History was not changed. See {work / "extraction.json"}.',file=sys.stderr)
                for error in errors[:5]: print(str(error),file=sys.stderr)
                return 2
            snapshot=normalize_reports(batch['reports'],period,batch.get('fx',{}))
            snapshot.setdefault('issues',[]).extend(batch.get('issues',[]))
            snapshot['input_files']=batch.get('files',[])
            snapshot['extraction_errors']=errors
            if args.sample:
                snapshot.setdefault('issues',[]).append({'severity':'warning','code':'STRUCTURE_TEST_ONLY','message':'Truncated sample inputs: figures are not production reporting figures.'})
                history={'schema_version':2,'snapshots':{period:snapshot}}
                write_json(work/'sample_history.json',history)
                print('Sample mode: saved a separate sample history; the main history is unchanged.')
            else:
                history=merge_snapshot(history,snapshot)
                result=save_history(history_path,history)
                print('History updated with a backup.' if result['backup'] else 'History saved.' if result['changed'] else 'History unchanged.')
            write_json(work/'snapshot.json',snapshot)
            extracted=True
        if args.step=='extract': return 0
        if args.sample and not extracted:
            raise ValueError('Sample mode requires country files to extract; it cannot relabel a stored report as a sample run.')
        if period not in history.get('snapshots',{}):
            raise ValueError(f'No data for {period}. Add files to {source}, or import the historical JSON first.')
        if not extracted:
            print(f'1/2 Using stored history for {period}; no country files imported.')
        print(f'2/2 Filling the editable report: {output}')
        result=generate_report(history,period,output,args.report_config)
        write_json(work/'report_mapping.json',{k:v for k,v in result.items() if k!='path'})
        print(f'Created: {result["path"]}')
        print('Yellow cells remain editable. Review Checks and the mapping issues before presenting the report.')
        print(f'History: {history_path}\nRun details: {work}')
        return 0


def main(argv=None):
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--year',type=int,choices=range(2000,2100),metavar='YEAR')
    parser.add_argument('--quarter',type=lambda x:int(x.upper().removeprefix('Q')),choices=range(1,5),metavar='Q1-Q4')
    parser.add_argument('--period',help='2026Q3 or Q3_2026')
    parser.add_argument('--input',type=Path,help='Quarter folder; default inputs/Qn_YYYY')
    parser.add_argument('--history',type=Path)
    parser.add_argument('--config',type=Path,help='Extraction configuration; quarter config.json is otherwise read automatically')
    parser.add_argument('--report-config',type=Path)
    parser.add_argument('--output',type=Path)
    parser.add_argument('--work',type=Path,help='Run audit folder')
    parser.add_argument('--step',choices=['all','extract','report'],default='all')
    parser.add_argument('--allow-partial',action='store_true',help='Continue despite explicitly recorded file errors')
    parser.add_argument('--sample',action='store_true',help='Test shortened files without changing the main history')
    parser.add_argument('--overwrite',action='store_true',help='Replace an explicitly selected report file')
    args=parser.parse_args(argv)
    try:
        return run(args)
    except (ValueError,OSError,KeyError) as exc:
        print(f'ERROR: {exc}',file=sys.stderr)
        return 2
    except (EOFError,KeyboardInterrupt):
        print('\nCancelled.',file=sys.stderr)
        return 2


if __name__=='__main__': raise SystemExit(main())
