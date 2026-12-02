"""Read Brazil's independent calendar-movement workbook without converting it."""
from __future__ import annotations

from datetime import date
from hashlib import sha256
from pathlib import Path
from openpyxl.utils import get_column_letter
from positive_balance_kpi.reader import parse_number


def read_brazil(path, period, settings):
    from pyxlsb import open_workbook
    path = Path(path)
    cells = {}
    with open_workbook(str(path)) as workbook:
        if settings['sheet'] not in workbook.sheets:
            raise ValueError(f'Brazil requires sheet {settings["sheet"]!r}; found {workbook.sheets}')
        with workbook.get_sheet(settings['sheet']) as sheet:
            for row in sheet.rows():
                for cell in row:
                    if cell.v is not None:
                        cells[cell.r+1,cell.c+1] = cell.v
    def numeric(row,col):
        value=cells.get((row,col))
        if value in ('-', '–', '—', ''): return None
        number=parse_number(value)
        return None if number is None else int(number) if number==int(number) else float(number)
    year, quarter = int(period[:4]), int(period[-1])
    end_index=year*12+quarter*3-1
    required=[f'{i//12:04d}-{i%12+1:02d}' for i in range(end_index-5,end_index+1)]
    months={}
    for (row,col),value in cells.items():
        if row!=settings['month_header_row'] or not isinstance(value,(int,float)) or isinstance(value,bool):continue
        if value!=int(value):continue
        y,m=divmod(int(value),100)
        if not (1900<=y<=2100 and 1<=m<=12):continue
        key=f'{y:04d}-{m:02d}'
        if key in months:raise ValueError(f'Duplicate Brazil calendar month {key}')
        months[key]=col
    missing=[m for m in required if m not in months]
    if missing:raise ValueError('Brazil is missing required calendar month columns: '+', '.join(missing))
    last=months[required[-1]]
    movements=[]
    for month in required:
        col=months[month]
        movements.append({'month':month, 'in':numeric(settings['in_amount_row'],col),
            'out':numeric(settings['out_amount_row'],col), 'in_count':numeric(settings['in_count_row'],col),
            'out_count':numeric(settings['out_count_row'],col),'closing_stock':numeric(settings['stock_amount_row'],col)})
    vintages=[]
    for row in range(settings['vintage_first_row'],settings['vintage_last_row']+1):
        value=cells.get((row,settings['vintage_year_column']))
        if value is None:continue
        vintage=parse_number(value)
        if vintage is None or vintage!=int(vintage) or not 1900<=vintage<=year:
            raise ValueError(f'Invalid Brazil stock vintage at row {row}: {value!r}')
        vintages.append({'vintage':str(int(vintage)), 'amount':numeric(row,last),
                        'count':numeric(row+settings['count_row_offset'],last)})
    import calendar
    closing=date(year,quarter*3,calendar.monthrange(year,quarter*3)[1]).isoformat()
    digest=sha256()
    with path.open('rb') as stream:
        for chunk in iter(lambda:stream.read(1024*1024),b''):digest.update(chunk)
    return {'source_format':'brazil','entity':'Brazil','currency':'BRL','reporting_date':closing,'amount_scale':1,
        'stock_total':{'amount':numeric(settings['stock_amount_row'],last),'count':numeric(settings['stock_count_row'],last)},
        'stock_vintages':vintages,'stock_vintages_total':{
            'amount':numeric(settings['distribution_total_amount_row'],last),'count':numeric(settings['distribution_total_count_row'],last)},
        'calendar_movements':movements,
        'source_sheets':{settings['sheet']:{'cells':{f'{get_column_letter(c)}{r}':{'value':v,'status':'reported'} for (r,c),v in cells.items()}}},
        'source':{'file':path.name,'sha256':digest.hexdigest(),'mode':'non_base','base_records_read':False},
        'quality':{'status':'partial' if any(m[k] is None for m in movements for k in ('in','out')) else 'complete',
            'issues':[{'code':'BRAZIL_CALENDAR','severity':'info','message':'IN and OUT are calendar movements, not treatment of the same incoming cohort.'}]}}
