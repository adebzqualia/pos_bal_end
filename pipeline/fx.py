"""Read closing (TC) rates, always local-currency units per 1 EUR."""
from datetime import date, datetime
import math
from pathlib import Path
import re

from openpyxl import load_workbook
from .periods import closing_date, canonical


def positive_rate(value, currency='rate'):
    if isinstance(value, bool):
        raise ValueError(f'Invalid closing rate for {currency}: boolean.')
    if isinstance(value, str):
        value = value.strip().replace('\u00a0','').replace('\u202f','').replace(' ','')
        if ',' in value and '.' not in value: value = value.replace(',','.')
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f'Missing or non-numeric closing rate for {currency}.') from exc
    if not math.isfinite(number) or number <= 0:
        raise ValueError(f'Closing rate for {currency} must be finite and positive.')
    if currency == 'EUR' and abs(number-1) > 1e-10:
        raise ValueError('EUR closing rate must equal 1.')
    return number


def validate_rates(values):
    rates = {str(c).upper():positive_rate(v,str(c).upper()) for c,v in values.items()}
    if any(not re.fullmatch('[A-Z]{3}',c) for c in rates):
        raise ValueError('Currency codes must contain three letters.')
    rates.setdefault('EUR',1.0)
    return rates


def _date(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    if isinstance(value,str):
        for pattern in ('%Y-%m-%d','%d/%m/%Y','%d.%m.%Y'):
            try: return datetime.strptime(value.strip(),pattern).date()
            except ValueError: pass
    return None


def parse_rates(path, period, options=None):
    """Support the supplied TC layouts; reject ambiguous/wrong-quarter tables.

    options.date_override is for genuinely undated worksheets only. A dated
    worksheet or embedded date may never be relabelled as another quarter.
    """
    path, options = Path(path), options or {}
    target=closing_date(period)
    book=load_workbook(path,data_only=True,read_only=True)
    candidates=[]; seen_dates=[]
    try:
        for sh in book:
            rows=list(sh.iter_rows(max_row=min(sh.max_row or 600,600),max_col=12,values_only=True))
            at=lambda r,c: rows[r-1][c-1] if r<=len(rows) else None
            month=re.fullmatch(r'(20\d{2})[.-](0[1-9]|1[0-2])',sh.title.strip())
            sheet_date=date(int(month[1]),int(month[2]),1) if month else None
            for currency_col, rate_col, date_cell in ((1,5,(2,2)),(2,6,None)):
                header=str(at(2,rate_col) or '').strip().casefold()
                if not (header=='tc' or header.startswith('closing rate')): continue
                embedded=_date(at(*date_cell)) if date_cell else None
                if sheet_date and embedded and (sheet_date.year,sheet_date.month)!=(embedded.year,embedded.month):
                    raise ValueError(f'{path.name}: worksheet date conflicts with embedded rate date.')
                known=embedded or sheet_date
                if known:
                    seen_dates.append(known.strftime('%Y-%m'))
                    if (known.year,known.month)!=(target.year,target.month): continue
                else:
                    override=_date(options.get('date_override'))
                    if override is None:
                        matches=re.findall(r'Q[1-4][_-]?20\d{2}|20\d{2}[_-]?Q[1-4]',path.stem.upper())
                        if len(matches)==1 and canonical(matches[0])==canonical(period): override=target
                    if override is None:
                        raise ValueError(f'{path.name}: undated TC table. Supply fx_options.date_override after checking its date.')
                    if (override.year,override.month)!=(target.year,target.month):
                        raise ValueError(f'{path.name}: configured rate date does not match {period}.')
                values={}
                for row in rows[3:]:
                    currency=str(row[currency_col-1] or '').strip().upper()
                    if not re.fullmatch('[A-Z]{3}',currency): continue
                    # The column can contain headings such as ISO. Only rows with
                    # a rate value belong to the rate table.
                    raw=row[rate_col-1]
                    if raw is None and currency in ('ISO','CCY'): continue
                    if currency in values: raise ValueError(f'{path.name}: duplicate rate for {currency}.')
                    values[currency]=positive_rate(raw,currency)
                if values: candidates.append((sh.title,values))
        if len(candidates)!=1:
            dates=', '.join(sorted(set(seen_dates))) or 'none'
            raise ValueError(f'{path.name}: expected one TC closing-rate table for {period}; found {len(candidates)}. Available dated tables: {dates}.')
        return validate_rates(candidates[0][1])
    finally:
        book.close()
