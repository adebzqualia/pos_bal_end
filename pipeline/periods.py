"""One period convention internally: YYYYQn. Input folders use Qn_YYYY."""
import calendar
from datetime import date
import re


def canonical(value):
    text = str(value).strip().upper()
    match = re.fullmatch(r'(20\d{2})[-_ ]?Q([1-4])', text)
    if match:
        return f'{match[1]}Q{match[2]}'
    match = re.fullmatch(r'Q([1-4])[-_ ]?(20\d{2})', text)
    if match:
        return f'{match[2]}Q{match[1]}'
    raise ValueError(f'Invalid period {value!r}. Use 2026Q3 or Q3_2026.')


def closing_date(period):
    p = canonical(period)
    year, month = int(p[:4]), int(p[-1]) * 3
    return date(year, month, calendar.monthrange(year, month)[1])


def previous(period):
    p = canonical(period)
    y, q = int(p[:4]), int(p[-1])
    return f'{y}Q{q-1}' if q > 1 else f'{y-1}Q4'


def folder_name(period):
    p = canonical(period)
    return f'Q{p[-1]}_{p[:4]}'
