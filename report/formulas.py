"""Small Excel expressions. Missing data stays blank; an entered zero stays zero."""
from xlsxwriter.utility import xl_rowcol_to_cell


def ref(sheet, row, col):
    return "'" + sheet.replace("'", "''") + "'!" + xl_rowcol_to_cell(row, col, True, True)


def link(cell):
    return f'IF(ISNUMBER({cell}),{cell},"")'


def total(cells):
    cells = list(cells)
    if not cells:
        return '""'
    args = ','.join(cells)
    return f'IF(COUNT({args})={len(cells)},SUM({args}),"")'


def divide(numerator, denominator):
    return f'IF(COUNT({numerator},{denominator})<>2,"",IF({denominator}=0,"",({numerator})/({denominator})))'


def difference(a, b):
    return f'IF(COUNT({a},{b})=2,({a})-({b}),"")'
