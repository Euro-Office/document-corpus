#!/usr/bin/env python3
"""Shift plan (ODS) of two pages across and two down: the page style prints across first, then down."""
from ods import PORTRAIT, automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#27506b', [4.2] + [2.9] * 8, {'Row': 0.8}
PEOPLE = [f'{first} {last}' for last in ('Example', 'Sample', 'Specimen', 'Template') for first in ('Alice', 'Bob', 'Carol', 'Dan', 'Erin', 'Frank', 'Grace', 'Henry', 'Ida', 'Jack')]
SHIFTS = ('early', 'early', 'late', 'late', 'night', 'night', 'free', 'free')

rows = row(cell('Shift plan, weeks 10 to 17', 'Title')) + row(cell('Weeks 10 to 13 are on the first page, weeks 14 to 17 on the page to the right.')) + row()
rows += row(cell('Name', 'Head'), *(cell(f'Week {w}', 'Head') for w in range(10, 18)))
rows += ''.join(row(cell(name, 'Cell'), *(cell(SHIFTS[(i + w) % 8], 'Cell') for w in range(8))) for i, name in enumerate(PEOPLE))
rows += row(cell('Changes: tell Alice Example at least one week before, plan@example.org'))
save(target('ods'), odf('spreadsheet', 'Shift plan', automatic(WIDTHS, HEIGHTS, COLOUR), table('Shifts', WIDTHS, rows), styles(PORTRAIT + ' style:print-page-order="ltr"')))
