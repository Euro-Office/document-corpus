#!/usr/bin/env python3
"""Attendance list of a choir (ODS), its page style has a header and a footer but does not give any margins."""
from ods import PORTRAIT, automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#6a3d7c', [4] + [1.4] * 8, {'Row': 0.6}
PAGE = PORTRAIT.replace(' fo:margin="2cm"', '')
VOICES = {'Soprano': 11, 'Alto': 11, 'Tenor': 8, 'Bass': 9}
FIRST = 'Alice Bob Carol Dan Erin Frank Grace Heidi Ivan Judy Karl Liam Mia'.split()

rows = row(cell('Choir rehearsals, February and March 2026', 'Title')) + row(cell('Mark who is there. Rehearsals start at 19:30 in the hall of the Sampletown school.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Name', '3 Feb', '10 Feb', '17 Feb', '24 Feb', '3 Mar', '10 Mar', '17 Mar', '24 Mar')))
n = 0
for voice, count in VOICES.items():
    rows += row(cell(voice, 'Sum'), *[cell(None, 'Sum')] * 8)
    for _ in range(count):
        rows += row(cell(f'{FIRST[n % 13]} {"ABCD"[n // 13]}.', 'Cell'), *[cell(None, 'Cell')] * 8)
        n += 1
gap = '<style:{0}-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-{1}="0.5cm"/></style:{0}-style>'
master = '<style:header><text:p>Sampletown Choir</text:p></style:header><style:footer><text:p>Page <text:page-number>1</text:page-number></text:p></style:footer>'
save(target('ods'), odf('spreadsheet', 'Choir attendance list', automatic(WIDTHS, HEIGHTS, COLOUR), table('Attendance', WIDTHS, rows), styles(PAGE, gap.format('header', 'bottom'), gap.format('footer', 'top'), master)))
