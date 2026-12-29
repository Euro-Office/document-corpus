#!/usr/bin/env python3
"""Room occupancy (ODS), a wide table that is scaled to one page in width for printing."""
from ods import automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#1d3557', [5] + [2.4] * 12 + [3], {'Row': 0.7}
PAGE = 'fo:page-width="29.7cm" fo:page-height="21cm" fo:margin="2cm" style:print-orientation="landscape" style:scale-to-X="1" style:scale-to-Y="0"'
MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
ROOMS = {'Lake view 1': 14, 'Lake view 2': 13, 'Garden 1': 11, 'Garden 2': 12, 'Family room': 16, 'Attic': 8, 'Dormitory, 6 beds': 60, 'Dormitory, 8 beds': 74}
SEASON = (0.4, 0.5, 0.7, 1.0, 1.3, 1.5, 1.9, 2.0, 1.4, 1.0, 0.5, 0.6)

rows = row(cell('Nights booked per room in 2025', 'Title')) + row(cell('Sampletown youth hostel, one line per room')) + row() + row(*(cell(t, 'Head') for t in ('Room', *MONTHS, 'Whole year')))
for r, (room, base) in enumerate(ROOMS.items(), 5):
    nights = [round(base * s) for s in SEASON]
    rows += row(cell(room, 'Cell'), *(cell(v, 'Num') for v in nights), cell(sum(nights), 'Sum', f'of:=SUM([.B{r}:.M{r}])'))
body = table('Nights', WIDTHS, rows, ' xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"')
save(target('ods'), odf('spreadsheet', 'Nights booked', automatic(WIDTHS, HEIGHTS, COLOUR), body, styles(PAGE)))
