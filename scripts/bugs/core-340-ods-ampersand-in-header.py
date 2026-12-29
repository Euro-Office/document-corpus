#!/usr/bin/env python3
"""Equipment list (ODS) with "R&D" in the page header and "Loans & repairs" in the page footer."""
from ods import PORTRAIT, automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#34495e', [5, 3, 3, 4.5], {'Row': 0.6}
ITEMS = [('Microscope', 'R-001', 'Room 12', 'in use'), ('Precision scale', 'R-002', 'Room 12', 'in use'), ('Oscilloscope', 'R-003', 'Room 14', 'repair until 6 March'), ('Soldering station', 'R-004', 'Room 14', 'in use'),
         ('Climate chamber', 'R-005', 'Basement', 'in use'), ('3D printer', 'R-006', 'Room 15', 'free'), ('Thermal camera', 'R-007', 'Room 15', 'lent to workshop'), ('Label printer', 'R-008', 'Room 12', 'free')]

rows = row(cell('Equipment list', 'Title')) + row(cell('As of 15 January 2026')) + row() + row(*(cell(t, 'Head') for t in ('Device', 'Number', 'Place', 'State')))
rows += ''.join(row(*(cell(t, 'Cell') for t in item)) for item in ITEMS)
gap = '<style:{0}-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-{1}="0.3cm"/></style:{0}-style>'
master = ('<style:header><style:region-left><text:p>R&amp;D department</text:p></style:region-left><style:region-right><text:p>Example Instruments</text:p></style:region-right></style:header>'
          '<style:footer><style:region-left><text:p>Loans &amp; repairs: lab@example.org</text:p></style:region-left>'
          '<style:region-right><text:p>Page <text:page-number>1</text:page-number></text:p></style:region-right></style:footer>')
save(target('ods'), odf('spreadsheet', 'Equipment list', automatic(WIDTHS, HEIGHTS, COLOUR), table('Equipment', WIDTHS, rows), styles(PORTRAIT, gap.format('header', 'bottom'), gap.format('footer', 'top'), master)))
