#!/usr/bin/env python3
"""Price list of a bicycle workshop (ODS) whose page header and footer are switched off but still hold their text."""
from ods import PORTRAIT, automatic, cell, row, styles, table
from office import odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#2d6a4f', [8, 4, 4], {'Row': 0.6}
PRICES = [('Flat tyre, material included', '30 min', 18), ('Brake pads, front or rear', '30 min', 22), ('New chain', '45 min', 35), ('Gears, adjust', '30 min', 20), ('Wheel, straighten', '60 min', 28),
          ('Light, find and repair a fault', '45 min', 25), ('Large service', '2 days', 89), ('Small service', '1 day', 49)]

rows = row(cell('Workshop prices 2026', 'Title')) + row(cell('Prices in euros, tax included')) + row() + row(*(cell(t, 'Head') for t in ('Work', 'Time', 'Price')))
rows += ''.join(row(cell(w, 'Cell'), cell(t, 'Cell'), cell(p, 'Num')) for w, t, p in PRICES)
gap = '<style:{0}-style><style:header-footer-properties fo:min-height="1.5cm" fo:margin-{1}="0.5cm"/></style:{0}-style>'
master = ('<style:header style:display="false"><text:p>DRAFT, for internal use only</text:p></style:header>'
          '<style:footer style:display="false"><text:p>Purchase prices: ask Alice. Page <text:page-number>1</text:page-number></text:p></style:footer>')
save(target('ods'), odf('spreadsheet', 'Workshop prices', automatic(WIDTHS, HEIGHTS, COLOUR), table('Prices', WIDTHS, rows), styles(PORTRAIT, gap.format('header', 'bottom'), gap.format('footer', 'top'), master)))
