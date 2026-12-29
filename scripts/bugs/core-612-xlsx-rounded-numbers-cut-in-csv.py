#!/usr/bin/env python3
"""Results of a visitor survey (XLSX), shown without decimals, meant to be saved as CSV."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

SURVEY = [('Exhibition', 1057.64, 0.256, 4.6, 72.5), ('Cafe', 832.5, 0.198, 3.8, 34.8), ('Shop', 611.82, 0.147, 2.5, 11.6),
          ('Guided tour', 1420.91, 0.337, 4.9, 58.7), ('Garden', 268.75, 0.062, 1.7, 41.9)]
put('A1', 'Visitor survey 2025', TITLE)
line(3, ('Area', 'Visitors per week', 'Share', 'Stars', 'Average visit'), HEAD)
for r, row in enumerate(SURVEY, 4):
    line(r, row, [CELL, 6, 7, 8, 9])
formats = '<numFmts count="4">' + ''.join(f'<numFmt numFmtId="{i}" formatCode="{f}"/>' for i, f in enumerate(('0 &quot;people&quot;', '0%', '0', '0 &quot;min&quot;'), 164)) + '</numFmts>'
save(target('xlsx'), workbook('Visitor survey', {'Survey': VIEW + cols(20, 20, 12, 12, 14) + sheet_data() + PAGE}, style_part('5B2A6E', [xf(i, 0, 0, 1) for i in range(164, 168)], formats)))
