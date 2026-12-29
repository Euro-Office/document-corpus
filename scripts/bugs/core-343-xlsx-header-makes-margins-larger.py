#!/usr/bin/env python3
"""Meter readings on one full page (XLSX), with a header and a footer."""
from office import save, target
from xlsx import CELL, HEAD, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

put('A1', 'Water meter readings, weeks 1 to 39', TITLE)
line(3, ['Week', 'Reading in m3', 'Used in m3', 'Read by'], HEAD)
reading = 2140
for week in range(1, 40):
    used = 9 + week * 7 % 6
    reading += used
    line(week + 3, [week, reading, used, 'Alice Example' if week % 3 else 'Bob Sample'], [6, 6, 6, CELL])
heights = {r: ' ht="15" customHeight="1"' for r in range(3, 43)}
sheet = (VIEW + cols(10, 18, 18, 26) + sheet_data(heights) + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"/>'
         '<headerFooter><oddHeader>&amp;LExample Road 7, Sampletown&amp;RWater meter</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>')
save(target('xlsx'), workbook('Water meter readings', {'Readings': sheet}, style_part('27506B', [xf(3, 0, 0, 1)])))
