#!/usr/bin/env python3
"""Cold store log (XLSX) with coloured number formats, meant to be saved as CSV."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

LOG = [('Cell 1', -18.4, 1.6, 33 / 96), ('Cell 2', -21.0, 0.5, 34 / 96), ('Cell 3', 4.2, 1.2, 53 / 144), ('Cell 4', 3.8, 0.8, 36 / 96), ('Loading bay', 7.5, 2.25, 37 / 96)]
FORMATS = ['[Red]0.0', '[Color10]0.00', '[&gt;=0]0.00;0.00', '[Blue]hh:mm']
put('A1', 'Cold store log, 14 April 2026', TITLE)
line(3, ('Room', 'Temperature', 'Humidity change', 'Door open, hours', 'Checked at'), HEAD)
for r, (room, degrees, hours, time) in enumerate(LOG, 4):
    line(r, (room, degrees, hours * 2, hours, time), [CELL, 6, 7, 8, 9])
formats = '<numFmts count="4">' + ''.join(f'<numFmt numFmtId="{i}" formatCode="{f}"/>' for i, f in enumerate(FORMATS, 164)) + '</numFmts>'
save(target('xlsx'), workbook('Cold store log', {'Log': VIEW + cols(16, 14, 17, 18, 13) + sheet_data() + PAGE}, style_part('27506B', [xf(i, 0, 0, 1) for i in range(164, 168)], formats)))
