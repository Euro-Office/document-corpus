#!/usr/bin/env python3
"""Climate log of a greenhouse (XLSX): two pages wide and two pages long, with page numbers in the footer."""
from office import save, target
from xlsx import CELL, HEAD, MARGINS, TITLE, VIEW, cols, put, sheet_data, style_part, workbook, xf

HOURS = [f'{h:02d}:00' for h in range(6, 22, 2)]
COLUMNS = ['Date', *(f'{h} °C' for h in HOURS), *(f'{h} %' for h in HOURS)]
name = lambda i: chr(65 + i)
put('A1', 'Greenhouse 2, climate log March and April 2026', TITLE)
for i, title in enumerate(COLUMNS):
    put(f'{name(i)}3', title, HEAD)
for day in range(61):
    r = day + 4
    put(f'A{r}', 46082 + day, 6)
    for i in range(8):
        put(f'{name(i + 1)}{r}', 14 + (i * 3 + day * 7) % 11 + (day % 4) / 2, 7)
        put(f'{name(i + 9)}{r}', 55 + (i * 5 + day * 3) % 30, CELL)
page = MARGINS + '<pageSetup paperSize="9" orientation="portrait"/><headerFooter><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>'
sheet = VIEW + cols(12, *[10] * 16) + sheet_data() + page
save(target('xlsx'), workbook('Climate log', {'Climate': sheet}, style_part('1F5C3A', [xf(14, 0, 0, 1), xf(164, 0, 0, 1)], '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts>')))
