#!/usr/bin/env python3
"""Meter readings (XLSX): protected sheet without a password, two named cell ranges can still be edited."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

FLATS = [('Flat 1', 'Alice Example', 1204), ('Flat 2', 'Bob Example', 877), ('Flat 3', 'Carol Example', 1530), ('Flat 4', 'Dan Example', 642), ('Flat 5', 'Erin Example', 990)]
put('A1', 'Water meter readings 2026', TITLE)
put('A2', '12 Sample Street, Sampletown. Please fill in the yellow cells, the rest of the sheet is protected.')
line(4, ['Flat', 'Tenant', 'January', 'December', 'Remark'], HEAD)
for n, item in enumerate(FLATS, 5):
    line(n, [*item, None, None], [CELL, CELL, CELL, 6, 6])
last = 4 + len(FLATS)
ranges = f'<sheetProtection sheet="1" objects="1" scenarios="1"/><protectedRanges><protectedRange sqref="D5:D{last}" name="Readings"/><protectedRange sqref="E5:E{last}" name="Remarks"/></protectedRanges>'
yellow = [xf(0, 0, 4, 1)]
style = style_part('1F5673', yellow).replace('<fills count="4">', '<fills count="5">').replace('</fills>', '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2B3"/><bgColor indexed="64"/></patternFill></fill></fills>')
save(target('xlsx'), workbook('Water meter readings', {'Readings': VIEW + cols(10, 20, 12, 12, 26) + sheet_data() + ranges + PAGE}, style))
