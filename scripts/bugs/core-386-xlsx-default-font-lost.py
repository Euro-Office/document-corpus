#!/usr/bin/env python3
"""Address list (XLSX): the default cell format names no font, so the first font of the workbook applies."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

PEOPLE = [('Alice Example', 'Example Road 7', '12345 Sampletown'), ('Bob Sample', 'Mill Lane 12', '12345 Sampletown'), ('Carla Placeholder', 'Station Street 3', '12346 Sampletown'),
          ('Deniz Example', 'Orchard Way 21', '12347 Sampletown'), ('Emil Sample', 'Church Square 1', '12345 Sampletown'), ('Fatma Placeholder', 'Harbour Road 40', '12349 Sampletown')]
put('A1', 'Address list of the allotment garden', TITLE)
line(3, ['Name', 'Street', 'Town'], HEAD)
for r, person in enumerate(PEOPLE, 4):
    line(r, person, CELL)
sheet = VIEW + cols(26, 26, 26) + sheet_data() + PAGE
save(target('xlsx'), workbook('Address list', {'Addresses': sheet}, style_part('1E6B52', base='<xf numFmtId="0" fillId="0" borderId="0"/>', name='Liberation Serif')))
