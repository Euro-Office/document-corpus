#!/usr/bin/env python3
"""Greenhouse log (XLSX): a "between" rule with both limits on another sheet marks the readings that are fine."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

X14, XM = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 'http://schemas.microsoft.com/office/excel/2006/main'
READINGS = [('08:00', 17.2, 71), ('10:00', 19.4, 66), ('12:00', 23.8, 58), ('14:00', 27.1, 49), ('16:00', 25.6, 52), ('18:00', 22.3, 60), ('20:00', 18.9, 68)]
put('A1', 'Greenhouse log, 14 May 2026', TITLE)
put('A2', 'Green: the temperature is between the two limits on the sheet "Limits"')
line(4, ['Time', 'Temperature in °C', 'Humidity in %'], HEAD)
for n, item in enumerate(READINGS, 5):
    line(n, item, [CELL, 6, CELL])
last = 4 + len(READINGS)
# A rule that refers to another sheet is stored in the extension of the sheet
rule = (f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}">'
        '<x14:cfRule type="cellIs" priority="1" operator="between" id="{5B0C2A11-7D3E-4F60-9A21-3C6E8D10F482}"><xm:f>Limits!$B$4</xm:f><xm:f>Limits!$B$5</xm:f>'
        '<x14:dxf><font><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill></x14:dxf></x14:cfRule>'
        f'<xm:sqref>B5:B{last}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>')
log = VIEW + cols(12, 20, 18) + sheet_data() + PAGE + rule
cells.clear()
put('A1', 'Limits for tomatoes', TITLE)
line(3, ['Limit', '°C'], HEAD)
line(4, ['Lowest temperature', 18.0], [CELL, 6])
line(5, ['Highest temperature', 25.0], [CELL, 6])
save(target('xlsx'), workbook('Greenhouse log', {'Log': log, 'Limits': VIEW + cols(24, 10) + sheet_data() + PAGE}, style_part('35632B', [xf(2, 0, 0, 1)])))
