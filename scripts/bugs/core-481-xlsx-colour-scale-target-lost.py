#!/usr/bin/env python3
"""Energy use of a school (XLSX): the middle of the colour scale is a formula, the monthly target in cell B3."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

USE = [('January', 4120), ('February', 3890), ('March', 3510), ('April', 2980), ('May', 2460), ('June', 2210), ('July', 1240), ('August', 1180), ('September', 2390), ('October', 3020), ('November', 3640), ('December', 3870)]
put('A1', 'Electricity use 2025', TITLE)
line(3, ['Monthly target in kWh', 3000], [SUM, 6])
line(5, ['Month', 'Use in kWh'], HEAD)
for n, item in enumerate(USE, 6):
    line(n, item, [CELL, 7])
line(18, ['Year', None], SUM)
put('B18', sum(v for _, v in USE), 6, 'SUM(B6:B17)')
put('A20', 'Green: below the target. Yellow: on target. Red: above the target.')
scale = ('<conditionalFormatting sqref="B6:B17"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="formula" val="$B$3"/><cfvo type="max"/>'
         '<color rgb="FF63BE7B"/><color rgb="FFFFEB84"/><color rgb="FFF8696B"/></colorScale></cfRule></conditionalFormatting>')
save(target('xlsx'), workbook('Electricity use', {'Use': VIEW + cols(26, 16) + sheet_data() + scale + PAGE}, style_part('3B4A6B', [xf(3, 3, 3, 1), xf(3, 0, 0, 1)])))
