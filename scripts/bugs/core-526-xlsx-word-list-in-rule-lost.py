#!/usr/bin/env python3
"""Goods received (XLSX): a rule with a limit on another sheet and a list of three words marks the deliveries that arrived too warm."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

X14, XM = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 'http://schemas.microsoft.com/office/excel/2006/main'
GOODS = [('2 March', 'Milk, 40 litres', 'Dairy', 5.1), ('2 March', 'Potatoes, 50 kg', 'Vegetables', 11.4), ('3 March', 'Trout fillets, 6 kg', 'Fish', 8.3), ('3 March', 'Flour, 25 kg', 'Dry goods', 14.0),
         ('4 March', 'Yoghurt, 60 cups', 'Dairy', 9.2), ('5 March', 'Minced meat, 8 kg', 'Meat', 4.0), ('5 March', 'Carrots, 20 kg', 'Vegetables', 9.8), ('6 March', 'Sausages, 10 kg', 'Meat', 7.9)]
put('A1', 'Goods received, week 10', TITLE)
put('A2', 'Red lines: dairy, fish or meat above the highest temperature on the sheet "Limits"')
line(4, ['Date', 'Delivery', 'Group', 'Temperature in °C'], HEAD)
for n, item in enumerate(GOODS, 5):
    line(n, item, [CELL, CELL, CELL, 6])
last = 4 + len(GOODS)
# A rule that refers to another sheet is stored in the extension of the sheet
rule = (f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}">'
        '<x14:cfRule type="expression" priority="1" id="{5B0C2A11-7D3E-4F60-9A21-3C6E8D10F526}"><xm:f>AND($D5&gt;Limits!$B$4,OR($C5={"Dairy","Fish","Meat"}))</xm:f>'
        '<x14:dxf><font><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf></x14:cfRule>'
        f'<xm:sqref>A5:D{last}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>')
goods = VIEW + cols(12, 24, 16, 20) + sheet_data() + PAGE + rule
cells.clear()
put('A1', 'Limits', TITLE)
line(3, ['Limit', '°C'], HEAD)
line(4, ['Highest temperature of cooled goods', 7.0], [CELL, 6])
save(target('xlsx'), workbook('Goods received', {'Goods received': goods, 'Limits': VIEW + cols(38, 10) + sheet_data() + PAGE}, style_part('2F5D50', [xf(2, 0, 0, 1)])))
