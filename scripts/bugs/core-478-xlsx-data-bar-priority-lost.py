#!/usr/bin/env python3
"""Ticket sales (XLSX): two rules on the same cells, sold out comes first, the data bars second."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

X14, XM = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 'http://schemas.microsoft.com/office/excel/2006/main'
GUID = '{5B0C2A11-7D3E-4F60-9A21-3C6E8D10F478}'
SHOWS = [('Friday, 5 June', 'The Lost Umbrella', 142), ('Saturday, 6 June', 'The Lost Umbrella', 180), ('Sunday, 7 June', 'Evening of Songs', 67), ('Friday, 12 June', 'Three Suitcases', 121),
         ('Saturday, 13 June', 'Three Suitcases', 180), ('Sunday, 14 June', 'Puppet theatre', 38), ('Friday, 19 June', 'The Lost Umbrella', 95)]
put('A1', 'Ticket sales, June 2026', TITLE)
put('A2', 'The hall has 180 seats. Red numbers: sold out. The bars show how full the evenings are.')
line(4, ['Date', 'Show', 'Tickets sold'], HEAD)
for n, item in enumerate(SHOWS, 5):
    line(n, item, CELL)
last = 4 + len(SHOWS)
# Excel splits a data bar into a rule with the priority and an extension without one, linked by the id
rules = (f'<conditionalFormatting sqref="C5:C{last}"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThanOrEqual"><formula>180</formula></cfRule>'
         '<cfRule type="dataBar" priority="2"><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="180"/><color rgb="FF8DB4E2"/></dataBar>'
         f'<extLst><ext xmlns:x14="{X14}" uri="{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}"><x14:id>{GUID}</x14:id></ext></extLst></cfRule></conditionalFormatting>')
extension = (f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}">'
             f'<x14:cfRule type="dataBar" id="{GUID}"><x14:dataBar minLength="0" maxLength="100" gradient="0"><x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>180</xm:f></x14:cfvo>'
             f'<x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>C5:C{last}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>')
red = '<dxf><font><b/><color rgb="FFC00000"/></font></dxf>'
save(target('xlsx'), workbook('Ticket sales', {'Tickets': VIEW + cols(20, 24, 26) + sheet_data() + rules + PAGE + extension}, style_part('5B2C6F', dxfs=[red])))
