#!/usr/bin/env python3
"""Savings plans (XLSX): one interest rate cannot be calculated, the cell shows #NUM! and the file stores details of the error."""
from office import S, XML, save, target
from xlsx import CELL, HEAD, NUM, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

RICH, MS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata', 'application/vnd.ms-excel.'
PLANS = [('New roof', 60, 150, 10000, 0.0035), ('School trip', 24, 80, 2000, 0.0036), ('Piano', 36, 100, 0, None), ('Van', 48, 210, 11000, 0.0036)]
put('A1', 'Savings plans', TITLE)
put('A2', 'Interest rate per month that is needed to reach the goal. The goal for the piano is still open.')
line(4, ['Plan', 'Months', 'Paid per month', 'Goal', 'Rate per month'], HEAD)


def rate(months, paid, goal):
    """Rate per month by bisection, as RATE() gives it"""
    low, high = 1e-9, 1.0
    for _ in range(100):
        middle = (low + high) / 2
        low, high = (middle, high) if paid * ((1 + middle) ** months - 1) / middle < goal else (low, middle)
    return low


for n, (plan, months, paid, goal, known) in enumerate(PLANS, 5):
    line(n, [plan, months, paid, goal], [CELL, CELL, NUM, NUM])
    formula = f'RATE(B{n},-C{n},0,D{n})'
    if known is None:
        # vm: details of the error in the parts below
        cells[f'E{n}'] = f'<c r="E{n}" s="6" t="e" vm="1"><f>{formula}</f><v>#NUM!</v></c>'
    else:
        put(f'E{n}', rate(months, paid, goal), 6, formula)
parts = {
    'xl/metadata.xml': XML + f'<metadata xmlns="{S}" xmlns:xlrd="{RICH}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" '
    'splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst>'
    '<ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>',
    'xl/richData/rdrichvalue.xml': XML + f'<rvData xmlns="{RICH}" count="1"><rv s="0"><fb t="e">#NUM!</fb><v>6</v><v>0</v></rv></rvData>',
    'xl/richData/rdrichvaluestructure.xml': XML + f'<rvStructures xmlns="{RICH}" count="1"><s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s></rvStructures>'}
MSREL = 'http://schemas.microsoft.com/office/2017/06/relationships/'
files = workbook('Savings plans', {'Plans': VIEW + cols(18, 10, 16, 14, 16) + sheet_data() + PAGE}, style_part('2E5E4E', [xf(10, 0, 0, 1)]),
                 {'xl/metadata.xml': 'officedocument.spreadsheetml.sheetMetadata+xml'}, parts, links=[
    ('rId4', 'sheetMetadata', 'metadata.xml'), ('rId5', MSREL + 'rdRichValue', 'richData/rdrichvalue.xml'), ('rId6', MSREL + 'rdRichValueStructure', 'richData/rdrichvaluestructure.xml')])
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', ''.join(
    f'<Override PartName="/xl/richData/{n}.xml" ContentType="{MS}{n}+xml"/>' for n in ('rdrichvalue', 'rdrichvaluestructure')) + '</Types>')
save(target('xlsx'), files)
