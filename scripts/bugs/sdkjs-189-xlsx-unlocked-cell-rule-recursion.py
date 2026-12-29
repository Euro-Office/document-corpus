#!/usr/bin/env python3
"""Travel budget template (XLSX): protected sheet, a conditional format marks the cells that may be filled in."""
from office import S, REL, XML, escape, ooxml, rels, save, target

TEXT, HEAD, TITLE, INPUT, SUM, RATE = 0, 1, 2, 3, 4, 5
TRIPS = [('Trade fair, Leipzig', 2, 3, 118.0, 89.5), ('Customer workshop, Utrecht', 3, 2, 96.0, 142.0), ('Training, Graz', 1, 4, 88.5, 164.9),
         ('Site visit, Aarhus', 2, 2, 131.0, 210.0), ('Conference, Porto', 4, 3, 102.0, 238.4)]
cells = {}


def put(ref, value=None, style=TEXT, formula=None):
    f = f'<f>{escape(formula)}</f>' if formula else ''
    if isinstance(value, str):
        cells[ref] = f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
    else:
        cells[ref] = f'<c r="{ref}" s="{style}">{f}' + (f'<v>{value:.10g}</v>' if value is not None else '') + '</c>'


put('A1', 'Travel budget, second quarter 2026', TITLE)
put('A2', 'Only the cells with a yellow background can be changed. Send the sheet to travel@example.org by 13 March.')
for col, name in zip('ABCDEFG', ('Trip', 'People', 'Nights', 'Hotel per night', 'Travel per person', 'Meals', 'Total')):
    put(f'{col}4', name, HEAD)
put('A14', 'Meals per person and day', TEXT)
put('B14', 28, RATE)
total = meals_sum = 0
for r, (trip, people, nights, hotel, travel) in enumerate(TRIPS, 5):
    meals = people * (nights + 1) * 28
    cost = people * (nights * hotel + travel) + meals
    total, meals_sum = total + cost, meals_sum + meals
    for col, v in zip('ABC', (trip, people, nights)):
        put(f'{col}{r}', v, INPUT)
    put(f'D{r}', hotel, 6)
    put(f'E{r}', travel, 6)
    put(f'F{r}', meals, RATE, f'B{r}*(C{r}+1)*$B$14')
    put(f'G{r}', cost, RATE, f'B{r}*(C{r}*D{r}+E{r})+F{r}')
put('A11', 'Total', SUM)
for col in 'BCDE':
    put(f'{col}11', None, SUM)
put('F11', meals_sum, SUM, 'SUM(F5:F10)')
put('G11', total, SUM, 'SUM(G5:G10)')
for col in 'ABC':
    put(f'{col}10', None, INPUT)
for col in 'DE':
    put(f'{col}10', None, 6)
put('F10', 0, RATE, 'IF(B10="",0,B10*(C10+1)*$B$14)')
put('G10', 0, RATE, 'IF(B10="",0,B10*(C10*D10+E10)+F10)')
put('A16', 'Approved by', TEXT)
put('B16', None, INPUT)

rows = ''.join(f'<row r="{r}">' + ''.join(cells[c] for c in sorted(cells) if int(c[1:]) == r) + '</row>' for r in sorted({int(c[1:]) for c in cells}))
sheet = XML + (
    f'<worksheet xmlns="{S}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:G16"/>'
    '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
    '<cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="3" width="10" customWidth="1"/><col min="4" max="7" width="17" customWidth="1"/></cols>'
    f'<sheetData>{rows}</sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/>'
    # The rule also covers cells without a format of their own, such as row 12 and column H
    '<conditionalFormatting sqref="A4:H16"><cfRule type="expression" dxfId="0" priority="1"><formula>NOT(CELL("protect",A4))</formula></cfRule></conditionalFormatting>'
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>')
font = '<font>{}<sz val="{}"/>{}<name val="Liberation Sans"/><family val="2"/></font>'
xf = '<xf numFmtId="{}" fontId="{}" fillId="{}" borderId="{}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1">{}</xf>'
free = '<protection locked="0"/>'
line = '<{0} style="thin"><color rgb="FFB0B7BC"/></{0}>'
styles = XML + (
    f'<styleSheet xmlns="{S}"><fonts count="4">' + font.format('', 10, '') + font.format('<b/>', 10, '<color rgb="FFFFFFFF"/>')
    + font.format('<b/>', 16, '<color rgb="FF27506B"/>') + font.format('<b/>', 10, '') + '</fonts>'
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF27506B"/><bgColor indexed="64"/></patternFill></fill></fills>'
    '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + ''.join(line.format(s) for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border>'
    '<border><left/><right/><top style="medium"><color rgb="FF27506B"/></top><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + xf.format(0, 1, 2, 1, '') + xf.format(0, 2, 0, 0, '') + xf.format(0, 0, 0, 1, free) + xf.format(4, 3, 0, 2, '') + xf.format(4, 0, 0, 1, '') + xf.format(4, 0, 0, 1, free)
    + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '<dxfs count="1"><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFF2B3"/></patternFill></fill></dxf></dxfs></styleSheet>')
workbook = XML + f'<workbook xmlns="{S}" xmlns:r="{REL}"><sheets><sheet name="Travel budget" sheetId="1" r:id="rId1"/></sheets></workbook>'
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), ooxml('xl/workbook.xml', 'Travel budget', {
    'xl/workbook.xml': ss + 'sheet.main+xml', 'xl/worksheets/sheet1.xml': ss + 'worksheet+xml', 'xl/styles.xml': ss + 'styles+xml'}, {
    'xl/workbook.xml': workbook, 'xl/worksheets/sheet1.xml': sheet, 'xl/styles.xml': styles,
    'xl/_rels/workbook.xml.rels': rels(('rId1', 'worksheet', 'worksheets/sheet1.xml'), ('rId2', 'styles', 'styles.xml'))}))
