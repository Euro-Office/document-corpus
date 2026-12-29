#!/usr/bin/env python3
"""Phone log (XLSX): date and time of each call in one cell, all calls start at a full minute."""
from datetime import date
from office import REL, S, XML, escape, ooxml, rels, save, target
from xlsx import cells, strings


def put(ref, value, style='Text', formula=''):
    f = f'<f>{escape(formula)}</f>' if formula else ''
    if isinstance(value, str):
        if value not in strings:
            strings.append(value)
        xml = f'<c r="{ref}" s="{list(STYLES).index(style)}" t="s"><v>{strings.index(value)}</v></c>'
    else:
        xml = f'<c r="{ref}" s="{list(STYLES).index(style)}">{f}<v>{value!r}</v></c>'
    cells.setdefault(int(ref[1:]), {})[ref] = xml


TITLE, ACCENT, SHEETS = 'Phone log', '5A2E7A', {'Calls': (14, 14, 14, 36)}
STYLES = {'Text': (0, 0, 0, 0), 'Title': (0, 2, 0, 0), 'Head': (0, 1, 2, 1), 'Cell': (0, 0, 0, 1), 'Date': ('dd/mm/yyyy', 0, 0, 1), 'Time': (21, 0, 0, 1)}
CALLS = [(8, 5, 'Alarm company, yearly check'), (8, 50, 'Bob Sample, lost keys'), (9, 20, 'Heating service, new date'), (10, 35, 'Dan Specimen, parking space'),
         (11, 10, 'Carol Placeholder, broken lamp'), (13, 25, 'Lift company, repair done'), (14, 40, 'Erin Template, visitor pass'), (15, 5, 'Post office, parcel')]
day = (date(2023, 11, 22) - date(1899, 12, 30)).days

put('A1', 'Phone log of the front desk', 'Title')
put('A2', 'Calls are entered by the full minute.')
for col, text in zip('ABCD', ('Number', 'Date', 'Time', 'Call')):
    put(f'{col}4', text, 'Head')
for r, (hour, minute, call) in enumerate(CALLS, 5):
    put(f'A{r}', r - 4, 'Cell')
    # Date and time are one number, as in every spreadsheet. It is often a tiny bit below the exact time
    moment = day + (hour * 60 + minute) / 1440
    put(f'B{r}', moment, 'Date')
    put(f'C{r}', moment, 'Time')
    put(f'D{r}', call, 'Cell')
put('A14', 'Front desk: 01632 960 222')


def sheet_xml(widths):
    rows = ''.join(f'<row r="{r}">' + ''.join(row[c] for c in sorted(row)) + '</row>' for r, row in sorted(cells.items()))
    cols = ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1))
    return XML + (f'<worksheet xmlns="{S}"><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
                  f'<cols>{cols}</cols><sheetData>{rows}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
                  '<pageSetup paperSize="9" orientation="portrait"/></worksheet>')


codes = sorted({s[0] for s in STYLES.values() if isinstance(s[0], str)})
font = '<font>{}<sz val="{}"/><color rgb="FF{}"/><name val="Liberation Sans"/><family val="2"/></font>'
fill = '<fill><patternFill patternType="solid"><fgColor rgb="FF{}"/></patternFill></fill>'
styles = XML + (
    f'<styleSheet xmlns="{S}"><numFmts count="{len(codes)}">' + ''.join(f'<numFmt numFmtId="{i}" formatCode="{escape(c, {chr(34): "&quot;"})}"/>' for i, c in enumerate(codes, 164)) + '</numFmts>'
    '<fonts count="4">' + font.format('', 10, '000000') + font.format('<b/>', 10, 'FFFFFF') + font.format('<b/>', 16, ACCENT) + font.format('<b/>', 10, '000000') + '</fonts>'
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + fill.format(ACCENT) + fill.format('E8EDF0') + '</fills>'
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
    + ''.join(f'<{s} style="thin"><color rgb="FFB0B7BC"/></{s}>' for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border></borders>'
    f'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{len(STYLES)}">'
    + ''.join(f'<xf numFmtId="{codes.index(n) + 164 if isinstance(n, str) else n}" fontId="{f}" fillId="{b}" borderId="{l}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>'
              for n, f, b, l in STYLES.values())
    + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
workbook = XML + (f'<workbook xmlns="{S}" xmlns:r="{REL}"><sheets>' + ''.join(f'<sheet name="{escape(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, n in enumerate(SHEETS, 1))
                  + f'</sheets></workbook>')
sst = XML + f'<sst xmlns="{S}">' + ''.join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in strings) + '</sst>'
ss, n = 'officedocument.spreadsheetml.', len(SHEETS)
save(target('xlsx'), ooxml('xl/workbook.xml', TITLE, {
    'xl/workbook.xml': ss + 'sheet.main+xml', 'xl/styles.xml': ss + 'styles+xml', 'xl/sharedStrings.xml': ss + 'sharedStrings+xml'}
    | {f'xl/worksheets/sheet{i + 1}.xml': ss + 'worksheet+xml' for i in range(n)}, {
    'xl/workbook.xml': workbook, 'xl/styles.xml': styles, 'xl/sharedStrings.xml': sst,
    'xl/_rels/workbook.xml.rels': rels(*((f'rId{i + 1}', 'worksheet', f'worksheets/sheet{i + 1}.xml') for i in range(n)),
                                       (f'rId{n + 1}', 'styles', 'styles.xml'), (f'rId{n + 2}', 'sharedStrings', 'sharedStrings.xml'))}
    | {f'xl/worksheets/sheet{i + 1}.xml': sheet_xml(w) for i, w in enumerate(SHEETS.values())}))
