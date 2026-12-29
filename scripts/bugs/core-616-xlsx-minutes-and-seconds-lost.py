#!/usr/bin/env python3
"""Water level log (XLSX): the time stamps use the built-in format for minutes, seconds and tenths (number 47)."""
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


TITLE, ACCENT, SHEETS = 'Water level log', '1E6B52', {'Log': (12, 20, 16, 36)}
STYLES = {'Text': (0, 0, 0, 0), 'Title': (0, 2, 0, 0), 'Head': (0, 1, 2, 1), 'Cell': (0, 0, 0, 1), 'Stamp': (47, 0, 0, 1), 'Level': (2, 0, 0, 1)}
# Seconds after 14:00 on 9 October 2026, level in metres, remark
READINGS = [(75, 1.42, 'Start'), (378, 1.44, ''), (702, 1.47, ''), (1011, 1.55, 'Lock gate opened'), (1337, 1.71, ''), (1684, 1.83, ''),
            (2059, 1.86, 'Lock gate closed'), (2391, 1.85, ''), (2718, 1.85, ''), (3046, 1.84, 'End')]
day = (date(2026, 10, 9) - date(1899, 12, 30)).days

put('A1', 'Water level at the Sampletown lock', 'Title')
put('A2', 'Readings of 9 October 2026 between 14:00 and 15:00, exported from the logger.')
for col, text in zip('ABCD', ('Reading', 'Minutes and seconds', 'Level in m', 'Remark')):
    put(f'{col}4', text, 'Head')
for r, (seconds, level, remark) in enumerate(READINGS, 5):
    put(f'A{r}', r - 4, 'Cell')
    put(f'B{r}', day + (14 * 3600 + seconds) / 86400, 'Stamp')
    put(f'C{r}', level, 'Level')
    put(f'D{r}', remark or 'none', 'Cell')
put('A16', 'Logger 3, serial number 000123')


def sheet_xml(widths):
    rows = ''.join(f'<row r="{r}">' + ''.join(row[c] for c in sorted(row)) + '</row>' for r, row in sorted(cells.items()))
    cols = ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1))
    return XML + (f'<worksheet xmlns="{S}"><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
                  f'<cols>{cols}</cols><sheetData>{rows}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
                  '<pageSetup paperSize="9" orientation="portrait"/></worksheet>')


font = '<font>{}<sz val="{}"/><color rgb="FF{}"/><name val="Liberation Sans"/><family val="2"/></font>'
fill = '<fill><patternFill patternType="solid"><fgColor rgb="FF{}"/></patternFill></fill>'
styles = XML + (
    f'<styleSheet xmlns="{S}"><fonts count="4">' + font.format('', 10, '000000') + font.format('<b/>', 10, 'FFFFFF') + font.format('<b/>', 16, ACCENT) + font.format('<b/>', 10, '000000') + '</fonts>'
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + fill.format(ACCENT) + fill.format('E8EDF0') + '</fills>'
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
    + ''.join(f'<{s} style="thin"><color rgb="FFB0B7BC"/></{s}>' for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border></borders>'
    f'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{len(STYLES)}">'
    + ''.join(f'<xf numFmtId="{n}" fontId="{f}" fillId="{b}" borderId="{l}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>'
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
