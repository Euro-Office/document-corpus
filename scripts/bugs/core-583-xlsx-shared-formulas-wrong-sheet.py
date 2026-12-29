#!/usr/bin/env python3
"""Sales per quarter (XLSX): formulas filled down as shared formulas, with digits in sheet, function and range names."""
from math import log10
from office import REL, S, XML, escape, ooxml, rels, save, target
from xlsx import cells, strings


def put(ref, value, style='Text', formula='', sheet=0):
    f = formula if formula.startswith('<f') else f'<f>{escape(formula)}</f>' if formula else ''
    if isinstance(value, str):
        if value not in strings:
            strings.append(value)
        xml = f'<c r="{ref}" s="{list(STYLES).index(style)}" t="s"><v>{strings.index(value)}</v></c>'
    else:
        xml = f'<c r="{ref}" s="{list(STYLES).index(style)}">{f}<v>{value!r}</v></c>'
    cells.setdefault(sheet, {}).setdefault(int(ref[1:]), {})[ref] = xml


TITLE, ACCENT = 'Sales overview', '27506B'
SHEETS = {'Overview': (22, 13, 13, 13, 15, 13), 'Q1 2026': (22, 13), 'Q2 2026': (22, 13)}
STYLES = {'Text': (0, 0, 0, 0), 'Title': (0, 2, 0, 0), 'Head': (0, 1, 2, 1), 'Cell': (0, 0, 0, 1), 'Num': (4, 0, 0, 1), 'Percent': (10, 0, 0, 0)}
NAMES = "<definedNames><definedName name=\"Rate2026\">Overview!$B$13</definedName></definedNames>"
SALES = {'Bicycles': (18400, 27350), 'Helmets': (3120.5, 4480), 'Lights': (2210, 1675.5), 'Locks': (1890, 2360), 'Pumps': (640, 815), 'Repairs': (9275, 12040)}
RATE = 0.03

for sheet, quarter in ((1, 0), (2, 1)):
    put('A1', f'Sales, quarter {quarter + 1}', 'Title', sheet=sheet)
    put('A3', 'Product group', 'Head', sheet=sheet)
    put('B3', 'Sales', 'Head', sheet=sheet)
    for r, (name, values) in enumerate(SALES.items(), 4):
        put(f'A{r}', name, 'Cell', sheet=sheet)
        put(f'B{r}', values[quarter], 'Num', sheet=sheet)


def shared(col, r, index, formula, value):
    """The first cell holds the formula and the range, the cells below only its number, as spreadsheet programs write it"""
    put(f'{col}{r}', value, 'Num', f'<f t="shared" ref="{col}4:{col}9" si="{index}">{escape(formula)}</f>' if r == 4 else f'<f t="shared" si="{index}"/>')


put('A1', 'Sales overview 2026', 'Title')
for col, text in zip('ABCDEF', ('Product group', 'Quarter 1', 'Quarter 2', 'Both', 'Bonus', 'Log. scale')):
    put(f'{col}3', text, 'Head')
for r, (name, (q1, q2)) in enumerate(SALES.items(), 4):
    put(f'A{r}', name, 'Cell')
    shared('B', r, 0, "'Q1 2026'!B4", q1)
    shared('C', r, 1, "'Q2 2026'!B4", q2)
    shared('D', r, 2, 'B4+C4', q1 + q2)
    shared('E', r, 3, 'D4*Rate2026', (q1 + q2) * RATE)
    shared('F', r, 4, 'LOG10(D4)', log10(q1 + q2))
put('A11', 'The bonus for the sales team is a share of both quarters.')
put('A13', 'Bonus rate')
put('B13', RATE, 'Percent')


def sheet_xml(sheet, widths):
    rows = ''.join(f'<row r="{r}">' + ''.join(row[c] for c in sorted(row)) + '</row>' for r, row in sorted(cells[sheet].items()))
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
                  + f'</sheets>{NAMES}</workbook>')
sst = XML + f'<sst xmlns="{S}">' + ''.join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in strings) + '</sst>'
ss, n = 'officedocument.spreadsheetml.', len(SHEETS)
save(target('xlsx'), ooxml('xl/workbook.xml', TITLE, {
    'xl/workbook.xml': ss + 'sheet.main+xml', 'xl/styles.xml': ss + 'styles+xml', 'xl/sharedStrings.xml': ss + 'sharedStrings+xml'}
    | {f'xl/worksheets/sheet{i + 1}.xml': ss + 'worksheet+xml' for i in range(n)}, {
    'xl/workbook.xml': workbook, 'xl/styles.xml': styles, 'xl/sharedStrings.xml': sst,
    'xl/_rels/workbook.xml.rels': rels(*((f'rId{i + 1}', 'worksheet', f'worksheets/sheet{i + 1}.xml') for i in range(n)),
                                       (f'rId{n + 1}', 'styles', 'styles.xml'), (f'rId{n + 2}', 'sharedStrings', 'sharedStrings.xml'))}
    | {f'xl/worksheets/sheet{i + 1}.xml': sheet_xml(i, w) for i, w in enumerate(SHEETS.values())}))
