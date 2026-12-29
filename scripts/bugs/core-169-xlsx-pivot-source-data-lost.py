#!/usr/bin/env python3
"""Library loans and a pivot table with the sum per branch (XLSX). The pivot table keeps a copy of its source data."""
from office import REL, S, XML, escape, ooxml, rels, save, target

TEXT, HEAD, TITLE, CELL, NUM, SUM = range(6)
cells, strings = {}, []


def put(ref, value=None, style=TEXT, formula=''):
    kind = ''
    if isinstance(value, str):
        if value not in strings:
            strings.append(value)
        value, kind = strings.index(value), ' t="s"'
    cells[ref] = (f'<c r="{ref}" s="{style}"{kind}>' + (f'<f>{escape(formula)}</f>' if formula else '')
                  + (f'<v>{value:.10g}</v>' if value is not None else '') + '</c>')


def line(row, values, styles, first='A'):
    """One style for all values, or one per value"""
    for i, value in enumerate(values):
        put(f'{chr(ord(first) + i)}{row}', value, styles if isinstance(styles, int) else styles[i])


def sheet_data(attrs={}):
    """attrs: {row: attributes}"""
    rows = {}
    for ref in sorted(cells):
        rows.setdefault(int(ref[1:]), []).append(cells[ref])
    return '<sheetData>' + ''.join(f'<row r="{r}"{attrs.get(r, "")}>' + ''.join(rows.get(r, ())) + '</row>' for r in sorted(rows.keys() | attrs.keys())) + '</sheetData>'


def cols(*widths):
    return '<cols>' + ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1)) + '</cols>'


def xf(number=0, font=0, fill=0, border=0, inner=''):
    return (f'<xf numFmtId="{number}" fontId="{font}" fillId="{fill}" borderId="{border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"'
            + (f' applyAlignment="1">{inner}</xf>' if inner else '/>'))


def style_part(colour, more=(), dxfs=()):
    """more: extra cell formats, numbered from 6; dxfs: formats of the conditional rules"""
    font = '<font>{}<sz val="{}"/><color rgb="FF{}"/><name val="Liberation Sans"/><family val="2"/></font>'
    solid = '<fill><patternFill patternType="solid"><fgColor rgb="FF{}"/><bgColor indexed="64"/></patternFill></fill>'
    xfs = [xf(), xf(0, 1, 2, 1), xf(0, 2), xf(0, 0, 0, 1), xf(4, 0, 0, 1), xf(4, 3, 3, 1), *more]
    return XML + (
        f'<styleSheet xmlns="{S}"><fonts count="4">' + font.format('', 10, '000000') + font.format('<b/>', 10, 'FFFFFF') + font.format('<b/>', 16, colour)
        + font.format('<b/>', 10, '000000') + '</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        + solid.format(colour) + solid.format('E8EDF0') + '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
        + ''.join(f'<{s} style="thin"><color rgb="FFB0B7BC"/></{s}>' for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border></borders>'
        f'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        + (f'<dxfs count="{len(dxfs)}">{"".join(dxfs)}</dxfs>' if dxfs else '') + '</styleSheet>')


def workbook(title, sheets, style, types={}, files={}, inner='', links=()):
    """sheets: {name: everything inside worksheet}; types, files: extra parts; inner, links: extra workbook content and relationships"""
    ss, n = 'officedocument.spreadsheetml.', len(sheets)
    parts = [f'xl/worksheets/sheet{i}.xml' for i in range(1, n + 1)]
    return ooxml('xl/workbook.xml', title, {'xl/workbook.xml': ss + 'sheet.main+xml', 'xl/styles.xml': ss + 'styles+xml', 'xl/sharedStrings.xml': ss + 'sharedStrings+xml'}
                 | {p: ss + 'worksheet+xml' for p in parts} | types, {
        'xl/workbook.xml': XML + f'<workbook xmlns="{S}" xmlns:r="{REL}"><sheets>'
        + ''.join(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>' for i, name in enumerate(sheets, 1)) + f'</sheets>{inner}</workbook>',
        'xl/_rels/workbook.xml.rels': rels(*((f'rId{i}', 'worksheet', p[3:]) for i, p in enumerate(parts, 1)), (f'rId{n + 1}', 'styles', 'styles.xml'),
                                           (f'rId{n + 2}', 'sharedStrings', 'sharedStrings.xml'), *links),
        'xl/styles.xml': style,
        'xl/sharedStrings.xml': XML + f'<sst xmlns="{S}" uniqueCount="{len(strings)}">' + ''.join(f'<si><t>{escape(t)}</t></si>' for t in strings) + '</sst>'}
        | {p: XML + f'<worksheet xmlns="{S}" xmlns:r="{REL}">{x}</worksheet>' for p, x in zip(parts, sheets.values())} | files)


VIEW = '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
MARGINS = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
PAGE = MARGINS + '<pageSetup paperSize="9" orientation="portrait"/>'


BRANCHES, KINDS = ['Harbour', 'Market', 'Station'], ['Books', 'Games', 'Music']
LOANS = [(b, k, 180 + 64 * i + 41 * j + (i * j * 23) % 50) for i, b in enumerate(BRANCHES) for j, k in enumerate(KINDS)]
line(1, ['Branch', 'Kind', 'Loans'], HEAD)
for n, loan in enumerate(LOANS, 2):
    line(n, loan, CELL)
loans = VIEW + cols(16, 14, 12) + sheet_data() + PAGE
cells.clear()

put('A1', 'Loans per branch, March 2026', TITLE)
line(3, ['Branch', 'Sum of Loans'], SUM)
for n, branch in enumerate(BRANCHES, 4):
    line(n, [branch, sum(c for b, _, c in LOANS if b == branch)], TEXT)
line(7, ['Grand Total', sum(c for _, _, c in LOANS)], 6)
summary = VIEW + cols(20, 16) + sheet_data() + PAGE

shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
counts = [c for _, _, c in LOANS]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46113" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(LOANS)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:C{len(LOANS) + 1}" sheet="Loans"/></cacheSource><cacheFields count="3">'
    f'<cacheField name="Branch" numFmtId="0">{shared(BRANCHES)}</cacheField><cacheField name="Kind" numFmtId="0">{shared(KINDS)}</cacheField>'
    f'<cacheField name="Loans" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(counts)}" maxValue="{max(counts)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(LOANS)}">' + ''.join(
    f'<r><x v="{BRANCHES.index(b)}"/><x v="{KINDS.index(k)}"/><n v="{c}"/></r>' for b, k, c in LOANS) + '</pivotCacheRecords>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="LoansPerBranch" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    '<location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0"><items count="4"><item x="0"/><item x="1"/><item x="2"/><item t="default"/></items></pivotField>'
    '<pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields>'
    '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems>'
    '<dataFields count="1"><dataField name="Sum of Loans" fld="2" baseField="0" baseItem="0"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('Library loans', {'Summary': summary, 'Loans': loans}, style_part('4A4E8C', [xf(0, 3, 3, 1)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
