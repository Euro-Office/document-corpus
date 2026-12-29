#!/usr/bin/env python3
"""Savings plans (XLSX): one interest rate cannot be calculated, the cell shows #NUM! and the file stores details of the error."""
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
