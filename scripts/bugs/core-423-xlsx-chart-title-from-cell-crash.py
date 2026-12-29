#!/usr/bin/env python3
"""Water use of a building (XLSX) with a line chart whose title is linked to a cell."""
from office import A, REL, S, XML, escape, ooxml, rels, save, target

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


def style_part(colour, more=(), formats='', dxfs=''):
    """more: extra cell formats, numbered from 6; dxfs: formats for conditional formatting"""
    font = '<font>{}<sz val="{}"/><color rgb="FF{}"/><name val="Liberation Sans"/><family val="2"/></font>'
    solid = '<fill><patternFill patternType="solid"><fgColor rgb="FF{}"/><bgColor indexed="64"/></patternFill></fill>'
    xfs = [xf(), xf(0, 1, 2, 1), xf(0, 2), xf(0, 0, 0, 1), xf(4, 0, 0, 1), xf(4, 3, 3, 1), *more]
    return XML + (
        f'<styleSheet xmlns="{S}">{formats}<fonts count="4">' + font.format('', 10, '000000') + font.format('<b/>', 10, 'FFFFFF') + font.format('<b/>', 16, colour)
        + font.format('<b/>', 10, '000000') + '</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        + solid.format(colour) + solid.format('E8EDF0') + '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
        + ''.join(f'<{s} style="thin"><color rgb="FFB0B7BC"/></{s}>' for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border></borders>'
        f'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
        f'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>{dxfs}</styleSheet>')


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


USE = [118, 109, 121, 116, 134, 152, 171, 165, 140, 123, 115, 112]
MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
put('A1', 'Water use of the sports hall in 2025', TITLE)
line(3, ['Month', 'Cubic metres'], HEAD)
for r, row in enumerate(zip(MONTHS, USE), 4):
    line(r, row, [CELL, 6])
line(16, ['Total', None], SUM)
put('B16', sum(USE), 7, 'SUM(B4:B15)')
sheet = VIEW + cols(14, 14, 4, 12, 12, 12, 12) + sheet_data() + PAGE + '<drawing r:id="rId1"/>'

CHART, XDR = 'http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
cache = lambda items: f'<c:ptCount val="{len(items)}"/>' + ''.join(f'<c:pt idx="{n}"><c:v>{v}</c:v></c:pt>' for n, v in enumerate(items))
text = lambda ref, items: f'<c:strRef><c:f>Water!{ref}</c:f><c:strCache>{cache(items)}</c:strCache></c:strRef>'
axis = lambda kind, own, other, pos, more: (f'<c:{kind}><c:axId val="{own}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{pos}"/>{more}'
                                            f'<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{other}"/><c:crosses val="autoZero"/></c:{kind}>')
chart = XML + (
    f'<c:chartSpace xmlns:c="{CHART}" xmlns:a="{A}" xmlns:r="{REL}"><c:chart>'
    # The title is not typed in, it shows the text of cell A1
    f'<c:title><c:tx>{text("$A$1", ["Water use of the sports hall in 2025"])}</c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
    f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx>{text("$B$3", ["Cubic metres"])}</c:tx>'
    '<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="1F6F8B"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
    f'<c:cat>{text("$A$4:$A$15", MONTHS)}</c:cat><c:val><c:numRef><c:f>Water!$B$4:$B$15</c:f><c:numCache><c:formatCode>General</c:formatCode>{cache(USE)}</c:numCache></c:numRef></c:val>'
    '<c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>'
    + axis('catAx', 1001, 1002, 'b', '') + axis('valAx', 1002, 1001, 'l', '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/>')
    + '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>')
place = lambda name, col, row: f'<xdr:{name}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>'
drawing = XML + (
    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"><xdr:twoCellAnchor>{place("from", 0, 18)}{place("to", 7, 38)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/>'
    f'</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic>'
    '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
save(target('xlsx'), workbook('Water use', {'Water': sheet}, style_part('1F6F8B', [xf(3, 0, 0, 1), xf(3, 3, 3, 1)]), {
    'xl/drawings/drawing1.xml': 'officedocument.drawing+xml', 'xl/charts/chart1.xml': 'officedocument.drawingml.chart+xml'}, {
    'xl/drawings/drawing1.xml': drawing, 'xl/charts/chart1.xml': chart,
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml')), 'xl/drawings/_rels/drawing1.xml.rels': rels(('rId1', 'chart', '../charts/chart1.xml'))}))
