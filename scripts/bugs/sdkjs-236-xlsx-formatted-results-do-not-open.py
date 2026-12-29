#!/usr/bin/env python3
"""Fire extinguisher inspections (XLSX): the next date is stored as a formatted number, a rich value with a fallback for older programs."""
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


def style_part(colour, more=(), formats='', base='<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>', name='Liberation Sans'):
    """more: extra cell formats, numbered from 6"""
    font = f'<font>{{}}<sz val="{{}}"/><color rgb="FF{{}}"/><name val="{name}"/><family val="2"/></font>'
    solid = '<fill><patternFill patternType="solid"><fgColor rgb="FF{}"/><bgColor indexed="64"/></patternFill></fill>'
    xfs = [xf(), xf(0, 1, 2, 1), xf(0, 2), xf(0, 0, 0, 1), xf(4, 0, 0, 1), xf(4, 3, 3, 1), *more]
    return XML + (
        f'<styleSheet xmlns="{S}">{formats}<fonts count="4">' + font.format('', 10, '000000') + font.format('<b/>', 10, 'FFFFFF') + font.format('<b/>', 16, colour)
        + font.format('<b/>', 10, '000000') + '</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        + solid.format(colour) + solid.format('E8EDF0') + '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>'
        + ''.join(f'<{s} style="thin"><color rgb="FFB0B7BC"/></{s}>' for s in ('left', 'right', 'top', 'bottom')) + '<diagonal/></border></borders>'
        f'<cellStyleXfs count="1">{base}</cellStyleXfs><cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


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


UNITS = [('Entrance', 'E-01', 46127), ('Kitchen', 'E-02', 46098), ('Workshop', 'E-03', 46203), ('Boiler room', 'E-04', 46098), ('Archive', 'E-05', 46266), ('Hall', 'E-06', 46301)]
put('A1', 'Fire extinguishers, next inspection', TITLE)
line(3, ('Place', 'Number', 'Inspection'), HEAD)
for r, unit in enumerate(UNITS, 4):
    line(r, unit, [CELL, CELL, 6])
put('A11', 'Next date', SUM)
put('B11', None, SUM)
# vm points to the value metadata, that points to the rich value
cells['C11'] = f'<c r="C11" s="7" vm="1"><f>MIN(C4:C9)</f><v>{min(u[2] for u in UNITS)}</v></c>'

MS = 'http://schemas.microsoft.com/office/'
RD, RD2 = MS + 'spreadsheetml/2017/richdata', MS + 'spreadsheetml/2017/richdata2'
metadata = XML + (
    f'<metadata xmlns="{S}" xmlns:xlrd="{RD}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" '
    'rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst>'
    '<ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>')
RICH = {  # part: (relationship and content type, content)
    'rdrichvalue': ('rdRichValue', f'<rvData xmlns="{RD}" count="1"><rv s="0"><v>0</v><fb>{min(u[2] for u in UNITS)}</fb></rv></rvData>'),
    'rdrichvaluestructure': ('rdRichValueStructure', f'<rvStructures xmlns="{RD}" count="1"><s t="_formattednumber"><k n="_Format" t="spb"/></s></rvStructures>'),
    'rdsupportingpropertybag': ('rdSupportingPropertyBag', f'<supportingPropertyBags xmlns="{RD2}"><spbData count="1"><spb s="0"><v>0</v></spb></spbData></supportingPropertyBags>'),
    'rdsupportingpropertybagstructure': ('rdSupportingPropertyBagStructure', f'<spbStructures xmlns="{RD2}" count="1"><s><k n="_Self" t="i"/></s></spbStructures>'),
    'richStyles': ('richStyles', f'<richStyleSheet xmlns="{RD2}"><dxfs count="1"><x:dxf xmlns:x="{S}"><x:numFmt numFmtId="14" formatCode="m/d/yyyy"/></x:dxf></dxfs>'
                   '<richProperties><rPr n="NumberFormat" t="s"/></richProperties><richStyles><rSty dxfid="0"/></richStyles></richStyleSheet>'),
}
files = workbook('Fire extinguishers', {'Inspections': VIEW + cols(24, 12, 16) + sheet_data() + PAGE}, style_part('8A2B2B', [xf(14, 0, 0, 1), xf(14, 3, 3, 1)]),
                 {'xl/metadata.xml': 'officedocument.spreadsheetml.sheetMetadata+xml'}, {'xl/metadata.xml': metadata} | {f'xl/richData/{n}.xml': XML + x for n, (_, x) in RICH.items()},
                 links=[('rId9', 'sheetMetadata', 'metadata.xml')] + [(f'rId{i}', f'{MS}2017/06/relationships/{t}', f'richData/{n}.xml') for i, (n, (t, _)) in enumerate(RICH.items(), 10)])
# These parts have content types of their own family, which ooxml() does not write
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', ''.join(
    f'<Override PartName="/xl/richData/{n}.xml" ContentType="application/vnd.ms-excel.{t.lower()}+xml"/>' for n, (t, _) in RICH.items()) + '</Types>')
save(target('xlsx'), files)
