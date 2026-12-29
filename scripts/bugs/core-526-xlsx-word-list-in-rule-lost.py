#!/usr/bin/env python3
"""Goods received (XLSX): a rule with a limit on another sheet and a list of three words marks the deliveries that arrived too warm."""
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


X14, XM = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main', 'http://schemas.microsoft.com/office/excel/2006/main'
GOODS = [('2 March', 'Milk, 40 litres', 'Dairy', 5.1), ('2 March', 'Potatoes, 50 kg', 'Vegetables', 11.4), ('3 March', 'Trout fillets, 6 kg', 'Fish', 8.3), ('3 March', 'Flour, 25 kg', 'Dry goods', 14.0),
         ('4 March', 'Yoghurt, 60 cups', 'Dairy', 9.2), ('5 March', 'Minced meat, 8 kg', 'Meat', 4.0), ('5 March', 'Carrots, 20 kg', 'Vegetables', 9.8), ('6 March', 'Sausages, 10 kg', 'Meat', 7.9)]
put('A1', 'Goods received, week 10', TITLE)
put('A2', 'Red lines: dairy, fish or meat above the highest temperature on the sheet "Limits"')
line(4, ['Date', 'Delivery', 'Group', 'Temperature in °C'], HEAD)
for n, item in enumerate(GOODS, 5):
    line(n, item, [CELL, CELL, CELL, 6])
last = 4 + len(GOODS)
# A rule that refers to another sheet is stored in the extension of the sheet
rule = (f'<extLst><ext xmlns:x14="{X14}" uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}">'
        '<x14:cfRule type="expression" priority="1" id="{5B0C2A11-7D3E-4F60-9A21-3C6E8D10F526}"><xm:f>AND($D5&gt;Limits!$B$4,OR($C5={"Dairy","Fish","Meat"}))</xm:f>'
        '<x14:dxf><font><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf></x14:cfRule>'
        f'<xm:sqref>A5:D{last}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>')
goods = VIEW + cols(12, 24, 16, 20) + sheet_data() + PAGE + rule
cells.clear()
put('A1', 'Limits', TITLE)
line(3, ['Limit', '°C'], HEAD)
line(4, ['Highest temperature of cooled goods', 7.0], [CELL, 6])
save(target('xlsx'), workbook('Goods received', {'Goods received': goods, 'Limits': VIEW + cols(38, 10) + sheet_data() + PAGE}, style_part('2F5D50', [xf(2, 0, 0, 1)])))
