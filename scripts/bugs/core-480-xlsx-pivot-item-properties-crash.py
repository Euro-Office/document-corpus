#!/usr/bin/env python3
"""Members per country (XLSX): pivot table on a data cube, the countries have a property (capital) in the cache."""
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


COUNTRIES = [('Austria', 'Vienna', 412), ('France', 'Paris', 958), ('Italy', 'Rome', 731), ('Spain', 'Madrid', 604)]
put('A1', 'Members per country', TITLE)
line(3, ['Country', 'Members'], SUM)
for r, (country, _, members) in enumerate(COUNTRIES, 4):
    line(r, [country, members], [TEXT, 6])
line(8, ['Grand Total', sum(c[2] for c in COUNTRIES)], [SUM, 7])
put('A10', 'Source: member statistics, January 2026')
sheet = VIEW + cols(22, 14) + sheet_data() + PAGE

LEVEL = '[Geography].[Country].[Country]'
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" saveData="0" refreshedBy="Alice Example" refreshedDate="46037" backgroundQuery="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0" supportSubquery="1" supportAdvancedDrill="1">'
    '<cacheSource type="external" connectionId="1"/><cacheFields count="3">'
    f'<cacheField name="{LEVEL}" caption="Country" numFmtId="0" hierarchy="0" level="1" mappingCount="1"><sharedItems count="{len(COUNTRIES)}">'
    # x is the number of the property value. The first one is 0, the default, and is left out
    + ''.join(f'<s v="[Geography].[Country].&amp;[{c}]" cp="1">' + (f'<x v="{i}"/>' if i else '<x/>') + '</s>' for i, (c, _, _) in enumerate(COUNTRIES)) + '</sharedItems><mpMap v="2"/></cacheField>'
    '<cacheField name="[Measures].[Members]" caption="Members" numFmtId="0" hierarchy="1" level="32767"/>'
    f'<cacheField name="{LEVEL}.[Capital]" caption="Capital" propertyName="Capital" numFmtId="0" hierarchy="0" level="1" memberPropertyField="1"><sharedItems count="{len(COUNTRIES)}">'
    + ''.join(f'<s v="{capital}"/>' for _, capital, _ in COUNTRIES) + '</sharedItems></cacheField></cacheFields>'
    '<cacheHierarchies count="2"><cacheHierarchy uniqueName="[Geography].[Country]" caption="Country" attribute="1" defaultMemberUniqueName="[Geography].[Country].[All]" allUniqueName="[Geography].[Country].[All]" dimensionUniqueName="[Geography]" count="2" unbalanced="0">'
    '<fieldsUsage count="2"><fieldUsage x="-1"/><fieldUsage x="0"/></fieldsUsage></cacheHierarchy>'
    '<cacheHierarchy uniqueName="[Measures].[Members]" caption="Members" measure="1" count="0" oneField="1"><fieldsUsage count="1"><fieldUsage x="1"/></fieldsUsage></cacheHierarchy></cacheHierarchies>'
    '<kpis count="0"/><dimensions count="2"><dimension name="Geography" uniqueName="[Geography]" caption="Geography"/><dimension measure="1" name="Measures" uniqueName="[Measures]" caption="Measures"/></dimensions></pivotCacheDefinition>')
items = ''.join(f'<i><x v="{i}"/></i>' if i else '<i><x/></i>' for i in range(len(COUNTRIES))) + '<i t="grand"><x/></i>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="Members" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" '
    'dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" subtotalHiddenItems="1" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" outline="1" outlineData="1" rowHeaderCaption="Country">'
    '<location ref="A3:B8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3">'
    f'<pivotField axis="axisRow" allDrilled="1" showAll="0" dataSourceSort="1" defaultAttributeDrillState="1"><items count="{len(COUNTRIES) + 1}">' + ''.join(f'<item x="{i}"/>' for i in range(len(COUNTRIES))) + '<item t="default"/></items></pivotField>'
    '<pivotField dataField="1" showAll="0"/><pivotField showAll="0" defaultSubtotal="0"/></pivotFields>'
    f'<rowFields count="1"><field x="0"/></rowFields><rowItems count="{len(COUNTRIES) + 1}">{items}</rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Members" fld="1" baseField="0" baseItem="0"/></dataFields>'
    '<pivotHierarchies count="2"><pivotHierarchy><mps count="1"><mp field="2"/></mps></pivotHierarchy><pivotHierarchy dragToRow="0" dragToCol="0" dragToPage="0" dragToData="1"/></pivotHierarchies>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/><rowHierarchiesUsage count="1"><rowHierarchyUsage hierarchyUsage="0"/></rowHierarchiesUsage></pivotTableDefinition>')
connections = XML + (f'<connections xmlns="{S}"><connection id="1" name="Members cube" type="5" refreshedVersion="6" background="1"><dbPr connection="Provider=MSOLAP;Data Source=cube.example.org;Initial Catalog=Members" command="Members" commandType="1"/>'
                     '<olapPr sendLocale="1" rowDrillCount="1000"/></connection></connections>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('Members per country', {'Members': sheet}, style_part('27506B', [xf(3), xf(3, 3, 3, 1)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml', 'xl/connections.xml': ss + 'connections+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotTables/pivotTable1.xml': pivot, 'xl/connections.xml': connections,
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId4"/></pivotCaches>', [('rId4', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml'), ('rId5', 'connections', 'connections.xml')]))
