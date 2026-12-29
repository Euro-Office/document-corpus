#!/usr/bin/env python3
"""Members per country (XLSX): pivot table on a data cube, the countries have a property (capital) in the cache."""
from office import REL, S, XML, rels, save, target
from xlsx import PAGE, SUM, TEXT, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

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
