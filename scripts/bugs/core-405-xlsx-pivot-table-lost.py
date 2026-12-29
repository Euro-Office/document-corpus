#!/usr/bin/env python3
"""Orders and a pivot table with the sum per region and quarter (XLSX)."""
from office import REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TEXT, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

REGIONS, QUARTERS = ['East', 'North', 'South', 'West'], ['Q1', 'Q2', 'Q3', 'Q4']
PRODUCTS = ['Bench', 'Shelf', 'Table']
ORDERS = [(r, q, PRODUCTS[(i + j) % 3], 1200 + 310 * i + 175 * j + (i * j * 37) % 90) for i, r in enumerate(REGIONS) for j, q in enumerate(QUARTERS)]
line(1, ['Region', 'Quarter', 'Product', 'Amount'], HEAD)
for n, order in enumerate(ORDERS, 2):
    line(n, order, [CELL, CELL, CELL, NUM])
orders = VIEW + cols(14, 12, 14, 14) + sheet_data() + PAGE
cells.clear()

total = lambda region=None, quarter=None: sum(a for r, q, _, a in ORDERS if region in (None, r) and quarter in (None, q))
put('A1', 'Orders per region and quarter 2025', TITLE)
put('A3', 'Sum of Amount', SUM)
put('B3', 'Quarter', SUM)
line(4, ['Region', *QUARTERS, 'Grand Total'], SUM)
for n, region in enumerate(REGIONS, 5):
    line(n, [region] + [total(region, q) for q in QUARTERS] + [total(region)], [TEXT] + [6] * 5)
line(9, ['Grand Total'] + [total(quarter=q) for q in QUARTERS] + [total()], SUM)
summary = VIEW + cols(18, 13, 13, 13, 13, 14) + sheet_data() + PAGE

last = len(ORDERS) + 1
shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
amounts = [o[3] for o in ORDERS]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46037" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(ORDERS)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:D{last}" sheet="Orders"/></cacheSource><cacheFields count="4">'
    + ''.join(f'<cacheField name="{n}" numFmtId="0">{shared(v)}</cacheField>' for n, v in (('Region', REGIONS), ('Quarter', QUARTERS), ('Product', PRODUCTS)))
    + f'<cacheField name="Amount" numFmtId="4"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(amounts)}" maxValue="{max(amounts)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(ORDERS)}">' + ''.join(
    f'<r><x v="{REGIONS.index(r)}"/><x v="{QUARTERS.index(q)}"/><x v="{PRODUCTS.index(p)}"/><n v="{a}"/></r>' for r, q, p, a in ORDERS) + '</pivotCacheRecords>'
axis = lambda name: f'<pivotField axis="{name}" showAll="0"><items count="5">' + ''.join(f'<item x="{i}"/>' for i in range(4)) + '<item t="default"/></items></pivotField>'
items = '<i><x/></i>' + ''.join(f'<i><x v="{i}"/></i>' for i in range(1, 4)) + '<i t="grand"><x/></i>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="OrdersPerRegion" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    f'<location ref="A3:F9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="4">{axis("axisRow")}{axis("axisCol")}<pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
    f'<rowFields count="1"><field x="0"/></rowFields><rowItems count="5">{items}</rowItems><colFields count="1"><field x="1"/></colFields><colItems count="5">{items}</colItems>'
    '<dataFields count="1"><dataField name="Sum of Amount" fld="3" baseField="0" baseItem="0" numFmtId="4"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('Orders per region', {'Summary': summary, 'Orders': orders}, style_part('27506B', [xf(4)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
