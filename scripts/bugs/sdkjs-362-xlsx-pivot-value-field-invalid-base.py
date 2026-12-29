#!/usr/bin/env python3
"""Harvest of an allotment garden (XLSX) with a pivot table whose value field has no base field, because it shows plain sums."""
from office import REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, NUM, PAGE, SUM, TEXT, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

BEDS, MONTHS = ['Bed A', 'Bed B', 'Bed C', 'Glasshouse'], ['June', 'July', 'August', 'September']
CROPS = ['Beans', 'Carrots', 'Tomatoes']
PICKED = [(r, q, CROPS[(i + j) % 3], 12 + 7 * i + 4 * j + (i * j * 5) % 9) for i, r in enumerate(BEDS) for j, q in enumerate(MONTHS)]
line(1, ['Bed', 'Month', 'Crop', 'Weight'], HEAD)
for n, picked in enumerate(PICKED, 2):
    line(n, picked, [CELL, CELL, CELL, NUM])
harvest = VIEW + cols(14, 12, 14, 14) + sheet_data() + PAGE
cells.clear()

total = lambda bed=None, month=None: sum(a for r, q, _, a in PICKED if bed in (None, r) and month in (None, q))
put('A1', 'Harvest per bed and month 2025, in kg', TITLE)
put('A3', 'Sum of Weight', SUM)
put('B3', 'Month', SUM)
line(4, ['Bed', *MONTHS, 'Grand Total'], SUM)
for n, bed in enumerate(BEDS, 5):
    line(n, [bed] + [total(bed, q) for q in MONTHS] + [total(bed)], [TEXT] + [6] * 5)
line(9, ['Grand Total'] + [total(month=q) for q in MONTHS] + [total()], SUM)
summary = VIEW + cols(18, 13, 13, 13, 13, 14) + sheet_data() + PAGE

last = len(PICKED) + 1
shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
amounts = [o[3] for o in PICKED]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46037" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(PICKED)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:D{last}" sheet="Harvest"/></cacheSource><cacheFields count="4">'
    + ''.join(f'<cacheField name="{n}" numFmtId="0">{shared(v)}</cacheField>' for n, v in (('Bed', BEDS), ('Month', MONTHS), ('Crop', CROPS)))
    + f'<cacheField name="Weight" numFmtId="4"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(amounts)}" maxValue="{max(amounts)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(PICKED)}">' + ''.join(
    f'<r><x v="{BEDS.index(r)}"/><x v="{MONTHS.index(q)}"/><x v="{CROPS.index(p)}"/><n v="{a}"/></r>' for r, q, p, a in PICKED) + '</pivotCacheRecords>'
axis = lambda name: f'<pivotField axis="{name}" showAll="0"><items count="5">' + ''.join(f'<item x="{i}"/>' for i in range(4)) + '<item t="default"/></items></pivotField>'
items = '<i><x/></i>' + ''.join(f'<i><x v="{i}"/></i>' for i in range(1, 4)) + '<i t="grand"><x/></i>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="HarvestPerBed" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    f'<location ref="A3:F9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="4">{axis("axisRow")}{axis("axisCol")}<pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
    f'<rowFields count="1"><field x="0"/></rowFields><rowItems count="5">{items}</rowItems><colFields count="1"><field x="1"/></colFields><colItems count="5">{items}</colItems>'
    '<dataFields count="1"><dataField name="Sum of Weight" fld="3" numFmtId="4"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('Garden harvest', {'Summary': summary, 'Harvest': harvest}, style_part('1F5C3A', [xf(4)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
