#!/usr/bin/env python3
"""Volunteer hours (XLSX): the time sheet and a pivot table with the sum of hours per project and quarter."""
from office import REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TEXT, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

HEADING, COLOUR, DATA, FIELDS = 'Volunteer hours per project 2025', '2E6B4F', 'Hours', ['Project', 'Quarter', 'Hours']
DOWN, ACROSS = ['Food bank', 'Homework help', 'Path repair', 'Tree planting'], ['Q1', 'Q2', 'Q3', 'Q4']
ROWS = [(d, a, 24 + 9 * i + (5 * j + 3 * i * j) % 17) for i, d in enumerate(DOWN) for j, a in enumerate(ACROSS)]
line(1, FIELDS, HEAD)
for n, row in enumerate(ROWS, 2):
    line(n, row, [CELL, CELL, 7])
data = VIEW + cols(20, 14, 14) + sheet_data() + PAGE
cells.clear()

total = lambda down=None, across=None: sum(v for d, a, v in ROWS if down in (None, d) and across in (None, a))
put('A1', HEADING, TITLE)
put('A3', f'Sum of {FIELDS[2]}', SUM)
put('B3', FIELDS[1], SUM)
line(4, [FIELDS[0], *ACROSS, 'Grand Total'], SUM)
for n, down in enumerate(DOWN, 5):
    line(n, [down] + [total(down, a) for a in ACROSS] + [total(down)], [TEXT] + [6] * (len(ACROSS) + 1))
line(5 + len(DOWN), ['Grand Total'] + [total(across=a) for a in ACROSS] + [total()], [SUM] + [8] * (len(ACROSS) + 1))
overview = VIEW + cols(22, *[13] * (len(ACROSS) + 1)) + sheet_data() + PAGE

last = len(ROWS) + 1
shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
values = [row[2] for row in ROWS]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46037" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(ROWS)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:C{last}" sheet="{DATA}"/></cacheSource><cacheFields count="3">'
    + ''.join(f'<cacheField name="{n}" numFmtId="0">{shared(v)}</cacheField>' for n, v in zip(FIELDS, (DOWN, ACROSS)))
    # The number field has no list of items, only the kind of its values and their range
    + f'<cacheField name="{FIELDS[2]}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(values)}" maxValue="{max(values)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(ROWS)}">' + ''.join(
    f'<r><x v="{DOWN.index(d)}"/><x v="{ACROSS.index(a)}"/><n v="{v}"/></r>' for d, a, v in ROWS) + '</pivotCacheRecords>'
axis = lambda name, items: f'<pivotField axis="{name}" showAll="0"><items count="{len(items) + 1}">' + ''.join(f'<item x="{i}"/>' for i in range(len(items))) + '<item t="default"/></items></pivotField>'
lines = lambda items: '<i><x/></i>' + ''.join(f'<i><x v="{i}"/></i>' for i in range(1, len(items))) + '<i t="grand"><x/></i>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="Overview" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    f'<location ref="A3:{chr(66 + len(ACROSS))}{5 + len(DOWN)}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="3">{axis("axisRow", DOWN)}{axis("axisCol", ACROSS)}<pivotField dataField="1" showAll="0"/></pivotFields>'
    f'<rowFields count="1"><field x="0"/></rowFields><rowItems count="{len(DOWN) + 1}">{lines(DOWN)}</rowItems><colFields count="1"><field x="1"/></colFields><colItems count="{len(ACROSS) + 1}">{lines(ACROSS)}</colItems>'
    f'<dataFields count="1"><dataField name="Sum of {FIELDS[2]}" fld="2" baseField="0" baseItem="0"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook(HEADING, {'Overview': overview, DATA: data}, style_part(COLOUR, [xf(3), xf(3, 0, 0, 1), xf(3, 3, 3, 1)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
