#!/usr/bin/env python3
"""Member numbers of a club and a pivot table with new members per month and the running total (XLSX)."""
from office import REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TEXT, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

MONTHS = ['January', 'February', 'March', 'April', 'May', 'June']
GROUPS = ['Adults', 'Children']
JOINED = [(m, g, 3 + (i * 5 + j * 7) % 11) for i, m in enumerate(MONTHS) for j, g in enumerate(GROUPS)]
line(1, ['Month', 'Group', 'New members'], HEAD)
for n, item in enumerate(JOINED, 2):
    line(n, item, CELL)
joined = VIEW + cols(16, 14, 16) + sheet_data() + PAGE
cells.clear()

put('A1', 'New members, first half of 2026', TITLE)
line(3, ['Month', 'New', 'New since January'], SUM)
running = 0
for n, month in enumerate(MONTHS, 4):
    new = sum(c for m, _, c in JOINED if m == month)
    running += new
    line(n, [month, new, running], TEXT)
line(10, ['Grand Total', running, None], 6)
summary = VIEW + cols(20, 12, 22) + sheet_data() + PAGE

shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
counts = [c for _, _, c in JOINED]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46204" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(JOINED)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:C{len(JOINED) + 1}" sheet="Members"/></cacheSource><cacheFields count="3">'
    f'<cacheField name="Month" numFmtId="0">{shared(MONTHS)}</cacheField><cacheField name="Group" numFmtId="0">{shared(GROUPS)}</cacheField>'
    f'<cacheField name="New members" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(counts)}" maxValue="{max(counts)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(JOINED)}">' + ''.join(
    f'<r><x v="{MONTHS.index(m)}"/><x v="{GROUPS.index(g)}"/><n v="{c}"/></r>' for m, g, c in JOINED) + '</pivotCacheRecords>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="NewMembers" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    '<location ref="A3:C10" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0"><items count="7">'
    + ''.join(f'<item x="{i}"/>' for i in range(6)) + '<item t="default"/></items></pivotField><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>'
    '<rowFields count="1"><field x="0"/></rowFields><rowItems count="7"><i><x/></i>' + ''.join(f'<i><x v="{i}"/></i>' for i in range(1, 6)) + '<i t="grand"><x/></i></rowItems>'
    '<colFields count="1"><field x="-2"/></colFields><colItems count="2"><i><x/></i><i i="1"><x v="1"/></i></colItems>'
    '<dataFields count="2"><dataField name="New" fld="2" baseField="0" baseItem="0"/><dataField name="New since January" fld="2" showDataAs="runTotal" baseField="0" baseItem="0"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('New members', {'Summary': summary, 'Members': joined}, style_part('6B2F4A', [xf(0, 3, 3, 1)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
