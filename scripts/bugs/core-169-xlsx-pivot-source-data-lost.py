#!/usr/bin/env python3
"""Library loans and a pivot table with the sum per branch (XLSX). The pivot table keeps a copy of its source data."""
from office import REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TEXT, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

BRANCHES, KINDS = ['Harbour', 'Market', 'Station'], ['Books', 'Games', 'Music']
LOANS = [(b, k, 180 + 64 * i + 41 * j + (i * j * 23) % 50) for i, b in enumerate(BRANCHES) for j, k in enumerate(KINDS)]
line(1, ['Branch', 'Kind', 'Loans'], HEAD)
for n, loan in enumerate(LOANS, 2):
    line(n, loan, CELL)
loans = VIEW + cols(16, 14, 12) + sheet_data() + PAGE
cells.clear()

put('A1', 'Loans per branch, March 2026', TITLE)
line(3, ['Branch', 'Sum of Loans'], SUM)
for n, branch in enumerate(BRANCHES, 4):
    line(n, [branch, sum(c for b, _, c in LOANS if b == branch)], TEXT)
line(7, ['Grand Total', sum(c for _, _, c in LOANS)], 6)
summary = VIEW + cols(20, 16) + sheet_data() + PAGE

shared = lambda values: f'<sharedItems count="{len(values)}">' + ''.join(f'<s v="{v}"/>' for v in values) + '</sharedItems>'
counts = [c for _, _, c in LOANS]
cache = XML + (
    f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{REL}" r:id="rId1" refreshedBy="Alice Example" refreshedDate="46113" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(LOANS)}">'
    f'<cacheSource type="worksheet"><worksheetSource ref="A1:C{len(LOANS) + 1}" sheet="Loans"/></cacheSource><cacheFields count="3">'
    f'<cacheField name="Branch" numFmtId="0">{shared(BRANCHES)}</cacheField><cacheField name="Kind" numFmtId="0">{shared(KINDS)}</cacheField>'
    f'<cacheField name="Loans" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(counts)}" maxValue="{max(counts)}"/></cacheField>'
    '</cacheFields></pivotCacheDefinition>')
records = XML + f'<pivotCacheRecords xmlns="{S}" xmlns:r="{REL}" count="{len(LOANS)}">' + ''.join(
    f'<r><x v="{BRANCHES.index(b)}"/><x v="{KINDS.index(k)}"/><n v="{c}"/></r>' for b, k, c in LOANS) + '</pivotCacheRecords>'
pivot = XML + (
    f'<pivotTableDefinition xmlns="{S}" name="LoansPerBranch" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
    'applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="1" outlineData="1">'
    '<location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0"><items count="4"><item x="0"/><item x="1"/><item x="2"/><item t="default"/></items></pivotField>'
    '<pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields>'
    '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems>'
    '<dataFields count="1"><dataField name="Sum of Loans" fld="2" baseField="0" baseItem="0"/></dataFields>'
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
ss = 'officedocument.spreadsheetml.'
save(target('xlsx'), workbook('Library loans', {'Summary': summary, 'Loans': loans}, style_part('4A4E8C', [xf(0, 3, 3, 1)]), {
    'xl/pivotCache/pivotCacheDefinition1.xml': ss + 'pivotCacheDefinition+xml', 'xl/pivotCache/pivotCacheRecords1.xml': ss + 'pivotCacheRecords+xml',
    'xl/pivotTables/pivotTable1.xml': ss + 'pivotTable+xml'}, {
    'xl/pivotCache/pivotCacheDefinition1.xml': cache, 'xl/pivotCache/pivotCacheRecords1.xml': records, 'xl/pivotTables/pivotTable1.xml': pivot,
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels': rels(('rId1', 'pivotCacheRecords', 'pivotCacheRecords1.xml')),
    'xl/pivotTables/_rels/pivotTable1.xml.rels': rels(('rId1', 'pivotCacheDefinition', '../pivotCache/pivotCacheDefinition1.xml')),
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'pivotTable', '../pivotTables/pivotTable1.xml'))},
    '<pivotCaches><pivotCache cacheId="1" r:id="rId5"/></pivotCaches>', [('rId5', 'pivotCacheDefinition', 'pivotCache/pivotCacheDefinition1.xml')]))
