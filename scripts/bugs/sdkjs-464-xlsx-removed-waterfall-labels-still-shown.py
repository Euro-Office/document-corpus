#!/usr/bin/env python3
"""Cash of a school shop with a waterfall chart (XLSX). The amounts stand above the bars."""
from office import REL, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

CX, DRAW = 'http://schemas.microsoft.com/office/drawing/2014/chartex', 'http://schemas.openxmlformats.org/drawingml/2006/'
STEPS = [('Start', 420), ('Drinks', 260), ('Cakes', 185), ('Supplies', -310), ('Repairs', -95), ('Donations', 140), ('End', 600)]
put('A1', 'School shop: cash in 2025', TITLE)
line(3, ['Item', 'Euro'], HEAD)
for n, item in enumerate(STEPS, 4):
    line(n, item, CELL)
last = 3 + len(STEPS)
points = lambda values: ''.join(f'<cx:pt idx="{i}">{v}</cx:pt>' for i, v in enumerate(values))
chart = XML + (
    f'<cx:chartSpace xmlns:a="{DRAW}main" xmlns:r="{REL}" xmlns:cx="{CX}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Shop!$A$4:$A${last}</cx:f><cx:lvl ptCount="{len(STEPS)}">{points(s for s, _ in STEPS)}</cx:lvl></cx:strDim>'
    f'<cx:numDim type="val"><cx:f>Shop!$B$4:$B${last}</cx:f><cx:lvl ptCount="{len(STEPS)}" formatCode="General">{points(v for _, v in STEPS)}</cx:lvl></cx:numDim></cx:data></cx:chartData>'
    '<cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>From start to end of the year</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion>'
    '<cx:series layoutId="waterfall" uniqueId="{5B0C2A11-7D3E-4F60-9A21-3C6E8D10F464}"><cx:tx><cx:txData><cx:f>Shop!$B$3</cx:f><cx:v>Euro</cx:v></cx:txData></cx:tx>'
    f'<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels><cx:dataId val="0"/><cx:layoutPr><cx:subtotals><cx:idx val="0"/><cx:idx val="{len(STEPS) - 1}"/></cx:subtotals></cx:layoutPr></cx:series>'
    '</cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>')
drawing = XML + (
    f'<xdr:wsDr xmlns:xdr="{DRAW}spreadsheetDrawing" xmlns:a="{DRAW}main"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
    '<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>32</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    '<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Cash chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
    f'<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CX}"><cx:chart xmlns:cx="{CX}" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>'
    '<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="2286000"/><a:ext cx="5400000" cy="3810000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
    '<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB"/><a:t>This program cannot show the chart.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
files = workbook('School shop', {'Shop': VIEW + cols(18, 14, 14, 14, 14) + sheet_data() + PAGE + '<drawing r:id="rId1"/>'}, style_part('A23B2A'), {'xl/drawings/drawing1.xml': 'officedocument.drawing+xml'}, {
    'xl/drawings/drawing1.xml': drawing, 'xl/charts/chartEx1.xml': chart, 'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml')),
    'xl/drawings/_rels/drawing1.xml.rels': rels(('rId1', 'http://schemas.microsoft.com/office/2014/relationships/chartEx', '../charts/chartEx1.xml'))})
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', '<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>')
save(target('xlsx'), files)
