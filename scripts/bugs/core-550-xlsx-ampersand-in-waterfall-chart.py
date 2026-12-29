#!/usr/bin/env python3
"""Budget of a research group (XLSX) with a waterfall chart. The sheet name and one label contain an ampersand."""
from office import A, REL, XML, escape, rels, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

STEPS = [('Budget 2026', 82000), ('Staff', -46500), ('Travel & training', -8200), ('Materials', -11900), ('New grant', 15000)]
put('A1', 'R&D budget 2026', TITLE)
line(3, ['Step', 'Euros'], HEAD)
for r, row in enumerate(STEPS, 4):
    line(r, row, [CELL, 6])
line(9, ['Left at the end of the year', None], SUM)
put('B9', sum(s[1] for s in STEPS), 7, 'SUM(B4:B8)')
sheet = VIEW + cols(28, 14, 12, 12, 12) + sheet_data() + PAGE + '<drawing r:id="rId1"/>'

CX, XDR = 'http://schemas.microsoft.com/office/drawing/2014/chartex', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
points = lambda items: ''.join(f'<cx:pt idx="{n}">{escape(str(v))}</cx:pt>' for n, v in enumerate(items))
name = escape("'R&D'!")
chart = XML + (
    f'<cx:chartSpace xmlns:a="{A}" xmlns:r="{REL}" xmlns:cx="{CX}"><cx:chartData><cx:data id="0">'
    f'<cx:strDim type="cat"><cx:f>{name}$A$4:$A$8</cx:f><cx:lvl ptCount="{len(STEPS)}">{points([s[0] for s in STEPS])}</cx:lvl></cx:strDim>'
    f'<cx:numDim type="val"><cx:f>{name}$B$4:$B$8</cx:f><cx:lvl ptCount="{len(STEPS)}" formatCode="#,##0">{points([s[1] for s in STEPS])}</cx:lvl></cx:numDim></cx:data></cx:chartData>'
    '<cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>From the budget to the balance</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion>'
    f'<cx:series layoutId="waterfall" uniqueId="{{0B8D2C54-31A7-4E0B-9C7A-5D1E6F2A9B01}}"><cx:tx><cx:txData><cx:f>{name}$B$3</cx:f><cx:v>Euros</cx:v></cx:txData></cx:tx>'
    '<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels><cx:dataId val="0"/><cx:layoutPr><cx:subtotals/></cx:layoutPr></cx:series></cx:plotAreaRegion>'
    '<cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>')
place = lambda tag, col, row: f'<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>'
position = place('from', 0, 10) + place('to', 5, 30)
drawing = XML + (
    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"><xdr:twoCellAnchor>{position}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    '<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
    f'<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CX}"><cx:chart xmlns:cx="{CX}" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>'
    '<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="1905000"/><a:ext cx="5400000" cy="3810000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
    '<xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB" sz="1100"/><a:t>This chart is not available in your version of the program.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
files = workbook('Research budget', {'R&D': sheet}, style_part('3D5A80', [xf(3, 0, 0, 1), xf(3, 3, 3, 1)]), {'xl/drawings/drawing1.xml': 'officedocument.drawing+xml'}, {
    'xl/drawings/drawing1.xml': drawing, 'xl/charts/chartEx1.xml': chart, 'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml')),
    'xl/drawings/_rels/drawing1.xml.rels': rels(('rId1', 'http://schemas.microsoft.com/office/2014/relationships/chartEx', '../charts/chartEx1.xml'))})
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', '<Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>')
save(target('xlsx'), files)
