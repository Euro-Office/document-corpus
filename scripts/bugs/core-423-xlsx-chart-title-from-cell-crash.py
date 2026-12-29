#!/usr/bin/env python3
"""Water use of a building (XLSX) with a line chart whose title is linked to a cell."""
from office import A, REL, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

USE = [118, 109, 121, 116, 134, 152, 171, 165, 140, 123, 115, 112]
MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
put('A1', 'Water use of the sports hall in 2025', TITLE)
line(3, ['Month', 'Cubic metres'], HEAD)
for r, row in enumerate(zip(MONTHS, USE), 4):
    line(r, row, [CELL, 6])
line(16, ['Total', None], SUM)
put('B16', sum(USE), 7, 'SUM(B4:B15)')
sheet = VIEW + cols(14, 14, 4, 12, 12, 12, 12) + sheet_data() + PAGE + '<drawing r:id="rId1"/>'

CHART, XDR = 'http://schemas.openxmlformats.org/drawingml/2006/chart', 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
cache = lambda items: f'<c:ptCount val="{len(items)}"/>' + ''.join(f'<c:pt idx="{n}"><c:v>{v}</c:v></c:pt>' for n, v in enumerate(items))
text = lambda ref, items: f'<c:strRef><c:f>Water!{ref}</c:f><c:strCache>{cache(items)}</c:strCache></c:strRef>'
axis = lambda kind, own, other, pos, more: (f'<c:{kind}><c:axId val="{own}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{pos}"/>{more}'
                                            f'<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{other}"/><c:crosses val="autoZero"/></c:{kind}>')
chart = XML + (
    f'<c:chartSpace xmlns:c="{CHART}" xmlns:a="{A}" xmlns:r="{REL}"><c:chart>'
    # The title is not typed in, it shows the text of cell A1
    f'<c:title><c:tx>{text("$A$1", ["Water use of the sports hall in 2025"])}</c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
    f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx>{text("$B$3", ["Cubic metres"])}</c:tx>'
    '<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="1F6F8B"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
    f'<c:cat>{text("$A$4:$A$15", MONTHS)}</c:cat><c:val><c:numRef><c:f>Water!$B$4:$B$15</c:f><c:numCache><c:formatCode>General</c:formatCode>{cache(USE)}</c:numCache></c:numRef></c:val>'
    '<c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="1001"/><c:axId val="1002"/></c:lineChart>'
    + axis('catAx', 1001, 1002, 'b', '') + axis('valAx', 1002, 1001, 'l', '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/>')
    + '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>')
place = lambda name, col, row: f'<xdr:{name}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>'
drawing = XML + (
    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"><xdr:twoCellAnchor>{place("from", 0, 18)}{place("to", 7, 38)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/>'
    f'</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic>'
    '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
save(target('xlsx'), workbook('Water use', {'Water': sheet}, style_part('1F6F8B', [xf(3, 0, 0, 1), xf(3, 3, 3, 1)]), {
    'xl/drawings/drawing1.xml': 'officedocument.drawing+xml', 'xl/charts/chart1.xml': 'officedocument.drawingml.chart+xml'}, {
    'xl/drawings/drawing1.xml': drawing, 'xl/charts/chart1.xml': chart,
    'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml')), 'xl/drawings/_rels/drawing1.xml.rels': rels(('rId1', 'chart', '../charts/chart1.xml'))}))
