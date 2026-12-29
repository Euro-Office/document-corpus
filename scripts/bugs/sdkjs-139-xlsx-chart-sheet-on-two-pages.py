#!/usr/bin/env python3
"""Bicycle counts per month (XLSX) with the chart on a chart sheet of its own."""
from office import A, REL, S, XML, rels, save, target
from xlsx import CELL, HEAD, MARGINS, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

MONTHS = 'January February March April May June July August September October November December'.split()
COUNTS = {'River path': [310, 355, 520, 740, 980, 1120, 1265, 1190, 930, 690, 450, 300], 'Station road': [420, 460, 590, 705, 830, 905, 780, 760, 880, 795, 610, 440]}
put('A1', 'Bicycles counted per day, average 2025', TITLE)
line(3, ['Month', *COUNTS], HEAD)
for r, row in enumerate(zip(MONTHS, *COUNTS.values()), 4):
    line(r, row, [CELL, 6, 6])
put('A17', 'Counting points of the town of Sampletown, both directions together.')
data = VIEW + cols(18, 16, 16) + sheet_data() + PAGE


def series(i, name, values):
    col, colour = 'BC'[i], ('27506B', 'E08E45')[i]
    points = lambda items: f'<c:ptCount val="{len(items)}"/>' + ''.join(f'<c:pt idx="{n}"><c:v>{v}</c:v></c:pt>' for n, v in enumerate(items))
    return (f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:strRef><c:f>Counts!${col}$3</c:f><c:strCache>{points([name])}</c:strCache></c:strRef></c:tx>'
            f'<c:spPr><a:solidFill><a:srgbClr val="{colour}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>'
            f'<c:cat><c:strRef><c:f>Counts!$A$4:$A$15</c:f><c:strCache>{points(MONTHS)}</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>Counts!${col}$4:${col}$15</c:f><c:numCache><c:formatCode>General</c:formatCode>{points(values)}</c:numCache></c:numRef></c:val></c:ser>')


CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
chart = XML + (
    f'<c:chartSpace xmlns:c="{CHART}" xmlns:a="{A}" xmlns:r="{REL}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB" sz="1600" b="1"/>'
    '<a:t>Bicycles per day, 2025</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
    '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' + ''.join(series(i, n, v) for i, (n, v) in enumerate(COUNTS.items()))
    + '<c:gapWidth val="80"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>'
    '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:catAx>'
    '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>'
    '</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>')
XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
# Spreadsheet programs store the chart of a chart sheet at a fixed position, with the size of a landscape page
drawing = XML + (
    f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9304020" cy="6073140"/>'
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>'
    f'<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic>'
    '</xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>')
# No page setup: chart sheets are landscape by default
chartsheet = XML + f'<chartsheet xmlns="{S}" xmlns:r="{REL}"><sheetPr/><sheetViews><sheetView workbookViewId="0" zoomToFit="1"/></sheetViews>{MARGINS}<drawing r:id="rId1"/></chartsheet>'
files = workbook('Bicycle counts', {'Counts': data}, style_part('27506B', [xf(3, 0, 0, 1)]), {
    'xl/chartsheets/sheet1.xml': 'officedocument.spreadsheetml.chartsheet+xml', 'xl/drawings/drawing1.xml': 'officedocument.drawing+xml',
    'xl/charts/chart1.xml': 'officedocument.drawingml.chart+xml'}, {
    'xl/chartsheets/sheet1.xml': chartsheet, 'xl/drawings/drawing1.xml': drawing, 'xl/charts/chart1.xml': chart,
    'xl/chartsheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml')),
    'xl/drawings/_rels/drawing1.xml.rels': rels(('rId1', 'chart', '../charts/chart1.xml'))}, links=[('rId9', 'chartsheet', 'chartsheets/sheet1.xml')])
files['xl/workbook.xml'] = files['xl/workbook.xml'].replace('</sheets>', '<sheet name="Chart" sheetId="2" r:id="rId9"/></sheets>').replace('<sheets>', '<bookViews><workbookView activeTab="1"/></bookViews><sheets>')
save(target('xlsx'), files)
