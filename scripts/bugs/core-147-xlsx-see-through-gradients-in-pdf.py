#!/usr/bin/env python3
"""Poster of a summer fair (XLSX): a box with a see-through gradient, then two boxes with ordinary gradients."""
from office import A, XML, rels, save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook

XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
put('A1', 'Summer fair, Sampletown', TITLE)
put('A2', 'Saturday, 20 June 2026, from 14:00 on the market square')
line(18, ('Time', 'Programme'), HEAD)
for r, row in enumerate((('14:00', 'Opening and brass band'), ('15:00', 'Puppet theatre'), ('16:30', 'Races for children'), ('18:00', 'Barbecue'), ('20:00', 'Dancing')), 19):
    line(r, row, CELL)
BOXES = [('Food', 0, 4, '<a:srgbClr val="1F8A5B"/>', '<a:srgbClr val="1F8A5B"><a:alpha val="15000"/></a:srgbClr>'),
         ('Music', 1, 4, '<a:srgbClr val="F2A33A"/>', '<a:srgbClr val="FBE3B9"/>'), ('Games', 1, 10, '<a:srgbClr val="3A6FC4"/>', '<a:srgbClr val="C9DAF5"/>')]
drawing = XML + f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}">' + ''.join(
    f'<xdr:oneCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>100000</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="2300000" cy="900000"/>'
    f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{i}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2300000" cy="900000"/></a:xfrm>'
    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="0">{first}</a:gs><a:gs pos="100000">{second}</a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>'
    '<a:ln><a:noFill/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-GB" sz="1600" b="1"><a:solidFill><a:srgbClr val="1C2B33"/></a:solidFill>'
    f'<a:latin typeface="Liberation Sans"/></a:rPr><a:t>{name}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>'
    for i, (name, col, row, first, second) in enumerate(BOXES, 2)) + '</xdr:wsDr>'
sheet = VIEW + cols(36, 40) + sheet_data() + PAGE + '<drawing r:id="rId1"/>'
save(target('xlsx'), workbook('Summer fair', {'Poster': sheet}, style_part('1F5C3A'), {'xl/drawings/drawing1.xml': 'officedocument.drawing+xml'}, {
    'xl/drawings/drawing1.xml': drawing, 'xl/worksheets/_rels/sheet1.xml.rels': rels(('rId1', 'drawing', '../drawings/drawing1.xml'))}))
