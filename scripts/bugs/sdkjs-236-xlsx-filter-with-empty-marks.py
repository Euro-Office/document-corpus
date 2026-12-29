#!/usr/bin/env python3
"""Stock list (XLSX): a FILTER formula lists the marked articles, but nobody has filled in the mark column yet."""
from office import S, XML, save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook

STOCK = [('Plaster, 5 m', 14), ('Gauze, sterile', 60), ('Triangular bandage', 9), ('Gloves, size M', 110), ('Rescue blanket', 7), ('Cold pack', 12), ('Scissors', 3)]
put('A1', 'First aid room, stock', TITLE)
put('A2', 'Enter 1 in column C for every article to order. The list on the right shows the marked articles.')
line(4, ('Article', 'In stock', 'Order'), HEAD)
put('E4', 'To order', HEAD)
for r, item in enumerate(STOCK, 5):
    line(r, item, CELL)  # column C has no cells at all
cells['E5'] = '<c r="E5" s="3" cm="1"><f t="array" ref="E5">_xlfn._xlws.FILTER(A5:A11,C5:C11,"nothing marked")</f></c>'
metadata = XML + (
    f'<metadata xmlns="{S}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1">'
    '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>'
    '</metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')
save(target('xlsx'), workbook('First aid stock', {'Stock': VIEW + cols(26, 10, 10, 4, 26) + sheet_data() + PAGE}, style_part('1F5C3A'),
                              {'xl/metadata.xml': 'officedocument.spreadsheetml.sheetMetadata+xml'}, {'xl/metadata.xml': metadata}, links=[('rId9', 'sheetMetadata', 'metadata.xml')]))
