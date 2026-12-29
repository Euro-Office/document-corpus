#!/usr/bin/env python3
"""Fire extinguisher inspections (XLSX): the next date is stored as a formatted number, a rich value with a fallback for older programs."""
from office import S, XML, save, target
from xlsx import CELL, HEAD, PAGE, SUM, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook, xf

UNITS = [('Entrance', 'E-01', 46127), ('Kitchen', 'E-02', 46098), ('Workshop', 'E-03', 46203), ('Boiler room', 'E-04', 46098), ('Archive', 'E-05', 46266), ('Hall', 'E-06', 46301)]
put('A1', 'Fire extinguishers, next inspection', TITLE)
line(3, ('Place', 'Number', 'Inspection'), HEAD)
for r, unit in enumerate(UNITS, 4):
    line(r, unit, [CELL, CELL, 6])
put('A11', 'Next date', SUM)
put('B11', None, SUM)
# vm points to the value metadata, that points to the rich value
cells['C11'] = f'<c r="C11" s="7" vm="1"><f>MIN(C4:C9)</f><v>{min(u[2] for u in UNITS)}</v></c>'

MS = 'http://schemas.microsoft.com/office/'
RD, RD2 = MS + 'spreadsheetml/2017/richdata', MS + 'spreadsheetml/2017/richdata2'
metadata = XML + (
    f'<metadata xmlns="{S}" xmlns:xlrd="{RD}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" '
    'rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst>'
    '<ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>')
RICH = {  # part: (relationship and content type, content)
    'rdrichvalue': ('rdRichValue', f'<rvData xmlns="{RD}" count="1"><rv s="0"><v>0</v><fb>{min(u[2] for u in UNITS)}</fb></rv></rvData>'),
    'rdrichvaluestructure': ('rdRichValueStructure', f'<rvStructures xmlns="{RD}" count="1"><s t="_formattednumber"><k n="_Format" t="spb"/></s></rvStructures>'),
    'rdsupportingpropertybag': ('rdSupportingPropertyBag', f'<supportingPropertyBags xmlns="{RD2}"><spbData count="1"><spb s="0"><v>0</v></spb></spbData></supportingPropertyBags>'),
    'rdsupportingpropertybagstructure': ('rdSupportingPropertyBagStructure', f'<spbStructures xmlns="{RD2}" count="1"><s><k n="_Self" t="i"/></s></spbStructures>'),
    'richStyles': ('richStyles', f'<richStyleSheet xmlns="{RD2}"><dxfs count="1"><x:dxf xmlns:x="{S}"><x:numFmt numFmtId="14" formatCode="m/d/yyyy"/></x:dxf></dxfs>'
                   '<richProperties><rPr n="NumberFormat" t="s"/></richProperties><richStyles><rSty dxfid="0"/></richStyles></richStyleSheet>'),
}
files = workbook('Fire extinguishers', {'Inspections': VIEW + cols(24, 12, 16) + sheet_data() + PAGE}, style_part('8A2B2B', [xf(14, 0, 0, 1), xf(14, 3, 3, 1)]),
                 {'xl/metadata.xml': 'officedocument.spreadsheetml.sheetMetadata+xml'}, {'xl/metadata.xml': metadata} | {f'xl/richData/{n}.xml': XML + x for n, (_, x) in RICH.items()},
                 links=[('rId9', 'sheetMetadata', 'metadata.xml')] + [(f'rId{i}', f'{MS}2017/06/relationships/{t}', f'richData/{n}.xml') for i, (n, (t, _)) in enumerate(RICH.items(), 10)])
# These parts have content types of their own family, which ooxml() does not write
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', ''.join(
    f'<Override PartName="/xl/richData/{n}.xml" ContentType="application/vnd.ms-excel.{t.lower()}+xml"/>' for n, (t, _) in RICH.items()) + '</Types>')
save(target('xlsx'), files)
