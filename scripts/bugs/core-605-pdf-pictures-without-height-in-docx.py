#!/usr/bin/env python3
"""List of lost property (PDF) with a photo per item. For items without a photo the program that wrote the list draws the picture with a height of 0."""
import zlib

from office import target


def stream(entries, data):
    data = zlib.compress(data, 9)
    return f'<< {entries} /Filter /FlateDecode /Length {len(data)} >>\nstream\n'.encode() + data + b'\nendstream'


def image(width, height, pixel):
    """pixel(x, y) -> (red, green, blue)"""
    return stream(f'/Type /XObject /Subtype /Image /Width {width} /Height {height} /ColorSpace /DeviceRGB /BitsPerComponent 8',
                  bytes(v for y in range(height) for x in range(width) for v in pixel(x, y)))


def pdf(objects):
    """Object 1 is the catalog, the last one the document information"""
    out, offsets = b'%PDF-1.7\n%\xe2\xe3\xcf\xd3\n', []
    for n, o in enumerate(objects, 1):
        offsets.append(len(out))
        out += f'{n} 0 obj\n'.encode() + (o if isinstance(o, bytes) else o.encode('cp1252')) + b'\nendobj\n'
    table = f'xref\n0 {len(objects) + 1}\n0000000000 65535 f \n' + ''.join(f'{o:010} 00000 n \n' for o in offsets)
    return out + f'{table}trailer\n<< /Size {len(objects) + 1} /Root 1 0 R /Info {len(objects)} 0 R >>\nstartxref\n{len(out)}\n%%EOF\n'.encode()


def document(title, content, resources, objects):
    """One A4 page with Helvetica as F1 and Helvetica Bold as F2. objects: extra objects, numbered from 7"""
    font = '<< /Type /Font /Subtype /Type1 /BaseFont /{} /Encoding /WinAnsiEncoding >>'.format
    return pdf(['<< /Type /Catalog /Pages 2 0 R /Lang (en-GB) >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
                f'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> {resources} >> >>',
                stream('', content.encode('cp1252')), font('Helvetica'), font('Helvetica-Bold'), *objects,
                f'<< /Title ({title}) /Author (Alice Example) /CreationDate (D:20260115090000Z) >>'])


def text(x, y, content, font='F1', size=10):
    return f'BT /{font} {size} Tf {x} {y} Td ({content}) Tj ET\n'


def umbrella(x, y):
    inside = (x - 40) ** 2 + (y - 34) ** 2 < 900 and y < 34
    return (180, 40, 60) if inside else (70, 70, 70) if 38 <= x <= 41 and 34 <= y < 66 else (232, 236, 238)


def ball(x, y):
    d = (x - 40) ** 2 + (y - 35) ** 2
    return ((240, 160, 40) if (x + y) % 24 < 12 else (250, 215, 120)) if d < 780 else (232, 236, 238)


def scarf(x, y):
    return ((40, 90, 150) if y // 6 % 2 else (225, 225, 235)) if 28 <= x < 52 and 6 <= y < 64 else (232, 236, 238)


# (item, place and day, picture or None)
ITEMS = [('Umbrella, red', 'Line 3, 5 January', 'Umbrella'), ('Key ring with two keys', 'Line 1, 6 January', None), ('Ball, orange', 'Bus station, 7 January', 'Ball'),
         ('Reading glasses in a black case', 'Line 3, 9 January', None), ('Scarf, blue and white', 'Line 7, 12 January', 'Scarf')]
page = (text(60, 770, 'Lost property', 'F2', 20) + text(60, 750, 'Sampletown bus company, found from 5 to 12 January 2026')
        + '0.16 0.35 0.45 rg 55 712 485 20 re f 1 g\n' + text(60, 718, 'Photo', 'F2') + text(170, 718, 'Item', 'F2') + text(370, 718, 'Found', 'F2') + '0 g\n')
y = 712
for item, place, picture in ITEMS:
    y -= 80
    page += text(170, y + 36, item) + text(370, y + 36, place) + f'0.7 G 55 {y} m 540 {y} l S\n'
    page += f'q 80 0 0 70 60 {y + 5} cm /{picture} Do Q\n' if picture else f'q 80 0 0 0 60 {y + 40} cm /Scarf Do Q\n'
page += text(60, y - 30, 'Things can be collected at the office in the bus station, Monday to Friday from 08:00 to 16:00.') + text(60, y - 46, 'Everything is kept for three months.')
target('pdf').write_bytes(document('Lost property', page, '/XObject << /Umbrella 7 0 R /Ball 8 0 R /Scarf 9 0 R >>', [image(80, 70, p) for p in (umbrella, ball, scarf)]))
print(target('pdf'))
