#!/usr/bin/env python3
"""Paid invoice (PDF). A scanned stamp with a white background lies over the total, blend mode Multiply keeps the text below it readable."""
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


LETTERS = {'P': (30, 17, 17, 30, 16, 16, 16), 'A': (14, 17, 17, 31, 17, 17, 17), 'I': (14, 4, 4, 4, 4, 4, 14), 'D': (30, 17, 17, 17, 17, 17, 30)}


def stamp(x, y):
    """PAID in a frame, 36 x 17 dots of 4 pixels, white background"""
    x, y = x // 4, y // 4
    frame = x in (1, 34) and 1 <= y <= 15 or y in (1, 15) and 1 <= x <= 34
    letter, column = divmod(x - 6, 6)
    ink = 0 <= letter < 4 and column < 5 and 5 <= y < 12 and LETTERS['PAID'[letter]][y - 5] >> (4 - column) & 1
    return (205, 40, 45) if frame or ink else (255, 255, 255)


ITEMS = [('Bicycle inspection', '1', '45.00'), ('Brake pads, front and rear', '2', '31.80'), ('Chain, 9 speed', '1', '24.50'), ('Inner tube, 28 inch', '2', '13.00'), ('Labour, 30 minutes', '1', '28.00')]
page = (text(60, 770, 'Bicycle workshop Example', 'F2', 18) + text(60, 752, '7 Bridge Street, Sampletown') + text(60, 700, 'Bob Example') + text(60, 686, '21 Garden Road') + text(60, 672, 'Sampletown')
        + text(60, 625, 'Invoice 2026-0042', 'F2', 14) + text(430, 625, 'Date: 12 January 2026'))
y = 590
page += f'0.16 0.35 0.45 rg 55 {y - 6} 485 20 re f 1 g\n' + text(60, y, 'Work', 'F2') + text(380, y, 'Quantity', 'F2') + text(470, y, 'Euros', 'F2') + '0 g\n'
for n, (name, count, price) in enumerate(ITEMS):
    y -= 20
    page += (f'0.92 0.95 0.96 rg 55 {y - 6} 485 20 re f 0 g\n' if n % 2 else '') + text(60, y, name) + text(380, y, count) + text(470, y, price)
page += f'0.85 0.9 0.92 rg 55 {y - 72} 485 58 re f 0 g\n' + text(300, y - 28, 'Net amount') + text(470, y - 28, '119.58') + text(300, y - 44, 'VAT 19 %') + text(470, y - 44, '22.72')
page += text(300, y - 60, 'Total in euros', 'F2', 11) + text(470, y - 60, '142.30', 'F2', 11)
# The stamp covers the three lines of the total
page += f'q /Multiply gs 170 0 0 80 340 {y - 84} cm /Stamp Do Q\n'
page += text(60, y - 120, 'Please pay within 14 days. Thank you for your visit.') + text(60, 60, 'Questions: workshop@example.org', 'F1', 9)
target('pdf').write_bytes(document('Invoice 2026-0042', page, '/XObject << /Stamp 7 0 R >> /ExtGState << /Multiply << /Type /ExtGState /BM /Multiply >> >>', [image(144, 68, stamp)]))
print(target('pdf'))
