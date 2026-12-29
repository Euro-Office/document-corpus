#!/usr/bin/env python3
"""Flyer for a guided walk (PDF): words are placed one by one with a small gap, the file has no space characters. Typesetting programs write text like this."""
from office import target

GAP = 230  # thousandths of the font size, a space of this font is 278 wide
TITLE = 'Guided walk along the river'
BODY = [
    ('Saturday 17 January 2026, 10:00 to 12:30', True),
    ('The walk starts at the old mill and follows the river', False), ('to the weir. We stop three times and look at birds,', False),
    ('trees and traces of beavers. The path is flat and four', False), ('kilometres long. You can bring children and dogs on', False), ('a lead.', False),
    ('What to bring', True),
    ('Solid shoes, a warm jacket and something to drink. We', False), ('have six pairs of binoculars that you can borrow.', False),
    ('How to take part', True),
    ('The walk is free. Please tell us by Thursday how many', False), ('people are coming: walks@example.org', False),
    ('If it rains', True),
    ('We walk in light rain. In a storm the walk moves to the', False), ('Saturday after, same time and same place.', False),
]


def show(line, bold=False):
    """Headings have real spaces, the running text has gaps"""
    if bold:
        return f'({line}) Tj'
    return '[' + f' {-GAP} '.join(f'({word})' for word in line.split()) + '] TJ'


page, y = ['0.12 0.37 0.29 rg', f'BT /F2 22 Tf 1 0 0 1 60 765 Tm {show(TITLE, True)} ET'], 730
for text, bold in BODY:
    y -= 28 if bold else 17
    page.append(f'BT /F{2 if bold else 1} 12 Tf {"0.12 0.37 0.29" if bold else "0 0 0"} rg 1 0 0 1 60 {y} Tm {show(text, bold)} ET')
page = '\n'.join(page).encode('ascii')


def pdf(objects, info):
    """Objects are numbered from 1, the first is the catalogue"""
    out, offsets = b'%PDF-1.4\n', []
    for i, body in enumerate(objects, 1):
        offsets.append(len(out))
        out += b'%d 0 obj\n%s\nendobj\n' % (i, body)
    table = b''.join(b'%010d 00000 n \n' % o for o in offsets)
    return out + b'xref\n0 %d\n0000000000 65535 f \n%strailer\n<</Size %d/Root 1 0 R/Info %d 0 R>>\nstartxref\n%d\n%%%%EOF\n' % (
        len(objects) + 1, table, len(objects) + 1, info, len(out))


# Character widths from the space to "z"
REGULAR = ('278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 '
           '722 778 667 778 722 667 611 722 667 944 667 667 611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 722 500 500 500')
BOLD = ('278 333 474 556 556 889 722 238 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 333 333 584 584 584 611 975 722 722 722 722 667 611 778 722 278 556 722 611 833 '
        '722 778 667 778 722 667 611 722 667 944 667 667 611 333 278 333 584 556 333 556 611 556 611 556 333 611 611 278 278 556 278 889 611 611 611 611 389 556 333 611 556 778 556 556 500')


def font(name, widths, descriptor):
    return b'<</Type/Font/Subtype/TrueType/BaseFont/%s/Encoding/WinAnsiEncoding/FirstChar 32/LastChar 122/Widths[%s]/FontDescriptor %d 0 R>>' % (name, widths.encode(), descriptor)


def descriptor(name, stem):
    return b'<</Type/FontDescriptor/FontName/%s/Flags 32/FontBBox[-665 -325 2000 1040]/ItalicAngle 0/Ascent 905/Descent -212/CapHeight 716/StemV %d>>' % (name, stem)


target('pdf').write_bytes(pdf([
    b'<</Type/Catalog/Pages 2 0 R/Lang(en-GB)>>', b'<</Type/Pages/Kids[3 0 R]/Count 1>>',
    b'<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Resources<</Font<</F1 5 0 R/F2 6 0 R>>>>/Contents 4 0 R>>',
    b'<</Length %d>>\nstream\n%s\nendstream' % (len(page), page), font(b'Arial', REGULAR, 7), font(b'Arial-BoldMT', BOLD, 8),
    descriptor(b'Arial', 88), descriptor(b'Arial-BoldMT', 138), b'<</Title(Guided walk along the river)/Author(Alice Example)/CreationDate(D:20260115090000Z)>>'], 9))
print(target('pdf'))
