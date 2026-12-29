#!/usr/bin/env python3
"""Tool loan list (XLSB) to fill in by hand: the default row height of the sheet is set to 18 pt, the empty lines have no height of their own."""
from struct import pack

from office import ooxml, rels, save, target


def rec(kind, data=b''):
    """One record: number and length in groups of 7 bits, then the data"""
    head = b''
    for value in (kind, len(data)):
        if value == kind and kind >= 128:
            head += bytes((kind & 0x7F | 0x80, kind >> 7))
            continue
        while value > 127:
            head += bytes((value & 0x7F | 0x80,))
            value >>= 7
        head += bytes((value,))
    return head + data


def text(value):
    return pack('<I', len(value)) + value.encode('utf-16-le')


def colour(rgb=''):
    return b'\x05\xff\0\0' + bytes.fromhex(rgb) + b'\xff' if rgb else b'\x01\0\0\0\0\0\0\xff'


def group(start, items, end):
    return rec(start, pack('<I', len(items))) + b''.join(items) + rec(end)


def font(size, rgb, bold=400):
    return rec(43, pack('<HHHHBBBB', size * 20, 0, bold, 0, 0, 2, 0, 0) + colour(rgb) + b'\0' + text('Liberation Sans'))


def fill(pattern, rgb=''):
    return rec(45, pack('<I', pattern) + colour(rgb) + colour() + bytes(48))


def border(style):
    line = bytes((style, 0)) + colour('8FA3AD' if style else '')
    return rec(46, b'\0' + line * 4 + bytes(2) + colour())


def xf(fonts=0, fills=0, borders=0, parent=0):
    # Text is centred vertically, cells are locked as usual
    return rec(47, pack('<HHHHHBBHBB', parent, 0, fonts, fills, borders, 0, 0, 1 << 3 | 1 << 12, 0x3F if not parent else 0, 0))


TEXT, TITLE, HEAD, CELL = range(4)
styles = (
    rec(278) + group(611, [font(10, '000000'), font(16, '2B5D73', 700), font(10, 'FFFFFF', 700)], 612) + group(603, [fill(0), fill(17), fill(1, '2B5D73')], 604)
    + group(613, [border(0), border(1)], 614) + group(626, [xf(parent=0xFFFF)], 627) + group(617, [xf(), xf(1), xf(2, 2, 1), xf(0, 0, 1)], 618)
    + group(619, [rec(48, pack('<IHBB', 0, 1, 0, 0) + text('Normal'))], 620) + rec(279))


strings = []


def shared(value):
    if value not in strings:
        strings.append(value)
    return pack('<I', strings.index(value))


def row(number, cells, style):
    data = rec(0, pack('<IIHBBBIII', number - 1, 0, 360, 0, 0, 0, 1, 0, len(cells) - 1))
    for column, value in enumerate(cells):
        cell = pack('<II', column, style)
        data += rec(1, cell) if value is None else rec(7, cell + shared(value))
    return data


HEADS = ['Tool', 'Borrowed by', 'Date', 'Back on', 'Signature']
LOANS = [['Cordless drill', 'Alice Example', '9 January', '12 January', None], ['Ladder, 4 m', 'Bob Example', '10 January', '11 January', None],
         ['Hedge trimmer', 'Carol Example', '13 January', None, None], ['Tile cutter', 'Dan Example', '14 January', None, None]]
WIDTHS = [20, 20, 14, 14, 20]
rows = [row(1, ['Tool loan list'], TITLE), row(2, ['Sampletown neighbourhood workshop, January 2026'], TEXT), row(4, HEADS, HEAD)]
rows += [row(r, loan, CELL) for r, loan in enumerate(LOANS, 5)]
# Rows 9 to 18 stay empty for handwritten entries, they are not stored in the file
rows += [row(19, ['Please hang the key back on the board.'], TEXT), row(20, ['Broken tools: tell us at workshop@example.org'], TEXT)]

sheet = (
    rec(129) + rec(148, pack('<IIII', 0, 19, 0, 4))
    # Default row height: 360 twips = 18 pt, set by hand (first flag)
    + rec(485, pack('<IHHHBB', 0xFFFFFFFF, 8, 360, 1, 0, 0))
    + rec(390) + b''.join(rec(60, pack('<IIIIH', i, i, w * 256, 0, 2)) for i, w in enumerate(WIDTHS)) + rec(391)
    + rec(145) + b''.join(rows) + rec(146) + rec(477, pack('<H', 1 << 3))
    + rec(476, pack('<6d', 0.7, 0.7, 0.75, 0.75, 0.3, 0.3)) + rec(478, pack('<8IH', 9, 100, 600, 600, 1, 1, 1, 1, 0) + text('')) + rec(130))
book = rec(131) + rec(153, pack('<II', 0, 0) + text('')) + rec(143) + rec(156, pack('<II', 0, 1) + text('rId1') + text('Loans')) + rec(144) + rec(132)

files = ooxml('xl/workbook.bin', 'Tool loan list', {}, {
    'xl/workbook.bin': book, 'xl/worksheets/sheet1.bin': sheet, 'xl/styles.bin': styles,
    'xl/sharedStrings.bin': rec(159, pack('<II', len(strings), len(strings))) + b''.join(rec(19, b'\0' + text(s)) for s in strings) + rec(160),
    'xl/_rels/workbook.bin.rels': rels(('rId1', 'worksheet', 'worksheets/sheet1.bin'), ('rId2', 'styles', 'styles.bin'), ('rId3', 'sharedStrings', 'sharedStrings.bin'))})
ms = 'application/vnd.ms-excel.'
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', ''.join(f'<Override PartName="/xl/{n}.bin" ContentType="{ms}{t}"/>' for n, t in (
    ('workbook', 'sheet.binary.macroEnabled.main'), ('worksheets/sheet1', 'worksheet'), ('styles', 'styles'), ('sharedStrings', 'sharedStrings'))) + '</Types>')
save(target('xlsb'), files)
