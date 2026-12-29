#!/usr/bin/env python3
"""Memo to caretakers (ODT) that contains the notice for the front doors as an embedded text document."""
import struct
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, size='fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait"', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties {size} fo:margin-top="2cm" fo:margin-bottom="2cm" '
            f'fo:margin-left="2.5cm" fo:margin-right="2.5cm"/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters):
    return (FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" '
            'fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


WIDTH, HEIGHT = 7370, 3400  # twips, 13 x 6 cm
HEAD = 'Water supply interrupted'
LINES = ['On Thursday 12 February the water is turned off', 'from 8:00 to 12:00. The water pipe in the cellar', 'gets a new valve.', 'Please fill a bucket or a few bottles before.']


def record(code, *words, tail=b''):
    data = struct.pack(f'<H{len(words)}h', code, *words) + tail + b'\0' * (len(tail) % 2)
    return struct.pack('<I', len(data) // 2 + 2) + data


def notice_picture():
    """Windows metafile that shows the embedded notice: a frame and five lines of text"""
    def font(height, weight):
        return record(0x02fb, -height, 0, 0, 0, weight, 0, 0, 0, 0x2200, tail=b'Liberation Sans'.ljust(32, b'\0'))

    def text(x, y, string):
        raw = string.encode()
        return record(0x0521, len(raw), tail=raw + b'\0' * (len(raw) % 2) + struct.pack('<hh', y, x))
    records = [record(0x020b, 0, 0), record(0x020c, HEIGHT, WIDTH), record(0x0102, 1), record(0x02fa, 0, 30, 0, 0x3e2c, 0x50), font(400, 400), font(260, 400),
               record(0x012d, 0), record(0x041b, HEIGHT - 20, WIDTH - 20, 20, 20), record(0x0209, 0x3e2c, 0x50), record(0x012d, 1), text(400, 350, HEAD),
               record(0x012d, 2)] + [text(400, 1100 + i * 420, line) for i, line in enumerate(LINES)] + [record(0)]
    data = b''.join(records)
    head = struct.pack('<IH4hHI', 0x9ac6cdd7, 0, 0, 0, WIDTH, HEIGHT, 1440, 0)
    checksum = 0
    for word in struct.unpack('<10H', head):
        checksum ^= word
    return head + struct.pack('<H', checksum) + struct.pack('<HHHIHIH', 1, 9, 0x300, 9 + len(data) // 2, 3, max(map(len, records)) // 2, 0) + data


named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#2c3e50"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="125%"')
         + style('Object', 'fo:margin-top="0.5cm" fo:margin-bottom="0.4cm" fo:text-align="center"'))
notice = odf('text', HEAD, '', p('Title', HEAD) + p('Body', ' '.join(LINES)),
             styles(named, page('Page', 'fo:page-width="13cm" fo:page-height="6cm"').replace('fo:margin-top="2cm" fo:margin-bottom="2cm"', 'fo:margin-top="0.6cm" fo:margin-bottom="0.6cm"')
                    .replace('2.5cm', '0.7cm'), master('Standard', 'Page')))
frame = ('<draw:frame draw:name="Notice" text:anchor-type="as-char" svg:width="13cm" svg:height="6cm"><draw:object xlink:href="./Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
         '<draw:image xlink:href="./ObjectReplacements/Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')
body = (
    p('Title', 'Memo: notice for the front doors') + p('Body', 'To: caretakers of the houses 2 to 14 in Garden Street', 'From: Bob Example, building services', 'Date: 2 February 2026')
    + p('Body', 'Please print the following notice and put it up at every front door by Monday 9 February. Double-click it to open and change the text, for example the name of your street.')
    + p('Object', frame)
    + p('Body', 'Ring at the flats on the ground floor as well, some of the people living there do not use the front door. Remove the notices when the water is back.',
        'Call me at 01632 960 158 if the work takes longer than planned.'))
files = odf('text', 'Memo: notice for the front doors', '', body, styles(named, page('Page'), master('Standard', 'Page')))
files |= {f'Object 1/{n}.xml': notice[f'{n}.xml'] for n in ('content', 'styles', 'meta')} | {'ObjectReplacements/Object 1': notice_picture()}
entry = '<manifest:file-entry manifest:full-path="{}" manifest:media-type="{}"/>'
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace(
    '</manifest:manifest>', entry.format('Object 1/', 'application/vnd.oasis.opendocument.text') + ''.join(entry.format(f'Object 1/{n}.xml', 'text/xml') for n in ('content', 'styles', 'meta'))
    + entry.format('ObjectReplacements/Object 1', 'image/x-wmf') + '</manifest:manifest>')
save(target('odt'), files)
