#!/usr/bin/env python3
"""Flyer of a hiking week (ODT): the first page has a picture as background, the landscape timetable after it a grey page colour."""
import math, struct, zlib
from office import FONTS, odf, save, target


def png(width, height, pixel):
    """pixel(x, y) -> (r, g, b)"""
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    lines = b''.join(b'\0' + bytes(c for x in range(width) for c in pixel(x, y)) for y in range(height))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(lines, 9)) + chunk(b'IEND', b'')


def hills(x, y):
    """Bright sky above three rows of green hills"""
    row = sum(y > base + size * math.sin((x + shift) / length) for base, size, shift, length in ((205, 14, 0, 30), (232, 10, 50, 22), (258, 8, 10, 40)))
    return ((225 + y // 12, 240, 250), (190, 215, 170), (165, 200, 140), (140, 182, 115))[row]


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


DAYS = [('Monday', 'Mill valley', '9 km', '180 m', '9:30, bus stop Mill Lane'), ('Tuesday', 'Two lakes', '13 km', '240 m', '9:00, railway station'),
        ('Wednesday', 'Forest walk for families', '5 km', '60 m', '10:30, car park at the forest'), ('Thursday', 'Ridge path', '17 km', '620 m', '8:30, railway station'),
        ('Friday', 'Evening walk with lanterns', '4 km', '40 m', '19:00, town hall')]
row = lambda name, cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(name, c)}</table:table-cell>' for c in cells) + '</table:table-row>'
body = (
    p('First', 'Hiking week') + p('Subtitle', '4 to 8 May 2026 around Sampletown')
    + p('Text', 'Five guided walks through valleys, along lakes and up to the ridge. Our guides know the paths and the stories that belong to them.',
        'Each walk costs 6 euros, children under 14 walk for free. You do not need to book. Wear sturdy shoes and bring something to eat and to drink.',
        'The timetable is on the next page. If there is a storm warning, the walk of that day is cancelled. Call 01632 960 222 from 7:00 to be sure.',
        'hiking@example.org')
    + p('Wide', 'Timetable of the hiking week')
    + '<table:table table:name="Timetable" table:style-name="Table"><table:table-column table:style-name="Narrow"/><table:table-column table:style-name="Broad"/>'
    '<table:table-column table:style-name="Narrow" table:number-columns-repeated="2"/><table:table-column table:style-name="Broad"/>'
    + row('Head', ('Day', 'Walk', 'Length', 'Climb', 'Start')) + ''.join(row('Value', d) for d in DAYS) + '</table:table>'
    + p('Text', 'All walks end where they start. Dogs are welcome on a lead, except on Wednesday.'))


def style(name, para='', text='', more='', parent='Standard'):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {more}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


automatic = (
    style('First', '', '', 'style:master-page-name="Standard"', 'Title') + style('Wide', '', '', 'style:master-page-name="Landscape"', 'Subtitle')
    + '<style:style style:name="Table" style:family="table"><style:table-properties style:width="25cm" fo:margin-top="0.6cm" fo:margin-bottom="0.6cm" table:align="left"/></style:style>'
    '<style:style style:name="Narrow" style:family="table-column"><style:table-column-properties style:column-width="3.4cm"/></style:style>'
    '<style:style style:name="Broad" style:family="table-column"><style:table-column-properties style:column-width="7.4cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.2cm" fo:border="0.5pt solid #5b7a45" fo:background-color="#ffffff"/></style:style>')
# The first page style has a picture and no page colour at all, the second one a page colour
fill = 'draw:fill="bitmap" draw:fill-image-name="Hills" style:repeat="stretch"'
styles = (
    FONTS + '<office:styles><draw:fill-image draw:name="Hills" xlink:href="Pictures/hills.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
    '<style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', 'fo:margin-top="1.5cm"', 'fo:font-size="40pt" fo:font-weight="bold" fo:color="#35591f"')
    + style('Subtitle', 'fo:margin-top="0.2cm" fo:margin-bottom="0.8cm"', 'fo:font-size="18pt" fo:color="#35591f"')
    + style('Text', 'fo:margin-top="0.4cm" fo:line-height="130%"', 'fo:font-size="13pt"') + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles>'
    f'<style:page-layout style:name="Portrait"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2.5cm" {fill}/></style:page-layout>'
    '<style:page-layout style:name="Wide"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape" fo:margin="2.3cm" '
    'fo:background-color="#d9d9d9" draw:fill="solid" draw:fill-color="#d9d9d9"/></style:page-layout>'
    f'<style:style style:name="Picture" style:family="drawing-page"><style:drawing-page-properties draw:background-size="full" {fill}/></style:style>'
    '<style:style style:name="Grey" style:family="drawing-page"><style:drawing-page-properties draw:background-size="full" draw:fill="solid" draw:fill-color="#d9d9d9"/></style:style></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Portrait" draw:style-name="Picture"/>'
    '<style:master-page style:name="Landscape" style:page-layout-name="Wide" draw:style-name="Grey"/></office:master-styles>')

files = odf('text', 'Hiking week 2026', automatic, body, styles)
files['Pictures/hills.png'] = png(210, 297, hills)
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace(
    '</manifest:manifest>', '<manifest:file-entry manifest:full-path="Pictures/hills.png" manifest:media-type="image/png"/></manifest:manifest>')
save(target('odt'), files)
