#!/usr/bin/env python3
"""Notice of an allotment club (ODT) with a plan of the plots; the picture has a title and a description for screen readers."""
import struct, zlib
from office import FONTS, odf, save, target


def png(width, height, pixel):
    """pixel(x, y) -> (r, g, b)"""
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    lines = b''.join(b'\0' + bytes(c for x in range(width) for c in pixel(x, y)) for y in range(height))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(lines, 9)) + chunk(b'IEND', b'')


def plan(x, y):
    """Three by two plots with paths between them, a pond on the right, one plot marked in orange"""
    if x < 4 or y < 4 or x >= 476 or y >= 236:
        return 70, 70, 70
    if (x - 410) ** 2 + (y - 120) ** 2 * 0.4 < 1900:
        return 120, 175, 215
    col, row = x // 110, y // 120
    if col < 3 and 14 < x % 110 < 104 and 14 < y % 120 < 106:
        return (235, 150, 60) if (col, row) == (1, 1) else ((150, 190, 110) if y % 10 < 6 else (125, 168, 90))
    return 226, 214, 190


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


picture = (
    '<draw:frame draw:style-name="Picture" draw:name="Plan" text:anchor-type="as-char" svg:width="14cm" svg:height="7cm" draw:z-index="0">'
    '<draw:image xlink:href="Pictures/plan.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="image/png"/>'
    '<svg:title>Plan of the garden: paths &amp; plots</svg:title>'
    '<svg:desc>Six plots in two rows of three. The middle plot in the lower row is orange, it is free from March. The pond is on the right.</svg:desc></draw:frame>')
body = (
    p('Title', 'A plot is free from March') + p('Body', 'Dear members,', 'the family on plot 5 is moving away, so their plot can be taken over on 1 March 2026. It is marked in orange on the plan:')
    + p('Centred', picture)
    + p('Body', 'The plot has 180 square metres, a shed built in 2019, two apple trees and a rain barrel. The rent is 145 euros a year, water is included.',
        'Everybody on the waiting list can visit the plot on Saturday, 24 January, from 10:00 to 12:00. Please bring rubber boots, the path along the pond is wet.',
        'If you are interested, write to garden@example.org by 31 January. If more than one member wants the plot, we draw lots at the meeting on 5 February.',
        'Alice Example, garden committee'))
automatic = ('<style:style style:name="Picture" style:family="graphic"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline" '
             'fo:border="none" draw:stroke="none" draw:fill="none"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#4d6b2c"') + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"')
    + style('Centred', 'fo:margin-top="0.5cm" fo:text-align="center"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

files = odf('text', 'A plot is free from March', automatic, body, styles)
files['Pictures/plan.png'] = png(480, 240, plan)
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace(
    '</manifest:manifest>', '<manifest:file-entry manifest:full-path="Pictures/plan.png" manifest:media-type="image/png"/></manifest:manifest>')
save(target('odt'), files)
