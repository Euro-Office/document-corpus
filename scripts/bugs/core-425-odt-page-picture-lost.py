#!/usr/bin/env python3
"""Swimming certificate (ODT) with a picture as page background; the page colour is transparent, as Writer stores it."""
import math, struct, zlib
from office import FONTS, odf, save, target


def png(width, height, pixel):
    """pixel(x, y) -> (r, g, b)"""
    chunk = lambda kind, data: struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))
    lines = b''.join(b'\0' + bytes(c for x in range(width) for c in pixel(x, y)) for y in range(height))
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(lines, 9)) + chunk(b'IEND', b'')


def waves(x, y):
    """Pale page with a blue frame and waves in the lower part"""
    edge = min(x, y, 209 - x, 296 - y)
    if edge in (8, 9, 12):
        return 40, 110, 160
    depth = sum(y > base + 5 * math.sin((x + shift) / 14) for base, shift in ((228, 0), (246, 20), (264, 45)))
    return ((244, 250, 253), (196, 226, 240), (160, 207, 230), (124, 186, 218))[depth] if edge > 12 else (255, 255, 255)


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


body = (
    p('Small', 'Sampletown swimming pool') + p('Title', 'Certificate') + p('Text', 'This is to certify that')
    + p('Name', 'Carol Example')
    + p('Text', 'born on 4 May 2017, passed the test for the<text:line-break/>swimming badge, level 2, on 15 January 2026.')
    + p('Head', 'What Carol did')
    + p('Text', '200 metres in less than 11 minutes', 'Ten metres under water', 'A ring picked up from a depth of two metres', 'A jump from the three metre board', 'Questions about the pool rules')
    + p('Sign', 'Alice Example<text:line-break/>Swimming instructor'))


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


fill = 'draw:fill="bitmap" draw:fill-image-name="Waves" style:repeat="stretch"'
styles = (
    FONTS + '<office:styles><draw:fill-image draw:name="Waves" xlink:href="Pictures/waves.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>'
    '<style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Small', 'fo:margin-top="1cm" fo:text-align="center"', 'fo:font-size="13pt" fo:color="#286ea0"')
    + style('Title', 'fo:margin-top="0.8cm" fo:margin-bottom="1cm" fo:text-align="center"', 'fo:font-size="36pt" fo:font-weight="bold" fo:color="#286ea0"')
    + style('Text', 'fo:margin-top="0.25cm" fo:text-align="center" fo:line-height="130%"', 'fo:font-size="13pt"')
    + style('Name', 'fo:margin-top="0.6cm" fo:margin-bottom="0.5cm" fo:text-align="center"', 'fo:font-size="26pt" fo:font-weight="bold"')
    + style('Head', 'fo:margin-top="1cm" fo:text-align="center"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Sign', 'fo:margin-top="1.6cm" fo:text-align="center"', 'fo:font-style="italic"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    f'fo:margin="2.5cm" fo:background-color="transparent" {fill}/></style:page-layout>'
    f'<style:style style:name="Background" style:family="drawing-page"><style:drawing-page-properties draw:background-size="full" {fill}/></style:style></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page" draw:style-name="Background"/></office:master-styles>')

files = odf('text', 'Swimming certificate', '', body, styles)
files['Pictures/waves.png'] = png(210, 297, waves)
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace(
    '</manifest:manifest>', '<manifest:file-entry manifest:full-path="Pictures/waves.png" manifest:media-type="image/png"/></manifest:manifest>')
save(target('odt'), files)
