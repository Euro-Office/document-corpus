#!/usr/bin/env python3
"""Inventory of a workshop (ODT) created by one person and last saved by another; the dates have no time zone, as Writer stores them."""
import re
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


TOOLS = [('Cordless drill', '4', 'Cupboard A', 'Two batteries each'), ('Jigsaw', '2', 'Cupboard A', 'Blades in the drawer below'), ('Belt sander', '1', 'Shelf 3', 'Dust bag is torn'),
         ('Clamp, 60 cm', '12', 'Wall', ''), ('Spirit level', '3', 'Wall', ''), ('Safety glasses', '10', 'Box at the door', 'Clean after use'), ('Workbench', '5', 'Room', 'Number 4 wobbles')]
row = lambda name, cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(name, c)}</table:table-cell>' for c in cells) + '</table:table-row>'
body = (
    p('Title', 'Inventory of the wood workshop') + p('Body', 'Youth centre Sampletown, basement. Counted on 12 January 2026 by Alice Example, checked by Bob Example.')
    + '<table:table table:name="Tools" table:style-name="Table"><table:table-column table:style-name="Broad"/><table:table-column table:style-name="Narrow"/>'
    '<table:table-column table:style-name="Broad"/><table:table-column table:style-name="Broad"/>'
    + row('Head', ('Tool', 'Number', 'Place', 'Remark')) + ''.join(row('Value', t) for t in TOOLS) + '</table:table>'
    + p('Body', 'Compared with last year one cordless drill and two clamps are missing. A new dust bag for the sander is ordered.', 'Next count: January 2027. Please report damaged tools to workshop@example.org.'))
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" fo:margin-top="0.5cm" fo:margin-bottom="0.3cm" table:align="left"/></style:style>'
    '<style:style style:name="Narrow" style:family="table-column"><style:table-column-properties style:column-width="2.5cm"/></style:style>'
    '<style:style style:name="Broad" style:family="table-column"><style:table-column-properties style:column-width="4.5cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #8d6e4b"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#6b4a26"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"')
    + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

files = odf('text', 'Inventory of the wood workshop', automatic, body, styles)
for old, new in (('<dc:creator>[^<]*', '<dc:creator>Bob Example'), ('<meta:creation-date>[^<]*', '<meta:creation-date>2026-01-12T14:05:31.482915200'),
                 ('<dc:date>[^<]*', '<dc:date>2026-01-15T09:00:12.730441900')):
    files['meta.xml'] = re.sub(old, new, files['meta.xml'])
save(target('odt'), files)
