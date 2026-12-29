#!/usr/bin/env python3
"""Word list for travellers (ODS), the Japanese words have their reading as ruby text."""
from office import FONTS, escape, odf, save, target


def cell(value=None, style='Text', formula='', inner=''):
    f = f' table:formula="of:={escape(formula)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}">{inner}</table:table-cell>'
    if isinstance(value, str):
        return f'<table:table-cell table:style-name="{style}"{f} office:value-type="string"><text:p>{escape(value)}</text:p></table:table-cell>'
    return f'<table:table-cell table:style-name="{style}"{f} office:value-type="float" office:value="{value}"><text:p>{value:,}</text:p></table:table-cell>'


def row(*cells, attrs='', style='Row'):
    return f'<table:table-row table:style-name="{style}"{attrs}>' + ''.join(cells) + '</table:table-row>'


def table(name, columns, rows, attrs='', style='Sheet'):
    return (f'<table:table table:name="{escape(name)}" table:style-name="{style}"{attrs} xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">'
            + ''.join(f'<table:table-column table:style-name="Col{c}"/>' for c in columns) + rows + '</table:table>')


HEIGHTS, WIDTHS = {'Row': 0.8}, {'A': 4.5, 'B': 4.5, 'C': 5.5}
WORDS = (('station', '駅', 'えき', ''), ('ticket', '切符', 'きっぷ', ''), ('ticket office', '切符', 'きっぷ', '売り場'), ('hospital', '病院', 'びょういん', ''),
         ('water, please', '水', 'みず', 'をください'), ('exit', '出口', 'でぐち', ''))


def ruby(base, reading):
    return f'<text:ruby><text:ruby-base>{base}</text:ruby-base><text:ruby-text>{reading}</text:ruby-text></text:ruby>'


def word(base, reading, rest):
    return f'<table:table-cell table:style-name="Cell" office:value-type="string"><text:p>{ruby(base, reading)}{rest}</text:p></table:table-cell>'


rows = row(cell('Useful words for the trip', 'Title')) + row(cell()) + row(*(cell(t, 'Head') for t in ('English', 'Japanese', 'Where to use it')))
USE = ('asking the way', 'machine or counter', 'reading signs', 'emergency', 'restaurant', 'reading signs')
rows += ''.join(row(cell(english, 'Cell'), word(*japanese), cell(use, 'Cell')) for (english, *japanese), use in zip(WORDS, USE))
body = table('Words', 'ABC', rows)


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


line = 'fo:border="0.5pt solid #b0b7bc"'
automatic = (
    '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
    + ''.join(f'<style:style style:name="Col{c}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for c, w in WIDTHS.items())
    + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
    + cell_style('Text') + cell_style('Title', '', 'fo:font-size="16pt" fo:font-weight="bold" fo:color="#8a2f2f"')
    + cell_style('Head', f'{line} fo:background-color="#8a2f2f"', 'fo:font-weight="bold" fo:color="#ffffff"')
    + cell_style('Cell', line))
styles = (
    FONTS + '<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="Page">'
    '<style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"/>'
    '<style:header-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-bottom="0.4cm"/></style:header-style>'
    '<style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.4cm"/></style:footer-style></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page"><style:header><text:p>Travel course ' + ruby('旅行', 'りょこう') + '</text:p></style:header>'
    '</style:master-page></office:master-styles>')
save(target('ods'), odf('spreadsheet', 'Word list for travellers', automatic, body, styles))
