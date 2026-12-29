#!/usr/bin/env python3
"""Noise measurement report (ODT) with table captions made of a label, a number field and a text."""
from office import FONTS, odf, save, target


def p(style, text):
    return f'<text:p text:style-name="{style}">{text}</text:p>'


def caption(number, text):
    """"Table 1: ..." as Writer stores it: the label is plain text, the number is a sequence field"""
    return p('Caption', f'Table <text:sequence text:ref-name="refTable{number - 1}" text:name="Table" text:formula="ooow:Table+1" '
             f'style:num-format="1">{number}</text:sequence>: {text}')


def table(name, *rows):
    out = f'<table:table table:name="{name}" table:style-name="Table"><table:table-column table:number-columns-repeated="{len(rows[0])}"/>'
    for i, row in enumerate(rows):
        out += '<table:table-row>' + ''.join(
            f'<table:table-cell table:style-name="{"Cell" if i else "HeadCell"}" office:value-type="string">{p("Value" if i else "Head", c)}</table:table-cell>'
            for c in row) + '</table:table-row>'
    return out + '</table:table>'


body = (
    '<text:sequence-decls><text:sequence-decl text:display-outline-level="0" text:name="Table"/></text:sequence-decls>'
    + p('Title', 'Noise measurements at the school crossing') + p('Subtitle', 'Example Acoustics, report 26-014, 15 January 2026')
    + p('Body', 'The town of Sampletown asked for a comparison of the noise level before and after the new road surface was laid in Mill Lane. '
        'We measured at three points on two school days, each time from 7:00 to 17:00 and in dry weather.')
    + caption(1, 'Measuring points') + table('Points', ('Point', 'Position', 'Distance to the road'), ('A', 'School gate', '4 m'),
                                              ('B', 'Playground, east fence', '18 m'), ('C', 'Classroom 2.04, window open', '31 m'))
    + p('Body', 'The microphones stood 1.5 m above the ground, at point C 1 m in front of the window. All values are averages in dB(A).')
    + caption(2, 'Average level before and after the work') + table(
        'Levels', ('Point', 'Before, 14 October', 'After, 9 December', 'Change'), ('A', '68.4', '64.9', '-3.5'), ('B', '61.2', '58.3', '-2.9'), ('C', '54.7', '52.6', '-2.1'))
    + p('Body', 'The level went down at every point. The change is largest at the school gate, where tyre noise is the main source.')
    + caption(3, 'Vehicles counted per hour') + table(
        'Traffic', ('Time', 'Before', 'After'), ('7:00 to 9:00', '412', '405'), ('9:00 to 13:00', '236', '241'), ('13:00 to 17:00', '318', '322'))
    + p('Body', 'Traffic was nearly the same on both days, so the lower level comes from the new surface. We suggest a third measurement after one winter.'))

box = 'fo:padding="0.12cm" fo:border="0.5pt solid #8a9aa5"'
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" table:align="left"/></style:style>'
    f'<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties {box}/></style:style>'
    f'<style:style style:name="HeadCell" style:family="table-cell"><style:table-cell-properties {box} fo:background-color="#dde7ec"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#24506b"') + style('Subtitle', 'fo:margin-bottom="0.4cm"', 'fo:color="#555555"')
    + style('Body', 'fo:margin-top="0.35cm" fo:line-height="120%"') + style('Caption', 'fo:margin-top="0.5cm" fo:margin-bottom="0.15cm" fo:keep-with-next="always"', 'fo:font-style="italic"')
    + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Noise measurements at the school crossing', automatic, body, styles))
