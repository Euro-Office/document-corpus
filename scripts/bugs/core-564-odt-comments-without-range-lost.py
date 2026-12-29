#!/usr/bin/env python3
"""Draft programme of a street fair (ODT) with reviewer comments that sit at a point and do not mark any text."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def comment(author, initials, minute, text):
    """What Writer stores when a comment is inserted without a selection: no name and no end mark"""
    return (f'<office:annotation><dc:creator>{author}</dc:creator><dc:date>2026-01-15T09:{minute}:00</dc:date>'
            f'<meta:creator-initials>{initials}</meta:creator-initials><text:p>{text}</text:p></office:annotation>')


PROGRAMME = [('10:00', 'Opening with the brass band', 'Main stage'), ('11:00', 'Puppet theatre', 'School yard'),
             ('12:30', 'Soup and bread for everyone', 'Long table, Mill Lane'),
             ('14:00', 'Bicycle repair workshop' + comment('Bob Example', 'BE', '20', 'The workshop needs a power socket. Is there one near the bakery?'), 'In front of the bakery'),
             ('15:30', 'Children\'s race', 'Start at the bridge'), ('17:00', 'Prize draw', 'Main stage')]
row = lambda name, *cells: '<table:table-row>' + ''.join(
    f'<table:table-cell table:style-name="Cell" office:value-type="string">{p(name, c)}</table:table-cell>' for c in cells) + '</table:table-row>'
body = (
    p('Title', 'Street fair in Mill Lane' + comment('Alice Example', 'AE', '05', 'Second draft. Please send your changes by Friday.'))
    + p('Body', 'Saturday, 13 June 2026, 10:00 to 18:00',
        'Mill Lane is closed to cars from 8:00. The stalls can be set up from then on and have to be cleared by 19:30.')
    + '<table:table table:name="Programme" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/><table:table-column table:style-name="Col2"/>'
    + row('Head', 'Time', 'What', 'Where') + ''.join(row('Value', *r) for r in PROGRAMME) + '</table:table>'
    + p('Body', 'If it rains, the puppet theatre moves to the gym and the race is cancelled.' + comment('Carol Example', 'CE', '45', 'The gym is booked until 11:30 on that day.'),
        'We are still looking for helpers for the soup kitchen and for clearing up. Write to fair@example.org.'))
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="16cm" fo:margin-top="0.4cm" table:align="left"/></style:style>'
    '<style:style style:name="Col1" style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:style>'
    '<style:style style:name="Col2" style:family="table-column"><style:table-column-properties style:column-width="6.5cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #b08d57"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#8a4b08"') + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"')
    + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', 'Street fair in Mill Lane: draft programme', automatic, body, styles))
