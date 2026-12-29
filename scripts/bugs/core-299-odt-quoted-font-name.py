#!/usr/bin/env python3
"""Sheet with network settings (ODT) whose addresses use a fixed-width font set as direct formatting, name in quotes."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def table(name, widths, rows):
    """First row is the head. Returns the automatic styles and the table"""
    auto = f'<style:style style:name="{name}" style:family="table"><style:table-properties style:width="{sum(widths)}cm" fo:margin-top="0.3cm" fo:margin-bottom="0.3cm" table:align="left"/></style:style>'
    auto += ''.join(f'<style:style style:name="{name}.{i}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for i, w in enumerate(widths))
    auto += (f'<style:style style:name="{name}.Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d"/></style:style>'
             f'<style:style style:name="{name}.Head" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #7f8c8d" fo:background-color="#dfe8ec"/></style:style>')
    auto += style(f'{name}.Label', '', 'fo:font-weight="bold"', 'Cell')
    xml = f'<table:table table:name="{name}" table:style-name="{name}">' + ''.join(f'<table:table-column table:style-name="{name}.{i}"/>' for i in range(len(widths)))
    for n, row in enumerate(rows):
        xml += '<table:table-row>' + ''.join(f'<table:table-cell table:style-name="{name}.{"Cell" if n else "Head"}" office:value-type="string">'
                                             f'{p("Cell" if n else f"{name}.Label", c)}</table:table-cell>' for c in row) + '</table:table-row>'
    return auto, xml + '</table:table>'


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



def code(text):
    return f'<text:span text:style-name="Code">{text}</text:span>'


automatic, settings = table('Settings', [6, 10], [
    ('Setting', 'Value'), ('Network name', code('sampletown-guest')), ('Address of the printer', code('192.0.2.41')), ('Address of the file server', code('files.example.org')),
    ('Gateway', code('192.0.2.1')), ('Name server', code('192.0.2.53')), ('Serial number of the router', code('RT-0O1lI-88412-7'))])
body = (
    p('Title', 'Network settings for the meeting rooms') + p('Body', 'These settings are for the rooms on the second floor. Laptops of the staff get them automatically.') + settings
    + p('Head', 'Check the connection') + p('Body', 'Open a terminal and type the following command:') + p('Block', 'ping -c 3 files.example.org')
    + p('Body', 'The answer should show three lines that look like this:')
    + p('Block', '64 bytes from 192.0.2.40: icmp_seq=1 ttl=64 time=0.8 ms', '64 bytes from 192.0.2.40: icmp_seq=2 ttl=64 time=0.7 ms', '64 bytes from 192.0.2.40: icmp_seq=3 ttl=64 time=0.9 ms')
    + p('Body', 'If there is no answer, check the cable first. Then call the help desk at 01632 960 120.'))
mono = 'fo:font-family="\'DejaVu Sans Mono\'" fo:font-size="9.5pt"'
automatic += f'<style:style style:name="Code" style:family="text"><style:text-properties {mono}/></style:style>' + style('Block', 'fo:margin-left="0.8cm" fo:background-color="#eef2f4"', mono)
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="19pt" fo:font-weight="bold" fo:color="#34495e"') + style('Head', 'fo:margin-top="0.5cm"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#34495e"')
         + style('Body', 'fo:margin-top="0.3cm" fo:margin-bottom="0.2cm"') + style('Cell'))
save(target('odt'), odf('text', 'Network settings for the meeting rooms', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
