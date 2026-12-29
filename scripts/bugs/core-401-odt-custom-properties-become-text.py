#!/usr/bin/env python3
"""Inspection record of a playground (ODT) with custom document properties: text, number, yes/no and date."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def table(name, widths, rows):
    """First row is the head. Returns the automatic styles and the table"""
    cell = '<style:style style:name="{}.{}" style:family="table-cell"><style:table-cell-properties fo:padding="0.12cm" fo:border="0.5pt solid #8a9ba8" {}/></style:style>'
    auto = f'<style:style style:name="{name}" style:family="table"><style:table-properties style:width="{sum(widths)}cm" fo:margin-top="0.4cm" table:align="left"/></style:style>'
    auto += ''.join(f'<style:style style:name="{name}.{i}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for i, w in enumerate(widths))
    auto += cell.format(name, 'Cell', '') + cell.format(name, 'Head', 'fo:background-color="#dfe8ec"') + style(f'{name}.Label', '', 'fo:font-weight="bold"')
    xml = f'<table:table table:name="{name}" table:style-name="{name}">' + ''.join(f'<table:table-column table:style-name="{name}.{i}"/>' for i in range(len(widths)))
    for n, row in enumerate(rows):
        xml += '<table:table-row>' + ''.join(f'<table:table-cell table:style-name="{name}.{"Cell" if n else "Head"}" office:value-type="string">'
                                             f'{p("Standard" if n else f"{name}.Label", c)}</table:table-cell>' for c in row) + '</table:table-row>'
    return auto, xml + '</table:table>'


def page(name, attrs='', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" '
            f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" {attrs}/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters, defaults=''):
    return (FONTS + f'<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties {defaults}/><style:text-properties style:font-name="Liberation Sans" '
            'fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


PROPERTIES = [('Site', 'string', 'Mill Lane playground'), ('Equipment count', 'float', '7'), ('Fall height in metres', 'float', '2.35'), ('Released', 'boolean', 'true'), ('Next inspection', 'date', '2026-07-15')]
automatic, checks = table('Checks', [5.5, 7, 3.5], [
    ('Equipment', 'Finding', 'Result'), ('Swing, two seats', 'Chains and bearings without wear', 'passed'), ('Slide', 'Surface clean, no cracks', 'passed'),
    ('Climbing frame', 'Two loose screws tightened on site', 'passed'), ('Seesaw', 'Rubber buffer worn, replace by June', 'passed'), ('Sandpit', 'Sand changed in November', 'passed'),
    ('Spring rider', 'Handle replaced', 'passed'), ('Balance beam', 'No remarks', 'passed')])
body = (
    p('Title', 'Inspection record: Mill Lane playground') + p('Body', 'Inspected on 15 January 2026 by Carol Example, Example Playground Services.') + checks
    + p('Body', 'All seven pieces of equipment can be used. The highest fall height is 2.35 metres, the wood chips below the climbing frame are 32 cm deep.',
        'The next main inspection is due on 15 July 2026. A visual check once a week is enough until then.', 'Signed: Carol Example, Sampletown'))
named = style('Title', '', 'fo:font-size="19pt" fo:font-weight="bold" fo:color="#2d6a3e"') + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"')
files = odf('text', 'Inspection record: Mill Lane playground', automatic, body, styles(named, page('Page'), master('Standard', 'Page')))
files['meta.xml'] = files['meta.xml'].replace('</office:meta>', ''.join(
    f'<meta:user-defined meta:name="{n}" meta:value-type="{t}">{v}</meta:user-defined>' for n, t, v in PROPERTIES) + '</office:meta>')
save(target('odt'), files)
