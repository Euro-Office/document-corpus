#!/usr/bin/env python3
"""Neighbourhood newsletter (ODT) with a section of three equal columns."""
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


NEWS = [('Library', 'The library in Mill Lane opens on Saturdays again, from 10:00 to 14:00. New books for children arrived in December. Volunteers read stories aloud at 11:00.'),
        ('Roadworks', 'Station Road is closed between the bakery and the bridge until 27 February. Buses stop in Garden Street during this time. Bicycles can pass.'),
        ('Lost and found', 'A grey scarf, two umbrellas and a set of keys with a blue tag are waiting in the town hall, room 3.'),
        ('Garden waste', 'Branches and leaves are collected on 9 and 23 March. Put them at the kerb by 7:00, in paper bags or tied in bundles.'),
        ('Choir', 'The choir looks for new voices, above all tenors. Rehearsals are on Wednesdays at 19:30 in the parish hall. You do not need to read music.'),
        ('Flea market', 'The flea market takes place on 18 April in the school yard. A table costs 8 euros. Register until 1 April at market@example.org.')]
body = (
    p('Title', 'Sampletown News') + p('Issue', 'January 2026, number 41')
    + p('Body', 'Winter is quiet in our part of town, but there is a lot to plan for spring. Here are the short notices of this month. '
        'The next issue comes out on 20 February, send your notice to news@example.org.')
    + '<text:section text:style-name="Columns" text:name="Notices">' + ''.join(p('Head', head) + p('Notice', text) for head, text in NEWS) + '</text:section>'
    + p('Body', ''))
# Equal columns the way word processors write them: relative widths that add up to 65535
automatic = ('<style:style style:name="Columns" style:family="section"><style:section-properties style:editable="false"><style:columns fo:column-count="3" fo:column-gap="0.8cm">'
             '<style:column style:rel-width="21845*" fo:start-indent="0cm" fo:end-indent="0.4cm"/><style:column style:rel-width="21845*" fo:start-indent="0.4cm" fo:end-indent="0.4cm"/>'
             '<style:column style:rel-width="21845*" fo:start-indent="0.4cm" fo:end-indent="0cm"/></style:columns></style:section-properties></style:style>')
named = (style('Title', '', 'fo:font-size="26pt" fo:font-weight="bold" fo:color="#1b4f72"') + style('Issue', 'fo:border-bottom="1pt solid #1b4f72" fo:padding-bottom="0.1cm"', 'fo:color="#555555"')
         + style('Body', 'fo:margin-top="0.4cm" fo:margin-bottom="0.3cm" fo:line-height="120%"') + style('Head', 'fo:margin-top="0.3cm" fo:keep-with-next="always"', 'fo:font-weight="bold" fo:color="#1b4f72"')
         + style('Notice', '', 'fo:font-size="10pt"'))
save(target('odt'), odf('text', 'Sampletown News, January 2026', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
