#!/usr/bin/env python3
"""Rehearsal plan of a choir (ODT). Its columns are set with tab characters and the default tab distance of 1.251 cm."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, attrs='', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" '
            f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" {attrs}/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters, defaults=''):
    return (FONTS + f'<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties {defaults}/><style:text-properties style:font-name="Liberation Sans" '
            'fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


PLAN = [('6 February', '19:00', 'Music room', 'Everybody, first reading'), ('13 February', '19:00', 'Music room', 'Sopranos and altos'), ('20 February', '19:00', 'Music room', 'Tenors and basses'),
        ('27 February', '18:30', 'Main hall', 'Everybody with piano'), ('6 March', '18:30', 'Main hall', 'Everybody with piano'), ('14 March', '10:00', 'Main hall', 'Rehearsal day, bring lunch'),
        ('20 March', '18:00', 'Main hall', 'Dress rehearsal'), ('21 March', '19:30', 'Main hall', 'Concert')]
TAB = '<text:tab/>'
rows = [(TAB * 2).join(line) for line in PLAN]
body = (
    p('Title', 'Rehearsal plan, spring 2026')
    + p('Body', 'Our spring concert is on 21 March. Please keep these evenings free and tell Bob Example early if you cannot come.')
    + p('Head', f'Date{TAB * 3}Time{TAB * 2}Room{TAB * 3}Who') + p('Row', *rows)
    + p('Body', 'Please bring a pencil and your own copy of the music. Water is fine in both rooms, coffee only in the corridor.',
        'The main hall opens 30 minutes before each rehearsal. The entrance is on the side of the car park.',
        'Bob Example, choir of the Sampletown evening school, choir@example.org'))
named = (style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#5b3a70"') + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"')
         + style('Head', 'fo:margin-top="0.6cm"', 'fo:font-weight="bold"') + style('Row', 'fo:margin-top="0.15cm"'))
save(target('odt'), odf('text', 'Rehearsal plan, spring 2026', '', body, styles(named, page('Page'), master('Standard', 'Page'), 'style:tab-stop-distance="1.251cm"')))
