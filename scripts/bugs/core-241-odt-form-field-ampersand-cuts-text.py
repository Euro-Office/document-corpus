#!/usr/bin/env python3
"""Application for a market stall (ODT). Input fields and a drop-down list hold texts with an ampersand."""
from office import FONTS, escape, odf, save, target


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


def entry(value, hint):
    return f'<text:text-input text:description="{escape(hint)}">{escape(value)}</text:text-input>'


def choice(name, value, *labels):
    items = ''.join(f'<text:label text:value="{escape(t)}"' + (' text:current-selected="true"' if t == value else '') + '/>' for t in labels)
    return f'<text:drop-down text:name="{name}">{items}{escape(value)}</text:drop-down>'


body = (
    p('Title', 'Application for a stall at the spring market')
    + p('Body', 'The spring market takes place on 25 and 26 April 2026 on the town square of Sampletown. Please fill in the fields and return the form by 27 February.')
    + p('Head', 'Your business')
    + p('Line', f'Name: {entry("Example & Daughters", "Name of the business")} (as it will appear in the programme)',
        f'Contact person: {entry("Alice Example", "First and last name")}, phone {entry("01632 960 145", "Phone number")}',
        f'We sell: {choice("Goods", "Bread & cakes", "Bread & cakes", "Cheese & sausages", "Plants & seeds", "Pottery")}, all from our own production')
    + p('Head', 'Your stall')
    + p('Line', f'Length of the stall: {entry("4 metres", "Length")}, with roof', f'Electricity: {entry("one socket for the till & lights", "What do you need power for?")}, 230 volts',
        f'We arrive on {entry("Friday evening", "Day and time")} with a van')
    + p('Head', 'Fees')
    + p('Body', 'The fee is 18 euros per metre and day. Electricity costs 10 euros per day. You get the bill together with the confirmation in the middle of March.')
    + p('Body', 'Questions? Call the market office on 01632 960 100 or write to market@example.org.'))
named = (style('Title', '', 'fo:font-size="19pt" fo:font-weight="bold" fo:color="#8a4b12"') + style('Head', 'fo:margin-top="0.8cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"') + style('Line', 'fo:margin-top="0.35cm"'))
save(target('odt'), odf('text', 'Application for a market stall', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
