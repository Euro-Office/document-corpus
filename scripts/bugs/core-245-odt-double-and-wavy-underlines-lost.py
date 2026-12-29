#!/usr/bin/env python3
"""Worksheet of a language course (ODT) with an account at the end: wavy underlines mark mistakes, double underlines mark totals."""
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


def wave(text):
    return f'<text:span text:style-name="Mistake">{text}</text:span>'


def double(text):
    return f'<text:span text:style-name="Sum">{text}</text:span>'


TAB = '<text:tab/>'
body = (
    p('Title', 'English for the office, lesson 6') + p('Body', 'Name: Dave Example', 'Date: 14 January 2026')
    + p('Head', '1. Correct the letter')
    + p('Body', 'Your teacher has marked five mistakes with a wavy line. Write the correct words above them.')
    + p('Letter', f'Dear Alice, thank you for your {wave("lettre")} of 5 January. We {wave("has")} received the order yesterday. The chairs will be {wave("deliver")} next week. '
        f'If you have any {wave("question")}, please call me. I look forward to {wave("hear")} from you.')
    + p('Head', '2. Read the numbers aloud')
    + p('Body', 'Work in pairs. One of you reads the bill, the other one writes the numbers down.')
    + p('Bill', f'Six chairs{TAB}540.00', f'Two desks{TAB}398.00', f'Delivery{TAB}45.00', f'Total in euros{TAB}{double("983.00")}')
    + p('Head', '3. Homework')
    + p('Body', 'Write a short answer from Alice to Dave. Use at least six words from this lesson and underline them.'))
line = 'style:text-underline-style="{}" style:text-underline-type="{}" style:text-underline-width="auto" style:text-underline-color="{}"'
named = (style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#245a7a"') + style('Head', 'fo:margin-top="0.8cm"', 'fo:font-size="13pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.25cm"') + style('Letter', 'fo:margin-top="0.4cm" fo:margin-left="1cm" fo:margin-right="1cm" fo:line-height="180%"')
         + '<style:style style:name="Bill" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-top="0.25cm" fo:margin-left="1cm">'
         '<style:tab-stops><style:tab-stop style:position="9cm" style:type="right"/></style:tab-stops></style:paragraph-properties></style:style>')
automatic = (f'<style:style style:name="Mistake" style:family="text"><style:text-properties {line.format("wave", "single", "#c0392b")}/></style:style>'
             f'<style:style style:name="Sum" style:family="text"><style:text-properties fo:font-weight="bold" {line.format("solid", "double", "font-color")}/></style:style>')
save(target('odt'), odf('text', 'English for the office, lesson 6', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
