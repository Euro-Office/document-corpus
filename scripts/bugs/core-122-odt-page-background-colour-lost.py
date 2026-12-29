#!/usr/bin/env python3
"""Lunch menu (ODT) on a cream-coloured page. The colour belongs to the page style "Menu", not to the default page style."""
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


DAYS = [('Monday', 'Pumpkin soup with bread', 'Pasta with tomato sauce', '7.50'), ('Tuesday', 'Green salad', 'Potato gratin with leek', '8.20'),
        ('Wednesday', 'Carrot soup', 'Fish with rice and spinach', '9.40'), ('Thursday', 'Beetroot salad', 'Vegetable curry', '7.90'), ('Friday', 'Tomato soup', 'Pancakes with apple sauce', '6.80')]
body = '<text:p text:style-name="First">Lunch at the Example Canteen</text:p>' + p('Under', '19 to 23 January 2026, served from 11:30 to 14:00')
for day, starter, main, price in DAYS:
    body += p('Day', day) + p('Dish', starter, f'{main}, {price} euros')
body += p('Under', 'All dishes are available as a small portion for 2 euros less.', 'Ask us about allergens. We are happy to help.')
centre = 'fo:text-align="center"'
automatic = '<style:style style:name="First" style:family="paragraph" style:parent-style-name="Title" style:master-page-name="Menu"/>'
named = (style('Title', centre, 'fo:font-size="26pt" fo:font-weight="bold" fo:color="#7a4a1e"') + style('Under', f'{centre} fo:margin-top="0.6cm"', 'fo:font-style="italic"')
         + style('Day', f'{centre} fo:margin-top="1cm"', 'fo:font-size="15pt" fo:font-weight="bold" fo:color="#7a4a1e"') + style('Dish', f'{centre} fo:margin-top="0.2cm"', 'fo:font-size="12pt"'))
save(target('odt'), odf('text', 'Lunch menu', automatic, body, styles(
    named, page('Page') + page('MenuPage', 'fo:background-color="#fbf0d9"'), master('Standard', 'Page') + master('Menu', 'MenuPage'))))
