#!/usr/bin/env python3
"""Recipe (ODT). The ingredients have a space below them that is left out between two ingredients (contextual spacing)."""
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


body = (
    p('Title', 'Apple cake for the school party') + p('Body', 'Makes one tray with 24 pieces. Preparation 30 minutes, baking 45 minutes.')
    + p('Head', 'Ingredients')
    + p('Ingredient', '1.5 kg apples', '500 g flour', '250 g butter', '200 g sugar', '4 eggs', '150 ml milk', '1 packet of baking powder', '2 teaspoons of cinnamon', '1 pinch of salt')
    + p('Head', 'Topping')
    + p('Ingredient', '100 g almonds, sliced', '50 g butter', '3 tablespoons of sugar')
    + p('Head', 'Method')
    + p('Body', 'Heat the oven to 180 degrees. Peel the apples and cut them into thin slices.', 'Mix butter and sugar until creamy, then add the eggs one by one. Stir in flour, baking powder, salt and milk.',
        'Spread the dough on a tray and press the apples into it. Sprinkle with cinnamon, almonds, sugar and small pieces of butter.', 'Bake for 45 minutes. The cake tastes best on the same day.',
        'Please label the cake with its ingredients and bring it to the school kitchen by 13:00.'))
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="21pt" fo:font-weight="bold" fo:color="#a13d2d"') + style('Head', 'fo:margin-bottom="0.2cm"', 'fo:font-size="14pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-bottom="0.35cm" fo:line-height="120%"') + style('Ingredient', 'fo:margin-left="0.8cm" fo:margin-bottom="0.6cm" style:contextual-spacing="true"'))
save(target('odt'), odf('text', 'Apple cake for the school party', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
