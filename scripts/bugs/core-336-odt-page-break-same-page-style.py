#!/usr/bin/env python3
"""Recipe cards of a canteen (ODT): the title style names the page style, so every recipe starts on a new page."""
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


RECIPES = [
    ('Carrot soup', 'Serves 40, 50 minutes', [('Carrots', '6 kg'), ('Onions', '1.5 kg'), ('Vegetable stock', '8 l'), ('Cream', '1 l'), ('Ginger', '120 g')],
     'Chop the onions and fry them until they are soft. Add the carrots in slices and the stock. Cook for 30 minutes and blend. Stir in the cream and the grated ginger just before serving.'),
    ('Potato salad', 'Serves 40, 90 minutes', [('Potatoes', '8 kg'), ('Cucumbers', '2 kg'), ('Mustard', '250 g'), ('Oil', '0.6 l'), ('Vinegar', '0.4 l')],
     'Boil the potatoes in their skins, peel them while they are warm and cut them into slices. Mix mustard, oil and vinegar with half a litre of hot water. '
     'Pour it over the potatoes and leave to rest for an hour. Add the cucumbers at the end.')]
automatic = body = ''
for n, (name, serves, items, text) in enumerate(RECIPES):
    auto, ingredients = table(f'Ingredients{n}', [7, 4], [('Ingredient', 'Amount')] + items)
    automatic += auto
    body += p('Recipe', name) + p('Body', serves) + ingredients + p('Body', text)
# Nothing but the page style name asks for the new page: no fo:break-before, and it is the page style already in use
named = (style('Recipe', 'fo:margin-bottom="0.2cm"', 'fo:font-size="24pt" fo:font-weight="bold" fo:color="#b5541c"', attrs='style:master-page-name="Standard"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="130%"') + style('Cell'))
save(target('odt'), odf('text', 'Recipe cards', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
