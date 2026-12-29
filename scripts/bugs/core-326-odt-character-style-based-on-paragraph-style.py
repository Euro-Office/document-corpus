#!/usr/bin/env python3
"""Plant care sheet (ODT) with a character style for plant names that has no parent style."""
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


PLANTS = [('Monstera deliciosa', 'once a week', 'bright, no direct sun'), ('Ficus elastica', 'every ten days', 'bright'), ('Sansevieria trifasciata', 'every three weeks', 'any place'),
          ('Spathiphyllum wallisii', 'twice a week', 'half shade'), ('Chlorophytum comosum', 'once a week', 'bright')]


def plant(name):
    return f'<text:span text:style-name="Plant_20_name">{name}</text:span>'


automatic, care = table('Care', [6, 4.5, 5.5], [('Plant', 'Water', 'Light')] + [(plant(n), w, l) for n, w, l in PLANTS])
body = (
    p('Title', 'Plants in the office') + p('Body', 'This sheet hangs next to the watering cans. The person on kitchen duty also looks after the plants.') + care
    + p('Body', f'{plant("Monstera deliciosa")} and {plant("Ficus elastica")} like to have the dust wiped off their leaves once a month.',
        f'Do not water {plant("Sansevieria trifasciata")} from above. Water between the leaves makes them rot.',
        f'{plant("Spathiphyllum wallisii")} lets its leaves hang when it is thirsty. It recovers within an hour after watering.',
        'Fertiliser is in the cupboard under the sink. Use half a cap for a full can, from April to September only.'))
# The character style is the point of this file: no style:parent-style-name
named = (style('Title', 'fo:margin-bottom="0.3cm"', 'fo:font-size="22pt" fo:font-weight="bold" fo:color="#2d6a4f"') + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Cell')
         + '<style:style style:name="Plant_20_name" style:display-name="Plant name" style:family="text"><style:text-properties fo:font-style="italic" fo:color="#2d6a4f"/></style:style>')
save(target('odt'), odf('text', 'Plants in the office', automatic, body, styles(named, page('Page'), master('Standard', 'Page'))))
