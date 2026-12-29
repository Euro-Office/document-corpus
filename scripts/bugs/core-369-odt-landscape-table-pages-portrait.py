#!/usr/bin/env python3
"""Report on water levels (ODT): portrait text, a wide table on a landscape page, portrait text again."""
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


MONTHS = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split()
GAUGES = [('Old bridge', 142), ('Weir', 118), ('Harbour', 205), ('Mill pond', 87), ('Lower meadow', 96), ('Sluice gate', 131), ('Boathouse', 164), ('Pumping station', 110)]
SEASON = [22, 25, 31, 18, 6, -4, -12, -17, -9, 3, 12, 19]
rows = [['Gauge', *MONTHS, 'Mean']]
for i, (name, base) in enumerate(GAUGES):
    levels = [base + s + (i * 7 + m * 5) % 9 - 4 for m, s in enumerate(SEASON)]
    rows.append([name, *map(str, levels), f'{sum(levels) / 12:.0f}'])
automatic, levels = table('Levels', [4] + [1.55] * 13, rows)
body = (
    p('Title', 'Water levels of the Sample River in 2025')
    + p('Body', 'Eight gauges measure the water level between the old bridge and the pumping station. The readings are taken every morning at 7:00.',
        'The year started with high water. After the dry summer the levels were at their lowest in August. From October on they rose again in all places.',
        'The next page shows the monthly mean of every gauge in centimetres.')
    + p('ToLandscape', 'Monthly mean levels in centimetres') + levels
    + p('ToPortrait', 'Assessment')
    + p('Body', 'No gauge reached the first warning level of 280 centimetres. The harbour was closest with 236 centimetres in March.',
        'The gauge at the mill pond needs a new sensor. The replacement is planned for May 2026 and costs about 1,400 euros.',
        'Questions about the readings: Bob Example, rivers@example.org'))
automatic += style('ToLandscape', 'fo:break-before="page"', parent='Head', attrs='style:master-page-name="Landscape"') + style('ToPortrait', 'fo:break-before="page"', parent='Head', attrs='style:master-page-name="Standard"')
named = (style('Title', 'fo:margin-bottom="0.4cm"', 'fo:font-size="20pt" fo:font-weight="bold" fo:color="#1f5f8b"') + style('Head', 'fo:margin-bottom="0.2cm"', 'fo:font-size="14pt" fo:font-weight="bold" fo:color="#1f5f8b"')
         + style('Body', 'fo:margin-top="0.3cm" fo:line-height="120%"') + style('Cell', '', 'fo:font-size="10pt"'))
layouts = page('Portrait') + page('Landscape', 'fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape"')
save(target('odt'), odf('text', 'Water levels in 2025', automatic, body, styles(named, layouts, master('Standard', 'Portrait') + master('Landscape', 'Landscape'))))
