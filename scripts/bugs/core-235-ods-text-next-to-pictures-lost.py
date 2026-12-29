#!/usr/bin/env python3
"""Campsite overview (ODS): the cell of each pitch holds its name and one to three small pictures for what it offers."""
from office import FONTS, escape, odf, png, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#606c38', [7.5, 3, 5], {'Row': 0.6, 'Tall': 1.4}
PITCHES = [('Meadow', 'PW', 'from 18 euros', 'Quiet, next to the stream'), ('Forest edge', 'P', 'from 16 euros', 'Shade in the afternoon'), ('Terrace', 'PWT', 'from 24 euros', 'View over the valley'),
           ('Lakeside', 'PW', 'from 27 euros', 'Book early in summer'), ('Tent field', 'W', 'from 9 euros', 'No cars')]
ICONS = {'P': ('Power', (230, 160, 0)), 'W': ('Water', (40, 120, 200)), 'T': ('Toilets', (120, 70, 150))}
QUOTE = {'"': '&quot;'}


def cell(value=None, style='Text', formula='', shown=None, attrs='', more=''):
    """One cell. shown: the displayed text when it is not simply the value, more: markup after the text, such as a picture"""
    attrs += f' table:formula="{escape(formula, QUOTE)}"' if formula else ''
    if value is None:
        return f'<table:table-cell table:style-name="{style}"{attrs}>{more}</table:table-cell>'
    if isinstance(value, str):
        kind = 'office:value-type="string"'
    else:
        kind = f'office:value-type="float" office:value="{value}"'
    text = escape(shown or (value if isinstance(value, str) else f'{value:,}'))
    return f'<table:table-cell table:style-name="{style}"{attrs} {kind}><text:p>{text}</text:p>{more}</table:table-cell>'


def row(*cells, style='Row', attrs=''):
    return f'<table:table-row table:style-name="{style}"{attrs}>' + ''.join(cells or [cell()]) + '</table:table-row>'


def table(name, rows, attrs=''):
    """A sheet with one column per entry in WIDTHS"""
    return (f'<table:table table:name="{escape(name)}" table:style-name="Sheet"{attrs}>'
            + ''.join(f'<table:table-column table:style-name="Col{n}"/>' for n in range(len(WIDTHS))) + rows + '</table:table>')


def cell_style(name, cell='', text='', para='', data=''):
    return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{data}><style:table-cell-properties style:vertical-align="middle" {cell}/>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def automatic(more=''):
    line = 'fo:border="0.5pt solid #b0b7bc"'
    return (
        '<style:style style:name="Sheet" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true"/></style:style>'
        + ''.join(f'<style:style style:name="Col{n}" style:family="table-column"><style:table-column-properties style:column-width="{w}cm"/></style:style>' for n, w in enumerate(WIDTHS))
        + ''.join(f'<style:style style:name="{n}" style:family="table-row"><style:table-row-properties style:row-height="{h}cm" style:use-optimal-row-height="false"/></style:style>' for n, h in HEIGHTS.items())
        + '<number:number-style style:name="Number"><number:number number:decimal-places="0" number:min-decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
        + cell_style('Text') + cell_style('Title', '', f'fo:font-size="16pt" fo:font-weight="bold" fo:color="{COLOUR}"')
        + cell_style('Head', f'{line} fo:background-color="{COLOUR}"', 'fo:font-weight="bold" fo:color="#ffffff"')
        + cell_style('Cell', f'{line} fo:wrap-option="wrap"') + cell_style('Num', line, data=' style:data-style-name="Number"')
        + cell_style('Sum', f'{line} fo:background-color="#e8edf0"', 'fo:font-weight="bold"', data=' style:data-style-name="Number"') + more)


def styles(page=PORTRAIT, header='<style:header-style/>', footer='<style:footer-style/>', master='', size='fo:font-size="10pt"'):
    """Default cell style, one page style. header and footer: their layout, master: their content"""
    return (
        FONTS + f'<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Liberation Sans" {size} fo:language="en" fo:country="GB"/></style:default-style>'
        '<style:style style:name="Default" style:family="table-cell"/></office:styles>'
        f'<office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties {page}/>{header}{footer}</style:page-layout></office:automatic-styles>'
        f'<office:master-styles><style:master-page style:name="Default" style:page-layout-name="Page">{master}</style:master-page></office:master-styles>')


def icon(kind, position):
    """Small picture at the right side of the cell"""
    return (f'<draw:frame draw:name="{ICONS[kind][0]}" draw:z-index="{position}" svg:width="0.8cm" svg:height="0.8cm" svg:x="{4.3 + position}cm" svg:y="0.3cm">'
            f'<draw:image xlink:href="Pictures/{kind}.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')


rows = row(cell('Pitches at the Sampletown campsite', 'Title')) + row(cell('Yellow: power, blue: water, purple: toilets close by. Prices per night for two people.')) + row()
rows += row(*(cell(t, 'Head') for t in ('Pitch', 'Price', 'Remarks')))
rows += ''.join(row(cell(name, 'Cell', more=''.join(icon(k, n) for n, k in enumerate(offers))), cell(price, 'Cell'), cell(text, 'Cell'), style='Tall') for name, offers, price, text in PITCHES)
disc = lambda colour: png(48, 48, lambda x, y: colour if (x - 23.5) ** 2 + (y - 23.5) ** 2 < 500 else (255, 255, 255))
pictures = {f'Pictures/{k}.png': ('image/png', disc(colour)) for k, (_, colour) in ICONS.items()}
save(target('ods'), odf('spreadsheet', 'Pitches at the campsite', automatic(), table('Pitches', rows), styles(), pictures))
