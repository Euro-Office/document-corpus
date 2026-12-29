#!/usr/bin/env python3
"""Reading list (ODS) with document properties: title, subject, description, author, dates and one property of its own."""
from office import FONTS, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#7a3e12', [7.5, 4.5, 2.5], {'Row': 0.6}
BOOKS = [('A week by the lake', 'Alice Example', 2019), ('The green staircase', 'Bob Sample', 2021), ('Letters from the harbour', 'Carol Placeholder', 2016),
         ('Bread and rain', 'Dan Specimen', 2023), ('Seven small islands', 'Erin Template', 2020), ('The last tram', 'Frank Muster', 2024)]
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


rows = row(cell('Reading list, spring 2026', 'Title')) + row(cell('Book group of the Sampletown library, every first Tuesday at 19:00')) + row()
rows += row(*(cell(t, 'Head') for t in ('Book', 'Author', 'Year')))
rows += ''.join(row(cell(book, 'Cell'), cell(author, 'Cell'), cell(year, 'Cell', shown=str(year))) for book, author, year in BOOKS)
rows += row() + row(cell('Suggestions for autumn: books@example.org'))
files = odf('spreadsheet', 'Reading list, spring 2026', automatic(), table('Books', rows), styles())
files['meta.xml'] = files['meta.xml'].replace('</dc:title>', '</dc:title><dc:subject>Book group</dc:subject><dc:description>Agreed on 13 January, print 20 copies</dc:description>'
                                              '<meta:user-defined meta:name="Department" meta:value-type="string">Library</meta:user-defined>')
save(target('ods'), files)
