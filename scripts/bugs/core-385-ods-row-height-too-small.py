#!/usr/bin/env python3
"""House rules of a tool library (ODS): long texts wrap, the rows fit their content, but the heights stored in the file are too small."""
from office import FONTS, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#1f5f8b', [3, 9.5, 3], {'Row': 0.6}
RULES = [
    ('Borrowing', 'You can borrow up to five tools at a time. Bring your membership card. Children under 16 need an adult who signs for them.', 'All tools'),
    ('Returning', 'Return tools clean and dry on the day agreed. If you need a tool for longer, call us before the last day, we can add a week if nobody else is waiting for it.', 'All tools'),
    ('Damage', 'Tell us about any damage, even a small one. Do not repair a tool yourself. Normal wear costs you nothing.', 'All tools'),
    ('Power tools', 'We show you how to use the tool before you take it home. Wear glasses and ear protection. Saws and grinders are not lent out on the same day you become a member.', 'Drills, saws, grinders'),
    ('Ladders', 'Check the feet and the locks before every use. The longest ladder needs a car with a roof rack.', 'Ladders'),
    ('Garden', 'Empty the fuel tank and remove cut grass and soil before you return the machine. We charge 10 euros if we have to clean it.', 'Mowers, trimmers')]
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


rows = row(cell('House rules of the tool library', 'Title')) + row(cell('Open on Tuesdays and Fridays from 16:00 to 19:00, 3 Example Road, Sampletown')) + row()
rows += row(*(cell(t, 'Head') for t in ('Topic', 'Rule', 'Applies to')))
# The application sets the height of these rows from their content. The stored height fits one line only
rows += ''.join(row(*(cell(t, 'Cell') for t in rule), style='Fit') for rule in RULES)
fit = '<style:style style:name="Fit" style:family="table-row"><style:table-row-properties style:row-height="0.45cm" style:use-optimal-row-height="true"/></style:style>'
save(target('ods'), odf('spreadsheet', 'House rules of the tool library', automatic(fit), table('Rules', rows), styles()))
