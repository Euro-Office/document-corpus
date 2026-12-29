#!/usr/bin/env python3
"""Swimming courses (ODS), three sheets: the header shows the sheet name, the footer the page number, both centred."""
from office import FONTS, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#0b7285', [3, 3, 5.5, 4], {'Row': 0.7}
COURSES = {'Monday': [('15:00', '15:45', 'Beginners, age 5 to 7', 'Alice'), ('16:00', '16:45', 'Bronze badge', 'Bob'), ('17:00', '18:00', 'Water fitness', 'Carol')],
           'Wednesday': [('14:30', '15:15', 'Parents and toddlers', 'Alice'), ('15:30', '16:15', 'Beginners, age 5 to 7', 'Dan'), ('18:00', '19:00', 'Adults, front crawl', 'Bob')],
           'Saturday': [('9:00', '9:45', 'Bronze badge', 'Carol'), ('10:00', '11:00', 'Silver badge', 'Carol'), ('11:15', '12:00', 'Adults, beginners', 'Dan')]}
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


def sheet(day, courses):
    rows = row(cell('Swimming courses, spring 2026', 'Title')) + row() + row(*(cell(t, 'Head') for t in ('From', 'To', 'Course', 'Trainer')))
    return table(day, rows + ''.join(row(*(cell(t, 'Cell') for t in c)) for c in courses))


# A header with a centre part only is one plain paragraph, without left, centre and right regions
gap = '<style:{0}-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-{1}="0.4cm"/></style:{0}-style>'
master = ('<style:header><text:p><text:sheet-name>Monday</text:sheet-name></text:p></style:header>'
          '<style:footer><text:p>Page <text:page-number>1</text:page-number></text:p></style:footer>')
save(target('ods'), odf('spreadsheet', 'Swimming courses', automatic(), ''.join(sheet(*s) for s in COURSES.items()),
                        styles(PORTRAIT, gap.format('header', 'bottom'), gap.format('footer', 'top'), master)))
