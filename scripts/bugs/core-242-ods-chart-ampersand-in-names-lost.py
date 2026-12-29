#!/usr/bin/env python3
"""Sales of a village shop (ODS) with a column chart, a series and two categories have an ampersand in their name."""
from office import FONTS, ODF_NS, XML, escape, odf, save, target

PORTRAIT = 'fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" style:print-orientation="portrait"'
COLOUR, WIDTHS, HEIGHTS = '#9b2226', [5, 4, 4, 3], {'Row': 0.6}
SIZE = 15, 8.4
GOODS, SHOP, ORDERS = ['Bread & cakes', 'Fruit & vegetables', 'Drinks', 'Newspapers'], [4210, 3150, 2890, 940], [1320, 2080, 760, 110]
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


def chart(kind, title, axes, sheet, names, head, columns, first, colours):
    """Chart document for a table on the sheet: names in column A, one series per following column, header above row first"""
    last = first + len(names) - 1
    p = lambda t: f'<text:p>{escape(t)}</text:p>'
    string = lambda t: f'<table:table-cell office:value-type="string">{p(t)}</table:table-cell>'
    heading = lambda t, style='Axis title': f'<chart:title chart:style-name="{style.replace(" ", "")}">{p(t)}</chart:title>' if t else ''
    look = lambda name, chart='', graphic='', text='': (f'<style:style style:name="{name}" style:family="chart"><style:chart-properties {chart}/>'
                                                       f'<style:graphic-properties {graphic}/><style:text-properties {text}/></style:style>')
    series = ''.join(
        f'<chart:series chart:style-name="Series{n}" chart:values-cell-range-address="{sheet}.{c}{first}:{sheet}.{c}{last}" chart:label-cell-address="{sheet}.{c}{first - 1}" chart:class="chart:{kind}">'
        f'<chart:data-point chart:repeated="{len(names)}"/></chart:series>' for n, c in enumerate('BCDE'[:len(columns)]))
    local = ('<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns>'
             f'<table:table-columns><table:table-column table:number-columns-repeated="{len(columns)}"/></table:table-columns>'
             '<table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell>' + ''.join(map(string, head)) + '</table:table-row></table:table-header-rows><table:table-rows>'
             + ''.join('<table:table-row>' + string(t) + ''.join(f'<table:table-cell office:value-type="float" office:value="{v}">{p(str(v))}</table:table-cell>' for v in values) + '</table:table-row>'
                       for t, *values in zip(names, *columns)) + '</table:table-rows></table:table>')
    kinds = 'office:version="1.3" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"'
    return XML + (
        f'<office:document-content {ODF_NS} {kinds}><office:automatic-styles>' + look('Chart', graphic='draw:stroke="none" draw:fill="solid" draw:fill-color="#ffffff"')
        + look('Title', text='fo:font-size="13pt" fo:font-weight="bold"') + look('Axistitle', text='fo:font-size="9pt"') + look('Legend', graphic='draw:stroke="none" draw:fill="none"', text='fo:font-size="9pt"')
        + look('Plot', 'chart:include-hidden-cells="false"') + look('Axis', 'chart:display-label="true" chart:visible="true"', 'svg:stroke-color="#b3b3b3"', 'fo:font-size="9pt"')
        + look('Grid', graphic='svg:stroke-color="#d9d9d9"') + ''.join(look(f'Series{n}', graphic=c and f'draw:stroke="none" draw:fill="solid" draw:fill-color="{c}"') for n, c in enumerate(colours))
        + f'</office:automatic-styles><office:body><office:chart><chart:chart svg:width="{SIZE[0]}cm" svg:height="{SIZE[1]}cm" chart:class="chart:{kind}" chart:style-name="Chart">'
        + heading(title, 'Title') + '<chart:legend chart:legend-position="end" chart:style-name="Legend"/>'
        f'<chart:plot-area chart:style-name="Plot" table:cell-range-address="{sheet}.A{first - 1}:{sheet}.{"ABCDE"[len(columns)]}{last}" chart:data-source-has-labels="both">'
        f'<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="Axis">{heading(axes[0])}<chart:categories table:cell-range-address="{sheet}.A{first}:{sheet}.A{last}"/></chart:axis>'
        f'<chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="Axis">{heading(axes[1])}<chart:grid chart:style-name="Grid" chart:class="major"/></chart:axis>'
        f'{series}<chart:wall chart:style-name="Legend"/></chart:plot-area>{local}</chart:chart></office:chart></office:body></office:document-content>')


def chart_frame(name):
    return (f'<draw:frame draw:name="{name}" draw:z-index="0" svg:width="{SIZE[0]}cm" svg:height="{SIZE[1]}cm" svg:x="0cm" svg:y="0cm">'
            '<draw:object xlink:href="./Object 1" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>')


def chart_parts(content):
    return {'Object 1/': ('application/vnd.oasis.opendocument.chart', ''), 'Object 1/content.xml': ('text/xml', content),
            'Object 1/styles.xml': ('text/xml', XML + f'<office:document-styles {ODF_NS} office:version="1.3"><office:styles/></office:document-styles>')}


rows = row(*(cell(t, 'Head') for t in ('Goods', 'In the shop', 'Phone & online')))
rows += ''.join(row(cell(g, 'Cell'), cell(a, 'Num'), cell(b, 'Num')) for g, a, b in zip(GOODS, SHOP, ORDERS)) + row() + row(cell(None, more=chart_frame('Sales')))
content = chart('bar', 'Sales in the fourth quarter of 2025', ('', 'Euros'), 'Sales', GOODS, ['In the shop', 'Phone & online'], [SHOP, ORDERS], 2, ['#9b2226', '#ee9b00'])
save(target('ods'), odf('spreadsheet', 'Sales of the village shop', automatic(), table('Sales', rows), styles(), chart_parts(content)))
