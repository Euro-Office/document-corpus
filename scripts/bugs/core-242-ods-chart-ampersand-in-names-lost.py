#!/usr/bin/env python3
"""Sales of a village shop (ODS) with a column chart, a series and two categories have an ampersand in their name."""
from ods import automatic, cell, row, styles, table
from office import ODF_NS, XML, escape, odf, save, target

COLOUR, WIDTHS, HEIGHTS = '#9b2226', [5, 4, 4, 3], {'Row': 0.6}
SIZE = 15, 8.4
GOODS, SHOP, ORDERS = ['Bread & cakes', 'Fruit & vegetables', 'Drinks', 'Newspapers'], [4210, 3150, 2890, 940], [1320, 2080, 760, 110]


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
save(target('ods'), odf('spreadsheet', 'Sales of the village shop', automatic(WIDTHS, HEIGHTS, COLOUR), table('Sales', WIDTHS, rows), styles(), chart_parts(content)))
