#!/usr/bin/env python3
"""Form letter of a housing cooperative (ODT) whose address and appointment are mail merge fields without a data source."""
import re
from office import FONTS, odf, save, target


def merge(text):
    """[[Column]] -> ODF database field that shows the column name, as an unconnected form letter does"""
    return re.sub(r'\[\[(.+?)\]\]', r'<text:database-display text:database-name="Tenants" text:table-name="Heating 2026" '
                  r'text:table-type="table" text:column-name="\1">&lt;\1&gt;</text:database-display>', text)


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{merge(t)}</text:p>' for t in lines)


def row(label, value):
    cell = '<table:table-cell table:style-name="Cell" office:value-type="string">{}</table:table-cell>'
    return '<table:table-row>' + cell.format(p('Label', label)) + cell.format(p('Value', value)) + '</table:table-row>'


body = (
    p('Address', '[[Title]] [[First name]] [[Last name]]', '[[Street]] [[House number]]', '[[Postcode]] [[Town]]')
    + p('Date', '15 January 2026')
    + p('Subject', 'Yearly heating inspection in your building')
    + p('Body', 'Dear [[Title]] [[Last name]],',
        'our contractor, Example Heating Services, will inspect the heating system in all flats of your building. '
        'The inspection takes about 30 minutes. Your appointment:')
    + '<table:table table:name="Appointment" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/>'
    + row('Flat', '[[Flat]]') + row('Date', '[[Appointment date]]') + row('Time', 'between [[From]] and [[To]]')
    + row('Contract number', '[[Contract number]]') + '</table:table>'
    + p('Body', 'Please make sure that all radiators and the meter in the hallway can be reached. Pets should stay in another room '
        'while the technician is working.',
        'If you cannot be at home, call us on 01632 960 123 by 30 January or write to heating@example.org. '
        'We will then find another date with you. A second missed appointment costs 35 euros.',
        'Kind regards,')
    + p('Signature', 'Alice Example<text:line-break/>Tenant services, Sampletown Housing Cooperative')
)

box = 'fo:padding="0.15cm" fo:border="0.5pt solid #7f8c8d"'
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="13cm" fo:margin-top="0.4cm" table:align="left"/></style:style>'
    '<style:style style:name="Col1" style:family="table-column"><style:table-column-properties style:column-width="5cm"/></style:style>'
    '<style:style style:name="Col2" style:family="table-column"><style:table-column-properties style:column-width="8cm"/></style:style>'
    f'<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties {box}/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Address') + style('Date', 'fo:margin-top="1.5cm" fo:text-align="end"')
    + style('Subject', 'fo:margin-top="0.8cm"', 'fo:font-weight="bold" fo:font-size="13pt"')
    + style('Body', 'fo:margin-top="0.4cm" fo:line-height="120%"')
    + style('Label', '', 'fo:font-weight="bold"') + style('Value') + style('Signature', 'fo:margin-top="0.4cm"')
    + style('Letterhead', 'fo:border-bottom="1pt solid #1f6f8b" fo:padding-bottom="0.2cm"', 'fo:color="#1f6f8b" fo:font-size="16pt" fo:font-weight="bold"')
    + style('Small', 'fo:text-align="center"', 'fo:font-size="8pt" fo:color="#555555"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="1.5cm" fo:margin-bottom="1.5cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/>'
    '<style:header-style><style:header-footer-properties fo:min-height="1cm" fo:margin-bottom="1.5cm"/></style:header-style>'
    '<style:footer-style><style:header-footer-properties fo:min-height="0.8cm" fo:margin-top="0.5cm"/></style:footer-style></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page">'
    '<style:header><text:p text:style-name="Letterhead">Sampletown Housing Cooperative</text:p></style:header>'
    '<style:footer><text:p text:style-name="Small">Sampletown Housing Cooperative, 12 Example Road, Sampletown, heating@example.org</text:p></style:footer>'
    '</style:master-page></office:master-styles>')

save(target('odt'), odf('text', 'Heating inspection: form letter', automatic, body, styles))
