#!/usr/bin/env python3
"""Minutes of a parents' evening (ODT) with tracked changes: the first draft of a cost table was deleted."""
from office import FONTS, odf, save, target

INFO = '<office:change-info><dc:creator>Bob Example</dc:creator><dc:date>2026-01-15T09:00:00</dc:date></office:change-info>'


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def table(name, *rows):
    return (f'<table:table table:name="{name}" table:style-name="Table"><table:table-column table:style-name="Col1"/><table:table-column table:style-name="Col2"/>'
            + ''.join('<table:table-row>' + ''.join(f'<table:table-cell table:style-name="Cell" office:value-type="string">{p("Head" if i == 0 else "Value", c)}</table:table-cell>'
                                                   for c in row) + '</table:table-row>' for i, row in enumerate(rows)) + '</table:table>')


draft = table('Draft', ('Item', 'Cost per child'), ('Coach', '19.00'), ('Hostel, two nights', '64.00'), ('Boat trip', '12.50'))
body = (
    f'<text:tracked-changes text:track-changes="true"><text:changed-region xml:id="ct1" text:id="ct1"><text:deletion>{INFO}{p("Body", "")}{draft}{p("Body", "")}</text:deletion></text:changed-region></text:tracked-changes>'
    + p('Title', 'Parents\' evening of class 6b') + p('Body', '14 January 2026, 19:00 to 20:15, room 112. Present: 21 parents, Alice Example (class teacher), Bob Example (minutes)')
    + p('Subhead', '1. Class trip') + p('Body', 'The class goes to the lake from 18 to 20 May. The hostel is booked. The costs are lower than expected, because the boat trip is paid by the school:<text:change text:change-id="ct1"/>')
    + table('Final', ('Item', 'Cost per child'), ('Coach', '17.50'), ('Hostel, two nights', '64.00'), ('Total', '81.50'))
    + p('Body', 'Please pay by 31 March. Families who need support can write to the class teacher, this is treated in confidence.')
    + p('Subhead', '2. Homework') + p('Body', 'Homework should take no longer than one hour a day. The teachers use a shared calendar from February, so that there are not more than two tests in one week.')
    + p('Subhead', '3. Summer party') + p('Body', 'The party is on 3 July. Class 6b looks after the drinks. Five parents offered to help with setting up, three more are needed for clearing away.')
    + p('Subhead', '4. Next meeting') + p('Body', '15 April 2026, 19:00. Topics can be sent to class6b@example.org.'))
automatic = (
    '<style:style style:name="Table" style:family="table"><style:table-properties style:width="10cm" fo:margin-top="0.3cm" fo:margin-bottom="0.2cm" table:align="left"/></style:style>'
    '<style:style style:name="Col1" style:family="table-column"><style:table-column-properties style:column-width="6cm"/></style:style>'
    '<style:style style:name="Col2" style:family="table-column"><style:table-column-properties style:column-width="4cm"/></style:style>'
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #7f8c8d"/></style:style>')


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold"') + style('Subhead', 'fo:margin-top="0.6cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold"')
    + style('Body', 'fo:margin-top="0.25cm" fo:line-height="120%"') + style('Head', '', 'fo:font-weight="bold"') + style('Value')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

save(target('odt'), odf('text', "Parents' evening of class 6b: minutes", automatic, body, styles))
