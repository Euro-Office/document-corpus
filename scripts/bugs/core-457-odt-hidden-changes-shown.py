#!/usr/bin/env python3
"""Rules of a rehearsal room (ODT) with tracked changes, saved while the changes were hidden."""
from office import FONTS, XML, odf, save, target

INFO = '<office:change-info><dc:creator>Alice Example</dc:creator><dc:date>2026-01-15T09:00:00</dc:date></office:change-info>'
regions = []


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def region(kind, content=''):
    n = f'ct{len(regions) + 1}'
    regions.append(f'<text:changed-region xml:id="{n}" text:id="{n}"><text:{kind}>{INFO}{content}</text:{kind}></text:changed-region>')
    return n


def deleted(text):
    return f'<text:change text:change-id="{region("deletion", p("Body", text))}"/>'


def inserted(text):
    n = region('insertion')
    return f'<text:change-start text:change-id="{n}"/>{text}<text:change-end text:change-id="{n}"/>'


content = (
    p('Title', 'Rules for the rehearsal room') + p('Body', 'Music room in the basement of 5 Example Street, Sampletown. Valid from 1 February 2026.')
    + p('Subhead', 'Times')
    + p('Body', 'The room can be used from 9:00 to ' + deleted('20:00') + inserted('22:00') + ' on weekdays and from 10:00 to 18:00 at weekends.',
        'Book your time in the online calendar.' + deleted(' Bookings on paper are possible as well: the list hangs next to the door of the caretaker. Write your name, the name '
        'of the band, the date and the time into the list. Cross out your entry if you do not need the room, and tell the caretaker by phone. '
        'Entries without a name are removed on Monday morning.'))
    + p('Subhead', 'Equipment')
    + p('Body', 'Drums, two amplifiers and the piano belong to the room and stay there. ' + inserted('Report broken strings or drum heads in the calendar entry.')
        + deleted('Broken strings are paid by the band, broken drum heads by the house.'),
        'Switch off the amplifiers and the light when you leave.')
    + p('Subhead', 'Neighbours')
    + p('Body', 'Keep the windows closed while you play. ' + deleted('There is a break from 13:00 to 15:00 on every day of the week, in which only quiet instruments without an amplifier may be played. ')
        + 'The door to the stairs closes by itself, do not block it.')
    + p('Subhead', 'Keys')
    + p('Body', 'Each band gets one key for a deposit of ' + deleted('20') + inserted('30') + ' euros. A lost key costs 45 euros.', 'Questions: music@example.org'))
body = f'<text:tracked-changes text:track-changes="true">{"".join(regions)}</text:tracked-changes>{content}'


def style(name, para='', text=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="Standard">'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


styles = (
    FONTS + '<office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="Liberation Sans" fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style>'
    '<style:style style:name="Standard" style:family="paragraph"/>'
    + style('Title', '', 'fo:font-size="20pt" fo:font-weight="bold"') + style('Subhead', 'fo:margin-top="0.6cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold" fo:color="#7a2e4d"')
    + style('Body', 'fo:margin-top="0.25cm" fo:line-height="120%"')
    + '</office:styles><office:automatic-styles><style:page-layout style:name="Page"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" '
    'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm"/></style:page-layout></office:automatic-styles>'
    '<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="Page"/></office:master-styles>')

files = odf('text', 'Rules for the rehearsal room', '', body, styles)
# What Writer stores for Edit > Track Changes > Show switched off
files['settings.xml'] = XML + (
    '<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" '
    'xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:view-settings">'
    '<config:config-item config:name="ShowRedlineChanges" config:type="boolean">false</config:config-item></config:config-item-set></office:settings></office:document-settings>')
files['META-INF/manifest.xml'] = files['META-INF/manifest.xml'].replace(
    '</manifest:manifest>', '<manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/></manifest:manifest>')
save(target('odt'), files)
