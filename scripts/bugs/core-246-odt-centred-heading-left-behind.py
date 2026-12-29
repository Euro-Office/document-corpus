#!/usr/bin/env python3
"""Programme of a concert evening (ODT). The centred headings have to stay with the text that follows them."""
from office import FONTS, odf, save, target


def p(style, *lines):
    return ''.join(f'<text:p text:style-name="{style}">{t}</text:p>' for t in lines)


def style(name, para='', text='', parent='Standard', attrs=''):
    return (f'<style:style style:name="{name}" style:family="paragraph" style:parent-style-name="{parent}" {attrs}>'
            f'<style:paragraph-properties {para}/><style:text-properties {text}/></style:style>')


def page(name, attrs='', inner=''):
    return (f'<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" '
            f'fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2.5cm" fo:margin-right="2.5cm" {attrs}/>{inner}</style:page-layout>')


def master(name, layout, inner=''):
    return f'<style:master-page style:name="{name}" style:page-layout-name="{layout}">{inner}</style:master-page>'


def styles(named, layouts, masters, defaults=''):
    return (FONTS + f'<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties {defaults}/><style:text-properties style:font-name="Liberation Sans" '
            'fo:font-size="11pt" fo:language="en" fo:country="GB"/></style:default-style><style:style style:name="Standard" style:family="paragraph"/>'
            f'{named}</office:styles><office:automatic-styles>{layouts}</office:automatic-styles><office:master-styles>{masters}</office:master-styles>')


PIECES = [
    ('Morning on the river', 'Alice Example, clarinet, and Bob Example, piano',
     'The first piece was written for a school concert. It starts with a slow melody for the clarinet alone. The piano joins later and brings the current of the river. '
     'In the middle, both instruments change roles: the piano sings and the clarinet plays the waves. The piece ends as quietly as it began.'),
    ('Three dances', 'Example String Quartet',
     'Three short dances from three centuries. The first is a calm walk in triple time, the second a fast round dance with many plucked notes. '
     'The third one came about when the quartet had to fill five minutes on the radio. It has been the most requested encore since then.'),
    ('Songs of the lighthouse', 'Carol Example, voice, and Bob Example, piano',
     'Five songs about the keeper of a lighthouse, his dog and a ship that never comes. The words are taken from an old logbook. '
     'The singer speaks some lines and sings others. Please do not clap between the songs, they belong together and last about twelve minutes.'),
    ('Interval', '20 minutes, drinks and pretzels in the foyer',
     'The foyer is open during the whole interval. A bell rings five minutes before the second half. The proceeds of the bar go to the instrument fund of the music school, '
     'which lends instruments to children for free. Last year, the fund paid for two violins, a cello and the repair of the old piano.'),
    ('Night train', 'All musicians of the evening',
     'The last piece brings everybody on stage. The strings play the rails, the clarinet the whistle, the piano the engine. The voice announces the stations, and some of them may sound familiar. '
     'The train slows down twice and speeds up again, before it reaches its destination in the morning light. Dave Example wrote the piece for this evening, it is heard for the first time today. '
     'It takes nine minutes. The composer is in the hall and is happy to answer questions after the concert.')]
body = p('Title', 'An evening with friends') + p('Under', 'Concert on 21 February 2026, 19:30, Sampletown Music School')
body += p('Text', 'Welcome to our fourth concert evening. Teachers, pupils and friends of the music school play together tonight. We thank everybody who has helped to prepare the hall, the lights and the drinks. '
          'Please switch off your phones. Taking pictures is fine, but without a flash.')
for name, players, text in PIECES:
    body += p('Piece', name) + p('Players', players) + p('Text', text)
body += p('Text', 'Admission is free. Donations for the instrument fund are welcome.')
centre = 'fo:text-align="center"'
named = (style('Title', centre, 'fo:font-size="24pt" fo:font-weight="bold" fo:color="#7a2f3b"') + style('Under', f'{centre} fo:margin-top="0.3cm"')
         # Alignment and "keep with next" together
         + style('Piece', f'{centre} fo:margin-top="1cm" fo:keep-with-next="always"', 'fo:font-size="15pt" fo:font-weight="bold" fo:color="#7a2f3b"')
         + style('Players', f'{centre} fo:margin-top="0.1cm" fo:keep-with-next="always"', 'fo:font-style="italic"')
         + style('Text', 'fo:margin-top="0.3cm" fo:line-height="130%" fo:keep-together="always"'))
save(target('odt'), odf('text', 'An evening with friends', '', body, styles(named, page('Page'), master('Standard', 'Page'))))
