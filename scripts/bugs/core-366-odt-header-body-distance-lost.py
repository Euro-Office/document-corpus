#!/usr/bin/env python3
"""Minutes of a parents' meeting (ODT) with a set distance between header, text and footer."""
from odt import master, p, page, style, styles, table
from office import odf, save, target

automatic, tasks = table('Tasks', [8.5, 4, 3.5], [
    ('Task', 'Who', 'Until'), ('Ask three companies for a quote for the awning', 'Alice Example', '6 February'), ('Collect the list of cake donations', 'Bob Example', '13 March'),
    ('Book the hall for the summer party', 'Carol Example', '30 January')])
body = p('Title', 'Minutes of the parents’ meeting') + p('Body', 'Date: 14 January 2026, 19:00 to 20:40. Place: Room 12. Present: 17 parents and two teachers.')
for head, text in [
    ('Playground', 'The sandpit has no shade in the afternoon. The parents agree to buy an awning. The budget is 600 euros. The caretaker checks if the wall can carry the brackets.'),
    ('Spring fair', 'The spring fair takes place on Saturday 21 March from 11:00 to 16:00. Class 3 runs the cake stall, class 4 organises the games. Helpers for setting up are still needed from 9:00.'),
    ('Summer party', 'The date is 26 June. If it rains, the party moves to the hall.')]:
    body += p('Head', head) + p('Body', text)
body += p('Head', 'Tasks') + tasks + p('Body', 'The next meeting is on 15 April 2026 at 19:00.')
named = (style('Title', '', 'fo:font-size="18pt" fo:font-weight="bold"') + style('Head', 'fo:margin-top="0.5cm" fo:keep-with-next="always"', 'fo:font-size="13pt" fo:font-weight="bold"')
         + style('Body', 'fo:margin-top="0.2cm" fo:line-height="120%"') + style('Cell') + style('Strip', 'fo:background-color="#e8eef2" fo:padding="0.15cm"', 'fo:font-size="10pt"'))
# The distances under test: header to text and text to footer
layout = page('Page', inner='<style:header-style><style:header-footer-properties fo:min-height="0cm" fo:margin-bottom="1.5cm"/></style:header-style>'
              '<style:footer-style><style:header-footer-properties fo:min-height="0cm" fo:margin-top="1cm"/></style:footer-style>')
bars = f'<style:header>{p("Strip", "Sampletown Primary School, parents’ council")}</style:header><style:footer>{p("Strip", "Sent to all parents on 16 January 2026")}</style:footer>'
save(target('odt'), odf('text', 'Minutes of the parents’ meeting', automatic, body, styles(named, layout, master('Standard', 'Page', bars))))
