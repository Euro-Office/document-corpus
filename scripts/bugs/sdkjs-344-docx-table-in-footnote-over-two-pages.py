#!/usr/bin/env python3
"""Report about a village survey (DOCX). A footnote contains a table whose row continues on the next page."""
from docx import document, p, r, section, table
from office import W, save, target

MARK = '<w:vertAlign w:val="superscript"/>'
QUESTIONS = ('How do you usually get to work? How long does it take, and do you change on the way? ', 'Which bus stops do you use, and at what time of the day? ', 'Do you feel safe when you walk to the stop in the dark? ',
             'Would you use a bus that has to be ordered by phone or on the web? ', 'How much would you pay for one ride within the village? ', 'Do you own a bicycle, and do you use it in winter? ',
             'Which roads do you avoid with a bicycle, and why? ', 'Is there a safe place for your bicycle at the station? ', 'Do your children walk to school alone? If not, what would have to change? ',
             'Do you share a car with neighbours? Could you imagine doing so? ', 'How often do you order goods that are delivered to your door? ', 'What would you change first if you could decide alone? ')
note = (p(f'<w:r><w:rPr>{MARK}</w:rPr><w:footnoteRef/></w:r>' + r(' The questions in full:'), 'TableText')
        + table([1600, 7460], [('Part', 'Questions'), ('Travel', ''.join(f'{n}. {q}' for n, q in enumerate(QUESTIONS * 3, 1)))]) + p('', 'TableText'))
footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
             f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="1">{note}</w:footnote></w:footnotes>')
body = (
    p('Getting around in Sampletown', 'Title') + p('Results of the survey of autumn 2025, summary for the council meeting on 20 January 2026')
    + p('Background', 'Heading1')
    + p('The bus to the station runs once an hour and not at all on Sundays. The council wants to know what people need before it signs a new contract with the bus company. All 640 households got a form with questions, 212 of them sent it back.')
    + p('Most answers came from the old centre and from the houses along the main road. Only a few came from the new estate on the hill, although the way to the station is longest there. A second round in spring is meant to close this gap.')
    + p('Results', 'Heading1')
    + p('More than half of the people who answered drive to work alone. One in five would leave the car at home if there were a bus every half hour in the morning. A bus that can be ordered by phone was popular with older people.')
    + p('Many answers are about the road to the school. There is no pavement between the bridge and the sports ground, and cars drive fast here. Parents ask for a speed limit and better lights.')
    + p(r('The form had two pages. It asked about the way to work, about shopping and about the way to school.') + f'<w:r><w:rPr>{MARK}</w:rPr><w:footnoteReference w:id="1"/></w:r>')
    + p('Bicycles', 'Heading1') + p('Four out of ten people have a bicycle that they use every week. In winter it is only one out of ten. The bicycle stands at the station are full by 07:30, and there is no roof over them.')
    + p('Next steps', 'Heading1') + p('The council discusses the results on 20 January. Bob Example prepares a proposal for a bus every half hour and asks the county about the speed limit on the school road.')
    + p('The full table with all answers is available at the town hall or from survey@example.org.') + section())
save(target('docx'), document('Getting around in Sampletown', body, parts={'footnotes.xml': ('footnotes', footnotes)}))
