#!/usr/bin/env python3
"""Rehearsal plan of a choir (DOCX). Positional tabs put the parts of the header and footer in the centre and at the right margin."""
from docx import document, p, r, section, style, table
from office import W, save, target


def ptab(where, leader='none'):
    return f'<w:r><w:ptab w:relativeTo="margin" w:alignment="{where}" w:leader="{leader}"/></w:r>'


def field(code, shown):
    return f'<w:fldSimple w:instr=" {code} ">{r(shown)}</w:fldSimple>'


NS = f'xmlns:w="{W}"'
header = f'<w:hdr {NS}>' + p(r('Sampletown Choir') + ptab('center') + r('Rehearsal plan') + ptab('right') + r('Spring 2026'), 'HeaderLine') + '</w:hdr>'
footer = f'<w:ftr {NS}>' + p(r('Questions: choir@example.org') + ptab('right', 'dot') + r('Page ') + field('PAGE', '1'), 'HeaderLine') + '</w:ftr>'
body = (
    p('Rehearsals for the spring concert', 'Title')
    + p('We meet every Thursday from 19:30 to 21:30 in the hall of the primary school, 7 Placeholder Lane. Please be there ten minutes earlier for the warm-up.')
    + table([1700, 4300, 3060], [('Date', 'Pieces', 'Who'), ('5 February', 'Opening song, first verse', 'Everyone'), ('12 February', 'Opening song, all verses', 'Everyone'),
                                 ('19 February', 'Two folk songs', 'Sopranos and altos'), ('26 February', 'Two folk songs', 'Tenors and basses'),
                                 ('5 March', 'Evening song in four parts', 'Everyone'), ('12 March', 'Full programme', 'Everyone, with piano'), ('19 March', 'Dress rehearsal', 'Everyone, with piano')])
    + p('What to bring', 'Heading1') + p('Bring your folder, a pencil and something to drink. Sheet music for new members is on the table next to the entrance.')
    + p('Concert day', 'Heading1') + p('The concert is on Saturday, 21 March 2026, at 18:00. Meet at 16:30 for a short sound check. Alice Example collects the folders afterwards.')
    + section('<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>'))
save(target('docx'), document('Rehearsal plan, spring 2026', body, style('HeaderLine', 'Header Line', '', '<w:color w:val="5C6B75"/><w:sz w:val="18"/>'),
                              {'header1.xml': ('header', header), 'footer1.xml': ('footer', footer)}))
