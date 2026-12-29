#!/usr/bin/env python3
"""Course handout (DOCX) with two sections on separate pages. Each section has its own header and footer."""
from docx import document, p, r, section, table
from office import W, save, target


def part(tag, text):
    line = '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="2B4A5E"/></w:pBdr>' if tag == 'hdr' else '<w:jc w:val="center"/>'
    return f'<w:{tag} xmlns:w="{W}">' + p(r(text, '<w:color w:val="2B4A5E"/><w:sz w:val="18"/>'), '', line) + f'</w:{tag}>'


def refs(n):
    return f'<w:headerReference w:type="default" r:id="header{n}"/><w:footerReference w:type="default" r:id="footer{n}"/>'


body = (
    p('First aid for sports trainers', 'Title')
    + p('This evening course lasts three hours. You learn what to do in the first ten minutes after an accident in the sports hall.')
    + p('Programme', 'Heading1')
    + table([2000, 7060], [('Time', 'Topic'), ('18:00', 'Welcome, emergency call'), ('18:30', 'Sprains and bruises'), ('19:15', 'Break'), ('19:30', 'Recovery position, practice in pairs'), ('20:15', 'Heart massage, practice with a dummy')])
    + p('Remember', 'Heading1')
    + p('Stay calm and look after your own safety first. Then call for help and stay with the injured person until help arrives.', 'BodyText', section(refs(1)))
    + p('Material list for the instructor', 'Title')
    + p('Please check the material the day before the course and order what is missing.')
    + table([6060, 3000], [('Material', 'Quantity'), ('Dummy with spare lungs', '4'), ('Blankets', '10'), ('Triangular bandages', '20'), ('Cold packs', '10'), ('Disinfectant wipes', '2 packets'), ('Course certificates', '16')])
    + p('After the course', 'Heading1')
    + p('Clean the dummies, count the blankets and send the list of participants to the office.')
    + section(refs(2), 'nextPage'))
parts = {'header1.xml': ('header', part('hdr', 'Handout for participants')), 'footer1.xml': ('footer', part('ftr', 'Sampletown sports club, courses@example.org')),
         'header2.xml': ('header', part('hdr', 'Instructor only, do not hand out')), 'footer2.xml': ('footer', part('ftr', 'Storage room 3, key at the front desk'))}
save(target('docx'), document('First aid for sports trainers', body, parts=parts))
