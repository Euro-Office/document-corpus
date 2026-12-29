#!/usr/bin/env python3
"""Notice about roadworks (DOCX). Every paragraph has a space before and a space after, only the larger one counts."""
from docx import document, p, section, style
from office import save, target

TEXT = [('What happens', 'The water pipes in Station Road are more than sixty years old. We will replace them between house number 2 and house number 48.'),
        ('When', 'The work starts on Monday, 2 March 2026, and takes about five weeks. We work from Monday to Friday between 07:00 and 17:00.'),
        ('Traffic', 'Station Road is closed for cars during this time. The bus stops at the library instead. The footpath stays open on one side.'),
        ('Parking', 'You cannot park in Station Road while we work. There are 30 free spaces behind the sports hall, a five-minute walk away.'),
        ('Water', 'The water will be turned off twice for about four hours. You will find a note with the exact time in your letter box two days before.'),
        ('Waste', 'Please take your bins to the corner of Mill Lane on collection days. If you need help with that, give us a call.')]
body = p('Roadworks in Station Road', 'NoticeTitle') + ''.join(p(h, 'NoticeHead') + p(t, 'NoticeText') for h, t in TEXT) + p('Questions? Call Bob Example, Sampletown water works, on 01632 960 170.', 'NoticeText') + section()
space = '<w:spacing w:before="280" w:after="280"/>'
named = (style('NoticeTitle', 'Notice Title', space, '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="40"/>') + style('NoticeHead', 'Notice Head', f'<w:keepNext/>{space}', '<w:b/><w:sz w:val="26"/>') + style('NoticeText', 'Notice Text', space))
save(target('docx'), document('Roadworks in Station Road', body, named, compat=''))
