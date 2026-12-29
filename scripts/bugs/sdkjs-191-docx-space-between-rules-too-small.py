#!/usr/bin/env python3
"""House rules of a youth hostel (DOCX). The file asks for the space after a paragraph and the space before the next one to be added up."""
from docx import document, p, section, style
from office import save, target

RULES = (
    ('Arrival', 'Check-in is from 15:00 to 21:00. Please tell us if you arrive later, the front door is locked at 22:00.'),
    ('Rooms', 'Bed linen is on the bed. Please make your bed yourself and put the linen in the basket on the day you leave.'),
    ('Kitchen', 'The kitchen on the ground floor is open from 06:30 to 22:30. Wash up after cooking and write your name on food in the fridge.'),
    ('Quiet hours', 'It is quiet in the house from 22:00 to 07:00. The common room stays open until midnight.'),
    ('Bicycles', 'Bicycles stay in the shed behind the house. The key is at the front desk, a pump and tools are in the shed.'),
    ('Laundry', 'The washing machine takes tokens. A token costs 3 euros and is sold at the front desk.'),
    ('Departure', 'Please leave your room by 10:00. Luggage can stay in the locker room until the evening.'))
# Space between two rules: 12 pt after the text plus 12 pt before the next heading
named = style('Rule', 'Rule', '<w:keepNext/><w:spacing w:before="240" w:after="120"/>', '<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="26"/>') + style('RuleText', 'Rule Text', '<w:spacing w:before="120" w:after="240"/>')
body = (p('House rules', 'Title') + p('Youth hostel Sampletown, 12 Station Road')
        + ''.join(p(head, 'Rule') + p(text, 'RuleText') for head, text in RULES)
        + p('Questions? Ask at the front desk or write to hostel@example.org.') + section())
save(target('docx'), document('House rules', body, named))
