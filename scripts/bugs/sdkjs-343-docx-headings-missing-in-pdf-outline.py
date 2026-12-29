#!/usr/bin/env python3
"""Handbook for volunteers (DOCX) with headings on three levels."""
from docx import document, p, section, style
from office import save, target

body = (
    p('Handbook for volunteers', 'Title') + p('Animal shelter Sampletown, edition of January 2026')
    + p('Your first day', 'Heading1') + p('Come to the office at 09:00. Carol Example shows you the house and gives you a key card and work clothes.')
    + p('What to bring', 'Heading2') + p('Sturdy shoes, a rain jacket and something to eat. Drinks are in the kitchen.')
    + p('Who to ask', 'Heading2') + p('The names of the people on duty are on the board next to the office.')
    + p('Working with animals', 'Heading1') + p('Never enter a kennel alone in the first four weeks.')
    + p('Dogs', 'Heading2') + p('Dogs go out three times a day, always on a lead.')
    + p('Walks', 'Heading3') + p('A walk takes at least 30 minutes. Write the time in the list at the gate.')
    + p('Feeding', 'Heading3') + p('Dogs are fed at 08:00 and 17:00. The amount is on the card at the kennel.')
    + p('Cats', 'Heading2') + p('The cat rooms are cleaned every morning. Close the first door before you open the second one.')
    + p('Safety', 'Heading1', '<w:pageBreakBefore/>') + p('Report every bite and every scratch at the office, even small ones.')
    + p('First aid', 'Heading2') + p('First-aid boxes hang in the office, in the kitchen and at the gate.')
    + p('Fire', 'Heading2') + p('Leave the house by the nearest exit and go to the meeting point in the car park. Do not go back for the animals, the fire brigade does that.')
    + p('Contact', 'Heading1') + p('Office: 09:00 to 18:00, volunteers@example.org') + section())
named = ''.join(style(f'Heading{n}', f'heading {n}', f'<w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="{n - 1}"/>', f'<w:b/><w:color w:val="2B4A5E"/><w:sz w:val="{size}"/>') for n, size in ((2, 24), (3, 22)))
save(target('docx'), document('Handbook for volunteers', body, named, compat=''))
