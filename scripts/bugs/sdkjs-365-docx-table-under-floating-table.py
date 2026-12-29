#!/usr/bin/env python3
"""Duty roster (DOCX). A table with text wrapping is followed directly by a second table."""
from docx import document, p, section, table
from office import save, target


def floating(xml):
    """Text wrapping on, position directly below the paragraph before"""
    return xml.replace('<w:tblPr>', '<w:tblPr><w:tblpPr w:leftFromText="141" w:rightFromText="141" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"/>', 1)


DAYS = ('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday')
morning = [('Morning, 09:00 to 13:00', 'Desk', 'Returns')] + list(zip(DAYS, ('Alice', 'Bob', 'Alice', 'Dan', 'Carol'), ('Dan', 'Carol', 'Bob', 'Carol', 'Bob')))
afternoon = [('Afternoon, 13:00 to 18:00', 'Desk', 'Reading room')] + list(zip(DAYS, ('Erin', 'Frank', 'Grace', 'Erin', 'Frank'), ('Grace', 'Erin', 'Frank', 'Grace', 'Heidi')))
widths = [3460, 2800, 2800]
body = (
    p('Library desk, duty roster', 'Title') + p('Week of 2 to 6 March 2026, Sampletown town library. The first table is for the morning, the second one for the afternoon.')
    + floating(table(widths, morning)) + table(widths, afternoon)
    + p('Swapping a shift', 'Heading1') + p('Find someone who takes over your shift and tell Alice Example by the evening before. Write the change into the paper copy at the desk as well.')
    + p('Opening and closing', 'Heading1') + p('The morning shift switches on the self-service machines and empties the returns box. The afternoon shift locks the reading room and switches the lights off.') + section())
save(target('docx'), document('Library desk, duty roster', body))
