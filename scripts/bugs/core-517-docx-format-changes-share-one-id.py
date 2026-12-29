#!/usr/bin/env python3
"""Draft of allotment garden rules (DOCX) with tracked format changes. The five changed runs share one revision number."""
from docx import document, p, r, section
from office import DATE, save, target


def bold(text):
    """Text that Bob Example has set in bold while changes were tracked"""
    return r(text, f'<w:b/><w:rPrChange w:id="7" w:author="Bob Example" w:date="{DATE}"><w:rPr/></w:rPrChange>')


body = (
    p('Garden rules, draft for the meeting in March', 'Title')
    + p('Bob has gone through the text and highlighted the important words. Please accept or reject his changes before the meeting.')
    + p('Water', 'Heading1') + p(r('The water is turned on in ') + bold('early April') + r(' and turned off at the end of October. Please water your beds in the morning or in the evening.'))
    + p('Noise', 'Heading1') + p(r('Lawn mowers and other machines are allowed from Monday to Saturday, ') + bold('not between 12:00 and 15:00') + r(' and not on Sundays.'))
    + p('Paths', 'Heading1') + p(r('Everybody looks after the path in front of their own garden. Hedges may be ') + bold('1.20 metres') + r(' high at most.'))
    + p('Waste', 'Heading1') + p(r('Garden waste goes on the compost. ') + bold('Fires are not allowed') + r('. The town collects branches in March and November.'))
    + p('Work days', 'Heading1') + p(r('There are two work days a year. Each garden sends one person or pays ') + bold('25 euros') + r('.'))
    + p('Comments go to garden@example.org by 27 February.') + section())
save(target('docx'), document('Garden rules, draft', body))
