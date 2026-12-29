#!/usr/bin/env python3
"""Checklist for a move (DOCX) with a numbered list and a bullet list, to be saved as DOCX again."""
from docx import document, p, section
from office import W, save, target


def level(n, kind, text, left, rpr=''):
    return (f'<w:lvl w:ilvl="{n}"><w:start w:val="1"/><w:numFmt w:val="{kind}"/><w:suff w:val="tab"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{left}" w:hanging="425"/></w:pPr><w:rPr>{rpr}</w:rPr></w:lvl>')


numbering = (
    f'<w:numbering xmlns:w="{W}">'
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' + level(0, 'decimal', '%1.', 425, '<w:b/>') + level(1, 'lowerLetter', '%2)', 850) + '</w:abstractNum>'
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>' + level(0, 'bullet', '\u2022', 425) + level(1, 'bullet', '\u2013', 850) + '</w:abstractNum>'
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')


def item(text, lvl=0, num=1):
    return p(text, 'BodyText', f'<w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="{num}"/></w:numPr><w:spacing w:after="40"/>')


body = (
    p('Office move, checklist', 'Title') + p('Example Design Studio moves from Sample Street to 7 Placeholder Lane on 27 March 2026. Tick off what is done and return the list to Alice Example.')
    + p('Before the move', 'Heading1')
    + item('Order boxes and labels') + item('Clear out the cupboards') + item('Old paper files go to the shredder', 1) + item('Files from the last ten years go into the archive', 1)
    + item('Tell customers and suppliers the new address') + item('Website and e-mail signature', 1) + item('Bank, insurance and tax office', 1) + item('Book the lift for the day of the move')
    + p('What everyone packs', 'Heading1')
    + item('The contents of your desk', 0, 2) + item('Your computer', 0, 2) + item('Screens stay on the desk, the movers wrap them', 1, 2) + item('Cables go into a bag with your name', 1, 2) + item('Plants, if they fit into your own car', 0, 2)
    + p('After the move', 'Heading1') + p('The new office opens on Monday, 30 March 2026, at 09:00. Breakfast is on the house.') + section())
save(target('docx'), document('Office move, checklist', body, parts={'numbering.xml': ('numbering', numbering)}))
