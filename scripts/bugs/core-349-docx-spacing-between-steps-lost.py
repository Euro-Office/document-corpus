#!/usr/bin/env python3
"""Instructions for a coffee machine (DOCX). One list style leaves out the space between its lines, the style based on it turns that off."""
from docx import document, p, section, style
from office import save, target


def lines(style, *texts):
    return ''.join(p(t, style) for t in texts)


body = (
    p('Coffee machine, second floor', 'Title') + p('Please read this page before you use the machine for the first time.')
    + p('What you need', 'Heading1') + lines('ListTight', 'Beans from the blue tin', 'Fresh water', 'A clean cup', 'A cloth for the steam nozzle')
    + p('Making coffee', 'Heading1')
    + lines('ListSteps', 'Switch the machine on. The lamp blinks while the water is heating and stays on when the machine is ready. This takes about three minutes.',
            'Fill in water up to the mark and beans up to the edge of the container. Close both lids, otherwise the machine does not start.',
            'Put your cup under the spout and press the button with one or two cups. The machine grinds the beans first, which is loud for a moment.',
            'For milk foam, hold the nozzle just below the surface of the milk and turn the knob to the left. Clean the nozzle with the cloth right away.',
            'Empty the tray when the red mark is visible. The last person in the evening switches the machine off.')
    + p('Problems', 'Heading1') + p('If the red lamp stays on, call Bob Example on extension 14. Please do not open the machine yourself.') + section())
named = (style('ListTight', 'List Tight', '<w:spacing w:after="200"/><w:ind w:left="454"/><w:contextualSpacing/>')
         + style('ListSteps', 'List Steps', '<w:spacing w:after="200"/><w:contextualSpacing w:val="0"/>', base='ListTight'))
save(target('docx'), document('Coffee machine, second floor', body, named))
