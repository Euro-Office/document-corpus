#!/usr/bin/env python3
"""Consent form (DOCX) whose content controls are marked as "showing placeholder text" but have no content."""
from docx import document, p, r, section
from office import save, target


def control(n, title):
    return (f'<w:sdt><w:sdtPr><w:alias w:val="{title}"/><w:tag w:val="field{n}"/><w:id w:val="{1000 + n}"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent/></w:sdt>')


body = (
    p('Class trip: consent form', 'Title') + p('Class 5b visits the science centre in Sampletown on 23 April 2026. Please fill in this form and send it back by 10 April.')
    + p('Your child', 'Heading1') + p(r('My child ') + control(1, 'Name of the child') + r(', born on ') + control(2, 'Date of birth') + r(', may take part in the trip.'))
    + p(r('My child is allergic to ') + control(3, 'Allergies') + r(' and has to take ') + control(4, 'Medicine') + r(' during the day.'))
    + p('How we reach you', 'Heading1') + p(r('Call ') + control(5, 'Contact person') + r(' on ') + control(6, 'Phone number') + r(' if something happens.'))
    + p('Costs and times', 'Heading1') + p('The trip costs 18 euros for the bus and the entrance. We leave at 08:15 from the main gate and are back at about 16:00.')
    + p('Every child needs a packed lunch, a drink and a rain jacket. Questions go to class5b@example.org.') + section())
save(target('docx'), document('Class trip: consent form', body))
