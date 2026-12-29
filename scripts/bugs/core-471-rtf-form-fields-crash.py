#!/usr/bin/env python3
"""Registration form of an adult education centre (RTF) with text, check box and drop-down form fields."""
from office import target


def text(name, default, kind=0, width=0):
    """kind: 0 any text, 1 number, 2 date"""
    return (r'{\field{\*\fldinst {FORMTEXT {\*\formfield{\fftype0\ffownhelp0\fftypetxt%d\ffmaxlen%d{\*\ffname %s}{\*\ffdeftext %s}}}}}'
            r'{\fldrslt {%s}}}' % (kind, width, name, default, default))


def check(name, label, on=0):
    return (r'{\field{\*\fldinst {FORMCHECKBOX {\*\formfield{\fftype1\ffres%d\ffhps22\ffdefres%d{\*\ffname %s}}}}}{\fldrslt }} %s' % (on, on, name, label))


def choice(name, *options):
    entries = ''.join(r'{\*\ffl %s}' % o for o in options)
    return r'{\field{\*\fldinst {FORMDROPDOWN {\*\formfield{\fftype2\ffres0\ffhaslistbox1\ffdefres0{\*\ffname %s}%s}}}}{\fldrslt {\fs22 %s}}}' % (name, entries, options[0])


def row(label, field):
    edge = r'\clbrdrb\brdrs\brdrw10\brdrcf3'
    return r'\trowd\trgaph100\trrh440%s\cellx3000%s\cellx9000' % (edge, edge) + '\n' + r'\pard\intbl\b %s\b0\cell %s\cell\row' % (label, field)


head = r'\pard\sb280\sa100\keepn\cf2\b\fs26 %s\b0\cf1\fs22\par'
body = [
    r'\pard\sa60\cf2\b\fs36 Registration form\b0\cf1\fs22\par',
    r'\pard\sa160 Sampletown Adult Education Centre, spring term 2026\par',
    r'\pard\sa120 Fill in the grey fields and send the form to courses@example.org by 13 February 2026. We confirm your place by e-mail within five working days.\par',
    head % 'Participant',
    row('First name', text('FirstName', 'Bob')), row('Last name', text('LastName', 'Example')),
    row('Date of birth', text('Birthday', '04/05/1987', 2, 10)), row('E-mail', text('Email', 'bob@example.org')),
    r'\pard',
    head % 'Course',
    row('Course', choice('Course', 'Watercolour for beginners', 'Bicycle repair', 'Spanish A1', 'Bread baking')),
    row('Number of places', text('Places', '1', 1, 2)),
    row('Time', choice('Time', 'Tuesday, 18:30 to 20:00', 'Thursday, 18:30 to 20:00', 'Saturday, 10:00 to 13:00')),
    r'\pard',
    head % 'Please tick',
    r'\pard\sa80 ' + check('Newsletter', 'Send me the programme for the next term', 1) + r'\par',
    r'\pard\sa80 ' + check('Reduced', 'I am entitled to the reduced fee (students, pensioners, job seekers)') + r'\par',
    r'\pard\sa80 ' + check('Terms', 'I have read the terms and conditions', 1) + r'\par',
    head % 'Fees',
    r'\pard\sa120 The fee is 84 euros for eight evenings, 56 euros at the reduced rate. Materials are included. You can cancel free of charge until one week before the first evening.\par',
    r'\pard\sb400 ______________________________\line Place, date and signature\par',
]
rtf = '\n'.join([
    r'{\rtf1\ansi\ansicpg1252\deff0\deflang2057{\fonttbl{\f0\fswiss\fcharset0 Liberation Sans;}}',
    r'{\colortbl;\red0\green0\blue0;\red31\green94\blue73;\red166\green166\blue166;}',
    r'{\info{\title Registration form}{\author Alice Example}{\creatim\yr2026\mo1\dy15\hr9\min0}}',
    r'\paperw11906\paperh16838\margl1304\margr1304\margt1134\margb1134\f0\fs22', *body, '}', ''])
target('rtf').write_bytes(rtf.encode('ascii'))
print(target('rtf'))
