#!/usr/bin/env python3
"""Instructions for a computer course (DOCX). The text uses the font Times, the commands use Courier."""
from docx import document, p, r, section
from office import save, target


def mono(text):
    return p(r(text, '<w:rFonts w:ascii="Courier" w:hAnsi="Courier" w:cs="Courier"/><w:sz w:val="20"/>'), 'BodyText', '<w:spacing w:after="0"/><w:ind w:left="567"/>')


gap = '<w:spacing w:before="140"/>'
body = (
    p('Course sheet 3: files and folders', 'Title')
    + p('This sheet belongs to the evening course at the Sampletown adult education centre. Work in pairs and write down what you see.')
    + p('Look around', 'Heading1') + p('Open the terminal and list what is in your home folder. The first column shows the rights, the last column the name.')
    + mono('$ ls -l') + mono('drwxr-xr-x  2 alice  course  4096 Jan 15 19:02 letters') + mono('drwxr-xr-x  2 alice  course  4096 Jan 15 19:04 photos') + mono('-rw-r--r--  1 alice  course   812 Jan 15 19:10 notes.txt')
    + p('In a font with fixed width the columns stand exactly below each other. That is why commands are printed in Courier.', 'BodyText', gap)
    + p('Create a folder', 'Heading1') + p('Create a folder for the course and copy your notes into it. The computer does not answer if everything went well.')
    + mono('$ mkdir course') + mono('$ cp notes.txt course/') + mono('$ ls course') + mono('notes.txt')
    + p('Questions', 'Heading1', gap) + p('Which of the entries in the first list are folders? How can you see it? What happens if you create the folder a second time?')
    + p('Bring your answers to the next evening on 22 January 2026.') + section())
save(target('docx'), document('Course sheet 3', body, fonts='w:ascii="Times" w:hAnsi="Times" w:cs="Times"'))
