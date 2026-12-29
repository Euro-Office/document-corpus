#!/usr/bin/env python3
"""Report on a bird count (DOCX). A section break after the text puts the endnotes on a page of their own."""
from docx import document, p, r, section, table
from office import W, save, target

NOTES = ['Counting rules of the Sampletown nature group, version of 2024.', 'Weather station at the school, 10 January 2026, 9:00.', 'Report of 2025, page 2. The count of 2024 was cancelled because of storm.']


def note(i):
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="{i}"/></w:r>'


body = (
    p('Winter bird count 2026', 'Title')
    + p(r('Fourteen people counted the birds in the gardens and parks of Sampletown on 10 January. Each group watched one place for an hour and wrote down the highest number of birds seen at the same time.') + note(1))
    + p(r('It was a cold and clear morning with minus three degrees and no wind.') + note(2))
    + table([4000, 2530, 2530], [('Bird', '2025', '2026'), ('House sparrow', '212', '231'), ('Great tit', '148', '139'), ('Blackbird', '77', '64'), ('Robin', '31', '35'), ('Woodpecker', '4', '6')])
    + p('Results', 'Heading1')
    + p(r('Sparrows are the most common birds again. The number of blackbirds went down for the second time.') + note(3))
    + p('The next count is on 9 January 2027. New helpers are welcome, binoculars can be borrowed.', 'BodyText', section())
    # Last section: new page, one empty paragraph, the endnotes follow it
    + p('', '') + section(kind='nextPage'))
endnotes = (f'<w:endnotes xmlns:w="{W}"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>'
            '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>'
            + ''.join(f'<w:endnote w:id="{i}">' + p('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteRef/></w:r>' + r(' ' + t)) + '</w:endnote>' for i, t in enumerate(NOTES, 1)) + '</w:endnotes>')
save(target('docx'), document('Winter bird count 2026', body, parts={'endnotes.xml': ('endnotes', endnotes)}))
