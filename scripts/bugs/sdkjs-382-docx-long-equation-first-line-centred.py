#!/usr/bin/env python3
"""Report about water use (DOCX) with an equation that is too long for one line."""
from docx import document, p, section
from office import escape, save, target


def m(text):
    return f'<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>{escape(text)}</m:t></m:r>'


def equation(text):
    """Display equation, "centred as a group": the block is in the centre, its lines start at the same edge"""
    return p(f'<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>{m(text)}</m:oMath></m:oMathPara>')


READINGS = [1312, 1287, 1345, 1402, 1398, 1421, 1377, 1290, 1266, 1318, 1354, 1409, 1433, 1386, 1301, 1279, 1322, 1367, 1415, 1428, 1391, 1308, 1284, 1339, 1376, 1420, 1437, 1402]
body = (
    p('Water use of the swimming pool, February 2026', 'Title')
    + p('The meter is read every evening after closing time. This note shows how the monthly figure for the Sampletown pool was calculated.')
    + p('Total', 'Heading1') + p('The 28 daily readings, in cubic metres times ten, are added up:')
    + equation('Total=' + '+'.join(map(str, READINGS)) + f'={sum(READINGS)}')
    + p('Average', 'Heading1') + p('Divided by the number of days, the pool used this much water per day:')
    + equation(f'Average={sum(READINGS)}/28={sum(READINGS) / 28:.1f}')
    + p('Result', 'Heading1') + p('The use is highest on Fridays and Saturdays, when the filters are cleaned after closing time. Compared with February 2025, the pool used 3 percent less water.')
    + p('Alice Example checks the meter again in March, because the display was hard to read on two evenings.') + section())
save(target('docx'), document('Water use, February 2026', body, extra_ns=' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'))
