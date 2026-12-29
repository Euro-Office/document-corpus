#!/usr/bin/env python3
"""Lab sheet of a school (DOCX). The small numbers in formulas and units are lowered or raised by a number of points."""
import re
from docx import document, p, r, section, table
from office import save, target


def formula(text):
    """H_2_O -> lowered 2, cm^3^ -> raised 3. The font size stays the same as in Word's font dialog, tab Advanced"""
    return ''.join(r(t[1:-1], f'<w:position w:val="{-6 if t[0] == "_" else 8}"/>') if t[:1] in '_^' else r(t) for t in re.split(r'(_\d+_|\^\d+\^)', text) if t)


body = (
    p('Lab sheet 4: testing for carbon dioxide', 'Title')
    + p(formula('Goal: show that the air we breathe out contains more CO_2_ than fresh air.'))
    + table([4700, 2180, 2180], [('Material', 'Formula', 'Amount'), ('Lime water', formula('Ca(OH)_2_'), formula('50 cm^3^')), ('Baking soda', formula('NaHCO_3_'), '5 g'),
                                 ('Vinegar', formula('C_2_H_4_O_2_'), formula('20 cm^3^')), ('Distilled water', formula('H_2_O'), formula('100 cm^3^'))])
    + p('Method', 'Heading1')
    + p(formula('Pour 25 cm^3^ of lime water into each of two glasses. Blow through a straw into the first glass for one minute. Use the hand pump to blow fresh air into the second glass.'))
    + p(formula('The lime water in the first glass turns milky because CaCO_3_ is formed. The second glass stays clear.'))
    + p('Questions', 'Heading1')
    + p(formula('1. Which gas is needed to form CaCO_3_ from Ca(OH)_2_?')) + p(formula('2. Mix baking soda and vinegar. How can you show that CO_2_ is set free?'))
    + p(formula('3. The classroom has a volume of 180 m^3^. How much CO_2_ is in it if its share is 0.1 percent?'))
    + p('Wear safety glasses. Wash your hands after the experiment.') + section())
save(target('docx'), document('Lab sheet 4', body))
