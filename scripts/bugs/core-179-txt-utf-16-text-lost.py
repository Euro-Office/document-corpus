#!/usr/bin/env python3
"""Text for the signs of a nature trail in five languages (TXT), saved as UTF-16 with a byte order mark like "Unicode" in Windows Notepad."""
from office import target

TEXT = '''Nature trail around the mill pond
Texts for the signs, version of 15 January 2026

Sign 1: Start
English: The trail is 2.4 km long. Please keep dogs on a lead.
Deutsch: Der Weg ist 2,4 km lang. Bitte führen Sie Hunde an der Leine.
Français: Le sentier mesure 2,4 km. Merci de tenir les chiens en laisse.
Polski: Ścieżka ma 2,4 km długości. Prosimy trzymać psy na smyczy.
Ελληνικά: Η διαδρομή έχει μήκος 2,4 χλμ. Κρατάτε τους σκύλους με λουρί.

Sign 2: Mill pond
English: Frogs and newts live here from March to September.
Deutsch: Von März bis September leben hier Frösche und Molche.
Français: Grenouilles et tritons vivent ici de mars à septembre.
Polski: Od marca do września żyją tu żaby i traszki.
Ελληνικά: Εδώ ζουν βάτραχοι και τρίτωνες από τον Μάρτιο έως τον Σεπτέμβριο.

Questions: trail@example.org
'''
target('txt').write_bytes(b'\xff\xfe' + TEXT.replace('\n', '\r\n').encode('utf-16-le'))
print(target('txt'))
