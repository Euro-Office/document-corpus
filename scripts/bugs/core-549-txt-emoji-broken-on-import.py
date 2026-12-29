#!/usr/bin/env python3
"""Notes of a club meeting as plain text (UTF-8) with emoji in some lines."""
from office import target

TEXT = '''Running club Sampletown: notes of 12 January 2026

Present: Alice, Bob, Carol, Dan and Erin

1. Spring run \U0001F3C3
The run takes place on Sunday, 12 April. Start is at 10:00 at the sports ground.
Bob asks the town for the permit. Carol orders 150 numbers.

2. Food and drinks
Erin bakes four cakes \U0001F370 and Dan brings water and apples \U0001F34E for the finish.
The café on Mill Lane lends us 60 cups.

3. New shirts
The club shirts will be green \U0001F455 this year. They cost 18 € each.

Next meeting: 9 February 2026, 19:00
'''
target('txt').write_text(TEXT, encoding='utf-8')
print(target('txt'))
