#!/usr/bin/env python3
"""Stock list of a seed library (CSV in UTF-8, comma) that ends with a line break, as most programs write it."""
from office import target

ROWS = '''Article,Variety,Bags,Best before,Shelf
Tomato,Crème brûlée,14,2027-03,A1
Tomato,Yellow pear,9,2027-06,A1
Bean,Purple climber,22,2028-01,A2
Radish,Eighteen days,31,2027-09,A2
Lettuce,Forellenschluß,17,2027-04,B1
Carrot,Jaune du Doubs,12,2027-11,B1
Pumpkin,Small blue,6,2028-02,B2
Basil,Genovese,25,2027-05,C1
Dill,Tall,19,2027-08,C1
Marigold,Orange,28,2028-03,C2
'''
target('csv').write_bytes(ROWS.encode())
print(target('csv'))
