#!/usr/bin/env python3
"""Registration form for a summer camp (XLSX): five cells accept only certain entries and explain them."""
from office import escape, save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cols, line, put, sheet_data, style_part, workbook, xf

FIELDS = [('Name of the child', 'Hana Example'), ('Age', 11), ('T-shirt size', 'M'), ('Swimming badge', 'Bronze'), ('Weeks', 2), ('Phone of the parents', '555 0123')]
put('A1', 'Summer camp 2026: registration', TITLE)
put('A2', 'Please fill in one form per child and send it to camp@example.org by 30 April.')
line(4, ['Question', 'Answer'], HEAD)
for n, item in enumerate(FIELDS, 5):
    line(n, item, [CELL, 6])
put('A12', 'The camp is for children from 8 to 14 years. Prices: 120 per week, 200 for two weeks.')


def rule(ref, attrs, title, message, *formulas):
    return (f'<dataValidation {attrs} allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{title}" error="{message}" promptTitle="{title}" prompt="{message}" sqref="{ref}">'
            + ''.join(f'<formula{i}>{escape(f)}</formula{i}>' for i, f in enumerate(formulas, 1)) + '</dataValidation>')


rules = [rule('B6', 'type="whole"', 'Age', 'A whole number from 8 to 14', '8', '14'), rule('B7', 'type="list"', 'Size', 'S, M, L or XL', '"S,M,L,XL"'),
         # A list inside a formula instead of a list to choose from
         rule('B8', 'type="custom"', 'Badge', 'None, Bronze, Silver or Gold', 'OR(B8={"None","Bronze","Silver","Gold"})'),
         rule('B9', 'type="whole" operator="lessThanOrEqual"', 'Weeks', 'At most 3 weeks', '3'), rule('B10', 'type="textLength" operator="greaterThan"', 'Phone', 'At least 6 characters', '5')]
form = VIEW + cols(30, 30) + sheet_data() + f'<dataValidations count="{len(rules)}">{"".join(rules)}</dataValidations>' + PAGE
save(target('xlsx'), workbook('Summer camp registration', {'Registration': form}, style_part('00695C', [xf(0, 0, 3, 1, '<alignment horizontal="left"/>')])))
