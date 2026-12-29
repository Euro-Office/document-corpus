#!/usr/bin/env python3
"""Shift plan (XLSX) with a password on the workbook structure: sheets cannot be added, renamed or deleted."""
from office import save, target
from xlsx import CELL, HEAD, PAGE, TITLE, VIEW, cells, cols, line, put, sheet_data, style_part, workbook

import base64, hashlib

PEOPLE = ['Alice Example', 'Bob Example', 'Carol Example', 'Dan Example']
DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
sheets = {}
for week in (3, 4):
    cells.clear()
    put('A1', f'Shift plan information desk, week {week}', TITLE)
    line(3, ['Day', '08:00 to 12:00', '12:00 to 16:00', '16:00 to 20:00'], HEAD)
    for r, day in enumerate(DAYS):
        line(r + 4, [day] + [PEOPLE[(r + i + week) % 4] for i in range(3)], CELL)
    put('A10', 'Please arrange swaps among yourselves and tell the office.')
    sheets[f'Week {week}'] = VIEW + cols(16, 20, 20, 20) + sheet_data() + PAGE
# Password "sample", hashed the way spreadsheet programs do it
salt, rounds = bytes(range(16)), 100000
key = hashlib.sha512(salt + 'sample'.encode('utf-16-le')).digest()
for i in range(rounds):
    key = hashlib.sha512(key + i.to_bytes(4, 'little')).digest()
lock = (f'<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="{base64.b64encode(key).decode()}" workbookSaltValue="{base64.b64encode(salt).decode()}" '
        f'workbookSpinCount="{rounds}" lockStructure="1"/>')
files = workbook('Shift plan', sheets, style_part('27506B'))
files['xl/workbook.xml'] = files['xl/workbook.xml'].replace('<sheets>', lock + '<sheets>')
save(target('xlsx'), files)
