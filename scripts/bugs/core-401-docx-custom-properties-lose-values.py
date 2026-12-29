#!/usr/bin/env python3
"""Rental agreement for a meeting room (DOCX) with custom document properties: text, decimal number, yes/no and date."""
from docx import document, p, section, table
from office import REL, XML, save, target

PROPERTIES = [('Contract number', 'lpwstr', 'R-2026-031'), ('Price per hour', 'r8', '42.5'), ('Deposit paid', 'bool', 'true'), ('Rental date', 'filetime', '2026-03-14T00:00:00Z')]
body = (
    p('Rental agreement R-2026-031', 'Title')
    + p('The Sampletown community centre rents the meeting room on the first floor to Dave Example for a family party.')
    + table([3200, 5860], [('Item', 'Agreement'), ('Date', '14 March 2026'), ('Time', '14:00 to 20:00'), ('Room', 'Meeting room, first floor, up to 40 people'),
                           ('Price', '42.50 euros per hour, 255.00 euros in total'), ('Deposit', '100.00 euros, paid on 12 January 2026')])
    + p('Rules', 'Heading1')
    + p('The room has to be left tidy. Tables and chairs go back to their places. Music has to stop at 19:30. The kitchen can be used, dishes are in the left cupboard.')
    + p('The key is handed out one hour before the start and returned to the letter box afterwards. The deposit is paid back within a week if nothing is damaged.')
    + p('Signatures', 'Heading1') + p('Community centre: Alice Example') + p('Tenant: Dave Example') + section())
files = document('Rental agreement R-2026-031', body)
props = XML + ('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
               + ''.join(f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i}" name="{n}"><vt:{t}>{v}</vt:{t}></property>' for i, (n, t, v) in enumerate(PROPERTIES, 2)) + '</Properties>')
files['docProps/custom.xml'] = props
files['[Content_Types].xml'] = files['[Content_Types].xml'].replace('</Types>', '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>')
files['_rels/.rels'] = files['_rels/.rels'].replace('</Relationships>', f'<Relationship Id="rId4" Type="{REL}/custom-properties" Target="docProps/custom.xml"/></Relationships>')
save(target('docx'), files)
