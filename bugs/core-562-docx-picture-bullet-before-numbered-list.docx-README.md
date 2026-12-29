# Picture bullet before the list definitions (DOCX)

Fixed in https://github.com/Euro-Office/core/pull/562

Instructions for a compost bin. The list "What you need" has a green leaf as bullet, the list "How to build it" is numbered. The picture bullet comes first in the numbering part, before the definitions of both lists.

## Steps

1. Convert the file to PDF, or open it in the editor and save it as DOCX

- Expected: leaves in the first list, the numbers 1 to 5 in the second list
- Actual: according to the pull request, the lists lose their numbers. This was not seen: the numbers are kept. The leaves are shown as round dots instead. The editor was not checked

## Versions

- Not reproduced with 9.3.1-beta.1 (conversion to PDF, ODT and the editor format, and from there back to DOCX)
- The development build of 2026-12-27, which has the fix, gives the same result, also with dots instead of leaves
- The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-562-docx-picture-bullet-before-numbered-list.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
