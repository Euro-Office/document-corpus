# Web links of an ODT that open in a new window lead nowhere

Fixed in https://github.com/Euro-Office/core/pull/247

A newsletter with three web links. All of them have the target frame `_blank`, which means "open in a new window".

## Steps

1. Convert the file to DOCX
2. Look at the three links, for example "route description"

- Expected: they lead to the web addresses, for example `https://www.example.org/rides/water-tower`, and keep the target frame
- Actual: they become links to a bookmark that does not exist, named like the address without its first letter (`ttps://www.example.org/rides/water-tower`). The addresses are no longer link targets

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-247-odt-links-in-new-window-broken.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
