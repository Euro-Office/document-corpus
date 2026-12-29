# Document corpus

Office documents for regression tests, feature tests and day-to-day development.

## Layout

| Folder      | Purpose                                   | Naming                                  |
|-------------|-------------------------------------------|-----------------------------------------|
| `bugs/`     | Minimal reproducers for reported bugs     | `<repo>-<issue#>-description.ext`      |
| `features/` | One file per feature under test           | `<feature>.ext`, e.g. `tracked-changes.docx` |
| `samples/`  | Realistic documents for general dev use   | descriptive kebab-case                  |
| `scripts/`  | Generators and checks for sample files    | `generate-<ext>.py`, `check-<ext>.py`, `bugs/<bug file>.py` |

- Use lowercase kebab-case names, no subfolders in `bugs/`, `features/` and `samples/`.
- CI checks names with [`.github/check-filenames.sh`](.github/check-filenames.sh), run it locally before committing.
- Bug files are prefixed with the lowercase Euro-Office repo name (underscores become hyphens) and issue number (or the number of the pull request with the fix, if there is no issue), e.g. `core-157-…`, `documentserver-215-…`, `build-tools-12-…`.
- Bugs that need several files share that prefix, e.g. `core-1234-source.docx`, `core-1234-roundtrip.odt`.

## Generated samples

The `*-ooxml-kitchen-sink-test` files are written by the scripts in `scripts/`. Change the script, not the file, then regenerate and check it:

```sh
python3 scripts/generate-xlsx.py samples/spreadsheet-editor-ooxml-kitchen-sink-test.xlsx
python3 scripts/check-xlsx.py samples/spreadsheet-editor-ooxml-kitchen-sink-test.xlsx
```

- Use Python 3.12 or newer, older versions fail or write slightly different values
- Validating against the ECMA-376 schemas needs `xmllint` and a local copy of the schemas, the header of each check script lists its arguments
- Open the file in Microsoft Office as well: the schemas do not catch everything that Office rejects

## Generated bug files

Most files in `bugs/` come from a script with the same name in `scripts/bugs/`. Change the script, not the file, then run it, for example:

```sh
python3 scripts/bugs/core-341-odt-form-letter-merge-fields-lost.py
```

`scripts/bugs/office.py` holds the parts that all of them share, `xlsx.py`, `ods.py`, `docx.py` and `odt.py` next to it the tables, styles and packages of one format. After a change there, run all scripts: `git status` must not show changed documents.

## Sidecar notes

Add a `<filename>-README.md` next to a file to describe it, e.g. `core-1234-table-border-lost.docx-README.md`.
Keep the extension in the name so files with the same stem stay distinct.

Useful content: issue link, steps to reproduce, expected vs. actual result, source of the file.

## Licensing

This repository follows the [REUSE](https://reuse.software) specification.

- Everything defaults to `CC0-1.0` via [`REUSE.toml`](REUSE.toml).
- Files under a different license get an override entry in `REUSE.toml`:

  ```toml
  [[annotations]]
  path = "samples/example-report.pdf"
  precedence = "override"
  SPDX-FileCopyrightText = "2026 Example Org"
  SPDX-License-Identifier = "CC-BY-4.0"
  ```

- Add the full license text to `LICENSES/` with `reuse download <SPDX-ID>`.
- Check with `reuse lint` before committing.

License information belongs in `REUSE.toml`, not in sidecar READMEs, so tooling can verify it.

## What may be added

- Only files you created yourself, or files whose license allows redistribution.
- No files from user bug reports unless the reporter explicitly agreed. Recreate a minimal reproducer instead.
- No personal or confidential data. Check document metadata (author, comments, tracked changes) before committing.
