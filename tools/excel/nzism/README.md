# Import the New Zealand Information Security Manual

Run these commands from the repository root with the NZISM export in
`nzism.xml.zip`. You can also supply an uncompressed XML file. The second
argument sets the output directory and resolves relative input paths.

```sh
uv run --python 3.14 --with-requirements tools/requirements.txt \
  tools/excel/nzism/prep_nzism.py "$PWD/nzism.xml.zip" tools/excel/nzism 4.0 DEFEND
uv run --directory backend --frozen python ../tools/check_library_v2.py \
  ../tools/excel/nzism/nzism-4.xlsx
uv run --python 3.14 --with-requirements tools/requirements.txt \
  tools/convert_library_v2.py tools/excel/nzism/nzism-4.xlsx \
  --output backend/library/libraries/nzism-4.yaml
```

The major edition determines the filename and URNs. The first v4 library
starts at revision 1. For later updates to the same edition, increment
`version` in `library_meta` before converting to YAML.

Each paragraph with a compliance level becomes one assessable control.
The importer creates groups for the classification and compliance pairs in
the export.

When rebuilding v3, use the converter directly after generating the workbook.
The v2 checker rejects spaces and slashes in the published v3 group IDs.
The importer preserves those IDs so existing audit selections continue to match.

The workbook contains text only. Standalone figures refer back to the
manual, and long glossary entries continue in non-assessable child rows
to stay within Excel's cell limit.

Run the conversion tests without downloading the manual.

```sh
uv run --python 3.14 --with-requirements tools/requirements.txt \
  python -m unittest tools.excel.nzism.test_prep_nzism
```
