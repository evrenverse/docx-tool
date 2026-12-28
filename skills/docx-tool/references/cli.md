# CLI reference

Use `docx-tool <command> --help` as the authoritative option reference. All
document addresses are one-based; only `failed[].index` in the result of a
rejected `write` counts operations from zero. `find` exits 1 when nothing
matches.

## Agent discovery

```bash
docx-tool capabilities --json
docx-tool doctor --json
docx-tool doctor --json --require libreoffice
docx-tool schema
docx-tool schema batch
docx-tool version --json
```

Use bundled schemas instead of inferring structured input. The contract reports
hard input limits and whether each command mutates files.

## Inspect

```bash
docx-tool info document.docx --json
docx-tool find document.docx "Project owner" --json
docx-tool read document.docx --paragraphs 2,5 --json
docx-tool read document.docx --table 1 --cells 1:1,2:3 --json
docx-tool fields form.docx
docx-tool fields form.docx --json
```

## Modify

```bash
docx-tool write document.docx changes.json --output result.docx --json
docx-tool comment result.docx --paragraph 2 --text "Verify this." --author Reviewer
docx-tool accept-changes reviewed.docx --output accepted.docx --json
```

`write` takes a JSON array with operation types `replace`, `paragraph`,
`table_cell`, `field`, `checkbox`, `content_control`, and `image`. Run
`docx-tool schema batch` for the schema. Any failure prevents all output.

`replace` keeps the format of the first matched run. `paragraph` keeps the
paragraph style and the format of the first run, and removes images in the
paragraph. `table_cell` replaces everything in the cell by one paragraph that
keeps the style of the cell's first paragraph and the format of its first run:
further paragraphs, images, nested tables, and form fields in the cell are gone.
A read-back shows text only, neither format nor images. Prefer `replace` when the
old text is known, and `field` for a form field.

## Fill a form

`fields` prints the lines of the form with a marker for each field, such as
`[12 ☐] Yes` or `[13 text: ]`. Fill them by number:

```json
[
  {"type": "field", "field": 12, "checked": true},
  {"type": "field", "field": 13, "value": "Example Ltd"},
  {"type": "image", "field": 14, "image": "signature.png", "width_inches": 2}
]
```

The result repeats the line of each filled field, so a wrong number shows. A
field marked `locked` was closed by the author and is refused.

## Convert

```bash
docx-tool convert legacy.doc --output modern.docx
docx-tool export-pdf modern.docx --output modern.pdf
```

These two commands require LibreOffice. Core inspection and editing do not.
