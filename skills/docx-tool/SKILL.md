---
name: docx-tool
description: Inspect, search, read, edit, comment, accept supported tracked changes in, convert, and export Microsoft Word DOCX documents with the docx-tool CLI. Use when an agent must work with DOCX paragraphs, tables, cells, form fields, checkboxes, comments, images, or revisions while keeping reads bounded, using one-based addresses, applying edits transactionally, and verifying the output.
---

# DOCX Tool

Use `docx-tool` instead of writing a one-off Word-processing script for
everything it covers: text, table cells, form fields, pictures, comments, and
tracked changes that are there. It cannot create a document, add or delete
paragraphs, table rows, or form fields, or change formatting. For those, use
another tool on a copy and say so in your report.

## Prepare

1. If `command -v docx-tool` finds nothing, run `uv tool install .` in a checkout
   of this repository, otherwise
   `uv tool install git+https://github.com/evrenverse/docx-tool`.
2. Run `docx-tool schema batch` before you write structured input.
3. Work on a copy unless the user explicitly wants an in-place edit.
4. `convert` and `export-pdf` need LibreOffice. Run `docx-tool doctor --json`
   before you use them; it shows whether LibreOffice is installed.

## Inspect before editing

1. Run `docx-tool info <file> --json`.
2. Use `find`, `read --paragraphs`, or `read --table --cells`.
3. Remember that all DOCX addresses are one-based.
4. Avoid an unscoped full read when bounded content is enough.

`info`, `find`, `read`, and `replace` do not see text in headers, footers,
footnotes, text boxes, or nested tables. A `find` without matches therefore does
not prove that a text is gone from the document; name the unchecked parts when
the user asked for a document-wide change. `find` and `read` show hyperlink
text, but `replace` does not change it. Form fields are the exception: `fields`
lists those in text boxes and nested tables too, with the line around each.

## Fill a form

1. Run `docx-tool fields <file>`; it prints each field with its number inside
   the line it belongs to. If it lists fields, fill those and nothing else:
   in a document protected for forms, other edits touch the author's text.
2. Fill all of them in one `write` with `{"type": "field", ...}` operations.
3. Run `fields` again and compare every line with the intended answer.

## Edit and verify

1. Prefer one `write` or `batch` operation for related edits. Without
   `--output`, `write`, `batch`, `comment`, and `accept-changes` replace the
   input file.
2. Treat any failed operation as a failed transaction; the CLI writes nothing.
3. Read every changed paragraph or table cell back with `--json`.
4. Report the output path and any round-trip limitation.

Use `comment` only for an entire ordinary body paragraph. Do not use this CLI
to rewrite a digitally signed DOCX.

In a document with tracked changes, the paragraphs and table cells of `read` and
`find` leave out inserted and moved text as well as deleted text; only the lines
of `fields` show it. To read the final wording, run
`docx-tool accept-changes <file> --output <copy>` and read the copy. `replace`
and `paragraph` do not change text inside a revision.

Inspect revisions before `accept-changes`: every `read --json`, even one scoped
to `--paragraphs 1`, returns the complete `revisions` list, without positions.
The list holds insertions, deletions, and moves in the document body only.
`accept-changes` also accepts formatting, row, and cell changes and changes in
headers, footers, and notes; it aborts if unsupported change markup remains.

Read [references/cli.md](references/cli.md) when exact syntax, operation
schemas, or LibreOffice requirements are needed.
