# Changelog

All notable changes are documented here. This project follows Semantic
Versioning and keeps an [Unreleased] section.

## [Unreleased]

- `read --json` gives the text of a tracked move at its source. The `move_from`
  entry was empty for documents written by Word.
- `table_cell` keeps the style of the cell's first paragraph and the format of
  its first run. The new text came out plain. Everything else in the cell is
  still replaced; the help now says so.
- The help of `write`, `batch`, `comment`, and `accept-changes` says that they
  replace the input file without `--output`.
- Add `fields`, which prints a form with a number for each field, and the
  `field` operation of `write`, which ticks or fills a field by that number.
  Real forms seldom name their fields, so `checkbox` and `content_control`
  could not reach them. Legacy fields of protected forms, dates, choices, and
  boxes printed as `☐` are supported. `image` takes a field number as well.
- `checkbox` and `content_control` refuse a name that several fields share.
  They changed the first one and reported success.
- A filled placeholder becomes ordinary text. Word still greyed it out.
- A ticked box shows the character and font its author chose.
- `info`, `read`, and `find` list every field with its number and its line;
  `info` also reports the document protection.
- `read --table` prints the table only. It printed every body paragraph as well.
- Renew all locked packages. Pillow 12.3.0 had known vulnerabilities that
  13.0.0 fixes.

## [0.1.0] - 2026-07-24

- Provide an independent implementation on public `python-docx` and `lxml`
  APIs, without vendored schemas, macros, or native shims.
- Add bounded reads, transactional edit batches, atomic output, and signature
  protection.
- Add independently implemented, guarded tracked-change acceptance.
- Add an Agent Skill and Codex plugin manifest.
- Upgrade and audit all dependencies.
- Add a versioned, machine-readable Agent Contract with capabilities, doctor,
  version, and bundled JSON Schema commands.
- Add explicit document and JSON/batch limits, property tests, mypy, branch
  coverage enforcement, and a real CLI locate-edit-verify eval.
- Add CI, CodeQL, dependency review, OpenSSF Scorecard, SBOMs, and provenance
  attestations with commit-pinned GitHub Actions.
- Add architecture, threat-model, compatibility, release, support, governance,
  and public-publishing documentation.

[Unreleased]: https://github.com/evrenverse/docx-tool/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/evrenverse/docx-tool/releases/tag/v0.1.0
