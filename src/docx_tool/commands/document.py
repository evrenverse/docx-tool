"""Read-only document-model helpers based on python-docx."""

from __future__ import annotations

from collections.abc import Iterator
from typing import Any

from docx.oxml.ns import nsmap, qn

from docx_tool.commands.forms import FormField


def extract_checkboxes(fields: list[FormField]) -> list[dict]:
    """Return the checkboxes with the line of the document each stands in."""
    return [
        {"field": f.number, "id": f.name, "text": f.line, "checked": f.checked}
        for f in fields
        if f.kind == "checkbox"
    ]


def extract_content_controls(fields: list[FormField]) -> list[dict]:
    """Return the fields that take a value with the line of the document each stands in."""
    return [
        {"field": f.number, "id": f.name, "type": f.kind, "value": f.value, "text": f.line}
        for f in fields
        if f.kind != "checkbox"
    ]


def extract_revisions(document) -> list[dict]:
    """Return insertion, deletion, and move revision summaries."""
    revisions = []
    # Moved text stands in w:t; w:delText is for a move inside a deletion, and some
    # writers use it anyway. What was deleted within the moved text did not move.
    moved = ".//w:t | .//w:delText[not(ancestor::w:del[ancestor::w:moveFrom])]"
    for revision_type, element_name, text_path in (
        ("insertion", "w:ins", ".//w:t"),
        ("deletion", "w:del", ".//w:delText"),
        ("move_from", "w:moveFrom", moved),
        ("move_to", "w:moveTo", ".//w:t"),
    ):
        for element in document.element.iter(qn(element_name)):
            text = "".join(node.text or "" for node in element.xpath(text_path, namespaces=nsmap))
            revisions.append(
                {
                    "type": revision_type,
                    "author": element.get(qn("w:author"), ""),
                    "date": element.get(qn("w:date"), ""),
                    "text": text,
                }
            )
    return revisions


def iter_table_cells(document) -> Iterator[tuple[int, int, int, Any]]:
    """Yield unique table cells using one-based indices."""
    for table_index, table in enumerate(document.tables, 1):
        seen = set()
        for row_index, row in enumerate(table.rows, 1):
            for column_index, cell in enumerate(row.cells, 1):
                identity = id(cell._tc)
                if identity in seen:
                    continue
                seen.add(identity)
                yield table_index, row_index, column_index, cell


def iter_editable_paragraphs(document) -> Iterator[tuple[str, Any]]:
    """Yield body and unique table-cell paragraphs with stable locations."""
    for index, paragraph in enumerate(document.paragraphs, 1):
        yield f"P{index}", paragraph
    for table_index, row_index, column_index, cell in iter_table_cells(document):
        for paragraph_index, paragraph in enumerate(cell.paragraphs, 1):
            yield (
                f"T{table_index}:R{row_index}:C{column_index}:P{paragraph_index}",
                paragraph,
            )


def comments_data(document) -> list[dict]:
    """Return simple comment metadata and text."""
    return [
        {
            "id": comment.comment_id,
            "author": comment.author,
            "initials": comment.initials,
            "text": comment.text,
        }
        for comment in document.comments
    ]
