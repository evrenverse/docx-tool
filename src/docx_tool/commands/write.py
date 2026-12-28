"""Apply validated, all-or-nothing DOCX edits through python-docx."""

from __future__ import annotations

import json
import sys
from copy import deepcopy
from pathlib import Path

import typer
from docx.oxml.ns import qn
from docx.shared import Inches

from docx_tool.commands.common import (
    MAX_BATCH_ITEMS,
    ensure_json_size,
    load_document,
    read_utf8,
    reject_digitally_signed,
    save_document,
)
from docx_tool.commands.document import iter_editable_paragraphs
from docx_tool.commands.forms import (
    FormField,
    find_field,
    form_fields,
    named_field,
    set_checked,
    set_picture,
    set_value,
)


def _replace_once(paragraph, search: str, replacement: str, start_at: int) -> int | None:
    """Replace one match across adjacent runs, preserving unaffected runs."""
    runs = list(paragraph.runs)
    full_text = "".join(run.text for run in runs)
    start = full_text.find(search, start_at)
    if start < 0:
        return None
    end = start + len(search)

    boundaries = []
    position = 0
    for run in runs:
        boundaries.append((position, position + len(run.text)))
        position += len(run.text)

    start_run = next(
        (index for index, (left, right) in enumerate(boundaries) if left <= start < right),
        None,
    )
    end_run = next(
        (index for index, (left, right) in enumerate(boundaries) if left < end <= right),
        None,
    )
    if start_run is None or end_run is None:
        return None

    start_offset = start - boundaries[start_run][0]
    end_offset = end - boundaries[end_run][0]
    if start_run == end_run:
        text = runs[start_run].text
        runs[start_run].text = text[:start_offset] + replacement + text[end_offset:]
        return start

    runs[start_run].text = runs[start_run].text[:start_offset] + replacement
    for index in range(start_run + 1, end_run):
        runs[index].text = ""
    runs[end_run].text = runs[end_run].text[end_offset:]
    return start


def _replace(document, search: str, replacement: str, first_only: bool) -> int:
    count = 0
    for _, paragraph in iter_editable_paragraphs(document):
        start_at = 0
        while True:
            match = _replace_once(paragraph, search, replacement, start_at)
            if match is None:
                break
            count += 1
            if first_only:
                return count
            start_at = match + len(replacement)
    return count


def _set_paragraph_text(paragraph, value: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = value
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(value)


def _set_cell_text(cell, value: str) -> None:
    """Replace everything in a cell by text that looks like its first paragraph and first run."""
    before = next(iter(cell.paragraphs), None)
    cell.text = value
    if before is None:
        return
    paragraph = cell.paragraphs[0]._p
    properties = before._p.pPr
    if before.runs:
        look = before.runs[0]._r.rPr
    else:  # Word types into an empty paragraph with the format of its paragraph mark.
        look = None if properties is None else properties.find(qn("w:rPr"))
    if look is not None:
        look = deepcopy(look)
        for change in look.xpath("w:ins|w:del|w:moveFrom|w:moveTo|w:rPrChange"):
            look.remove(change)
        paragraph.r_lst[0].insert(0, look)
    if properties is not None:
        paragraph.insert(0, properties)


def _insert_image(document, search: str, image: Path, width_inches: float) -> bool:
    for _, paragraph in iter_editable_paragraphs(document):
        for run in paragraph.runs:
            if search in run.text:
                before, _, after = run.text.partition(search)
                run.text = before
                run.add_picture(str(image), width=Inches(width_inches))
                if after:
                    run.add_text(after)
                return True
    return False


def _positive_index(value: object, name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError(f"{name} must be a positive one-based integer")
    return value


def _apply_operation(document, operation: dict, fields: list[FormField]) -> dict:
    operation_type = operation.get("type")
    if operation_type == "replace":
        search = operation.get("search")
        replacement = operation.get("value")
        if not isinstance(search, str) or not search:
            raise ValueError("replace.search must be a non-empty string")
        if not isinstance(replacement, str):
            raise ValueError("replace.value must be a string")
        first_only = operation.get("first_only", False)
        if not isinstance(first_only, bool):
            raise ValueError("replace.first_only must be a boolean")
        matches = _replace(document, search, replacement, first_only)
        if matches == 0:
            raise ValueError("search text not found in editable runs")
        return {"type": "replace", "search": search, "value": replacement, "matches": matches}

    if operation_type == "paragraph":
        index = _positive_index(operation.get("index"), "paragraph.index")
        value = operation.get("value")
        if not isinstance(value, str):
            raise ValueError("paragraph.value must be a string")
        if index > len(document.paragraphs):
            raise ValueError(f"paragraph index out of range (1-{len(document.paragraphs)})")
        _set_paragraph_text(document.paragraphs[index - 1], value)
        return {"type": "paragraph", "index": index, "value": value}

    if operation_type == "table_cell":
        table = _positive_index(operation.get("table"), "table_cell.table")
        row = _positive_index(operation.get("row"), "table_cell.row")
        column = _positive_index(operation.get("column", operation.get("col")), "table_cell.column")
        value = operation.get("value")
        if not isinstance(value, str):
            raise ValueError("table_cell.value must be a string")
        if table > len(document.tables):
            raise ValueError(f"table index out of range (1-{len(document.tables)})")
        current = document.tables[table - 1]
        if row > len(current.rows) or column > len(current.columns):
            raise ValueError("table row or column out of range")
        _set_cell_text(current.cell(row - 1, column - 1), value)
        return {
            "type": "table_cell",
            "table": table,
            "row": row,
            "column": column,
            "value": value,
        }

    if operation_type == "field":
        entry = find_field(fields, _positive_index(operation.get("field"), "field.field"))
        checked, value = operation.get("checked"), operation.get("value")
        if (checked is None) is (value is None):
            raise ValueError("field takes either checked or value")
        if checked is not None:
            if not isinstance(checked, bool):
                raise ValueError("field.checked must be a boolean")
            set_checked(entry, checked, document)
            return {"type": "field", "field": entry.number, "checked": checked, "text": entry.line}
        if not isinstance(value, str):
            raise ValueError("field.value must be a string")
        set_value(entry, value, document)
        return {"type": "field", "field": entry.number, "value": value, "text": entry.line}

    if operation_type == "checkbox":
        identifier = operation.get("id")
        checked = operation.get("checked")
        if not isinstance(identifier, str) or not identifier:
            raise ValueError("checkbox.id must be a non-empty string")
        if not isinstance(checked, bool):
            raise ValueError("checkbox.checked must be a boolean")
        set_checked(named_field(fields, identifier, checkbox=True), checked, document)
        return {"type": "checkbox", "id": identifier, "checked": checked}

    if operation_type == "content_control":
        identifier = operation.get("id")
        value = operation.get("value")
        if not isinstance(identifier, str) or not identifier:
            raise ValueError("content_control.id must be a non-empty string")
        if not isinstance(value, str):
            raise ValueError("content_control.value must be a string")
        set_value(named_field(fields, identifier, checkbox=False), value, document)
        return {"type": "content_control", "id": identifier, "value": value}

    if operation_type == "image":
        search = operation.get("search")
        image_value = operation.get("image")
        width = operation.get("width_inches", 2.0)
        number = operation.get("field")
        if (search is None) is (number is None):
            raise ValueError("image takes either search or field")
        if number is None and (not isinstance(search, str) or not search):
            raise ValueError("image.search must be a non-empty string")
        if not isinstance(image_value, str):
            raise ValueError("image.image must be a path string")
        image = Path(image_value)
        if not image.is_file():
            raise ValueError(f"image file not found: {image}")
        if isinstance(width, bool) or not isinstance(width, int | float) or width <= 0:
            raise ValueError("image.width_inches must be a positive number")
        done = {"type": "image", "image": str(image), "width_inches": width}
        if number is not None:
            entry = find_field(fields, _positive_index(number, "image.field"))
            set_picture(entry, image, float(width), document)
            return {**done, "field": number, "text": entry.line}
        if not _insert_image(document, str(search), image, float(width)):
            raise ValueError("image marker not found inside one editable run")
        return {**done, "search": search}

    raise ValueError(f"unknown operation type: {operation_type}")


def write(
    file: Path = typer.Argument(..., help="Path to the DOCX file."),
    changes: str = typer.Argument(..., help="JSON file with operations, or '-' for stdin."),
    output: Path | None = typer.Option(
        None, "--output", "-o", help="Output DOCX path. Default: replace the input file."
    ),
    output_json: bool = typer.Option(False, "--json", help="Output a structured result."),
) -> None:
    """Apply a validated, all-or-nothing JSON edit batch.

    Text keeps the format it replaces: that of the first matched run
    (replace), or of the first run and its paragraph (paragraph, table_cell).
    A paragraph edit removes images in it. A table_cell edit replaces
    everything in the cell by one paragraph: further paragraphs, images,
    nested tables and form fields in it are gone.
    """
    document = load_document(file)
    reject_digitally_signed(file)
    if changes == "-":
        raw = sys.stdin.read()
    else:
        changes_path = Path(changes)
        if not changes_path.is_file():
            typer.echo(f"Error: changes file not found: {changes}", err=True)
            raise typer.Exit(code=1)
        raw = read_utf8(changes_path, "changes file")
    ensure_json_size(raw)

    try:
        operations = json.loads(raw)
    except json.JSONDecodeError as exc:
        typer.echo(f"Error: invalid JSON: {exc}", err=True)
        raise typer.Exit(code=1)
    if not isinstance(operations, list):
        typer.echo("Error: JSON must be an array of operation objects", err=True)
        raise typer.Exit(code=1)
    if len(operations) > MAX_BATCH_ITEMS:
        typer.echo(f"Error: batch exceeds {MAX_BATCH_ITEMS} operations", err=True)
        raise typer.Exit(code=2)

    fields = form_fields(document)
    applied = []
    failures = []
    for index, operation in enumerate(operations):
        if not isinstance(operation, dict):
            failures.append({"index": index, "reason": "operation must be an object"})
            continue
        try:
            applied.append(_apply_operation(document, operation, fields))
        except (TypeError, ValueError) as exc:
            failures.append(
                {
                    "index": index,
                    "type": operation.get("type"),
                    "reason": str(exc),
                }
            )

    output_path = output or file
    if failures:
        if output_json:
            typer.echo(
                json.dumps(
                    {
                        "file": output_path.name,
                        "applied": [],
                        "failed": failures,
                        "written": False,
                    },
                    indent=2,
                    ensure_ascii=False,
                )
            )
        else:
            for failure in failures:
                typer.echo(
                    f"Error: operation {failure['index']}: {failure['reason']}",
                    err=True,
                )
        raise typer.Exit(code=1)

    save_document(document, output_path)
    result = {
        "file": output_path.name,
        "applied": applied,
        "failed": [],
        "written": True,
    }
    if output_json:
        typer.echo(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        typer.echo(f"Written: {len(applied)} operations to {output_path.name}")
