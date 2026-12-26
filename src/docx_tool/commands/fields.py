"""Show the form fields of a document the way a person reads the form."""

import json
from pathlib import Path

import typer

from docx_tool.commands.common import load_document
from docx_tool.commands.forms import form_fields, form_lines, protection

# The question often stands in the lines above, the label of a signature line below.
LINES_ABOVE, LINES_BELOW = 2, 1


def fields(
    file: Path = typer.Argument(..., help="Path to the DOCX file."),
    output_json: bool = typer.Option(False, "--json", help="Output as JSON."),
) -> None:
    """List every form field with its number and the line it stands in."""
    document = load_document(file)
    entries = form_fields(document)
    protected = protection(document)
    if output_json:
        listed = []
        for entry in entries:
            item: dict = {"field": entry.number, "kind": entry.kind, "id": entry.name}
            if entry.kind == "checkbox":
                item["checked"] = entry.checked
            else:
                item["value"] = entry.value
            if entry.placeholder:
                item["placeholder"] = entry.placeholder
            if entry.options:
                item["options"] = entry.options
            if entry.max_length is not None:
                item["max_length"] = entry.max_length
            if entry.locked:
                item["locked"] = True
            listed.append({**item, "text": entry.line})
        data = {"file": file.name, "protection": protected, "fields": listed}
        typer.echo(json.dumps(data, indent=2, ensure_ascii=False))
        return

    typer.echo(
        f"File: {file.name} | Form fields: {len(entries)}"
        + (f" | Protected: {protected}" if protected else "")
    )
    lines = [entry for entry in form_lines(document, entries) if entry[0]]
    shown = {
        near
        for index, (_, numbers) in enumerate(lines)
        if numbers
        for near in range(index - LINES_ABOVE, index + LINES_BELOW + 1)
        if 0 <= near < len(lines)
    }
    previous = -1
    for index in sorted(shown):
        if index != previous + 1:
            typer.echo("…")
        typer.echo(lines[index][0])
        previous = index
