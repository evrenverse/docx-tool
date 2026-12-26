"""Form fields: content controls, legacy form fields, and boxes printed as a character.

Real forms rarely name their fields, so a field is addressed by its number in document order.
"""

from __future__ import annotations

from collections.abc import Iterator
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.run import Run

_W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"
_BOXES = {"☐": False, "☒": True, "☑": True}
_SYMBOL_FONTS = ("Wingdings", "Webdings", "Symbol")
_OFF = {"0", "false", "off"}
# A longer table row is a layout grid, not one line of a form.
_ROW_LIMIT = 600


@dataclass
class FormField:
    """One field a person could fill in Word."""

    kind: str  # checkbox, text, date, or choice
    element: Any  # w:sdt, the w:fldChar that begins a legacy field, or the w:t with the box
    name: str = ""
    value: str = ""
    placeholder: str = ""
    checked: bool = False
    options: list[str] = field(default_factory=list)
    open_choice: bool = False
    max_length: int | None = None
    locked: bool = False
    offset: int = 0  # of the box in its w:t
    separator: Any = None  # the run after which a legacy text field shows its value
    results: list[Any] = field(default_factory=list)  # the runs that show it
    number: int = 0
    line: str = ""


def _val(element, tag: str) -> str | None:
    child = element.find(qn(tag))
    return None if child is None else child.get(qn("w:val"))


def _on(element, tag: str) -> bool:
    """Whether an OOXML on/off child is present and not switched off."""
    child = element.find(qn(tag))
    return child is not None and child.get(qn("w:val"), "1").lower() not in _OFF


def _text(element) -> str:
    """The text of the element, a line break or tab as a space."""
    return "".join(
        (node.text or "") if node.tag == qn("w:t") else " "
        for run in element.iter(qn("w:r"))
        for node in run.iterchildren(qn("w:t"), qn("w:br"), qn("w:tab"))
    )


def _sdt_field(sdt) -> FormField | None:
    properties, content = sdt.find(qn("w:sdtPr")), sdt.find(qn("w:sdtContent"))
    if properties is None or content is None:
        return None
    if any(properties.find(qn(tag)) is not None for tag in ("w:docPartObj", "w:docPartList")):
        return None
    if any(properties.find(qn(tag)) is not None for tag in ("w:group", "w:picture")):
        return None
    found = FormField(
        kind="text",
        element=sdt,
        name=_val(properties, "w:alias") or _val(properties, "w:tag") or "",
        locked=_val(properties, "w:lock") in {"contentLocked", "sdtContentLocked"},
    )
    box = properties.find(qn("w14:checkbox"))
    if box is not None:
        state = box.find(qn("w14:checked"))
        found.kind = "checkbox"
        found.checked = state is not None and state.get(qn("w14:val"), "1").lower() not in _OFF
        return found
    unanswered = properties.find(qn("w:showingPlcHdr")) is not None
    # A control around other fields, a table, or a written section is a frame, not a field.
    if any(content.find(f".//{qn(tag)}") is not None for tag in ("w:sdt", "w:ffData", "w:tr")):
        return None
    paragraphs = content.findall(f".//{qn('w:p')}")
    if not unanswered and len(paragraphs) > 1:
        return None
    if properties.find(qn("w:date")) is not None:
        found.kind = "date"
    for tag in ("w:dropDownList", "w:comboBox"):
        choice = properties.find(qn(tag))
        if choice is not None:
            found.kind, found.open_choice = "choice", tag == "w:comboBox"
            found.options = [
                item.get(qn("w:displayText")) or item.get(qn("w:value"))
                for item in choice.findall(qn("w:listItem"))
                if item.get(qn("w:value"))
            ]
    shown = " ".join(map(_text, paragraphs or [content])).strip()
    if unanswered:
        found.placeholder = shown
    else:
        found.value = shown
    return found


def _legacy_field(begin, data) -> FormField | None:
    found = FormField(
        kind="text",
        element=begin,
        name=_val(data, "w:name") or "",
        locked=data.find(qn("w:enabled")) is not None and not _on(data, "w:enabled"),
    )
    box, choice = data.find(qn("w:checkBox")), data.find(qn("w:ddList"))
    text = data.find(qn("w:textInput"))
    if box is not None:
        found.kind = "checkbox"
        state = "w:checked" if box.find(qn("w:checked")) is not None else "w:default"
        found.checked = _on(box, state)
    elif choice is not None:
        found.kind = "choice"
        found.options = [entry.get(qn("w:val"), "") for entry in choice.findall(qn("w:listEntry"))]
        chosen = int(_val(choice, "w:result") or _val(choice, "w:default") or 0)
        found.value = found.options[chosen] if chosen < len(found.options) else ""
    elif text is not None:
        found.kind = "date" if _val(text, "w:type") == "date" else "text"
        limit = _val(text, "w:maxLength")
        found.max_length = int(limit) if limit else None
    else:
        return None
    return found


def _complete_fields(body) -> list[Any]:
    """Return the w:fldChar that begin a field which also ends.

    Template engines leave a lone beginning in front of the text they filled in.
    """
    complete, begun = [], []
    for mark in body.iter(qn("w:fldChar")):
        kind = mark.get(qn("w:fldCharType"))
        if kind == "begin":
            begun.append(mark)
        elif kind == "end" and begun:
            complete.append(begun.pop())
    return complete


def form_fields(document) -> list[FormField]:
    """Return every form field of the body, numbered from one in document order."""
    found: list[FormField] = []
    control = None  # the content control the walk is in
    legacy: list[FormField | None] = []  # the complex fields it is in; None for other fields
    complete = set(_complete_fields(document.element.body))
    for node in document.element.body.iter(
        qn("w:sdt"), qn("w:fldChar"), qn("w:r"), qn("w:t"), _FALLBACK
    ):
        # Word repeats a text box in a fallback for old readers.
        if node.tag == _FALLBACK or next(node.iterancestors(_FALLBACK), None) is not None:
            continue
        if control is not None and control in node.iterancestors(qn("w:sdt")):
            continue
        if node.tag == qn("w:sdt"):
            entry = _sdt_field(node)
            if entry is not None:
                found.append(entry)
                control = node
        elif node.tag == qn("w:fldChar"):
            kind = node.get(qn("w:fldCharType"))
            if kind == "begin" and node in complete:
                data = node.find(qn("w:ffData"))
                entry = None if data is None else _legacy_field(node, data)
                if entry is not None:
                    found.append(entry)
                legacy.append(entry)
            elif legacy and kind == "separate" and legacy[-1] is not None:
                legacy[-1].separator = node.getparent()
            elif legacy and kind == "end":
                legacy.pop()
        elif legacy and legacy[-1] is not None:
            shown = legacy[-1].separator is not None and node.tag == qn("w:r")
            if shown and node.find(qn("w:fldChar")) is None:
                legacy[-1].results.append(node)
        elif node.tag == qn("w:t"):
            found.extend(
                FormField(kind="checkbox", element=node, offset=offset, checked=_BOXES[character])
                for offset, character in enumerate(node.text or "")
                if character in _BOXES
            )
    for number, entry in enumerate(found, 1):
        entry.number = number
        if entry.results and entry.kind in {"text", "date"}:
            entry.value = "".join(_text(run) for run in entry.results).strip()
    for line, numbers in form_lines(document, found):
        for number in numbers:
            found[number - 1].line = line
    return found


def _marker(entry: FormField) -> str:
    lock = " locked" if entry.locked else ""
    if entry.kind == "checkbox":
        return f"[{entry.number} {'☒' if entry.checked else '☐'}{lock}]"
    hint = f" ({'/'.join(entry.options) or entry.placeholder})"
    if hint == " ()":
        hint = ""
    return f"[{entry.number} {entry.kind}{hint}{lock}: {entry.value}]"


class _Renderer:
    """Turns blocks into lines in which every field stands as a marker."""

    def __init__(self, fields: list[FormField]) -> None:
        self.markers = {id(entry.element): entry for entry in fields if not self._printed(entry)}
        self.boxes: dict[int, list[FormField]] = {}
        for entry in filter(self._printed, fields):
            self.boxes.setdefault(id(entry.element), []).append(entry)
        self.depth = 0  # of complex fields inside a legacy form field
        self.numbers: list[int] = []

    @staticmethod
    def _printed(entry: FormField) -> bool:
        return entry.element.tag == qn("w:t")

    def _mark(self, entry: FormField) -> str:
        self.numbers.append(entry.number)
        return _marker(entry)

    def render(self, node) -> str:
        if node.tag == _FALLBACK or not isinstance(node.tag, str):
            return ""
        if node.tag == qn("w:fldChar"):
            kind = node.get(qn("w:fldCharType"))
            if self.depth:
                self.depth += {"begin": 1, "end": -1}.get(kind, 0)
            elif id(node) in self.markers:
                self.depth = 1
                return self._mark(self.markers[id(node)])
            return ""
        if self.depth and node.tag in {qn("w:t"), qn("w:tab"), qn("w:br")}:
            return ""
        if id(node) in self.markers:
            return self._mark(self.markers[id(node)])
        if node.tag == qn("w:t"):
            text = node.text or ""
            for entry in reversed(self.boxes.get(id(node), [])):
                text = f"{text[: entry.offset]}{_marker(entry)}{text[entry.offset + 1 :]}"
            self.numbers.extend(entry.number for entry in self.boxes.get(id(node), []))
            return text
        if node.tag in {qn("w:tab"), qn("w:br")} and node.getparent().tag == qn("w:r"):
            return " "
        inner = "".join(self.render(child) for child in node)
        return f"{inner} " if node.tag == qn("w:p") else inner


def _is_field(node, renderer: _Renderer) -> bool:
    return id(node) in renderer.markers


def _blocks(container, renderer: _Renderer) -> Iterator[list[Any]]:
    """Yield the paragraphs and table rows of a container, a row as its cells."""
    for child in container:
        if child.tag == qn("w:p") or _is_field(child, renderer):
            yield [child]
        elif child.tag == qn("w:tr"):
            cells = [
                node
                for node in child.iter(qn("w:tc"), qn("w:sdt"))
                if next(node.iterancestors(qn("w:tr"))) is child
                and (_is_field(node, renderer) or node.tag == qn("w:tc"))
                and not any(_is_field(up, renderer) for up in node.iterancestors(qn("w:sdt")))
                and next(node.iterancestors(qn("w:tc")), None)
                is next(child.iterancestors(qn("w:tc")), None)
            ]
            if child.find(f".//{qn('w:tbl')}") is None and len(_text(child)) <= _ROW_LIMIT:
                yield cells
            else:
                for cell in cells:
                    yield from _blocks([cell] if _is_field(cell, renderer) else cell, renderer)
        elif child.find(f".//{qn('w:p')}") is not None:
            yield from _blocks(child, renderer)


def form_lines(document, fields: list[FormField]) -> Iterator[tuple[str, list[int]]]:
    """Yield each paragraph and table row as one line with the numbers of its fields."""
    renderer = _Renderer(fields)
    for block in _blocks(document.element.body, renderer):
        renderer.numbers = []
        cells = [" ".join(renderer.render(node).split()) for node in block]
        yield " | ".join(cell for cell in cells if cell), renderer.numbers


def find_field(fields: list[FormField], number: int) -> FormField:
    """Return the field with this number."""
    if number > len(fields):
        raise ValueError(f"field number out of range (the document has {len(fields)} fields)")
    return fields[number - 1]


def named_field(fields: list[FormField], name: str, *, checkbox: bool) -> FormField:
    """Return the only checkbox, or the only other field, with this name."""
    matches = [f for f in fields if f.name == name and (f.kind == "checkbox") is checkbox]
    kind = "checkbox" if checkbox else "content control"
    if not matches:
        raise ValueError(f"{kind} id not found")
    if len(matches) > 1:
        numbers = ", ".join(str(entry.number) for entry in matches)
        raise ValueError(f"{len(matches)} fields have this {kind} id; use field {numbers}")
    return matches[0]


def _require_open(entry: FormField, document) -> None:
    if entry.locked:
        raise ValueError(f"field {entry.number} is locked by the document's author")
    if document.element.body not in entry.element.iterancestors():
        raise ValueError(f"an earlier operation removed field {entry.number}")


def _sole_run(container, like=None):
    """Keep one run of a container, or add one that is formatted like ``like``."""
    runs = list(container.iter(qn("w:r")))
    for run in runs[1:]:
        run.getparent().remove(run)
    if runs:
        return runs[0]
    run = OxmlElement("w:r")
    if like is not None:
        run.append(deepcopy(like))
    container.append(run)
    return run


def _draw_box(sdt, checked: bool) -> None:
    """Show the character the author chose for this state."""
    box = sdt.find(qn("w:sdtPr")).find(qn("w14:checkbox"))
    state = box.find(qn("w14:checkedState" if checked else "w14:uncheckedState"))
    code = "2612" if checked else "2610"
    font = None
    if state is not None:
        code, font = state.get(qn("w14:val"), code), state.get(qn("w14:font"))
    content = sdt.find(qn("w:sdtContent"))
    symbol = font is not None and font.startswith(_SYMBOL_FONTS)
    label = next((t for t in content.iter(qn("w:t")) if set(t.text or "") & set(_BOXES)), None)
    if label is not None and not symbol:
        character = chr(int(code, 16))
        label.text = "".join(character if c in _BOXES else c for c in label.text)
        run = label.getparent()
    else:
        paragraph = next(content.iter(qn("w:p")), content)
        run = _sole_run(paragraph)
        for child in [c for c in run if c.tag != qn("w:rPr")]:
            run.remove(child)
        if symbol:
            mark = OxmlElement("w:sym")
            mark.set(qn("w:font"), font)
            mark.set(qn("w:char"), f"F0{code[-2:]}")
        else:
            mark = OxmlElement("w:t")
            mark.text = chr(int(code, 16))
        run.append(mark)
    if font is not None and not symbol:
        fonts = run.get_or_add_rPr().get_or_add_rFonts()
        for name in ("w:ascii", "w:hAnsi", "w:eastAsia"):
            fonts.set(qn(name), font)


def set_checked(entry: FormField, checked: bool, document) -> None:
    """Tick or clear a checkbox."""
    _require_open(entry, document)
    if entry.kind != "checkbox":
        raise ValueError(f"field {entry.number} is a {entry.kind} field; give a value")
    element = entry.element
    if element.tag == qn("w:t"):
        mark = "☒" if checked else "☐"
        text = element.text
        element.text = f"{text[: entry.offset]}{mark}{text[entry.offset + 1 :]}"
        return
    if element.tag == qn("w:sdt"):
        box = element.find(qn("w:sdtPr")).find(qn("w14:checkbox"))
        attribute = "w14:checked"
    else:
        box = element.find(qn("w:ffData")).find(qn("w:checkBox"))
        attribute = "w:checked"
    state = box.find(qn(attribute))
    if state is None:
        state = OxmlElement(attribute)
        # In both schemas the state follows the size and the default.
        if element.tag == qn("w:sdt"):
            box.insert(0, state)
        else:
            box.append(state)
    state.set(qn("w14:val" if element.tag == qn("w:sdt") else "w:val"), "1" if checked else "0")
    if element.tag == qn("w:sdt"):
        _draw_box(element, checked)


def _fill_control(entry: FormField, value: str):
    """Write the value and return its run."""
    properties = entry.element.find(qn("w:sdtPr"))
    content = entry.element.find(qn("w:sdtContent"))
    plain = properties.find(qn("w:text"))
    if "\n" in value and (
        entry.kind != "text"
        or (plain is not None and plain.get(qn("w:multiLine"), "0").lower() in _OFF)
    ):
        raise ValueError(f"field {entry.number} takes a single line")
    paragraphs = list(content.iter(qn("w:p")))
    for extra in paragraphs[1:]:
        extra.getparent().remove(extra)
    typed = properties.find(qn("w:rPr"))
    run = _sole_run(paragraphs[0] if paragraphs else content, like=typed)
    placeholder = properties.find(qn("w:showingPlcHdr"))
    if placeholder is not None:
        # Word greys a placeholder out and selects it as a whole; the value is neither.
        properties.remove(placeholder)
        if run.rPr is not None:
            run.remove(run.rPr)
        if typed is not None:
            run.insert(0, deepcopy(typed))
    run.text = value
    # Word would show the bound value again when it opens the file.
    for tag in (qn("w:dataBinding"), f"{_W15}dataBinding"):
        for binding in properties.findall(tag):
            properties.remove(binding)
    date = properties.find(qn("w:date"))
    if date is not None:
        date.attrib.pop(qn("w:fullDate"), None)
        for pattern in ("%d.%m.%Y", "%Y-%m-%d"):
            try:
                day = datetime.strptime(value, pattern)
            except ValueError:
                continue
            date.set(qn("w:fullDate"), f"{day:%Y-%m-%d}T00:00:00Z")
    return run


def _fill_legacy(entry: FormField, value: str):
    """Write the value and return its run; a choice shows its entry without one."""
    if entry.kind == "choice":
        choice = entry.element.find(qn("w:ffData")).find(qn("w:ddList"))
        result = choice.find(qn("w:result"))
        if result is None:
            result = OxmlElement("w:result")
            choice.insert(0, result)
        result.set(qn("w:val"), str(entry.options.index(value)))
        return None
    if entry.separator is None:
        raise ValueError(f"field {entry.number} has no place that shows a value")
    if entry.results:
        run, *extra = entry.results
        for other in extra:
            other.getparent().remove(other)
    else:
        run = OxmlElement("w:r")
        if entry.separator.rPr is not None:
            run.append(deepcopy(entry.separator.rPr))
        entry.separator.addnext(run)
    run.text = value
    entry.results = [run]
    return run


def set_picture(entry: FormField, image: Path, width: float, document) -> None:
    """Show a picture, such as a signature, as the content of a text field."""
    if entry.kind != "text":
        raise ValueError(f"field {entry.number} is a {entry.kind} field; a picture needs text")
    Run(set_value(entry, "", document), document._body).add_picture(str(image), width=Inches(width))


def set_value(entry: FormField, value: str, document):
    """Fill a text, date, or choice field and return the run that shows it."""
    _require_open(entry, document)
    if entry.kind == "checkbox":
        raise ValueError(f"field {entry.number} is a checkbox; give checked")
    if entry.kind == "choice" and not entry.open_choice and value not in entry.options:
        raise ValueError(f"field {entry.number} takes one of: {', '.join(entry.options)}")
    if entry.max_length is not None and len(value) > entry.max_length:
        raise ValueError(f"field {entry.number} takes at most {entry.max_length} characters")
    fill = _fill_control if entry.element.tag == qn("w:sdt") else _fill_legacy
    return fill(entry, value)


def protection(document) -> str | None:
    """Return what the author still allows in a protected document, such as ``forms``."""
    setting = document.settings.element.find(qn("w:documentProtection"))
    if setting is None or setting.get(qn("w:enforcement"), "0").lower() in _OFF:
        return None
    return setting.get(qn("w:edit"), "none")
