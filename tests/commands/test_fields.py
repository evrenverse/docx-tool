import json

import pytest
from docx import Document
from docx.oxml.ns import qn
from typer.testing import CliRunner

from docx_tool.cli import app
from docx_tool.commands.forms import form_fields

runner = CliRunner()


def fill(path, *operations):
    result = runner.invoke(
        app,
        ["write", str(path), "-", "--json"],
        input=json.dumps([{"type": "field", **operation} for operation in operations]),
    )
    return result.exit_code, json.loads(result.output)


def field(path, number):
    return form_fields(Document(path))[number - 1]


def test_the_form_reads_like_the_form(form_docx):
    result = runner.invoke(app, ["fields", str(form_docx)])
    assert result.exit_code == 0
    assert result.output.splitlines() == [
        "File: form.docx | Form fields: 15 | Protected: forms",
        "Is the company insured?",
        "[1 ☐] Yes | [2 ☐]",
        "Annex (preset by the buyer)[3 ☐ locked]",
        "[4 text (Name of the insurer second line): ]",
        "Valid until [5 date: 01.01.2020][6 choice (Register A/B): B][7 choice (monthly): ]",
        "[8 ☒] Partner company",
        "[9 ☐ locked][10 text: ]",
        "[11 text: ][12 choice (north/south): north]filled by an engine [13 ☐] [14 ☒]",
        "[15 ☐]",
        "A frame around",
    ]


def test_json_names_what_a_field_accepts(form_docx):
    result = runner.invoke(app, ["fields", str(form_docx), "--json"])
    data = json.loads(result.output)
    fields = {entry["field"]: entry for entry in data["fields"]}
    assert data["protection"] == "forms"
    assert fields[3]["locked"] is True
    assert fields[4] == {
        "field": 4,
        "kind": "text",
        "id": "",
        "value": "",
        "placeholder": "Name of the insurer second line",
        "text": "[4 text (Name of the insurer second line): ]",
    }
    assert fields[6]["options"] == ["Register A", "B"]
    assert fields[10]["max_length"] == 5
    assert fields[10]["id"] == "Text1"


def test_every_open_field_takes_its_value(form_docx):
    boxes = {1: True, 2: True, 8: False, 13: True, 14: False, 15: True}
    values = {4: "Muster\nAG", 5: "31.12.2027", 6: "Register A", 7: "weekly", 10: "Ağ 1"}
    values |= {11: "typed", 12: "south"}
    code, data = fill(
        form_docx,
        *({"field": number, "checked": state} for number, state in boxes.items()),
        *({"field": number, "value": value} for number, value in values.items()),
    )
    assert code == 0, data
    assert data["applied"][0] == {
        "type": "field",
        "field": 1,
        "checked": True,
        "text": "[1 ☐] Yes | [2 ☐]",
    }
    after = {entry.number: entry for entry in form_fields(Document(form_docx))}
    assert {number: after[number].checked for number in boxes} == boxes
    assert {n: after[n].value for n in values} == {**values, 4: "Muster AG"}
    assert not after[3].checked


def test_a_ticked_box_shows_the_character_of_the_author(form_docx):
    fill(form_docx, {"field": 1, "checked": True})
    run = next(field(form_docx, 1).element.iter(qn("w:r")))
    assert run.text == "☒"
    assert run.rPr.find(qn("w:rFonts")).get(qn("w:ascii")) == "MS Gothic"


def test_a_symbol_font_box_stays_a_symbol(form_docx):
    document = Document(form_docx)
    for state in document.element.body.iter(qn("w14:checkedState")):
        state.set(qn("w14:font"), "Wingdings")
        state.set(qn("w14:val"), "00FE")
    document.save(form_docx)
    fill(form_docx, {"field": 1, "checked": True})
    content = field(form_docx, 1).element.find(qn("w:sdtContent"))
    symbol = next(content.iter(qn("w:sym")))
    assert (symbol.get(qn("w:font")), symbol.get(qn("w:char"))) == ("Wingdings", "F0FE")
    assert not list(content.iter(qn("w:t")))


def test_a_filled_placeholder_is_ordinary_text(form_docx):
    fill(form_docx, {"field": 4, "value": "Muster AG"})
    control = field(form_docx, 4).element
    assert control.find(qn("w:sdtPr")).find(qn("w:showingPlcHdr")) is None
    runs = list(control.iter(qn("w:r")))
    assert [run.text for run in runs] == ["Muster AG"]
    assert [child.tag for child in runs[0].rPr] == [qn("w:b")]


def test_a_date_moves_with_its_text(form_docx):
    fill(form_docx, {"field": 5, "value": "2027-12-31"})
    date = next(field(form_docx, 5).element.iter(qn("w:date")))
    assert date.get(qn("w:fullDate")) == "2027-12-31T00:00:00Z"
    fill(form_docx, {"field": 5, "value": "end of 2027"})
    date = next(field(form_docx, 5).element.iter(qn("w:date")))
    assert date.get(qn("w:fullDate")) is None


def test_a_legacy_value_keeps_the_format_of_the_field(form_docx):
    fill(form_docx, {"field": 10, "value": "abc"}, {"field": 11, "value": "typed"})
    for number in (10, 11):
        (run,) = field(form_docx, number).results
        assert run.rPr.find(qn("w:i")) is not None


def test_a_bound_control_keeps_the_new_value(form_docx):
    document = Document(form_docx)
    properties = form_fields(document)[3].element.find(qn("w:sdtPr"))
    properties.append(properties.makeelement(qn("w:dataBinding"), {}))
    document.save(form_docx)
    fill(form_docx, {"field": 4, "value": "Muster AG"})
    assert not list(field(form_docx, 4).element.iter(qn("w:dataBinding")))


@pytest.mark.parametrize(
    ("operation", "reason"),
    [
        ({"field": 3, "checked": True}, "locked by the document's author"),
        ({"field": 9, "checked": True}, "locked by the document's author"),
        ({"field": 6, "value": "C"}, "takes one of: Register A, B"),
        ({"field": 7, "value": "two\nlines"}, "takes a single line"),
        ({"field": 10, "value": "123456"}, "at most 5 characters"),
        ({"field": 1, "value": "x"}, "is a checkbox"),
        ({"field": 4, "checked": True}, "is a text field"),
        ({"field": 16, "checked": True}, "the document has 15 fields"),
        ({"field": 0, "checked": True}, "positive one-based"),
        ({"field": 1}, "either checked or value"),
        ({"field": 1, "checked": True, "value": "x"}, "either checked or value"),
        ({"field": 1, "checked": 1}, "must be a boolean"),
        ({"field": 4, "value": 1}, "must be a string"),
        ({"type": "image", "image": "x.png"}, "either search or field"),
        ({"type": "content_control", "id": "Text1", "value": "x"}, "use field 10, 11"),
        ({"type": "checkbox", "id": "Box", "checked": True}, "use field 8, 9"),
    ],
)
def test_a_value_the_field_does_not_take_is_refused(form_docx, operation, reason):
    before = form_docx.read_bytes()
    code, data = fill(form_docx, operation)
    assert code == 1
    assert reason in data["failed"][0]["reason"]
    assert form_docx.read_bytes() == before


def test_a_field_an_earlier_operation_removed_is_refused(form_docx):
    code, data = fill(
        form_docx,
        {"type": "table_cell", "table": 1, "row": 1, "column": 1, "value": "gone"},
        {"field": 1, "checked": True},
    )
    assert code == 1
    assert "an earlier operation removed field 1" in data["failed"][0]["reason"]


@pytest.mark.parametrize("number", [4, 10])
def test_a_picture_fills_a_text_field(form_docx, image_png, number):
    operation = {"type": "image", "field": number, "image": str(image_png), "width_inches": 1}
    code, data = fill(form_docx, operation)
    assert code == 0, data
    assert len(Document(form_docx).element.body.xpath(".//w:sdt//pic:pic")) == (number == 4)
    assert len(Document(form_docx).element.body.xpath(".//pic:pic")) == 1


def test_find_and_info_give_the_number_of_a_field(form_docx):
    found = json.loads(runner.invoke(app, ["find", str(form_docx), "Partner", "--json"]).output)
    assert {"kind": "checkbox", "field": 8}.items() <= found["matches"][-1].items()
    info = json.loads(runner.invoke(app, ["info", str(form_docx), "--json"]).output)
    assert info["protection"] == "forms"
    assert [box["field"] for box in info["checkboxes"]] == [1, 2, 3, 8, 9, 13, 14, 15]
    assert (
        "Form fields: 15 | Protected: forms" in runner.invoke(app, ["info", str(form_docx)]).output
    )


def test_a_long_row_and_a_nested_table_are_read_cell_by_cell(tmp_path):
    document = Document()
    table = document.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Question " * 80
    table.cell(0, 1).text = "☐ Yes"
    inner = table.cell(0, 1).add_table(rows=1, cols=2)
    inner.cell(0, 0).text, inner.cell(0, 1).text = "No", "☐"
    path = tmp_path / "grid.docx"
    document.save(path)
    assert [entry.line for entry in form_fields(Document(path))] == ["[1 ☐] Yes", "No | [2 ☐]"]
    assert "Protected" not in runner.invoke(app, ["fields", str(path)]).output
