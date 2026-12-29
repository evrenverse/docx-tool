import json

import pytest
from docx import Document
from docx.oxml.ns import nsdecls
from docx.oxml.parser import parse_xml
from typer.testing import CliRunner

from docx_tool.cli import app

runner = CliRunner()


def test_read_scoped_paragraphs(sample_docx):
    result = runner.invoke(
        app,
        ["read", str(sample_docx), "--paragraphs", "1,3", "--json"],
    )
    assert result.exit_code == 0
    data = json.loads(result.output)
    assert [item["index"] for item in data["paragraphs"]] == [1, 3]
    assert data["paragraphs"][0]["text"] == "Quarterly Report"


def test_read_table_cells(sample_docx):
    result = runner.invoke(
        app,
        ["read", str(sample_docx), "--table", "1", "--cells", "1:1,2:2", "--json"],
    )
    assert result.exit_code == 0
    data = json.loads(result.output)
    rows = data["tables"][0]["rows"]
    assert rows[0]["cells"] == [{"column": 1, "text": "Item"}]
    assert rows[1]["cells"] == [{"column": 2, "text": "10"}]


def test_a_table_read_leaves_the_paragraphs_out(sample_docx):
    result = runner.invoke(app, ["read", str(sample_docx), "--table", "1", "--json"])
    assert result.exit_code == 0
    data = json.loads(result.output)
    assert data["tables"][0]["rows"]
    assert data["paragraphs"] == []


def test_read_cells_requires_table(sample_docx):
    result = runner.invoke(app, ["read", str(sample_docx), "--cells", "1:1"])
    assert result.exit_code == 2


def test_read_reports_revisions(tracked_docx):
    result = runner.invoke(app, ["read", str(tracked_docx), "--json"])
    assert result.exit_code == 0
    revisions = json.loads(result.output)["revisions"]
    assert {item["type"] for item in revisions} == {"insertion", "deletion"}
    assert {item["text"] for item in revisions} == {"added", "removed"}


@pytest.mark.parametrize(
    ("xml", "expected"),
    [
        # As Word writes a move
        ("<w:moveFrom {ns}><w:r><w:t>moved</w:t></w:r></w:moveFrom>", {"move_from": "moved"}),
        # Some writers mark the moved text as deleted
        (
            "<w:moveFrom {ns}><w:r><w:delText>moved</w:delText></w:r></w:moveFrom>",
            {"move_from": "moved"},
        ),
        # A move out of a deleted region
        (
            "<w:del {ns}><w:moveFrom><w:r><w:delText>moved</w:delText></w:r></w:moveFrom></w:del>",
            {"deletion": "moved", "move_from": "moved"},
        ),
        # Text deleted at the source did not move; the deletion lists it
        (
            "<w:moveFrom {ns}><w:r><w:t>mo</w:t></w:r>"
            "<w:del><w:r><w:delText>gone</w:delText></w:r></w:del>"
            "<w:r><w:t>ved</w:t></w:r></w:moveFrom>",
            {"deletion": "gone", "move_from": "moved"},
        ),
    ],
)
def test_read_reports_moved_text_once(tmp_path, xml, expected):
    path = tmp_path / "moved.docx"
    document = Document()
    document.add_paragraph()._p.append(parse_xml(xml.replace("{ns}", nsdecls("w"))))
    document.save(path)
    result = runner.invoke(app, ["read", str(path), "--json"])
    assert result.exit_code == 0
    revisions = json.loads(result.output)["revisions"]
    assert [(item["type"], item["text"]) for item in revisions] == list(expected.items())


def test_read_missing_paragraph(sample_docx):
    result = runner.invoke(
        app,
        ["read", str(sample_docx), "--paragraphs", "99", "--json"],
    )
    assert result.exit_code == 1
    assert json.loads(result.output)["missing"] == ["P99"]
