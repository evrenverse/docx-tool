"""Synthetic fixtures for docx-tool."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image


@pytest.fixture
def sample_docx(tmp_path: Path) -> Path:
    path = tmp_path / "sample.docx"
    document = Document()
    title = document.add_paragraph(style="Title")
    title.add_run("Quarterly ").bold = True
    title.add_run("Report")
    document.add_paragraph("Owner: Example Team")
    document.add_paragraph("Replace TARGET in this paragraph.")
    document.add_paragraph("Image: [[LOGO]]")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Item"
    table.cell(0, 1).text = "Value"
    table.cell(1, 0).text = "Alpha"
    table.cell(1, 1).text = "10"
    document.save(path)
    return path


@pytest.fixture
def controls_docx(tmp_path: Path) -> Path:
    path = tmp_path / "controls.docx"
    document = Document()
    document.add_paragraph("Form fields")

    checkbox = OxmlElement("w:sdt")
    checkbox_properties = OxmlElement("w:sdtPr")
    alias = OxmlElement("w:alias")
    alias.set(qn("w:val"), "Approved")
    checkbox_properties.append(alias)
    checkbox_definition = OxmlElement("w14:checkbox")
    checked = OxmlElement("w14:checked")
    checked.set(qn("w14:val"), "0")
    checkbox_definition.append(checked)
    checkbox_properties.append(checkbox_definition)
    checkbox.append(checkbox_properties)
    checkbox_content = OxmlElement("w:sdtContent")
    checkbox_run = OxmlElement("w:r")
    checkbox_text = OxmlElement("w:t")
    checkbox_text.text = "☐ Approved"
    checkbox_run.append(checkbox_text)
    checkbox_content.append(checkbox_run)
    checkbox.append(checkbox_content)

    control = OxmlElement("w:sdt")
    control_properties = OxmlElement("w:sdtPr")
    control_alias = OxmlElement("w:alias")
    control_alias.set(qn("w:val"), "ProjectName")
    control_properties.append(control_alias)
    control.append(control_properties)
    control_content = OxmlElement("w:sdtContent")
    control_run = OxmlElement("w:r")
    control_text = OxmlElement("w:t")
    control_text.text = "Example Project"
    control_run.append(control_text)
    control_content.append(control_run)
    control.append(control_content)

    body = document.element.body
    body.insert(len(body) - 1, checkbox)
    body.insert(len(body) - 1, control)
    document.save(path)
    return path


def _rewrite_document_xml(path: Path, transform) -> None:
    with zipfile.ZipFile(path, "r") as source:
        entries = [(member, source.read(member)) for member in source.infolist()]
    temporary = path.with_suffix(".rewrite")
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    with zipfile.ZipFile(temporary, "w") as destination:
        for member, data in entries:
            if member.filename == "word/document.xml":
                root = etree.fromstring(data, parser)
                transform(root)
                data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
            destination.writestr(member, data)
    temporary.replace(path)


@pytest.fixture
def tracked_docx(tmp_path: Path) -> Path:
    path = tmp_path / "tracked.docx"
    document = Document()
    paragraph = document.add_paragraph()
    paragraph.add_run("Before ")
    paragraph.add_run("removed")
    paragraph.add_run("added")
    paragraph.add_run(" after")
    document.save(path)

    def transform(root) -> None:
        paragraph = root.find(f".//{qn('w:p')}")
        runs = list(paragraph.findall(qn("w:r")))
        deleted_run = runs[1]
        inserted_run = runs[2]

        deleted_index = paragraph.index(deleted_run)
        paragraph.remove(deleted_run)
        deleted_text = deleted_run.find(qn("w:t"))
        deleted_text.tag = qn("w:delText")
        deletion = etree.Element(qn("w:del"))
        deletion.set(qn("w:author"), "Reviewer")
        deletion.append(deleted_run)
        paragraph.insert(deleted_index, deletion)

        inserted_index = paragraph.index(inserted_run)
        paragraph.remove(inserted_run)
        insertion = etree.Element(qn("w:ins"))
        insertion.set(qn("w:author"), "Reviewer")
        insertion.append(inserted_run)
        paragraph.insert(inserted_index, insertion)

    _rewrite_document_xml(path, transform)
    return path


@pytest.fixture
def unsupported_revision_docx(tmp_path: Path) -> Path:
    path = tmp_path / "unsupported.docx"
    document = Document()
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Cell"
    document.save(path)

    def transform(root) -> None:
        properties = root.find(f".//{qn('w:tcPr')}")
        properties.append(etree.Element(qn("w:cellMerge")))

    _rewrite_document_xml(path, transform)
    return path


@pytest.fixture
def image_png(tmp_path: Path) -> Path:
    path = tmp_path / "image.png"
    Image.new("RGB", (40, 20), "blue").save(path)
    return path


FORM_BODY = """
<w:p><w:r><w:t>Is the company insured?</w:t></w:r></w:p>
<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>
  <w:tc><w:p>{yes}<w:r><w:t xml:space="preserve"> Yes</w:t></w:r></w:p></w:tc>
  <w:sdt><w:sdtPr>{box}</w:sdtPr><w:sdtContent>
    <w:tc><w:p><w:r><w:t>\u2610</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt>
</w:tr></w:tbl>
<w:p><w:r><w:t>Annex (preset by the buyer)</w:t></w:r>
  <w:sdt><w:sdtPr><w:lock w:val="contentLocked"/>{box}</w:sdtPr>
    <w:sdtContent><w:r><w:t>\u2610</w:t></w:r></w:sdtContent></w:sdt></w:p>
<w:sdt><w:sdtPr><w:rPr><w:b/></w:rPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>
  <w:p><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr>
    <w:t>Name of the insurer</w:t></w:r></w:p>
  <w:p><w:r><w:t>second line</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p><w:r><w:t xml:space="preserve">Valid until </w:t></w:r>
  <w:sdt><w:sdtPr><w:date w:fullDate="2020-01-01T00:00:00Z"/></w:sdtPr>
    <w:sdtContent><w:r><w:t>01.01.2020</w:t></w:r></w:sdtContent></w:sdt>
  <w:sdt><w:sdtPr><w:dropDownList><w:listItem w:displayText="Choose"/>
    <w:listItem w:displayText="Register A" w:value="A"/><w:listItem w:value="B"/></w:dropDownList>
    </w:sdtPr><w:sdtContent><w:r><w:t>B</w:t></w:r></w:sdtContent></w:sdt>
  <w:sdt><w:sdtPr><w:comboBox><w:listItem w:value="monthly"/></w:comboBox></w:sdtPr>
    <w:sdtContent/></w:sdt></w:p>
<w:p>{legacy_box}<w:r><w:t xml:space="preserve"> Partner company</w:t></w:r></w:p>
<w:p>{disabled_box}{legacy_text}</w:p>
<w:p>{legacy_empty}{legacy_choice}{lone}
  <w:r><w:t>filled by an engine \u2610 \u2612</w:t></w:r></w:p>
<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:txbxContent><w:p>{yes}</w:p>
  </w:txbxContent></mc:Choice><mc:Fallback><w:txbxContent><w:p>{yes}</w:p></w:txbxContent>
  </mc:Fallback></mc:AlternateContent></w:r></w:p>
<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>A frame around</w:t></w:r></w:p>
  <w:p><w:r><w:t>two paragraphs</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p><w:r><w:t>Place, date</w:t></w:r></w:p>
"""
BOX = """<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612"
  w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>"""


def _legacy(name: str, data: str, result: str | None) -> str:
    """A complex field as Word stores it: begin, code, separator, result, end."""
    parts = [
        f'<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="{name}"/>{data}'
        "</w:ffData></w:fldChar>",
        "<w:instrText> FORMTEXT </w:instrText>",
        '<w:rPr><w:i/></w:rPr><w:fldChar w:fldCharType="separate"/>',
        *([f"<w:rPr><w:i/></w:rPr><w:t>{result}</w:t>", "<w:t> </w:t>"] if result else []),
        '<w:fldChar w:fldCharType="end"/>',
    ]
    return "".join(f"<w:r>{part}</w:r>" for part in parts)


@pytest.fixture
def form_docx(tmp_path: Path) -> Path:
    """A protected form with every kind of field; hardly one of them has a name."""
    path = tmp_path / "form.docx"
    Document().save(path)
    text = FORM_BODY.format(
        box=BOX,
        yes=f"<w:sdt><w:sdtPr>{BOX}</w:sdtPr><w:sdtContent><w:r><w:t>\u2610</w:t></w:r>"
        "</w:sdtContent></w:sdt>",
        legacy_box=_legacy(
            "Box", '<w:enabled/><w:checkBox><w:default w:val="1"/></w:checkBox>', ""
        ),
        disabled_box=_legacy("Box", '<w:enabled w:val="0"/><w:checkBox/>', ""),
        legacy_text=_legacy(
            "Text1", '<w:enabled/><w:textInput><w:maxLength w:val="5"/></w:textInput>', "\u2002"
        ),
        legacy_empty=_legacy("Text1", "<w:enabled/><w:textInput/>", None),
        legacy_choice=_legacy(
            "Choice",
            '<w:ddList><w:listEntry w:val="north"/><w:listEntry w:val="south"/></w:ddList>',
            None,
        ),
        lone='<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:textInput/></w:ffData>'
        "</w:fldChar></w:r>",
    )
    spaces = " ".join(
        f'xmlns:{prefix}="{uri}"'
        for prefix, uri in {
            "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
            "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
        }.items()
    )

    def transform(root) -> None:
        parsed = etree.fromstring(f"<w:body {spaces}>{text}</w:body>")
        for index, block in enumerate(parsed):
            root.find(qn("w:body")).insert(index, block)

    _rewrite_document_xml(path, transform)
    document = Document(path)
    guard = OxmlElement("w:documentProtection")
    guard.set(qn("w:edit"), "forms")
    guard.set(qn("w:enforcement"), "1")
    document.settings.element.append(guard)
    document.save(path)
    return path
