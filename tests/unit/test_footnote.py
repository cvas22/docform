import pytest
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree

import docform

from conftest import body_text, saved
from test_render import _footnote_doc, _footnotes


def _references(doc):
    return [ref.get(qn("w:id")) for ref in doc.element.iter(qn("w:footnoteReference"))]


@pytest.mark.parametrize("autoescape", [False, True])
def test_first_footnote_is_literal_text(make_docx, autoescape):
    tpl = docform.DocxTemplate(make_docx(["One{{ source }} two"]))
    text = "O'Brien & <Co> — 東京 {{ name }}"
    tpl.render(
        {"source": docform.Footnote(tpl, text), "name": "Ada"}, autoescape=autoescape
    )

    doc = saved(tpl)
    assert body_text(doc) == ["One two"]
    ref = doc.element.find(".//" + qn("w:footnoteReference"))
    assert ref.getparent().getprevious().text == "One"
    assert ref.getparent().getnext().text == " two"
    assert ref.getparent().style == doc.styles["Footnote Reference"].style_id
    assert doc.styles["Footnote Reference"].font.superscript
    part = doc.part.part_related_by(RT.FOOTNOTES)
    assert part.content_type == CT.WML_FOOTNOTES
    root = etree.fromstring(part.blob)
    assert root.find(".//" + qn("w:separator")) is not None
    assert root.find(".//" + qn("w:continuationSeparator")) is not None
    assert root.find(".//" + qn("w:footnoteRef")) is not None
    assert _footnotes(tpl) == {ref.get(qn("w:id")): " " + text}


def test_footnote_in_a_table_uses_word_breaks_and_tabs(make_docx):
    tpl = docform.DocxTemplate(make_docx(table=[["Cell{{ note }}"]]))
    tpl.render({"note": docform.Footnote(tpl, "First\r\nSecond\tThird")})
    doc = saved(tpl)
    assert len(_references(doc)) == 1
    part = doc.part.part_related_by(RT.FOOTNOTES)
    root = etree.fromstring(part.blob)
    assert len(list(root.iter(qn("w:br")))) == 1
    assert len(list(root.iter(qn("w:tab")))) == 1


def test_each_use_gets_a_note_and_render_resets(make_docx):
    tpl = docform.DocxTemplate(
        make_docx(["{%p for source in sources %}", "Row{{ source }}", "{%p endfor %}"])
    )
    source = docform.Footnote(tpl, "Repeated")
    tpl.render({"sources": [source, source]})
    refs = _references(saved(tpl))
    assert len(set(refs)) == 2
    assert _footnotes(tpl) == {ref: " Repeated" for ref in refs}

    tpl.render({"sources": []})
    doc = saved(tpl)
    assert _references(doc) == []
    assert not any(rel.reltype == RT.FOOTNOTES for rel in doc.part.rels.values())


def test_new_and_existing_notes_follow_reference_order(tmp_path):
    path = _footnote_doc(tmp_path, ["A{{ note }}", ("B", 8)], {8: "Old {{ name }}"})
    tpl = docform.DocxTemplate(path)
    tpl.render_many(
        [
            {"note": docform.Footnote(tpl, "First"), "name": "one"},
            {"note": docform.Footnote(tpl, "Second"), "name": "two"},
        ]
    )
    doc = saved(tpl)
    refs = _references(doc)
    notes = _footnotes(tpl)
    assert len(set(refs)) == 4
    assert refs[1] == "8"
    assert list(notes) == refs
    assert list(notes.values()) == [" First", "Old one", " Second", "Old two"]
    assert sum(s.style_id == "FootnoteReference" for s in doc.styles) == 1


@pytest.mark.parametrize("where", ["header", "footer", "title"])
def test_footnotes_outside_the_body_raise(make_docx, where):
    tpl = docform.DocxTemplate(make_docx(["Body"], **{where: "{{ note }}"}))
    with pytest.raises(ValueError, match="body"):
        tpl.render({"note": docform.Footnote(tpl, "Invalid")})


def test_no_footnote_inside_an_existing_note(tmp_path):
    path = _footnote_doc(tmp_path, [("Text", 1)], {1: "{{ nested }}"})
    tpl = docform.DocxTemplate(path)
    with pytest.raises(ValueError, match="body"):
        tpl.render_many([{"nested": docform.Footnote(tpl, "Invalid")}])
