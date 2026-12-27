"""render_many(): one template, several contexts, one document."""
import re
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.shared import Mm

from docform import DocxTemplate, InlineImage

from conftest import body_text, saved
from test_render import _footnote_doc, _footnotes

CONTEXTS = [{"title": "One"}, {"title": "Two"}, {"title": "Three"}]
IMAGES = str(Path(__file__).resolve().parents[1] / "templates")


def _breaks_before(doc):
    return [bool(p.paragraph_format.page_break_before) for p in doc.paragraphs]


def _num_ids(doc):
    return [
        p._p.pPr.numPr.numId.val if p._p.pPr is not None and p._p.pPr.numPr is not None else None
        for p in doc.paragraphs
    ]


def test_copies_start_on_new_pages(make_docx):
    tpl = DocxTemplate(make_docx(["{{ title }}", "text of {{ title }}"]))
    tpl.render_many(CONTEXTS)
    doc = saved(tpl)
    assert body_text(doc) == [
        "One", "text of One", "Two", "text of Two", "Three", "text of Three",
    ]
    assert _breaks_before(doc) == [False, False, True, False, True, False]
    # one final sectPr, at the end of the body
    assert len(doc.element.body.findall(qn("w:sectPr"))) == 1
    assert doc.element.body[-1].tag == qn("w:sectPr")


def test_without_page_break(make_docx):
    tpl = DocxTemplate(make_docx(["{{ title }}"]))
    tpl.render_many(CONTEXTS, page_break=False)
    doc = saved(tpl)
    assert body_text(doc) == ["One", "Two", "Three"]
    assert not any(_breaks_before(doc))


@pytest.mark.parametrize("page_break", [True, False])
def test_template_that_is_a_table(tmp_path, page_break):
    doc = Document()
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "{{ title }}"
    path = tmp_path / "t.docx"
    doc.save(path)
    tpl = DocxTemplate(path)
    tpl.render_many(CONTEXTS[:2], page_break=page_break)
    out = saved(tpl)
    cells = [t.cell(0, 0).paragraphs[0] for t in out.tables]
    assert [p.text for p in cells] == ["One", "Two"]
    assert [bool(p.paragraph_format.page_break_before) for p in cells] == [False, page_break]
    # the tables stay apart, and there's no page break paragraph that could end up alone on a page
    assert [el.tag for el in out.element.body] == [
        qn("w:tbl"), qn("w:p"), qn("w:tbl"), qn("w:sectPr"),
    ]
    assert "<w:br " not in out.element.body.xml


def test_single_context_matches_render(make_docx):
    path = make_docx(["{{ title }}"], table=[["{{ title }}"]], header="{{ title }}")
    one, many = DocxTemplate(path), DocxTemplate(path)
    one.render(CONTEXTS[0])
    many.render_many(CONTEXTS[:1])
    assert saved(one).element.xml == saved(many).element.xml


def test_copy_that_renders_to_nothing(make_docx):
    tpl = DocxTemplate(make_docx(["{%p if title %}", "{{ title }}", "{%p endif %}"]))
    tpl.render_many([{"title": "One"}, {}, {"title": "Three"}])
    assert [t for t in body_text(saved(tpl)) if t] == ["One", "Three"]


def test_no_contexts(make_docx):
    with pytest.raises(ValueError):
        DocxTemplate(make_docx(["x"])).render_many([])


def test_accepts_a_generator_and_can_be_repeated(make_docx):
    tpl = DocxTemplate(make_docx(["{{ title }}"]))
    for _ in range(2):
        tpl.render_many(c for c in CONTEXTS)
        assert body_text(saved(tpl)) == ["One", "Two", "Three"]
    tpl.render(CONTEXTS[1])
    assert body_text(saved(tpl)) == ["Two"]


def test_header_and_properties_use_the_first_context(make_docx):
    tpl = DocxTemplate(make_docx(["x"], header="{{ title }}", title="{{ title }}"))
    tpl.render_many(CONTEXTS)
    doc = saved(tpl)
    assert doc.sections[0].header.paragraphs[0].text == "One"
    assert doc.core_properties.title == "One"


def test_autoescape(make_docx):
    tpl = DocxTemplate(make_docx(["{{ x }}"]))
    tpl.render_many([{"x": "a < b"}, {"x": "c & d"}], autoescape=True)
    assert body_text(saved(tpl)) == ["a < b", "c & d"]


def test_images_and_drawing_ids(make_docx):
    tpl = DocxTemplate(make_docx(["{{ img }}"]))
    tpl.render_many(
        {"img": InlineImage(tpl, IMAGES + "/" + name, width=Mm(10))}
        for name in ("python_logo.png", "django.png")
    )
    doc = saved(tpl)
    blobs = [
        doc.part.related_parts[s._inline.graphic.graphicData.pic.blipFill.blip.embed].blob
        for s in doc.inline_shapes
    ]
    assert len(set(blobs)) == 2
    ids = re.findall(r'<wp:docPr id="(\d+)"', doc.element.xml)
    assert len(ids) == len(set(ids)) == 2


@pytest.mark.parametrize("indent", [None, Mm(30)])
def test_numbered_lists_start_over(tmp_path, indent):
    doc = Document()
    doc.styles["List Number"].paragraph_format.left_indent = indent
    for _ in range(2):
        doc.add_paragraph("{{ title }}", style="List Number")
    path = tmp_path / "t.docx"
    doc.save(path)
    tpl = DocxTemplate(path)
    tpl.render_many(CONTEXTS)
    out = saved(tpl)
    ids = _num_ids(out)
    # the first copy keeps the style's list, the others get their own
    assert ids[:2] == [None, None]
    assert ids[2] == ids[3] != ids[4] == ids[5]
    numbering = out.part.numbering_part.element
    for num_id in (ids[2], ids[4]):
        num = numbering.num_having_numId(num_id)
        assert num.xpath("./w:lvlOverride[@w:ilvl='0']/w:startOverride/@w:val") == ["1"]
    if indent is not None:
        assert out.paragraphs[2].paragraph_format.left_indent.mm == pytest.approx(30, abs=0.1)


def test_footnotes_get_their_own_context(tmp_path):
    path = _footnote_doc(tmp_path, [("text", 1)], {1: "note {{ title }}"})
    tpl = DocxTemplate(str(path))
    tpl.render_many(CONTEXTS)
    refs = [r.get(qn("w:id")) for r in tpl.docx.element.iter(qn("w:footnoteReference"))]
    notes = _footnotes(tpl)
    assert [notes[r] for r in refs] == ["note One", "note Two", "note Three"]
    assert len(notes) == 3


@pytest.mark.parametrize("page_break, start", [
    (True, WD_SECTION.NEW_PAGE), (False, WD_SECTION.CONTINUOUS),
])
def test_sections_keep_their_page_setup(tmp_path, page_break, start):
    doc = Document()
    doc.add_paragraph("{{ title }}")
    doc.sections[0].start_type = WD_SECTION.CONTINUOUS
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    doc.add_paragraph("wide")
    path = tmp_path / "t.docx"
    doc.save(path)
    tpl = DocxTemplate(path)
    tpl.render_many(CONTEXTS[:2], page_break=page_break)
    out = saved(tpl)
    assert [s.orientation for s in out.sections] == [
        WD_ORIENT.PORTRAIT, WD_ORIENT.LANDSCAPE,
    ] * 2
    assert out.sections[2].start_type == start


def test_subdocs(make_docx):
    pytest.importorskip("docxcompose")
    tpl = DocxTemplate(make_docx(["{{ title }}", "{{p sub }}"]))
    contexts = []
    for title in "AB":
        sub = tpl.new_subdoc()
        sub.add_paragraph("sub " + title)
        contexts.append({"title": title, "sub": sub})
    tpl.render_many(contexts)
    assert body_text(saved(tpl)) == ["A", "sub A", "B", "sub B"]


def test_error_in_a_later_copy_raises(make_docx):
    tpl = DocxTemplate(make_docx(["{{ title }}", "{{ 1 / 0 if title == 'Two' else '' }}"]))
    with pytest.raises(ZeroDivisionError):
        tpl.render_many(CONTEXTS)
