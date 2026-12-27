import io
import os
from pathlib import Path

import pytest
from lxml import etree
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from jinja2 import Environment
from jinja2.exceptions import SecurityError, TemplateSyntaxError, UndefinedError
from jinja2 import StrictUndefined

import docform
from docform import DocxTemplate

from conftest import saved, body_text, table_rows


def test_variables(make_docx):
    tpl = DocxTemplate(make_docx(["Hello {{ name }}", "Total: {{ order.total }}"]))
    tpl.render({"name": "Ada", "order": {"total": "$12"}})
    assert body_text(saved(tpl)) == ["Hello Ada", "Total: $12"]


@pytest.mark.parametrize(
    ("separator", "expected"), [("", "}}"), ("\t", "}\t_}"), ("\n", "}\n_}")]
)
def test_escaped_delimiter_across_runs(tmp_path, separator, expected):
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("left }")
    paragraph.add_run(separator)
    paragraph.add_run("_").bold = True
    paragraph.add_run("} right")
    path = tmp_path / "delimiter.docx"
    doc.save(path)

    tpl = DocxTemplate(path)
    tpl.render({})
    assert body_text(saved(tpl)) == ["left " + expected + " right"]


def test_escaped_delimiter_across_proofing_marks(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("left }")
    for mark, text in (("spellStart", "_"), ("spellEnd", "} right")):
        marker = OxmlElement("w:proofErr")
        marker.set(qn("w:type"), mark)
        paragraph._p.append(marker)
        paragraph.add_run(text)
    path = tmp_path / "proofing.docx"
    doc.save(path)

    tpl = DocxTemplate(path)
    tpl.render({})
    assert body_text(saved(tpl)) == ["left }} right"]


def test_missing_variable_renders_empty(make_docx):
    tpl = DocxTemplate(make_docx(["Hi {{ missing }}!"]))
    tpl.render({})
    assert body_text(saved(tpl)) == ["Hi !"]


def test_strict_undefined_raises(make_docx):
    tpl = DocxTemplate(make_docx(["Hi {{ missing }}"]))
    with pytest.raises(UndefinedError):
        tpl.render({}, jinja_env=Environment(undefined=StrictUndefined))


def test_syntax_error_raises(make_docx):
    tpl = DocxTemplate(make_docx(["{% if %}"]))
    with pytest.raises(TemplateSyntaxError):
        tpl.render({})


def test_table_syntax_error_has_document_location(make_docx):
    tpl = DocxTemplate(make_docx(["Introduction"], table=[["Name"], ["{% if %}"]]))
    with pytest.raises(TemplateSyntaxError) as error:
        tpl.render({})

    assert error.value.docx_part == "body"
    assert error.value.docx_lineno == error.value.lineno == 4
    assert "{% if %}" in list(error.value.docx_context)


def test_header_runtime_error_has_document_location(make_docx):
    tpl = DocxTemplate(make_docx(["{{ body }}"], header="{{ missing }}"))
    env = Environment(undefined=StrictUndefined)
    with pytest.raises(UndefinedError) as error:
        tpl.render({"body": "example"}, jinja_env=env)

    assert error.value.docx_part == "header"
    assert error.value.docx_lineno == 2
    assert str(error.value) == "'missing' is undefined"
    assert not hasattr(error.value, "docx_context")


def test_paragraph_if_removes_tag_paragraphs(make_docx):
    path = make_docx(["{%p if paid %}", "PAID", "{%p else %}", "DUE", "{%p endif %}", "end"])
    tpl = DocxTemplate(path)
    tpl.render({"paid": True})
    assert body_text(saved(tpl)) == ["PAID", "end"]

    tpl = DocxTemplate(path)
    tpl.render({"paid": False})
    assert body_text(saved(tpl)) == ["DUE", "end"]


def test_paragraph_for_loop(make_docx):
    tpl = DocxTemplate(make_docx(["{%p for x in items %}", "- {{ x }}", "{%p endfor %}"]))
    tpl.render({"items": ["a", "b", "c"]})
    assert body_text(saved(tpl)) == ["- a", "- b", "- c"]


def test_paragraph_tag_with_percent_and_brace(make_docx):
    tpl = DocxTemplate(make_docx([
        "{%p set d = {'label': 'even'} %}",
        "{%p for i in range(4) %}",
        "{%p if i % 2 == 0 %}",
        "{{ d.label }} {{ i }}",
        "{%p endif %}",
        "{%p endfor %}",
    ]))
    tpl.render({})
    assert body_text(saved(tpl)) == ["even 0", "even 2"]


def test_table_row_loop(make_docx):
    table = [
        ["Name", "Qty"],
        ["{%tr for i in items %}", ""],
        ["{{ i.name }}", "{{ i.qty }}"],
        ["{%tr endfor %}", ""],
        ["Total", "{{ total }}"],
    ]
    tpl = DocxTemplate(make_docx(table=table))
    tpl.render({"items": [{"name": "pen", "qty": 2}, {"name": "ink", "qty": 5}], "total": 7})
    assert table_rows(saved(tpl)) == [
        ["Name", "Qty"],
        ["pen", "2"],
        ["ink", "5"],
        ["Total", "7"],
    ]


def test_whitespace_control_before_a_table_keeps_the_table(tmp_path):
    doc = Document()
    doc.add_paragraph("{% if True -%}")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "cell"
    doc.add_paragraph("{% endif %}after")
    path = tmp_path / "ws.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render({})
    out = saved(tpl)
    assert table_rows(out) == [["cell"]]
    assert body_text(out)[-1] == "after"


def test_vm_with_paragraph_text_alignment(tmp_path):
    doc = Document()
    table = doc.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "{%tr for x in xs %}"
    table.cell(1, 0).text = "{% vm %}{{ x.g }}"
    table.cell(1, 1).text = "{{ x.v }}"
    table.cell(2, 0).text = "{%tr endfor %}"
    # Word adds this for vertically centered text, and it starts with "w:t"
    align = OxmlElement("w:textAlignment")
    align.set(qn("w:val"), "center")
    table.cell(1, 0).paragraphs[0]._p.get_or_add_pPr().append(align)
    doc.add_paragraph("after table")
    path = tmp_path / "vm.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render({"xs": [{"g": "A", "v": n} for n in (1, 2, 3)]})
    out = saved(tpl)
    assert [row[1] for row in table_rows(out)] == ["1", "2", "3"]
    merges = out.element.body.xpath(".//w:tc/w:tcPr/w:vMerge/@w:val")
    assert merges == ["restart", "continue", "continue"]
    assert body_text(out) == ["after table"]


def test_table_row_loop_with_no_items_leaves_header(make_docx):
    table = [["Name"], ["{%tr for i in items %}"], ["{{ i }}"], ["{%tr endfor %}"]]
    tpl = DocxTemplate(make_docx(table=table))
    tpl.render({"items": []})
    assert table_rows(saved(tpl)) == [["Name"]]


def test_table_column_loop(make_docx):
    table = [["first", "{%tc for c in cols %}", "{{ c }}", "{%tc endfor %}"]]
    tpl = DocxTemplate(make_docx(table=table))
    tpl.render({"cols": ["a", "b", "c"]})
    assert table_rows(saved(tpl)) == [["first", "a", "b", "c"]]


def test_run_tag_is_removed(make_docx):
    tpl = DocxTemplate(make_docx(["x{%r if True %}y{%r endif %}z"]))
    tpl.render({})
    assert body_text(saved(tpl)) == ["xyz"]


def test_cellbg_sets_shading(make_docx):
    tpl = DocxTemplate(make_docx(table=[["{% cellbg color %}hot"]]))
    tpl.render({"color": "FF0000"})
    cell = saved(tpl).tables[0].rows[0].cells[0]
    assert cell.text == "hot"
    assert 'w:fill="FF0000"' in cell._tc.xml


def test_colspan_sets_gridspan(make_docx):
    tpl = DocxTemplate(make_docx(table=[["{% colspan n %}wide"]]))
    tpl.render({"n": 3})
    xml = saved(tpl).tables[0]._tbl.xml
    assert 'w:gridSpan w:val="3"' in xml


TC_PR_ORDER = ["tcW", "gridSpan", "vMerge", "tcBorders", "shd", "vAlign"]


def _style_cell(cell):
    # Borders and vertical alignment, as Word writes them for a formatted cell.
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    borders.append(top)
    tc_pr.append(borders)
    v_align = OxmlElement("w:vAlign")
    v_align.set(qn("w:val"), "center")
    tc_pr.append(v_align)


def _tc_pr_orders(doc):
    orders = []
    for tc_pr in doc.element.body.iter(qn("w:tcPr")):
        names = [etree.QName(child).localname for child in tc_pr]
        orders.append([n for n in names if n in TC_PR_ORDER])
    return orders


@pytest.mark.parametrize(
    "cells, context",
    [
        (["{%tr for x in xs %}", "{% vm %}{{ x }}", "{%tr endfor %}"], {"xs": [1, 2]}),
        (["{% cellbg color %}hot"], {"color": "FF0000"}),
        (["{% colspan n %}wide"], {"n": 2}),
    ],
    ids=["vm", "cellbg", "colspan"],
)
def test_cell_tags_keep_tcpr_in_schema_order(tmp_path, cells, context):
    doc = Document()
    table = doc.add_table(rows=len(cells), cols=2)
    for row, text in enumerate(cells):
        table.cell(row, 0).text = text
        _style_cell(table.cell(row, 0))
    path = tmp_path / "styled.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render(context)
    orders = _tc_pr_orders(saved(tpl))
    assert orders
    for names in orders:
        assert names == sorted(names, key=TC_PR_ORDER.index)


def test_hm_keeps_tcpr_in_schema_order(tmp_path):
    doc = Document()
    table = doc.add_table(rows=1, cols=3)
    for col, text in enumerate(["{%tc for x in xs %}", "{% hm %}{{ x }}", "{%tc endfor %}"]):
        table.cell(0, col).text = text
        _style_cell(table.cell(0, col))
    path = tmp_path / "hm.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render({"xs": [1, 2, 3]})
    out = saved(tpl)
    assert 'w:gridSpan w:val="3"' in out.tables[0]._tbl.xml
    for names in _tc_pr_orders(out):
        assert names == sorted(names, key=TC_PR_ORDER.index)


@pytest.mark.parametrize(
    "paragraphs, break_at, context",
    [
        (["{%p if show %}", "{{ text }}", "{%p endif %}"], 0, {"show": True}),
        (["{%p if show %}", "{{ text }}", "{%p endif %}"], 0, {"show": False}),
        (["{%p if show %}", "{{ text }}", "{%p endif %}"], 2, {"show": True}),
        (["{%p if show %}", "{{ text }}", "{%p endif %}"], 2, {"show": False}),
        (["{%p for x in xs %}", "{{ x }}", "{%p endfor %}"], 0, {"xs": [1, 2, 3]}),
        (["{%p for x in xs %}", "{{ x }}", "{%p endfor %}"], 2, {"xs": [1, 2, 3]}),
    ],
    ids=["if-shown", "if-hidden", "endif-shown", "endif-hidden", "for", "endfor"],
)
def test_section_break_on_paragraph_tag_is_kept(tmp_path, paragraphs, break_at, context):
    from docx.shared import Inches

    doc = Document()
    for index, text in enumerate(paragraphs):
        if index == break_at:
            # python-docx puts the section break in a new last paragraph
            doc.add_section()
            doc.paragraphs[-1].text = text
        else:
            doc.add_paragraph(text)
    doc.sections[0].left_margin = Inches(2)
    path = tmp_path / "sections.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render(dict(context, text="body"))
    out = saved(tpl)
    assert len(out.sections) == 2
    assert out.sections[0].left_margin == Inches(2)
    assert out.sections[1].left_margin != Inches(2)
    assert not any("{%" in text for text in body_text(out))


def test_header_footer_and_properties(make_docx):
    path = make_docx(["body {{ x }}"], header="head {{ x }}", footer="foot {{ x }}", title="Report {{ x }}")
    tpl = DocxTemplate(path)
    tpl.render({"x": "42"})
    doc = saved(tpl)
    assert body_text(doc) == ["body 42"]
    assert doc.sections[0].header.paragraphs[0].text == "head 42"
    assert doc.sections[0].footer.paragraphs[0].text == "foot 42"
    assert doc.core_properties.title == "Report 42"


def test_header_docproperty_matches_its_stored_value(tmp_path):
    doc = Document()
    doc.core_properties.keywords = "{{ dob }}"
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), " DOCPROPERTY Keywords ")
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "{{ dob }}"
    run.append(text)
    field.append(run)
    doc.sections[0].header.paragraphs[0]._p.append(field)
    path = tmp_path / "property-field.docx"
    doc.save(path)

    tpl = DocxTemplate(path)
    tpl.render({"dob": "01/01/2011"})
    out = saved(tpl)
    field = out.sections[0].header._element.xpath(".//w:fldSimple")[0]
    assert field.get(qn("w:instr")) == " DOCPROPERTY Keywords "
    assert field.find(".//" + qn("w:t")).text == "01/01/2011"
    assert out.core_properties.keywords == "01/01/2011"


def test_keywords_missing_from_the_template_stay_missing(tmp_path):
    # Word leaves Keywords out of a document that doesn't use it, while
    # python-docx's default template has it, empty
    doc = Document()
    doc.add_paragraph("{{ x }}")
    doc.core_properties.title = "Report {{ x }}"
    props = doc.core_properties._element
    for el in props.findall(qn("cp:keywords")):
        props.remove(el)
    path = tmp_path / "no-keywords.docx"
    doc.save(path)

    tpl = DocxTemplate(path)
    tpl.render({"x": "42"})
    out = saved(tpl).core_properties
    assert out.title == "Report 42"
    assert out._element.find(qn("cp:keywords")) is None


UNSAFE_EXPR = "{{ cycler.__init__.__globals__.os.name }}"


@pytest.mark.parametrize("where", ["body", "header", "footer", "title"])
def test_sandboxed_by_default(make_docx, where):
    tpl = DocxTemplate(make_docx(**{
        "paragraphs": [UNSAFE_EXPR] if where == "body" else ["ok"],
        "header": UNSAFE_EXPR if where == "header" else None,
        "footer": UNSAFE_EXPR if where == "footer" else None,
        "title": UNSAFE_EXPR if where == "title" else None,
    }))
    with pytest.raises(SecurityError):
        tpl.render({})


def test_sandboxed_with_autoescape(make_docx):
    tpl = DocxTemplate(make_docx([UNSAFE_EXPR]))
    with pytest.raises(SecurityError):
        tpl.render({}, autoescape=True)


def test_plain_environment_opts_out_of_sandbox(make_docx):
    tpl = DocxTemplate(make_docx([UNSAFE_EXPR]))
    tpl.render({}, jinja_env=Environment())
    assert body_text(saved(tpl)) == [os.name]


def test_custom_filter(make_docx):
    env = Environment()
    env.filters["shout"] = lambda s: s.upper() + "!"
    tpl = DocxTemplate(make_docx(["{{ word|shout }}"]))
    tpl.render({"word": "hey"}, jinja_env=env)
    assert body_text(saved(tpl)) == ["HEY!"]


def test_xml_special_chars_need_autoescape(make_docx):
    tpl = DocxTemplate(make_docx(["{{ s }}"]))
    tpl.render({"s": "a < b & c"}, autoescape=True)
    assert body_text(saved(tpl)) == ["a < b & c"]


def test_invalid_xml_warns_instead_of_dropping_silently(make_docx):
    tpl = DocxTemplate(make_docx(["{%p for x in items %}", "{{ x }}", "{%p endfor %}", "after"]))
    with pytest.warns(UserWarning, match="autoescape=True"):
        tpl.render({"items": ["1", "<NA>", "3"]})


def test_valid_render_does_not_warn(make_docx, recwarn):
    tpl = DocxTemplate(make_docx(["{{ s }}"]))
    tpl.render({"s": "a < b"}, autoescape=True)
    assert not [w for w in recwarn if issubclass(w.category, UserWarning)]


def test_render_twice_with_init(make_docx):
    tpl = DocxTemplate(make_docx(["Hi {{ n }}"]))
    tpl.render({"n": 1})
    assert body_text(saved(tpl)) == ["Hi 1"]
    tpl.init_docx()
    tpl.render({"n": 2})
    assert body_text(saved(tpl)) == ["Hi 2"]


def test_document_attributes_before_render(make_docx):
    tpl = DocxTemplate(make_docx(["Hello {{ name }}"], title="T"))
    assert [p.text for p in tpl.paragraphs] == ["Hello {{ name }}"]
    assert tpl.core_properties.title == "T"

    tpl.render({"name": "Ada"})
    assert [p.text for p in tpl.paragraphs] == ["Hello Ada"]


def test_missing_attribute_still_raises(make_docx):
    tpl = DocxTemplate(make_docx(["x"]))
    with pytest.raises(AttributeError):
        tpl.no_such_attribute


def test_save_to_path(make_docx, tmp_path):
    tpl = DocxTemplate(make_docx(["{{ a }}"]))
    tpl.render({"a": "ok"})
    out = tmp_path / "out.docx"
    tpl.save(out)

    assert body_text(Document(str(out))) == ["ok"]


def test_undeclared_variables(make_docx):
    path = make_docx(
        ["{{ name }}", "{%p for i in items %}", "{{ i.x }}", "{%p endfor %}"],
        header="{{ company }}",
    )
    tpl = DocxTemplate(path)
    assert tpl.get_undeclared_template_variables() == {"name", "items", "company"}
    assert tpl.get_undeclared_template_variables(context={"name": 1}) == {"items", "company"}


def test_undeclared_variables_nested(make_docx):
    path = make_docx(
        [
            "{{ foo.bar.baz }} {{ foo.bar }} {{ foo['Qux'] }}",
            "{{ rows[i].x }} {{ name }}",
            "{% for k, v in data.items() %}{{ v }}{% endfor %}",
            "{% for it in items %}{{ it.price }}{% endfor %}",
        ],
        header="{{ company.name|upper }}",
    )
    tpl = DocxTemplate(path)
    assert tpl.get_undeclared_template_variables(nested=True) == {
        "foo.bar.baz", "foo.Qux", "rows", "i", "name", "data", "items", "company.name",
    }
    # plain names are unchanged without nested
    assert tpl.get_undeclared_template_variables() == {
        "foo", "rows", "i", "name", "data", "items", "company",
    }


def test_undeclared_variables_nested_with_context(make_docx):
    class Company:
        name = "ACME"

    tpl = DocxTemplate(make_docx(["{{ foo.bar }} {{ foo['Qux'] }} {{ c.name }} {{ c.city }}"]))
    context = {"foo": {"Qux": 1}, "c": Company()}
    assert tpl.get_undeclared_template_variables(context=context, nested=True) == {
        "foo.bar", "c.city",
    }
    context["foo"]["bar"] = 2
    assert tpl.get_undeclared_template_variables(context=context, nested=True) == {"c.city"}


def test_public_api_and_alias():
    assert docform.Template is docform.DocxTemplate
    assert docform.docx.Template is docform.docx.DocxTemplate
    assert isinstance(docform.__version__, str)


def test_libreoffice_core_properties_are_not_duplicated(make_docx, tmp_path):
    import collections
    import zipfile

    src = make_docx(["{{ x }}"], title="Report {{ x }}")
    lo = tmp_path / "libreoffice.docx"
    with zipfile.ZipFile(str(src)) as zin, zipfile.ZipFile(str(lo), "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                data = data.replace(
                    b"package/2006/relationships/metadata/core-properties",
                    b"officedocument/2006/relationships/metadata/core-properties",
                )
            zout.writestr(item, data)

    tpl = DocxTemplate(str(lo))
    tpl.render({"x": "ok"})
    out = tmp_path / "out.docx"
    tpl.save(str(out))

    with zipfile.ZipFile(str(out)) as z:
        names = collections.Counter(z.namelist())
    assert names["docProps/core.xml"] == 1
    assert Document(str(out)).core_properties.title == "Report ok"


FOOTNOTES_TPL = Path(__file__).resolve().parents[1] / "templates" / "footnotes_tpl.docx"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _footnote_doc(tmp_path, body_paragraphs, footnotes):
    """Rebuild footnotes_tpl.docx with the given body and footnote texts.

    body_paragraphs: list of plain text or ("text", footnote_id) tuples.
    footnotes: {id: text}
    """
    import zipfile
    from xml.sax.saxutils import escape

    def para(item):
        if isinstance(item, tuple):
            text, fid = item
            return (
                '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r>'
                '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
                '<w:footnoteReference w:id="%s"/></w:r></w:p>' % (escape(text), fid)
            )
        return '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % escape(item)

    out = tmp_path / "fn.docx"
    with zipfile.ZipFile(str(FOOTNOTES_TPL)) as zin, zipfile.ZipFile(str(out), "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename).decode("utf-8")
            if item.filename == "word/document.xml":
                start = data.index("<w:body>") + len("<w:body>")
                sect = data.index("<w:sectPr", start)
                data = data[:start] + "".join(map(para, body_paragraphs)) + data[sect:]
            elif item.filename == "word/footnotes.xml":
                head, tail = data.split('<w:footnote w:id="1"', 1)
                tail = tail.split("</w:footnote>", 1)[1]
                notes = "".join(
                    '<w:footnote w:id="%s"><w:p><w:r><w:t xml:space="preserve">%s'
                    "</w:t></w:r></w:p></w:footnote>" % (fid, escape(text))
                    for fid, text in footnotes.items()
                )
                data = head + notes + tail
            zout.writestr(item, data.encode("utf-8"))
    return out


def _footnotes(doc):
    import zipfile

    with zipfile.ZipFile(io.BytesIO(_saved_bytes(doc))) as z:
        root = etree.fromstring(z.read("word/footnotes.xml"))
    notes = {}
    for note in root.findall("{%s}footnote" % W_NS):
        if note.get("{%s}type" % W_NS, "normal") == "normal":
            notes[note.get("{%s}id" % W_NS)] = "".join(note.itertext())
    return notes


def _saved_bytes(tpl):
    stream = io.BytesIO()
    tpl.save(stream)
    return stream.getvalue()


def test_footnote_of_a_removed_paragraph_is_dropped(tmp_path):
    path = _footnote_doc(
        tmp_path,
        [("kept", 1), "{%p if False %}", ("gone", 2), "{%p endif %}", ("also kept", 3)],
        {1: "one", 2: "two", 3: "three"},
    )
    tpl = DocxTemplate(str(path))
    tpl.render({})
    assert _footnotes(tpl) == {"1": "one", "3": "three"}


def test_footnotes_are_rendered_once_with_several_sections(tmp_path):
    path = _footnote_doc(tmp_path, [("text", 1)], {1: "{_{ x }_} and {{ y }}"})
    doc = Document(str(path))
    doc.add_section()
    doc.add_paragraph("second section")
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render({"x": "evaluated", "y": "Y"})
    assert _footnotes(tpl) == {"1": "{{ x }} and Y"}


def _body_doc(tmp_path, body_xml):
    """Save a document whose body is the given paragraph XML."""
    import zipfile

    base = tmp_path / "base.docx"
    Document().save(str(base))
    out = tmp_path / "bm.docx"
    with zipfile.ZipFile(str(base)) as zin, zipfile.ZipFile(str(out), "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                xml = data.decode("utf-8")
                start = xml.index("<w:body>") + len("<w:body>")
                xml = xml[:start] + body_xml + xml[xml.index("<w:sectPr", start):]
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    return out


def _run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


BM_START = '<w:bookmarkStart w:id="7" w:name="_Ref1"/>'
BM_END = '<w:bookmarkEnd w:id="7"/>'


def _bookmarks(doc):
    body = doc.element.body
    return (
        body.xpath(".//w:bookmarkStart/@w:name"),
        body.xpath(".//w:bookmarkEnd/@w:id"),
    )


@pytest.mark.parametrize(
    "body",
    [
        # start between the runs of a tag Word split
        "<w:p>" + _run("a {% if x ") + BM_START + _run("%} b {% endif %}") + BM_END + "</w:p>",
        # end inside the runs of the closing tag
        "<w:p>" + BM_START + _run("a {% if x %} b {% en") + BM_END + _run("dif %}") + "</w:p>",
        # on a paragraph tag line
        "<w:p>" + BM_START + _run("{%p if x %}") + BM_END + "</w:p><w:p>" + _run("b")
        + "</w:p><w:p>" + _run("{%p endif %}") + "</w:p>",
        # in the span {%- merges away
        "<w:p>" + BM_START + _run("a") + BM_END + "</w:p><w:p>" + _run("{%- if x %} b{% endif %}") + "</w:p>",
    ],
    ids=["inside-open-tag", "inside-close-tag", "paragraph-tag", "dash-merge"],
)
def test_bookmarks_survive_tag_clean_up(tmp_path, body):
    tpl = DocxTemplate(str(_body_doc(tmp_path, body)))
    tpl.render({"x": True})
    assert _bookmarks(saved(tpl)) == (["_Ref1"], ["7"])


def test_bookmark_in_a_loop_is_kept_once(tmp_path):
    body = (
        "<w:p>" + _run("{%p for i in items %}") + "</w:p>"
        "<w:p>" + BM_START + _run("{{ i }}") + BM_END + "</w:p>"
        "<w:p>" + _run("{%p endfor %}") + "</w:p>"
    )
    tpl = DocxTemplate(str(_body_doc(tmp_path, body)))
    tpl.render({"items": ["a", "b", "c"]})
    out = saved(tpl)
    assert body_text(out) == ["a", "b", "c"]
    assert _bookmarks(out) == (["_Ref1"], ["7"])


def test_repeated_bookmark_does_not_rescan_earlier_elements():
    # Count element comparisons rather than assert on noisy wall-clock timings.
    comparisons = 0

    class Marker(etree.ElementBase):
        def __eq__(self, other):
            nonlocal comparisons
            comparisons += 1
            return self is other

    parser = etree.XMLParser()
    parser.set_element_class_lookup(etree.ElementDefaultClassLookup(element=Marker))
    copies = 64
    xml = '<w:body xmlns:w="%s">%s</w:body>' % (W_NS, (BM_START + BM_END) * copies)
    body = etree.fromstring(xml.encode(), parser)
    DocxTemplate.drop_duplicate_bookmarks(body)
    assert [element.tag for element in body] == [qn("w:bookmarkStart"), qn("w:bookmarkEnd")]
    assert comparisons <= 2 * copies


def test_render_and_save_async(make_docx):
    import asyncio
    from concurrent.futures import ThreadPoolExecutor

    async def build(name, executor):
        tpl = DocxTemplate(make_docx(["Hello {{ name }}"]))
        await tpl.render_async({"name": name}, executor=executor)
        out = io.BytesIO()
        await tpl.save_async(out, executor=executor)
        out.seek(0)
        return body_text(Document(out))

    async def main():
        with ThreadPoolExecutor(max_workers=2) as pool:
            return await asyncio.gather(*(build(n, pool) for n in ("Ann", "Bob", "Cy")))

    assert asyncio.run(main()) == [["Hello Ann"], ["Hello Bob"], ["Hello Cy"]]


def test_render_async_raises_render_errors(make_docx):
    import asyncio

    tpl = DocxTemplate(make_docx(["{{ broken "]))
    with pytest.raises(TemplateSyntaxError):
        asyncio.run(tpl.render_async({}))


def _grid_and_cell_widths(table):
    grid = [int(w) for w in table._tbl.xpath("./w:tblGrid/w:gridCol/@w:w")]
    cells = [[int(w) for w in tr.xpath("./w:tc/w:tcPr/w:tcW/@w:w")] for tr in table._tbl.tr_lst]
    return grid, cells


def test_table_without_grid_still_renders(tmp_path):
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "{{ name }}"
    table.cell(1, 1).text = "x"
    table._tbl.remove(table._tbl.tblGrid)
    path = tmp_path / "nogrid.docx"
    doc.save(str(path))

    tpl = DocxTemplate(path)
    tpl.render({"name": "Ada"})
    out = saved(tpl)
    assert [[c.text for c in r.cells] for r in out.tables[0].rows] == [["Ada", ""], ["", "x"]]


def test_nested_table_does_not_change_outer_grid(tmp_path):
    doc = Document()
    outer = doc.add_table(rows=1, cols=2)
    outer.cell(0, 0).text = "{{ name }}"
    outer.cell(0, 1).add_table(rows=1, cols=4)
    path = tmp_path / "nested.docx"
    doc.save(str(path))
    before, _ = _grid_and_cell_widths(Document(str(path)).tables[0])

    tpl = DocxTemplate(str(path))
    tpl.render({"name": "x"})
    after, _ = _grid_and_cell_widths(saved(tpl).tables[0])
    assert len(after) == 2
    assert after == before


@pytest.mark.parametrize("explicit_widths", [True, False])
def test_repeated_merged_cells_expand_table_grid(tmp_path, explicit_widths):
    doc = Document()
    table = doc.add_table(rows=2, cols=4)
    for row, label in zip(table.rows, ("top", "bottom")):
        cells = row.cells
        cells[0].text = "{%tc for n in values %}"
        cells[1].merge(cells[2]).text = label + " {{ n }}"
        cells[3].text = "{%tc endfor %}"
    widths, _ = _grid_and_cell_widths(table)
    if not explicit_widths:
        for col in table._tbl.tblGrid.gridCol_lst:
            del col.attrib[qn("w:w")]
    path = tmp_path / "merged-columns.docx"
    doc.save(path)

    tpl = DocxTemplate(path)
    tpl.render({"values": ["A", "B", "C"]})
    result = saved(tpl).tables[0]
    assert len(result.columns) == 6
    assert result.cell(1, 0).text == "bottom A"
    if explicit_widths:
        grid, cells = _grid_and_cell_widths(result)
        assert sum(grid) == sum(widths)
        assert all(row == [sum(grid[i:i + 2]) for i in (0, 2, 4)] for row in cells)
    else:
        assert all(col.width is None for col in result.columns)


def test_added_columns_update_cell_widths(make_docx):
    table = [["first", "{%tc for c in cols %}", "{{ c }}", "{%tc endfor %}"]]
    path = make_docx(table=table)
    total, _ = _grid_and_cell_widths(Document(str(path)).tables[0])

    tpl = DocxTemplate(str(path))
    tpl.render({"cols": ["a", "b", "c", "d", "e"]})
    out = saved(tpl).tables[0]
    assert table_rows(saved(tpl)) == [["first", "a", "b", "c", "d", "e"]]
    grid, cells = _grid_and_cell_widths(out)
    assert len(grid) == 6
    assert cells == [grid]
    assert abs(sum(grid) - sum(total)) <= len(grid)


@pytest.mark.parametrize("value", ["a\nb", "a\r\nb", "a\rb"], ids=["lf", "crlf", "cr"])
def test_line_endings_become_line_breaks(make_docx, value):
    tpl = DocxTemplate(make_docx(["{{ v }}"]))
    tpl.render({"v": value})
    p = saved(tpl).paragraphs[0]
    assert p._p.xml.count("<w:br/>") == 1
    assert p.text == "a\nb"


def test_plain_listing_xml_is_reused(make_docx):
    tpl = DocxTemplate(make_docx(["Plain text"]))
    xml = "<w:p><w:r><w:t>Plain text</w:t></w:r></w:p>"
    assert tpl.resolve_listing(xml) is xml


def test_listing_controls_created_by_a_filter(make_docx):
    env = Environment()
    env.filters["report"] = lambda v: v + "\tunit\nline\rnext\aparagraph\fpage"
    tpl = DocxTemplate(make_docx(["{{ v|report }}"]))
    tpl.render({"v": "item"}, jinja_env=env)
    out = saved(tpl)
    assert body_text(out) == ["item\tunit\nline\nnext", "paragraph", "", "page"]
    assert out._element.xpath(".//w:br[@w:type='page']")


def test_richtext_carriage_return_becomes_line_break(make_docx):
    from docform import RichText

    tpl = DocxTemplate(make_docx(["{{r rt }}"]))
    tpl.render({"rt": RichText("a\r\nb\rc", bold=True)})
    assert saved(tpl).paragraphs[0]._p.xml.count("<w:br/>") == 2


TEXT_BOX_XML = (
    '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    ' xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
    ' xmlns:v="urn:schemas-microsoft-com:vml"'
    ' xmlns:o="urn:schemas-microsoft-com:office:office">'
    '<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"'
    ' behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"'
    ' wp14:anchorId="1A2B3C4D" wp14:editId="5E6F7A8B">'
    '<wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    '<wp:extent cx="914400" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
    '<wp:wrapNone/><wp:docPr id="7" name="Text Box 7"/><wp:cNvGraphicFramePr/>'
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/>'
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor>'
    '</w:drawing></mc:Choice><mc:Fallback><w:pict>'
    '<v:shape id="Text Box 7" o:spid="_x0000_s1026" type="#_x0000_t202">'
    '<v:textbox><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></v:textbox>'
    '</v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>'
)


def test_text_box_in_loop_gets_unique_ids(tmp_path):
    from docx.oxml import parse_xml

    doc = Document()
    doc.add_paragraph("{%p for x in xs %}")
    doc.add_paragraph()._p.append(parse_xml(TEXT_BOX_XML))
    doc.add_paragraph("{%p endfor %}")
    path = tmp_path / "textbox.docx"
    doc.save(str(path))

    tpl = DocxTemplate(str(path))
    tpl.render({"xs": [1, 2, 3]})
    body = saved(tpl).element.body
    ns = {
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
        "v": "urn:schemas-microsoft-com:vml",
        "o": "urn:schemas-microsoft-com:office:office",
    }
    for path_ in (".//wp:anchor/@wp14:anchorId", ".//v:shape/@id", ".//v:shape/@o:spid", ".//wp:docPr/@id"):
        values = etree._Element.xpath(body, path_, namespaces=ns)
        assert len(values) == 3, path_
        assert len(set(values)) == 3, (path_, values)
    # the first copy keeps the ids from the template
    assert etree._Element.xpath(body, "(.//v:shape)[1]/@o:spid", namespaces=ns) == ["_x0000_s1026"]


def test_render_swaps_in_one_document_root(make_docx):
    tpl = DocxTemplate(make_docx(["{{ a }}", "{{ b }}"], table=[["{{ c }}"]]))
    tpl.render({"a": "one", "b": "two", "c": "three"})
    # the document and its part must share the rendered root, or save()
    # and python-docx reads would see different trees
    assert tpl.docx.element is tpl.docx.part.element
    assert [p.text for p in tpl.docx.paragraphs] == ["one", "two"]
    assert table_rows(tpl.docx) == [["three"]]
    assert body_text(saved(tpl)) == ["one", "two"]


def test_undeclared_variables_in_footnotes(tmp_path):
    path = _footnote_doc(tmp_path, [("{{ name }}", 1)], {1: "{{ order.total }}"})
    tpl = DocxTemplate(path)
    assert tpl.get_undeclared_template_variables() == {"name", "order"}
    assert tpl.get_undeclared_template_variables(
        context={"name": "Ada"}, nested=True
    ) == {"order.total"}
