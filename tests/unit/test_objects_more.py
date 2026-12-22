import io

import pytest
from docx.shared import Mm

from docform import DocxTemplate, InlineImage, Listing, RichText, RichTextParagraph

from conftest import saved
from test_objects import PNG


def render_image(make_docx, **kwargs):
    tpl = DocxTemplate(make_docx(["{{ img }}"]))
    tpl.render({"img": InlineImage(tpl, io.BytesIO(PNG), **kwargs)})
    return tpl, saved(tpl)


def test_inline_image_title_and_description(make_docx):
    _, doc = render_image(make_docx, title="Logo", descr="A small logo")
    xml = doc.element.body.xml
    assert xml.count('title="Logo"') == 2
    assert xml.count('descr="A small logo"') == 2


def test_inline_image_non_string_title_is_converted(make_docx):
    _, doc = render_image(make_docx, title=7)
    assert 'title="7"' in doc.element.body.xml


def test_inline_image_without_title_adds_no_attributes(make_docx):
    _, doc = render_image(make_docx)
    xml = doc.element.body.xml
    assert "title=" not in xml and "descr=" not in xml


def test_inline_image_hyperlink(make_docx):
    tpl, doc = render_image(make_docx, anchor="https://example.org/page")
    xml = doc.element.body.xml
    assert xml.count("hlinkClick") >= 2
    targets = [r.target_ref for r in doc.part.rels.values() if r.is_external]
    assert "https://example.org/page" in targets


def test_inline_image_height_only_keeps_ratio(make_docx):
    _, doc = render_image(make_docx, height=Mm(10))
    shape = doc.inline_shapes[0]
    assert shape.height == Mm(10)
    assert shape.width == Mm(10)  # the test image is square


def test_inline_image_renders_through_every_string_hook(make_docx):
    tpl = DocxTemplate(make_docx(["x"]))
    tpl.render({})
    img = InlineImage(tpl, io.BytesIO(PNG))
    assert "<w:drawing>" in str(img)
    assert "<w:drawing>" in img.__html__()
    assert "<w:drawing>" in img.__unicode__()


@pytest.mark.parametrize("value, expected", [("a\nb", "a\nb"), (12, "12"), ("<&>", "&lt;&amp;&gt;")])
def test_listing_text_conversion(value, expected):
    listing = Listing(value)
    assert str(listing) == expected
    assert listing.__html__() == expected
    assert listing.__unicode__() == expected


def test_listing_decodes_bytes():
    assert Listing("café\n<b>".encode("utf-8")).xml == "café\n&lt;b&gt;"
    assert Listing(b"a\xffb").xml == "ab"


@pytest.mark.parametrize(
    "kwargs, expected",
    [
        ({"style": "Strong"}, '<w:rStyle w:val="Strong"/>'),
        ({"color": "#FF0000"}, '<w:color w:val="FF0000"/>'),
        ({"highlight": "#00FF00"}, '<w:shd w:fill="00FF00"/>'),
        ({"size": 28}, '<w:sz w:val="28"/><w:szCs w:val="28"/>'),
        ({"subscript": True}, '<w:vertAlign w:val="subscript"/>'),
        ({"superscript": True}, '<w:vertAlign w:val="superscript"/>'),
        ({"strike": True}, "<w:strike/>"),
        ({"italic": True}, "<w:i/>"),
        ({"bold": True, "rtl": True}, "<w:b/><w:bCs/>"),
        ({"italic": True, "rtl": True}, "<w:i/><w:iCs/>"),
        ({"lang": "fr-FR"}, '<w:lang w:val="fr-FR"/>'),
        ({"underline": "wave"}, '<w:u w:val="wave"/>'),
        ({"underline": "not-a-style"}, '<w:u w:val="single"/>'),
        ({"underline": True}, '<w:u w:val="single"/>'),
        ({"font": "Arial"}, 'w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"'),
        ({"font": "eastAsia:SimSun"}, 'w:eastAsia="SimSun"'),
    ],
)
def test_richtext_properties(kwargs, expected):
    assert expected in RichText("t", **kwargs).xml


def test_richtext_decodes_bytes_and_ignores_bad_bytes():
    assert ">caf" in RichText("café".encode("utf-8")).xml
    assert "ab" in RichText(b"a\xffb").xml


def test_richtext_url_id_wraps_in_hyperlink():
    xml = RichText("link", url_id="rId9").xml
    assert xml.startswith('<w:hyperlink r:id="rId9"')
    assert xml.endswith("</w:hyperlink>")


def test_richtext_adds_another_richtext():
    rt = RichText("one ", bold=True)
    rt.add(RichText("two", italic=True))
    assert rt.xml.count("<w:r>") == 2
    assert "<w:i/>" in rt.xml


def test_richtext_string_hooks_return_the_xml():
    rt = RichText("x")
    assert str(rt) == rt.__html__() == rt.__unicode__() == rt.xml


def test_richtext_paragraph_style_and_string_hooks():
    rp = RichTextParagraph("body", parastyle="Heading1")
    assert '<w:pStyle w:val="Heading1"/>' in rp.xml
    assert str(rp) == rp.__html__() == rp.__unicode__() == rp.xml


def test_richtext_paragraph_accepts_richtext_and_is_truthy_only_with_text():
    assert RichTextParagraph(RichText("hi")).xml.count("<w:p>") == 1
    assert not RichTextParagraph(RichText(""))
    assert RichTextParagraph("text")


def test_richtext_paragraph_rtl_marks_the_paragraph():
    xml = RichTextParagraph("אבג", rtl=True).xml
    assert "<w:bidi/>" in xml
    assert '<w:rtl w:val="true"/>' in xml
