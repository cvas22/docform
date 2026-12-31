"""Inline references to footnotes supplied by the render context."""

from typing import cast

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.oxml import serialize_part_xml
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.text.paragraph import CT_P
from lxml import etree


class Footnote:
    """A plain-text footnote for a {{ variable }} in the document body."""

    def __init__(self, tpl, text: str):
        self._tpl = tpl
        self.text = text

    def __str__(self):
        pending = self._tpl._pending_footnotes
        if (
            pending is None
            or self._tpl.current_rendering_part is not self._tpl.docx.part
        ):
            raise ValueError("Footnotes can only be inserted in the document body")

        # Wait for render_many() to assign ids to the template's own notes.
        key = f"docform-{len(pending)}"
        pending[key] = self.text
        return (
            f'</w:t></w:r><w:r><w:footnoteReference w:id="{key}"/></w:r>'
            '<w:r><w:t xml:space="preserve">'
        )

    def __html__(self):
        return str(self)


def _footnotes_part(doc):
    try:
        part = doc.part.part_related_by(RT.FOOTNOTES)
    except KeyError:
        part = Part(
            PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, package=doc.part.package
        )
        doc.part.relate_to(part, RT.FOOTNOTES)
        root = OxmlElement("w:footnotes")
        for fid, kind in (("-1", "separator"), ("0", "continuationSeparator")):
            note = etree.SubElement(root, qn("w:footnote"))
            note.set(qn("w:type"), kind)
            note.set(qn("w:id"), fid)
            run = etree.SubElement(etree.SubElement(note, qn("w:p")), qn("w:r"))
            etree.SubElement(run, qn("w:" + kind))
    else:
        root = etree.fromstring(part.blob)
    return part, root


def _style_id(doc, name, kind):
    # Word may use localized ids for its built-in styles.
    default_id = name.replace(" ", "")
    for style in doc.styles:
        if style.style_id == default_id or (style.name or "").lower() == name.lower():
            return style.style_id
    style = doc.styles.add_style(name, kind, builtin=True)
    if kind == WD_STYLE_TYPE.CHARACTER:
        style.font.superscript = True
    return style.style_id


def _new_note(fid, text, ref_style, text_style):
    note = OxmlElement("w:footnote")
    note.set(qn("w:id"), fid)
    paragraph = cast(CT_P, OxmlElement("w:p"))
    note.append(paragraph)
    paragraph.style = text_style
    marker = paragraph.add_r()
    marker.style = ref_style
    marker.append(OxmlElement("w:footnoteRef"))
    # python-docx escapes the text and turns tabs and newlines into run elements.
    paragraph.add_r().text = " " + text.replace("\r\n", "\n")
    return note


def add_footnotes(doc, pending):
    """Resolve references after the template notes have been rendered."""
    id_attr = qn("w:id")
    refs = list(doc.element.iter(qn("w:footnoteReference")))
    if not any(ref.get(id_attr) in pending for ref in refs):
        return

    part, root = _footnotes_part(doc)
    ref_style = _style_id(doc, "Footnote Reference", WD_STYLE_TYPE.CHARACTER)
    text_style = _style_id(doc, "Footnote Text", WD_STYLE_TYPE.PARAGRAPH)
    existing = {n.get(id_attr): n for n in root.findall(qn("w:footnote"))}
    next_id = max(map(int, existing), default=0) + 1
    for ref in refs:
        key = ref.get(id_attr)
        if key in pending:
            ref.set(id_attr, str(next_id))
            ref.getparent().style = ref_style
            root.append(_new_note(str(next_id), pending[key], ref_style, text_style))
            next_id += 1
        elif key in existing:
            # LibreOffice needs the notes in reference order, including
            # existing notes after a newly inserted one.
            root.append(existing[key])
    part._blob = serialize_part_xml(root)
