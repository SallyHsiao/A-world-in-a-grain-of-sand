from __future__ import annotations

import shutil
import zipfile
from pathlib import Path

from lxml import etree


ROOT = Path(__file__).resolve().parents[1]
IN = ROOT / "output" / "一沙一世界：从无常到放下——基于坛城沙画与团体对话的参与式艺术治疗创作_脚注版.docx"
OUT = ROOT / "output" / "一沙一世界：从无常到放下——基于坛城沙画与团体对话的参与式艺术治疗创作_脚注修正版.docx"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
NS = {"w": W_NS}


def q(tag: str) -> str:
    return f"{W}{tag}"


def get_or_prepend(parent: etree._Element, tag: str) -> etree._Element:
    node = parent.find(q(tag))
    if node is None:
        node = etree.Element(q(tag))
        parent.insert(0, node)
    return node


def set_val(parent: etree._Element, tag: str, val: str) -> etree._Element:
    node = parent.find(q(tag))
    if node is None:
        node = etree.SubElement(parent, q(tag))
    node.set(q("val"), val)
    return node


def ensure_style(styles_root: etree._Element, style_id: str, style_type: str, name: str) -> None:
    found = styles_root.xpath(f'.//w:style[@w:styleId="{style_id}"]', namespaces=NS)
    if found:
        return
    style = etree.SubElement(styles_root, q("style"))
    style.set(q("type"), style_type)
    style.set(q("styleId"), style_id)
    style.set(q("default"), "0")
    n = etree.SubElement(style, q("name"))
    n.set(q("val"), name)
    if style_type == "paragraph":
        based = etree.SubElement(style, q("basedOn"))
        based.set(q("val"), "Normal")
        ppr = etree.SubElement(style, q("pPr"))
        spacing = etree.SubElement(ppr, q("spacing"))
        spacing.set(q("after"), "0")
        spacing.set(q("line"), "240")
        spacing.set(q("lineRule"), "auto")
        rpr = etree.SubElement(style, q("rPr"))
        etree.SubElement(rpr, q("sz")).set(q("val"), "18")
        etree.SubElement(rpr, q("szCs")).set(q("val"), "18")
    else:
        based = etree.SubElement(style, q("basedOn"))
        based.set(q("val"), "DefaultParagraphFont")
        rpr = etree.SubElement(style, q("rPr"))
        etree.SubElement(rpr, q("vertAlign")).set(q("val"), "superscript")


def xml_bytes(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def normalize() -> None:
    with zipfile.ZipFile(IN, "r") as zin:
        doc_root = etree.fromstring(zin.read("word/document.xml"))
        foot_root = etree.fromstring(zin.read("word/footnotes.xml"))
        styles_root = etree.fromstring(zin.read("word/styles.xml"))

        ensure_style(styles_root, "FootnoteReference", "character", "footnote reference")
        ensure_style(styles_root, "FootnoteText", "paragraph", "footnote text")

        for ref in doc_root.findall(".//w:footnoteReference", namespaces=NS):
            run = ref.getparent()
            if run is None or run.tag != q("r"):
                continue
            rpr = get_or_prepend(run, "rPr")
            set_val(rpr, "rStyle", "FootnoteReference")
            set_val(rpr, "vertAlign", "superscript")

        for footnote in foot_root.findall("w:footnote", namespaces=NS):
            note_id = footnote.get(q("id"))
            if note_id in {"-1", "0"}:
                continue
            for p in footnote.findall("w:p", namespaces=NS):
                ppr = get_or_prepend(p, "pPr")
                set_val(ppr, "pStyle", "FootnoteText")
                for r in p.findall("w:r", namespaces=NS):
                    rpr = get_or_prepend(r, "rPr")
                    if r.find("w:footnoteRef", namespaces=NS) is not None:
                        set_val(rpr, "rStyle", "FootnoteReference")
                        set_val(rpr, "vertAlign", "superscript")
                    else:
                        fonts = rpr.find(q("rFonts"))
                        if fonts is None:
                            fonts = etree.SubElement(rpr, q("rFonts"))
                        fonts.set(q("ascii"), "Times New Roman")
                        fonts.set(q("hAnsi"), "Times New Roman")
                        fonts.set(q("eastAsia"), "宋体")
                        set_val(rpr, "sz", "18")
                        set_val(rpr, "szCs", "18")

        overrides = {
            "word/document.xml": xml_bytes(doc_root),
            "word/footnotes.xml": xml_bytes(foot_root),
            "word/styles.xml": xml_bytes(styles_root),
        }
        with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                name = info.filename
                if name in overrides:
                    zout.writestr(name, overrides[name])
                else:
                    zout.writestr(name, zin.read(name))


if __name__ == "__main__":
    normalize()
    print(OUT)
