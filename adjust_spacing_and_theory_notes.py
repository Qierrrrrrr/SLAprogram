from __future__ import annotations

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
import tempfile
import xml.etree.ElementTree as ET


DOCX = Path("刷出来的二语能力_数字生活中的二语习得_书稿_平台扩展脚注版.docx")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ET.register_namespace("w", W_NS)


def wt(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def ensure_ppr(paragraph: ET.Element) -> ET.Element:
    p_pr = paragraph.find(wt("pPr"))
    if p_pr is None:
        p_pr = ET.Element(wt("pPr"))
        paragraph.insert(0, p_pr)
    return p_pr


def ensure_child(parent: ET.Element, tag: str) -> ET.Element:
    child = parent.find(tag)
    if child is None:
        child = ET.SubElement(parent, tag)
    return child


def set_spacing(p_pr: ET.Element) -> None:
    spacing = ensure_child(p_pr, wt("spacing"))
    for attr in list(spacing.attrib):
        local = attr.split("}", 1)[-1]
        if local in {
            "before",
            "after",
            "line",
            "lineRule",
            "beforeLines",
            "afterLines",
            "beforeAutospacing",
            "afterAutospacing",
        }:
            del spacing.attrib[attr]
    spacing.set(wt("before"), "0")
    spacing.set(wt("after"), "0")
    spacing.set(wt("line"), "360")
    spacing.set(wt("lineRule"), "auto")


def remove_paragraph_shading(p_pr: ET.Element) -> None:
    for shd in list(p_pr.findall(wt("shd"))):
        p_pr.remove(shd)


def update_text_part(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)
    for paragraph in root.iter(wt("p")):
        p_pr = ensure_ppr(paragraph)
        remove_paragraph_shading(p_pr)
        set_spacing(p_pr)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_styles(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)

    for style in root.findall(wt("style")):
        if style.get(wt("type")) != "paragraph":
            continue
        p_pr = ensure_child(style, wt("pPr"))
        remove_paragraph_shading(p_pr)
        set_spacing(p_pr)

    for p_pr in root.findall(f".//{wt('pPrDefault')}/{wt('pPr')}"):
        remove_paragraph_shading(p_pr)
        set_spacing(p_pr)

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def main() -> None:
    if not DOCX.exists():
        raise FileNotFoundError(DOCX)

    with ZipFile(DOCX, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    text_parts = [
        "word/document.xml",
        "word/footnotes.xml",
        *[
            name
            for name in entries
            if name.startswith("word/header") and name.endswith(".xml")
        ],
        *[
            name
            for name in entries
            if name.startswith("word/footer") and name.endswith(".xml")
        ],
    ]

    for name in text_parts:
        if name in entries:
            entries[name] = update_text_part(entries[name])

    if "word/styles.xml" in entries:
        entries["word/styles.xml"] = update_styles(entries["word/styles.xml"])

    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir=DOCX.parent) as tmp:
        tmp_path = Path(tmp.name)

    try:
        with ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        tmp_path.replace(DOCX)
    finally:
        if tmp_path.exists():
            tmp_path.unlink()

    print(DOCX.resolve())


if __name__ == "__main__":
    main()
