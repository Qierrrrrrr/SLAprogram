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


HEADING_STYLE_IDS = {
    "Title",
    "Subtitle",
    "Heading1",
    "Heading2",
    "Heading3",
}

HEADING_EAST_ASIA = "Microsoft YaHei"
BODY_EAST_ASIA = "SimSun"
LATIN_FONT = "Times New Roman"


def ensure_child(parent: ET.Element, tag: str, first: bool = False) -> ET.Element:
    child = parent.find(tag)
    if child is None:
        child = ET.Element(tag)
        if first:
            parent.insert(0, child)
        else:
            parent.append(child)
    return child


def clear_theme_attrs(element: ET.Element) -> None:
    for attr in list(element.attrib):
        local = attr.split("}", 1)[-1]
        if local.startswith("theme") or local in {"tint", "shade"}:
            del element.attrib[attr]


def set_run_font_and_color(r_pr: ET.Element, east_asia_font: str) -> None:
    r_fonts = ensure_child(r_pr, wt("rFonts"), first=True)
    clear_theme_attrs(r_fonts)
    r_fonts.set(wt("ascii"), LATIN_FONT)
    r_fonts.set(wt("hAnsi"), LATIN_FONT)
    r_fonts.set(wt("cs"), LATIN_FONT)
    r_fonts.set(wt("eastAsia"), east_asia_font)

    color = ensure_child(r_pr, wt("color"))
    clear_theme_attrs(color)
    color.set(wt("val"), "000000")


def paragraph_style_id(paragraph: ET.Element) -> str:
    p_pr = paragraph.find(wt("pPr"))
    if p_pr is None:
        return ""
    p_style = p_pr.find(wt("pStyle"))
    if p_style is None:
        return ""
    return p_style.get(wt("val"), "")


def east_asia_for_paragraph(paragraph: ET.Element) -> str:
    style_id = paragraph_style_id(paragraph)
    if style_id in HEADING_STYLE_IDS:
        return HEADING_EAST_ASIA
    return BODY_EAST_ASIA


def update_text_part(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)

    for paragraph in root.iter(wt("p")):
        east_asia = east_asia_for_paragraph(paragraph)
        p_pr = paragraph.find(wt("pPr"))
        if p_pr is not None:
            p_r_pr = p_pr.find(wt("rPr"))
            if p_r_pr is not None:
                set_run_font_and_color(p_r_pr, east_asia)

        for run in paragraph.findall(wt("r")):
            r_pr = ensure_child(run, wt("rPr"), first=True)
            set_run_font_and_color(r_pr, east_asia)

    force_all_font_colors_black(root)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def update_styles(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)

    for style in root.findall(wt("style")):
        style_id = style.get(wt("styleId"), "")
        east_asia = HEADING_EAST_ASIA if style_id in HEADING_STYLE_IDS else BODY_EAST_ASIA
        r_pr = ensure_child(style, wt("rPr"))
        set_run_font_and_color(r_pr, east_asia)

    for doc_defaults in root.findall(wt("docDefaults")):
        for r_pr_default in doc_defaults.findall(f".//{wt('rPr')}"):
            set_run_font_and_color(r_pr_default, BODY_EAST_ASIA)

    force_all_font_colors_black(root)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def force_all_font_colors_black(root: ET.Element) -> None:
    for color in root.iter(wt("color")):
        clear_theme_attrs(color)
        color.set(wt("val"), "000000")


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
