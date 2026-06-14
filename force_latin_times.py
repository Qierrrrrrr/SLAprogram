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


def update_part(xml_bytes: bytes) -> bytes:
    root = ET.fromstring(xml_bytes)
    for r_fonts in root.iter(wt("rFonts")):
        r_fonts.set(wt("ascii"), "Times New Roman")
        r_fonts.set(wt("hAnsi"), "Times New Roman")
        r_fonts.set(wt("cs"), "Times New Roman")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def main() -> None:
    with ZipFile(DOCX, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    parts = [
        "word/document.xml",
        "word/footnotes.xml",
        "word/styles.xml",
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

    for name in parts:
        if name in entries:
            entries[name] = update_part(entries[name])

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
