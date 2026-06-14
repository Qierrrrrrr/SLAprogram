from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET


DOCX = Path("D:/二语习得概论/刷出来的二语能力_数字生活中的二语习得_书稿_平台扩展脚注版.docx")
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}


def wt(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def text_of(el: ET.Element) -> str:
    return "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip()


def main() -> None:
    with ZipFile(DOCX) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        foot = ET.fromstring(z.read("word/footnotes.xml"))

    footnotes = {}
    for fn in foot.findall("w:footnote", NS):
        fid = fn.get(wt("id"))
        text = text_of(fn)
        if text:
            footnotes[fid] = text

    print("FOOTNOTES")
    for fid in sorted(footnotes, key=lambda x: int(x)):
        print(f"{fid}\t{footnotes[fid]}")

    print("\nANCHORS")
    for idx, para in enumerate(doc.findall(".//w:p", NS)):
        refs = para.findall(".//w:footnoteReference", NS)
        if not refs:
            continue
        ids = [r.get(wt("id")) for r in refs]
        print(f"{idx}\t{','.join(ids)}\t{text_of(para)}")

    print("\nTHEORY_LINES")
    for idx, para in enumerate(doc.findall(".//w:p", NS)):
        text = text_of(para)
        if "理论线索" in text:
            print(f"{idx}\t{text}")


if __name__ == "__main__":
    main()
