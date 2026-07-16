#!/usr/bin/env python3
"""Fast-format an existing DOCX with basic gongwen layout rules.

This script edits OOXML directly so Chinese paths, highlights, comments, and
other non-text document parts are preserved without opening Word.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"w": W_NS}
W = "{%s}" % W_NS
R = "{%s}" % R_NS
REL = "{%s}" % PKG_REL_NS
CT = "{%s}" % CT_NS
ET.register_namespace("w", W_NS)
ET.register_namespace("r", R_NS)


def register_source_namespaces(xml_bytes: bytes) -> dict[str, str]:
    """Preserve source OOXML prefixes when reserializing with ElementTree."""
    seen: set[tuple[str, str]] = set()
    nsmap: dict[str, str] = {}
    for _, namespace in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        prefix, uri = namespace
        nsmap[prefix] = uri
        if (prefix, uri) in seen:
            continue
        seen.add((prefix, uri))
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass
    return nsmap


def serialize_with_source_namespaces(root: ET.Element, nsmap: dict[str, str]) -> bytes:
    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    declaration_end = data.find(b">")
    if declaration_end == -1:
        return data
    root_end = data.find(b">", declaration_end + 1)
    if root_end == -1:
        return data
    root_start = data[:root_end]
    insertions: list[bytes] = []
    for prefix, uri in nsmap.items():
        if not prefix:
            continue
        marker = f"xmlns:{prefix}=".encode("utf-8")
        if marker not in root_start:
            insertions.append(f' xmlns:{prefix}="{uri}"'.encode("utf-8"))
    if not insertions:
        return data
    return data[:root_end] + b"".join(insertions) + data[root_end:]

BODY_FONT = "\u4eff\u5b8b_GB2312"
TITLE_FONT = "\u65b9\u6b63\u5c0f\u6807\u5b8b"
HEITI = "\u9ed1\u4f53"
KAITI = "\u6977\u4f53_GB2312"

PAGE_W = "11906"  # A4 width, twips
PAGE_H = "16838"  # A4 height, twips
MARGINS = {
    "top": "2098",  # 3.7 cm
    "bottom": "1984",  # 3.5 cm
    "left": "1587",  # 2.8 cm
    "right": "1474",  # 2.6 cm
}
LINE_28_9_PT = "578"
BODY_SIZE = "32"  # 16 pt / 三号
TITLE_SIZE = "44"  # 22 pt / 二号
FIRST_LINE_2_CHARS = "640"


def resolve_output(input_path: Path, output_arg: str | None) -> Path:
    if output_arg:
        return Path(output_arg)
    return input_path.with_name(f"{input_path.stem}_\u516c\u6587\u683c\u5f0f{input_path.suffix}")


def paragraph_text(paragraph: ET.Element) -> str:
    return "".join((node.text or "") for node in paragraph.findall(".//w:t", NS)).strip()


def classify_paragraph(text: str, index: int, previous_role: str | None, mode: str) -> str:
    if not text:
        return "blank"
    if mode == "body-only":
        return "body"
    if re.match(r"^[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+、", text):
        return "h1"
    if re.match(r"^（[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+）", text):
        return "h2"
    if re.match(r"^\d+[．.]", text) or re.match(r"^[IVXLCDM]+\.\s+", text):
        return "h3"
    if re.match(r"^（\d+）", text) or re.match(r"^\(\d+\)", text):
        return "h4"
    if previous_role == "title" and len(text) <= 60 and text.startswith("（") and text.endswith("）"):
        return "subtitle"
    if index == 1 and len(text) <= 120 and not text.endswith(("。", "；", "：", ":", ".", ";")):
        return "title"
    return "body"


def get_or_add(parent: ET.Element, tag: str, insert_at: int | None = None) -> ET.Element:
    child = parent.find(f"w:{tag}", NS)
    if child is None:
        child = ET.Element(W + tag)
        if insert_at is None:
            parent.append(child)
        else:
            parent.insert(insert_at, child)
    return child


def footer_xml() -> bytes:
    xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W_NS}">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>— </w:t></w:r>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve">PAGE</w:instrText></w:r>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
    <w:r><w:rPr><w:rFonts w:eastAsia="宋体" w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t> —</w:t></w:r>
  </w:p>
</w:ftr>'''
    return xml.encode("utf-8")


def set_paragraph_format(paragraph: ET.Element, role: str) -> None:
    ppr = paragraph.find("w:pPr", NS)
    if ppr is None:
        ppr = ET.Element(W + "pPr")
        paragraph.insert(0, ppr)

    spacing = get_or_add(ppr, "spacing")
    spacing.set(W + "lineRule", "exact")
    spacing.set(W + "line", LINE_28_9_PT)
    spacing.set(W + "before", "0")
    spacing.set(W + "after", "0")

    indent = get_or_add(ppr, "ind")
    indent.attrib.pop(W + "firstLineChars", None)
    if role in {"body", "h3", "h4"}:
        indent.set(W + "firstLine", FIRST_LINE_2_CHARS)
    else:
        indent.set(W + "firstLine", "0")

    jc = ppr.find("w:jc", NS)
    if role in {"title", "subtitle"}:
        if jc is None:
            jc = ET.Element(W + "jc")
            ppr.append(jc)
        jc.set(W + "val", "center")
    elif jc is not None:
        ppr.remove(jc)


def set_run_format(run: ET.Element, role: str, preserve_bold: bool) -> None:
    if run.find("w:t", NS) is None:
        return
    rpr = run.find("w:rPr", NS)
    if rpr is None:
        rpr = ET.Element(W + "rPr")
        run.insert(0, rpr)

    rfonts = get_or_add(rpr, "rFonts", insert_at=0)
    if role == "title":
        east_asia_font = TITLE_FONT
        size = TITLE_SIZE
    elif role == "subtitle":
        east_asia_font = BODY_FONT
        size = BODY_SIZE
    elif role == "h1":
        east_asia_font = HEITI
        size = BODY_SIZE
    elif role == "h2":
        east_asia_font = KAITI
        size = BODY_SIZE
    else:
        east_asia_font = BODY_FONT
        size = BODY_SIZE
    rfonts.set(W + "eastAsia", east_asia_font)
    rfonts.set(W + "ascii", "Times New Roman")
    rfonts.set(W + "hAnsi", "Times New Roman")

    sz = get_or_add(rpr, "sz")
    sz.set(W + "val", size)
    szcs = get_or_add(rpr, "szCs")
    szcs.set(W + "val", size)

    if role == "h1":
        get_or_add(rpr, "b")
        get_or_add(rpr, "bCs")
    elif not preserve_bold:
        for tag in ("b", "bCs"):
            node = rpr.find(f"w:{tag}", NS)
            if node is not None:
                rpr.remove(node)


def set_sections(root: ET.Element, footer_rid: str | None) -> None:
    for section in root.findall(".//w:sectPr", NS):
        if footer_rid:
            for old in list(section.findall("w:footerReference", NS)):
                section.remove(old)
            footer_ref = ET.Element(W + "footerReference")
            footer_ref.set(W + "type", "default")
            footer_ref.set(R + "id", footer_rid)
            section.insert(0, footer_ref)
        page_size = get_or_add(section, "pgSz", insert_at=0)
        page_size.set(W + "w", PAGE_W)
        page_size.set(W + "h", PAGE_H)
        margins = get_or_add(section, "pgMar")
        for key, value in MARGINS.items():
            margins.set(W + key, value)


def patch_document_xml(data: bytes, mode: str, preserve_bold: bool, footer_rid: str | None) -> tuple[bytes, dict[str, int]]:
    nsmap = register_source_namespaces(data)
    root = ET.fromstring(data)
    set_sections(root, footer_rid=footer_rid)
    nonempty_index = 0
    previous_role: str | None = None
    counts = {"paragraphs": 0, "text_runs": 0}

    for paragraph in root.findall(".//w:body/w:p", NS):
        text = paragraph_text(paragraph)
        if text:
            nonempty_index += 1
            counts["paragraphs"] += 1
        role = classify_paragraph(text, nonempty_index, previous_role, mode)
        if role == "blank":
            set_paragraph_format(paragraph, role)
            continue
        set_paragraph_format(paragraph, role)
        for run in paragraph.findall(".//w:r", NS):
            if run.find("w:t", NS) is not None:
                counts["text_runs"] += 1
            set_run_format(run, role, preserve_bold=preserve_bold)
        previous_role = role

    return serialize_with_source_namespaces(root, nsmap), counts


def ensure_footer_relationship(rels_xml: bytes | None) -> tuple[bytes, str]:
    if rels_xml:
        nsmap = register_source_namespaces(rels_xml)
        root = ET.fromstring(rels_xml)
    else:
        nsmap = {}
        root = ET.Element(REL + "Relationships")

    for rel in root.findall(REL + "Relationship"):
        if rel.get("Type") == f"{R_NS}/footer" and rel.get("Target") == "footer_gongwen.xml":
            return serialize_with_source_namespaces(root, nsmap), rel.get("Id")

    used = {rel.get("Id") for rel in root.findall(REL + "Relationship")}
    index = 1
    while f"rId{index}" in used:
        index += 1
    rid = f"rId{index}"
    rel = ET.Element(REL + "Relationship")
    rel.set("Id", rid)
    rel.set("Type", f"{R_NS}/footer")
    rel.set("Target", "footer_gongwen.xml")
    root.append(rel)
    return serialize_with_source_namespaces(root, nsmap), rid


def ensure_footer_content_type(content_types_xml: bytes) -> bytes:
    nsmap = register_source_namespaces(content_types_xml)
    root = ET.fromstring(content_types_xml)
    for override in root.findall(CT + "Override"):
        if override.get("PartName") == "/word/footer_gongwen.xml":
            return serialize_with_source_namespaces(root, nsmap)
    override = ET.Element(CT + "Override")
    override.set("PartName", "/word/footer_gongwen.xml")
    override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
    root.append(override)
    return serialize_with_source_namespaces(root, nsmap)


def format_docx(input_path: Path, output_path: Path, mode: str, preserve_bold: bool, add_page_numbers: bool) -> dict[str, object]:
    if not input_path.exists():
        raise FileNotFoundError(input_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(input_path) as zf:
        before_xml = zf.read("word/document.xml")
        before_highlights = before_xml.count(b"<w:highlight")
        has_comments = "word/comments.xml" in zf.namelist()

    temp_fd, temp_name = tempfile.mkstemp(prefix="gongwen_fast_", suffix=".docx")
    os.close(temp_fd)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(input_path, "r") as zin:
            infos = zin.infolist()
            payloads = {item.filename: zin.read(item.filename) for item in infos}

        footer_rid: str | None = None
        if add_page_numbers:
            rels_path = "word/_rels/document.xml.rels"
            payloads[rels_path], footer_rid = ensure_footer_relationship(payloads.get(rels_path))
            payloads["word/footer_gongwen.xml"] = footer_xml()
            payloads["[Content_Types].xml"] = ensure_footer_content_type(payloads["[Content_Types].xml"])

        payloads["word/document.xml"], patch_counts = patch_document_xml(
            payloads["word/document.xml"], mode=mode, preserve_bold=preserve_bold, footer_rid=footer_rid
        )

        written = set()
        with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in infos:
                zout.writestr(item, payloads[item.filename])
                written.add(item.filename)
            for filename, data in payloads.items():
                if filename not in written:
                    zout.writestr(filename, data)

        with zipfile.ZipFile(temp_path) as zf:
            bad_member = zf.testzip()
            if bad_member:
                raise RuntimeError(f"Invalid DOCX output member: {bad_member}")
            after_xml = zf.read("word/document.xml")

        shutil.move(str(temp_path), output_path)
        return {
            "input": str(input_path),
            "output": str(output_path),
            "paragraphs": patch_counts["paragraphs"],
            "text_runs": patch_counts["text_runs"],
            "highlights_before": before_highlights,
            "highlights_after": after_xml.count(b"<w:highlight"),
            "comments_preserved": has_comments,
            "page_numbers_added": add_page_numbers,
        }
    finally:
        if temp_path.exists():
            temp_path.unlink()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Fast-format an existing DOCX using basic gongwen rules.")
    parser.add_argument("--input", required=True, help="Existing .docx file to format.")
    parser.add_argument("--output", help="Output .docx path. Defaults to <input>_公文格式.docx.")
    parser.add_argument(
        "--mode",
        choices=("body-only", "auto"),
        default="auto",
        help="auto formats detected title/headings; body-only treats every paragraph as正文.",
    )
    parser.add_argument("--normalize-bold", action="store_true", help="Remove bold from non-heading text runs.")
    parser.add_argument("--no-page-numbers", action="store_true", help="Do not add the standard — PAGE — footer field.")
    args = parser.parse_args(argv)

    result = format_docx(
        input_path=Path(args.input),
        output_path=resolve_output(Path(args.input), args.output),
        mode=args.mode,
        preserve_bold=not args.normalize_bold,
        add_page_numbers=not args.no_page_numbers,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
