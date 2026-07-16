#!/usr/bin/env python3
"""Audit an existing DOCX against applicable gongwen format rules.

The audit follows "有则检查，无则不强加": always check base layout/body rules,
check conditional parts only when they appear in the document.
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
W = "{%s}" % W_NS
BODY_FONT = "\u4eff\u5b8b_GB2312"
TITLE_FONT = "\u65b9\u6b63\u5c0f\u6807\u5b8b"


def text_of(paragraph: ET.Element) -> str:
    return "".join((node.text or "") for node in paragraph.findall(".//w:t", NS)).strip()


def get_doc_parts(path: Path) -> tuple[set[str], bytes, ET.Element, dict[str, bytes]]:
    with zipfile.ZipFile(path) as zf:
        bad_member = zf.testzip()
        if bad_member:
            raise RuntimeError(f"Invalid DOCX member: {bad_member}")
        names = set(zf.namelist())
        xml = zf.read("word/document.xml")
        footer_payloads = {name: zf.read(name) for name in names if name.startswith("word/footer") and name.endswith(".xml")}
    return names, xml, ET.fromstring(xml), footer_payloads


def first_font_and_size(paragraph: ET.Element) -> tuple[str | None, str | None]:
    for run in paragraph.findall(".//w:r", NS):
        if run.find("w:t", NS) is None:
            continue
        rpr = run.find("w:rPr", NS)
        rfonts = rpr.find("w:rFonts", NS) if rpr is not None else None
        size = rpr.find("w:sz", NS) if rpr is not None else None
        return (
            rfonts.get(W + "eastAsia") if rfonts is not None else None,
            size.get(W + "val") if size is not None else None,
        )
    return None, None


def paragraph_alignment(paragraph: ET.Element) -> str | None:
    ppr = paragraph.find("w:pPr", NS)
    jc = ppr.find("w:jc", NS) if ppr is not None else None
    return jc.get(W + "val") if jc is not None else None


def heading_role(text: str) -> str | None:
    if re.match(r"^[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+、", text):
        return "h1"
    if re.match(r"^（[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+）", text):
        return "h2"
    if re.match(r"^\d+[．.]", text) or re.match(r"^[IVXLCDM]+\.\s+", text):
        return "h3"
    if re.match(r"^（\d+）", text) or re.match(r"^\(\d+\)", text):
        return "h4"
    return None


def audit(path: Path) -> dict[str, object]:
    names, document_xml, root, footer_payloads = get_doc_parts(path)
    paragraphs = [p for p in root.findall(".//w:body/w:p", NS) if text_of(p)]
    full_text = "\n".join(text_of(p) for p in paragraphs)
    findings: list[dict[str, str]] = []
    not_applicable: list[str] = []

    section = root.find(".//w:sectPr", NS)
    page_size = section.find("w:pgSz", NS) if section is not None else None
    margins = section.find("w:pgMar", NS) if section is not None else None
    if page_size is None or page_size.get(W + "w") != "11906" or page_size.get(W + "h") != "16838":
        findings.append({"part": "页面", "issue": "纸张不是 A4。"})
    if margins is None or (
        margins.get(W + "top"),
        margins.get(W + "right"),
        margins.get(W + "bottom"),
        margins.get(W + "left"),
    ) != ("2098", "1474", "1984", "1587"):
        findings.append({"part": "页面", "issue": "页边距不是上3.7cm、下3.5cm、左2.8cm、右2.6cm。"})

    title_present = False
    if paragraphs:
        first_text = text_of(paragraphs[0])
        title_present = len(first_text) <= 120 and not first_text.endswith(("。", "；", "：", ":", ".", ";"))
        if title_present:
            font, size = first_font_and_size(paragraphs[0])
            if paragraph_alignment(paragraphs[0]) != "center" or font != TITLE_FONT or size != "44":
                findings.append({"part": "标题", "issue": "已出现标题，但未按居中、二号方正小标宋设置。"})
        else:
            not_applicable.append("标题：未识别到独立标题，按正文处理。")

    bad_body_spacing = 0
    bad_body_indent = 0
    bad_body_font = 0
    bad_heading = 0
    start_index = 1 if title_present else 0
    for paragraph in paragraphs[start_index:]:
        text = text_of(paragraph)
        if len(text) <= 60 and text.startswith("（") and text.endswith("）") and paragraph_alignment(paragraph) == "center":
            continue
        role = heading_role(text)
        if role:
            font, size = first_font_and_size(paragraph)
            expected_font = "\u9ed1\u4f53" if role == "h1" else "\u6977\u4f53_GB2312" if role == "h2" else BODY_FONT
            if font != expected_font or size != "32":
                bad_heading += 1
            continue
        ppr = paragraph.find("w:pPr", NS)
        spacing = ppr.find("w:spacing", NS) if ppr is not None else None
        indent = ppr.find("w:ind", NS) if ppr is not None else None
        if spacing is None or spacing.get(W + "line") != "578" or spacing.get(W + "lineRule") != "exact":
            bad_body_spacing += 1
        if indent is None or indent.get(W + "firstLine") != "640":
            bad_body_indent += 1
        for run in paragraph.findall(".//w:r", NS):
            if run.find("w:t", NS) is None:
                continue
            rpr = run.find("w:rPr", NS)
            rfonts = rpr.find("w:rFonts", NS) if rpr is not None else None
            size = rpr.find("w:sz", NS) if rpr is not None else None
            if rfonts is None or rfonts.get(W + "eastAsia") != BODY_FONT or size is None or size.get(W + "val") != "32":
                bad_body_font += 1
    if bad_body_spacing:
        findings.append({"part": "正文", "issue": f"{bad_body_spacing} 个正文段落未设置固定行距 28.9 磅。"})
    if bad_body_indent:
        findings.append({"part": "正文", "issue": f"{bad_body_indent} 个正文段落未设置首行缩进 2 字符。"})
    if bad_body_font:
        findings.append({"part": "正文", "issue": f"{bad_body_font} 个正文文字片段未设置三号仿宋_GB2312。"})
    if bad_heading:
        findings.append({"part": "标题层级", "issue": f"{bad_heading} 个标题层级未按对应字体字号设置。"})

    conditional_checks = {
        "密级": bool(re.search(r"(\u79d8\u5bc6|\u673a\u5bc6|\u7edd\u5bc6)★", full_text)),
        "附件": "\u9644\u4ef6" in full_text,
        "联系人": "\u8054\u7cfb\u4eba" in full_text or "\u8054\u7cfb\u65b9\u5f0f" in full_text,
        "抄送/版记": "\u6284\u9001" in full_text or "\u6284\u62a5" in full_text,
        "签署日期": bool(re.search(r"20\d{2}\u5e74\d{1,2}\u6708\d{1,2}\u65e5", full_text[-200:])),
    }
    for part, present in conditional_checks.items():
        if not present:
            not_applicable.append(f"{part}：未出现，非本次强制检查项。")

    has_page_number_field = any(b"PAGE" in payload for payload in footer_payloads.values())
    if not has_page_number_field:
        findings.append({"part": "页码", "issue": "未检测到页脚页码字段；若正式装订且超过两页，应补页码。"})

    return {
        "file": str(path),
        "paragraphs": len(paragraphs),
        "highlights": document_xml.count(b"<w:highlight"),
        "comments_xml": "word/comments.xml" in names,
        "findings": findings,
        "not_applicable": not_applicable,
        "passed": not findings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Audit applicable gongwen formatting rules in a DOCX.")
    parser.add_argument("--input", required=True)
    args = parser.parse_args()
    print(json.dumps(audit(Path(args.input)), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
