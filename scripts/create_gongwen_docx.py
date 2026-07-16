#!/usr/bin/env python3
"""Create a basic Chinese official-document DOCX draft."""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def set_run_font(run, east_asia: str, size_pt: float, bold: bool = False) -> None:
    run.font.name = east_asia
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    run.font.size = Pt(size_pt)
    run.bold = bold


def set_paragraph_format(paragraph, first_line: bool = False) -> None:
    paragraph.paragraph_format.line_spacing = Pt(28.9)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    if first_line:
        paragraph.paragraph_format.first_line_indent = Pt(32)


def add_text_paragraph(doc, text: str, font: str = "仿宋_GB2312", size: float = 16, bold: bool = False, align=None, first_line: bool = False):
    paragraph = doc.add_paragraph()
    if align is not None:
        paragraph.alignment = align
    set_paragraph_format(paragraph, first_line=first_line)
    run = paragraph.add_run(text)
    set_run_font(run, font, size, bold=bold)
    return paragraph


def add_page_number(section) -> None:
    footer = section.footer
    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("— ")
    set_run_font(run, "宋体", 14)

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)

    run2 = paragraph.add_run(" —")
    set_run_font(run2, "宋体", 14)


def classify_heading(line: str):
    stripped = line.strip()
    if not stripped:
        return None
    if len(stripped) >= 2 and stripped[1] == "、":
        return ("黑体", True)
    if stripped.startswith("（") and "）" in stripped[:4]:
        return ("楷体_GB2312", False)
    if len(stripped) >= 2 and stripped[0].isdigit() and stripped[1] in {"．", "."}:
        return ("仿宋_GB2312", False)
    return None


def build_doc(args) -> Path:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.7)
    section.bottom_margin = Cm(3.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.6)
    add_page_number(section)

    if args.secret:
        add_text_paragraph(doc, args.secret, font="黑体", size=16, bold=True)

    if args.doc_number or args.signer:
        line = args.doc_number or ""
        if args.signer:
            line = f"{line} 签发人：{args.signer}".strip()
        add_text_paragraph(doc, line, size=16, align=WD_ALIGN_PARAGRAPH.CENTER)
        doc.add_paragraph()

    add_text_paragraph(doc, args.title, font="方正小标宋", size=22, align=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

    if args.recipient:
        add_text_paragraph(doc, f"{args.recipient}：", size=16)

    body_text = Path(args.body_file).read_text(encoding=args.encoding)
    for raw_line in body_text.splitlines():
        line = raw_line.strip()
        if not line:
            doc.add_paragraph()
            continue
        heading = classify_heading(line)
        if heading:
            font, bold = heading
            add_text_paragraph(doc, line, font=font, size=16, bold=bold)
        else:
            add_text_paragraph(doc, line, size=16, first_line=True)

    if args.attachments:
        doc.add_paragraph()
        attachment_lines = [item.strip() for item in args.attachments.split(";") if item.strip()]
        if len(attachment_lines) == 1:
            add_text_paragraph(doc, f"附件：{attachment_lines[0]}", size=16)
        elif attachment_lines:
            add_text_paragraph(doc, f"附件：1．{attachment_lines[0]}", size=16)
            for index, item in enumerate(attachment_lines[1:], start=2):
                add_text_paragraph(doc, f"      {index}．{item}", size=16)

    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()
    if args.issuer:
        add_text_paragraph(doc, args.issuer, size=16, align=WD_ALIGN_PARAGRAPH.CENTER)
    if args.date:
        add_text_paragraph(doc, args.date, size=16, align=WD_ALIGN_PARAGRAPH.CENTER)

    if args.contact:
        add_text_paragraph(doc, f"（联系人：{args.contact}）", size=16)

    if args.copy_to or args.print_line:
        doc.add_section(WD_SECTION.NEW_PAGE)
        if args.copy_to:
            add_text_paragraph(doc, f"抄送：{args.copy_to}", size=14)
        if args.print_line:
            add_text_paragraph(doc, args.print_line, size=14)

    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description="Create a basic 公文 DOCX draft.")
    parser.add_argument("--title", required=True)
    parser.add_argument("--body-file", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--encoding", default="utf-8")
    parser.add_argument("--doc-number")
    parser.add_argument("--signer")
    parser.add_argument("--recipient")
    parser.add_argument("--issuer")
    parser.add_argument("--date")
    parser.add_argument("--contact")
    parser.add_argument("--attachments", help="Separate multiple attachments with semicolons.")
    parser.add_argument("--copy-to")
    parser.add_argument("--print-line", help="印发机关和印发日期行.")
    parser.add_argument("--secret", help="密级★保密期限.")
    args = parser.parse_args()
    print(build_doc(args))


if __name__ == "__main__":
    main()
