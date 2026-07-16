#!/usr/bin/env python3
"""Regression tests for fast formatting existing DOCX files."""

from __future__ import annotations

import subprocess
import sys
import tempfile
import unittest
import zipfile
import json
import io
import xml.etree.ElementTree as ET
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX


SCRIPT = Path(__file__).with_name("fast_format_existing_docx.py")
AUDIT_SCRIPT = Path(__file__).with_name("audit_gongwen_docx.py")
SECTION_SCRIPT = Path(__file__).with_name("format_gongwen_section.py")
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{%s}" % NS["w"]
BODY_FONT = "\u4eff\u5b8b_GB2312"


def register_source_namespaces(xml_bytes: bytes) -> None:
    seen: set[tuple[str, str]] = set()
    for _, namespace in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        prefix, uri = namespace
        if (prefix, uri) in seen:
            continue
        seen.add((prefix, uri))
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass


def docx_text(path: Path) -> str:
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    return "\n".join(
        "".join((t.text or "") for t in para.findall(".//w:t", NS))
        for para in root.findall(".//w:body/w:p", NS)
    )


def docx_stats(path: Path) -> dict[str, object]:
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        document_xml = zf.read("word/document.xml")
        root = ET.fromstring(document_xml)

    section = root.find(".//w:sectPr", NS)
    page_size = section.find("w:pgSz", NS) if section is not None else None
    margins = section.find("w:pgMar", NS) if section is not None else None

    bad_spacing = 0
    bad_indent = 0
    bad_font = 0
    nonempty = 0
    centered = 0

    for para in root.findall(".//w:body/w:p", NS):
        text = "".join((t.text or "") for t in para.findall(".//w:t", NS)).strip()
        if not text:
            continue
        nonempty += 1
        ppr = para.find("w:pPr", NS)
        spacing = ppr.find("w:spacing", NS) if ppr is not None else None
        indent = ppr.find("w:ind", NS) if ppr is not None else None
        jc = ppr.find("w:jc", NS) if ppr is not None else None
        if jc is not None and jc.get(W + "val") == "center":
            centered += 1
        if spacing is None or spacing.get(W + "line") != "578" or spacing.get(W + "lineRule") != "exact":
            bad_spacing += 1
        if indent is None or indent.get(W + "firstLine") != "640":
            bad_indent += 1
        for run in para.findall(".//w:r", NS):
            if run.find("w:t", NS) is None:
                continue
            rpr = run.find("w:rPr", NS)
            rfonts = rpr.find("w:rFonts", NS) if rpr is not None else None
            size = rpr.find("w:sz", NS) if rpr is not None else None
            if rfonts is None or rfonts.get(W + "eastAsia") != BODY_FONT or size is None or size.get(W + "val") != "32":
                bad_font += 1

    return {
        "highlight_count": document_xml.count(b"<w:highlight"),
        "has_comments_xml": "word/comments.xml" in names,
        "nonempty": nonempty,
        "bad_spacing": bad_spacing,
        "bad_indent": bad_indent,
        "bad_font": bad_font,
        "centered": centered,
        "page_size": (page_size.get(W + "w"), page_size.get(W + "h")) if page_size is not None else None,
        "margins": (
            margins.get(W + "top"),
            margins.get(W + "right"),
            margins.get(W + "bottom"),
            margins.get(W + "left"),
        )
        if margins is not None
        else None,
    }


def paragraph_records(path: Path) -> list[dict[str, object]]:
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    records = []
    for para in root.findall(".//w:p", NS):
        text = "".join((t.text or "") for t in para.findall(".//w:t", NS)).strip()
        if not text:
            continue
        ppr = para.find("w:pPr", NS)
        numpr = ppr.find("w:numPr", NS) if ppr is not None else None
        pstyle = ppr.find("w:pStyle", NS) if ppr is not None else None
        records.append(
            {
                "text": text,
                "has_numpr": numpr is not None,
                "style": pstyle.get(W + "val") if pstyle is not None else None,
            }
        )
    return records


def add_fake_auto_numbering(path: Path, numbered_texts: set[str]) -> None:
    with zipfile.ZipFile(path, "r") as zin:
        payloads = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        infos = zin.infolist()
    register_source_namespaces(payloads["word/document.xml"])
    root = ET.fromstring(payloads["word/document.xml"])
    for para in root.findall(".//w:p", NS):
        text = "".join((t.text or "") for t in para.findall(".//w:t", NS)).strip()
        if text not in numbered_texts:
            continue
        ppr = para.find("w:pPr", NS)
        if ppr is None:
            ppr = ET.Element(W + "pPr")
            para.insert(0, ppr)
        pstyle = ET.Element(W + "pStyle")
        pstyle.set(W + "val", "ListNumber")
        ppr.insert(0, pstyle)
        numpr = ET.SubElement(ppr, W + "numPr")
        ilvl = ET.SubElement(numpr, W + "ilvl")
        ilvl.set(W + "val", "0")
        numid = ET.SubElement(numpr, W + "numId")
        numid.set(W + "val", "9")
    payloads["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        written = set()
        for item in infos:
            zout.writestr(item, payloads[item.filename])
            written.add(item.filename)
        for filename, data in payloads.items():
            if filename not in written:
                zout.writestr(filename, data)


class FastFormatExistingDocxTest(unittest.TestCase):
    def test_chinese_path_preserves_text_and_highlights_and_formats_body(self) -> None:
        with tempfile.TemporaryDirectory(prefix="\u516c\u6587\u6d4b\u8bd5_") as tmp:
            workdir = Path(tmp) / "\u6d17\u7a3f"
            workdir.mkdir()
            src = workdir / "\u65b0\u5efa DOCX \u6587\u6863.docx"

            doc = Document()
            paragraph = doc.add_paragraph()
            paragraph.add_run("\u6d77\u5357\u81ea\u7531\u8d38\u6613\u6e2f\u4f5c\u4e3a\u6211\u56fd\u65b0\u65f6\u4ee3\u5bf9\u5916\u5f00\u653e\u7684\u91cd\u8981\u95e8\u6237\uff0c")
            highlighted = paragraph.add_run("\u8bf7\u4fdd\u7559\u6807\u9ec4")
            highlighted.font.highlight_color = WD_COLOR_INDEX.YELLOW
            doc.add_paragraph("\u73b0\u573a\uff0c\u4f01\u4e1a\u4e0e\u4e13\u4e1a\u670d\u52a1\u673a\u6784\u70b9\u5bf9\u70b9\u5bf9\u63a5\u3002")
            doc.save(src)

            completed = subprocess.run(
                [sys.executable, str(SCRIPT), "--input", str(src), "--mode", "body-only"],
                text=True,
                capture_output=True,
                check=False,
            )

            self.assertEqual(completed.returncode, 0, completed.stderr)
            out = src.with_name("\u65b0\u5efa DOCX \u6587\u6863_\u516c\u6587\u683c\u5f0f.docx")
            self.assertTrue(out.exists(), completed.stdout)
            self.assertEqual(docx_text(src), docx_text(out))
            with zipfile.ZipFile(out) as zf:
                formatted_xml = zf.read("word/document.xml")
            self.assertIn(b"mc:Ignorable", formatted_xml)
            self.assertNotIn(b"xmlns:ns", formatted_xml[:3000])

            stats = docx_stats(out)
            self.assertEqual(stats["highlight_count"], 1)
            self.assertEqual(stats["bad_spacing"], 0)
            self.assertEqual(stats["bad_indent"], 0)
            self.assertEqual(stats["bad_font"], 0)
            self.assertEqual(stats["centered"], 0)
            self.assertEqual(stats["page_size"], ("11906", "16838"))
            self.assertEqual(stats["margins"], ("2098", "1474", "1984", "1587"))

    def test_auto_mode_formats_present_title_and_audit_marks_missing_optional_parts_not_applicable(self) -> None:
        with tempfile.TemporaryDirectory(prefix="\u516c\u6587\u5ba1\u6838_") as tmp:
            workdir = Path(tmp)
            src = workdir / "\u4f01\u4e1a\u51fa\u6d77.docx"

            doc = Document()
            doc.add_paragraph("\u4f01\u4e1a\u51fa\u6d77\u7efc\u5408\u670d\u52a1\u6e2f\u5efa\u8bbe\u7684\u76f8\u5173\u60c5\u51b5")
            doc.add_paragraph("\uff08\u7ecf\u8d38\u53d1\u5c55\u90e8  2026\u5e746\u670822\u65e5\uff09")
            doc.add_paragraph("\u9879\u76ee\u80cc\u666f")
            doc.add_paragraph("2025\u5e7410\u670814\u65e5\uff0c\u5546\u52a1\u90e8\u7b49\u5355\u4f4d\u53d1\u6587\u63d0\u51fa\u5b8c\u5584\u6d77\u5916\u7efc\u5408\u670d\u52a1\u4f53\u7cfb\u3002")
            doc.save(src)

            completed = subprocess.run(
                [sys.executable, str(SCRIPT), "--input", str(src)],
                text=True,
                capture_output=True,
                check=False,
            )
            self.assertEqual(completed.returncode, 0, completed.stderr)

            out = src.with_name("\u4f01\u4e1a\u51fa\u6d77_\u516c\u6587\u683c\u5f0f.docx")
            with zipfile.ZipFile(out) as zf:
                formatted_xml = zf.read("word/document.xml")
            self.assertIn(b"mc:Ignorable", formatted_xml)
            self.assertNotIn(b"xmlns:ns", formatted_xml[:3000])
            stats = docx_stats(out)
            self.assertGreater(stats["centered"], 0)

            audit = subprocess.run(
                [sys.executable, str(AUDIT_SCRIPT), "--input", str(out)],
                text=True,
                capture_output=True,
                check=False,
            )
            self.assertEqual(audit.returncode, 0, audit.stderr)
            report = json.loads(audit.stdout)
            not_applicable = "\n".join(report["not_applicable"])
            self.assertIn("\u9644\u4ef6", not_applicable)
            self.assertIn("\u5bc6\u7ea7", not_applicable)
            self.assertNotIn("\u9644\u4ef6", "\n".join(item["part"] for item in report["findings"]))

    def test_section_formatter_clears_auto_numbering_before_manual_heading_numbers(self) -> None:
        with tempfile.TemporaryDirectory(prefix="\u5c40\u90e8\u516c\u6587_") as tmp:
            src = Path(tmp) / "section.docx"

            doc = Document()
            for text in [
                "\uff08\u4e94\uff09\u6d77\u5357\u81ea\u7531\u8d38\u6613\u6e2f\u591a\u529f\u80fd\u81ea\u7531\u8d38\u6613\u8d26\u6237",
                "\u7ba1\u7406\u529e\u6cd5\u660e\u786e\uff0cEF\u8d26\u6237\u672c\u5916\u5e01\u5408\u4e00\u3002",
                "\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                "\u9002\u7528\u5bf9\u8c61\u4e0e\u6761\u4ef6",
                "\u672c\u653f\u7b56\u9002\u7528\u4e8e\u5728\u6d77\u5357\u7701\u4e3e\u529e\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u7684\u5404\u7c7b\u5e02\u573a\u4e3b\u4f53\u3002",
                "\u5956\u52b1\u6807\u51c6",
                "\u7533\u62a5\u6d41\u7a0b",
                "\u8d5b\u540e\u7533\u62a5",
                "\u653f\u7b56\u671f\u9650",
                "\uff08\u4e03\uff09\u56ed\u533a\u91d1\u878d\u653f\u7b56",
            ]:
                doc.add_paragraph(text)
            doc.save(src)
            add_fake_auto_numbering(
                src,
                {
                    "\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                    "\u9002\u7528\u5bf9\u8c61\u4e0e\u6761\u4ef6",
                    "\u5956\u52b1\u6807\u51c6",
                    "\u7533\u62a5\u6d41\u7a0b",
                    "\u8d5b\u540e\u7533\u62a5",
                    "\u653f\u7b56\u671f\u9650",
                },
            )
            out = Path(tmp) / "section-out.docx"

            completed = subprocess.run(
                [
                    sys.executable,
                    str(SECTION_SCRIPT),
                    "--input",
                    str(src),
                    "--output",
                    str(out),
                    "--start",
                    "\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                    "--end-prefix",
                    "\uff08\u4e03\uff09",
                    "--h2-prefix",
                    "\uff08\u516d\uff09",
                ],
                text=True,
                capture_output=True,
                check=False,
            )

            self.assertEqual(completed.returncode, 0, completed.stderr)
            with zipfile.ZipFile(out) as zf:
                section_xml = zf.read("word/document.xml")
            self.assertIn(b"mc:Ignorable", section_xml)
            self.assertNotIn(b"xmlns:ns", section_xml[:3000])
            records = paragraph_records(out)
            texts = [record["text"] for record in records]
            self.assertIn("\uff08\u516d\uff09\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd", texts)
            self.assertIn("1\uff0e\u9002\u7528\u5bf9\u8c61\u4e0e\u6761\u4ef6", texts)
            self.assertIn("2\uff0e\u5956\u52b1\u6807\u51c6", texts)
            self.assertIn("3\uff0e\u7533\u62a5\u6d41\u7a0b", texts)
            self.assertIn("\uff082\uff09\u8d5b\u540e\u7533\u62a5", texts)
            self.assertIn("4\uff0e\u653f\u7b56\u671f\u9650", texts)
            self.assertIn("\uff08\u4e03\uff09\u56ed\u533a\u91d1\u878d\u653f\u7b56", texts)
            sports_started = False
            for record in records:
                if record["text"].startswith("\uff08\u516d\uff09"):
                    sports_started = True
                if record["text"].startswith("\uff08\u4e03\uff09"):
                    sports_started = False
                if sports_started:
                    self.assertFalse(record["has_numpr"], record["text"])
                    self.assertIsNone(record["style"], record["text"])

            after_section = next(record for record in records if record["text"].startswith("\uff08\u4e03\uff09"))
            self.assertEqual(after_section["text"], "\uff08\u4e03\uff09\u56ed\u533a\u91d1\u878d\u653f\u7b56")

    def test_section_formatter_does_not_duplicate_existing_manual_section_prefix(self) -> None:
        with tempfile.TemporaryDirectory(prefix="\u5df2\u6709\u5e8f\u53f7_") as tmp:
            src = Path(tmp) / "prefixed.docx"

            doc = Document()
            for text in [
                "\uff08\u516d\uff09\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                "\u9002\u7528\u5bf9\u8c61\u4e0e\u6761\u4ef6",
                "\u672c\u653f\u7b56\u9002\u7528\u4e8e\u5728\u6d77\u5357\u7701\u4e3e\u529e\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u7684\u5404\u7c7b\u5e02\u573a\u4e3b\u4f53\u3002",
                "\uff08\u4e03\uff09\u56ed\u533a\u91d1\u878d\u653f\u7b56",
            ]:
                doc.add_paragraph(text)
            doc.save(src)
            out = Path(tmp) / "prefixed-out.docx"

            completed = subprocess.run(
                [
                    sys.executable,
                    str(SECTION_SCRIPT),
                    "--input",
                    str(src),
                    "--output",
                    str(out),
                    "--start",
                    "\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                    "--end-prefix",
                    "\uff08\u4e03\uff09",
                    "--h2-prefix",
                    "\uff08\u516d\uff09",
                ],
                text=True,
                capture_output=True,
                check=False,
            )

            self.assertEqual(completed.returncode, 0, completed.stderr)
            texts = [record["text"] for record in paragraph_records(out)]
            self.assertEqual(
                texts.count("\uff08\u516d\uff09\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd"),
                1,
            )
            self.assertNotIn(
                "\uff08\u516d\uff09\uff08\u516d\uff09\u6d77\u5357\u7701\u6709\u5f71\u54cd\u529b\u4f53\u80b2\u8d5b\u4e8b\u6d3b\u52a8\u5956\u52b1\u63aa\u65bd",
                texts,
            )


if __name__ == "__main__":
    unittest.main()
