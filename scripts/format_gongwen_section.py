#!/usr/bin/env python3
"""Format one bounded DOCX section using gongwen heading rules.

This script is intentionally conservative for section-only fixes:
- It only edits paragraphs from --start up to, but not including, --end-prefix.
- It clears Word automatic numbering (w:numPr) before writing manual heading
  numbers, preventing visible duplicates such as "（六）（六）标题".
- It does not rewrite body prose except for known heading-number normalization.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import shutil
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}
W = "{%s}" % W_NS
ET.register_namespace("w", W_NS)

BODY_FONT = "仿宋_GB2312"
HEITI = "黑体"
KAITI = "楷体_GB2312"
LINE_28_9_PT = "578"
BODY_SIZE = "32"
FIRST_LINE_2_CHARS = "640"

LEVEL3_DEFAULTS = {
    "适用对象与条件": "1．适用对象与条件",
    "1. 适用对象与条件": "1．适用对象与条件",
    "1．适用对象与条件": "1．适用对象与条件",
    "奖励标准": "2．奖励标准",
    "2. 奖励标准": "2．奖励标准",
    "2．奖励标准": "2．奖励标准",
    "申报流程": "3．申报流程",
    "3. 申报流程": "3．申报流程",
    "3．申报流程": "3．申报流程",
    "政策期限": "4．政策期限",
    "4. 政策期限": "4．政策期限",
    "4．政策期限": "4．政策期限",
}

KNOWN_LEVEL4_FIXES = {
    "赛后申报": "（2）赛后申报",
    "（2）赛后申报": "（2）赛后申报",
}


def register_source_namespaces(xml_bytes: bytes) -> dict[str, str]:
    """Preserve source prefixes so Word markup-compatibility attributes remain valid."""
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
            # Reserved prefixes such as xml are already managed by ElementTree.
            pass
    return nsmap


def serialize_with_source_namespaces(root: ET.Element, nsmap: dict[str, str]) -> bytes:
    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    head_end = data.find(b">")
    if head_end == -1:
        return data
    root_end = data.find(b">", head_end + 1)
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


def paragraph_text(paragraph: ET.Element) -> str:
    return "".join((node.text or "") for node in paragraph.findall(".//w:t", NS)).strip()


def get_or_add(parent: ET.Element, tag: str, insert_at: int | None = None) -> ET.Element:
    child = parent.find(f"w:{tag}", NS)
    if child is None:
        child = ET.Element(W + tag)
        if insert_at is None:
            parent.append(child)
        else:
            parent.insert(insert_at, child)
    return child


def set_paragraph_text(paragraph: ET.Element, value: str) -> bool:
    current = paragraph_text(paragraph)
    if current == value:
        return False
    text_nodes = paragraph.findall(".//w:t", NS)
    if not text_nodes:
        return False
    text_nodes[0].text = value
    for node in text_nodes[1:]:
        node.text = ""
    return True


def clear_auto_numbering(paragraph: ET.Element) -> None:
    ppr = get_or_add(paragraph, "pPr", insert_at=0)
    for tag in ("numPr", "pStyle"):
        node = ppr.find(f"w:{tag}", NS)
        if node is not None:
            ppr.remove(node)


def set_paragraph_format(paragraph: ET.Element, *, first_line: bool) -> None:
    ppr = get_or_add(paragraph, "pPr", insert_at=0)
    spacing = get_or_add(ppr, "spacing")
    spacing.set(W + "lineRule", "exact")
    spacing.set(W + "line", LINE_28_9_PT)
    spacing.attrib.pop(W + "before", None)
    spacing.attrib.pop(W + "after", None)

    indent = get_or_add(ppr, "ind")
    if first_line:
        indent.set(W + "firstLine", FIRST_LINE_2_CHARS)
        indent.set(W + "firstLineChars", "200")
    else:
        indent.attrib.pop(W + "firstLine", None)
        indent.attrib.pop(W + "firstLineChars", None)

    jc = ppr.find("w:jc", NS)
    if jc is not None:
        ppr.remove(jc)


def remove_all(parent: ET.Element, tag: str) -> None:
    for node in list(parent.findall(f"w:{tag}", NS)):
        parent.remove(node)


def set_run_format(paragraph: ET.Element, *, font: str, bold: bool) -> int:
    count = 0
    for run in paragraph.findall(".//w:r", NS):
        if run.find("w:t", NS) is None:
            continue
        rpr = get_or_add(run, "rPr", insert_at=0)
        rfonts = get_or_add(rpr, "rFonts", insert_at=0)
        rfonts.set(W + "eastAsia", font)
        rfonts.set(W + "ascii", "Times New Roman")
        rfonts.set(W + "hAnsi", "Times New Roman")
        rfonts.set(W + "cs", "Times New Roman")
        get_or_add(rpr, "sz").set(W + "val", BODY_SIZE)
        get_or_add(rpr, "szCs").set(W + "val", BODY_SIZE)
        get_or_add(rpr, "color").set(W + "val", "000000")
        remove_all(rpr, "u")
        remove_all(rpr, "b")
        remove_all(rpr, "bCs")
        if bold:
            get_or_add(rpr, "b")
            get_or_add(rpr, "bCs")
        count += 1
    return count


def normalize_section_title(text: str, h2_prefix: str | None) -> str:
    if not h2_prefix:
        return text
    stripped_prefix = h2_prefix.strip()
    if text.startswith(stripped_prefix):
        return text
    return f"{stripped_prefix}{text}"


def patch_document_xml(data: bytes, start: str, end_prefix: str, h2_prefix: str | None) -> tuple[bytes, dict[str, int]]:
    nsmap = register_source_namespaces(data)
    root = ET.fromstring(data)
    paragraphs = root.findall(".//w:p", NS)

    start_index = None
    for index, paragraph in enumerate(paragraphs):
        text = paragraph_text(paragraph)
        if text == start or (h2_prefix and text == f"{h2_prefix}{start}"):
            start_index = index
            break
    if start_index is None:
        raise RuntimeError(f"Start paragraph not found: {start}")

    end_index = None
    for index in range(start_index + 1, len(paragraphs)):
        if paragraph_text(paragraphs[index]).startswith(end_prefix):
            end_index = index
            break
    if end_index is None:
        raise RuntimeError(f"End paragraph prefix not found: {end_prefix}")

    replacements = 0
    formatted = 0
    cleared_numbering = 0
    text_runs = 0

    for index in range(start_index, end_index):
        paragraph = paragraphs[index]
        text = paragraph_text(paragraph)
        ppr = paragraph.find("w:pPr", NS)
        had_numpr = ppr is not None and ppr.find("w:numPr", NS) is not None

        clear_auto_numbering(paragraph)
        if had_numpr:
            cleared_numbering += 1

        if index == start_index:
            new_text = normalize_section_title(text, h2_prefix)
            if set_paragraph_text(paragraph, new_text):
                replacements += 1
            set_paragraph_format(paragraph, first_line=True)
            text_runs += set_run_format(paragraph, font=KAITI, bold=False)
        elif text in LEVEL3_DEFAULTS:
            if set_paragraph_text(paragraph, LEVEL3_DEFAULTS[text]):
                replacements += 1
            set_paragraph_format(paragraph, first_line=True)
            text_runs += set_run_format(paragraph, font=BODY_FONT, bold=False)
        elif text in KNOWN_LEVEL4_FIXES:
            if set_paragraph_text(paragraph, KNOWN_LEVEL4_FIXES[text]):
                replacements += 1
            set_paragraph_format(paragraph, first_line=True)
            text_runs += set_run_format(paragraph, font=BODY_FONT, bold=False)
        else:
            set_paragraph_format(paragraph, first_line=True)
            text_runs += set_run_format(paragraph, font=BODY_FONT, bold=False)
        formatted += 1

    return serialize_with_source_namespaces(root, nsmap), {
        "formatted_paragraphs": formatted,
        "text_runs": text_runs,
        "text_replacements": replacements,
        "cleared_auto_numbering": cleared_numbering,
    }


def format_section(input_path: Path, output_path: Path, start: str, end_prefix: str, h2_prefix: str | None) -> dict[str, object]:
    if not input_path.exists():
        raise FileNotFoundError(input_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    temp_fd, temp_name = tempfile.mkstemp(prefix="gongwen_section_", suffix=".docx")
    os.close(temp_fd)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(input_path, "r") as zin:
            infos = zin.infolist()
            payloads = {item.filename: zin.read(item.filename) for item in infos}

        payloads["word/document.xml"], counts = patch_document_xml(
            payloads["word/document.xml"], start=start, end_prefix=end_prefix, h2_prefix=h2_prefix
        )

        written = set()
        with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in infos:
                zout.writestr(item, payloads[item.filename])
                written.add(item.filename)
            for filename, payload in payloads.items():
                if filename not in written:
                    zout.writestr(filename, payload)

        with zipfile.ZipFile(temp_path) as zf:
            bad_member = zf.testzip()
            if bad_member:
                raise RuntimeError(f"Invalid DOCX output member: {bad_member}")

        shutil.move(str(temp_path), output_path)
        return {"input": str(input_path), "output": str(output_path), **counts}
    finally:
        if temp_path.exists():
            temp_path.unlink()


def main() -> int:
    parser = argparse.ArgumentParser(description="Format a bounded section in an existing DOCX.")
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--start", required=True, help="Exact first paragraph text for the section, without auto numbering.")
    parser.add_argument("--end-prefix", required=True, help="Paragraph prefix that marks the next section.")
    parser.add_argument("--h2-prefix", help="Manual second-level heading prefix, e.g. （六）. Clears auto numbering first.")
    args = parser.parse_args()

    result = format_section(
        input_path=Path(args.input),
        output_path=Path(args.output),
        start=args.start,
        end_prefix=args.end_prefix,
        h2_prefix=args.h2_prefix,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
