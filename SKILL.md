---
name: gongwen-format
description: Use when drafting, formatting, checking, or converting Chinese official documents, report submissions, requests, reports, notices, red-head documents, attachments, page numbers,鐗堣,瀵嗙骇,绛惧彂浜?鑱旂郴浜?鎶勯€? or GB/T 9704-2012 style 鍏枃鏍煎紡 based on the local 鎶ラ€佸叕鏂囨牸寮忚鑼冨弬鑰?template.
---

# Gongwen Format

## Overview

Use this skill to turn drafts into Chinese official-document style 鍏枃, check format compliance, fast-format an existing `.docx` without changing text, or create a `.docx` first draft from provided title/body/signature/date content.

Primary references:

- Read `references/format-spec.md` for the extracted rules and sample structures.
- Use `assets/鎶ラ€佸叕鏂囨牸寮忚鑼冨弬鑰?docx` as the source template when the user wants the original local Word reference preserved.
- Run `scripts/fast_format_existing_docx.py` first when the user provides an existing `.docx` and asks to adjust format without changing the original text, highlights, or comments.
- Run `scripts/format_gongwen_section.py` when the user asks to fix only one bounded section in an existing `.docx`, especially heading levels, visible numbering, or spacing around that section.
- Run `scripts/audit_gongwen_docx.py` when checking an existing `.docx`; it reports applicable findings and marks absent optional parts as 涓嶉€傜敤.
- Run `scripts/create_gongwen_docx.py` only when creating a new formatted `.docx` draft from title/body/signature/date fields.

## Workflow

1. Identify the document type: 涓婅鏂?璇风ず/鎶ュ憡, 涓ゅ姙鍙戞枃/閫氱煡/浠ｆ嫙绋? 鍑戒欢, or general 鎶ラ€佸叕鏂?
2. Read `references/format-spec.md` before giving formatting advice or generating output.
3. Apply "鏈夊垯妫€鏌ワ紝鏃犲垯涓嶅己鍔?: first identify which elements exist, then check or format only those elements plus the basic required layout/body rules. Do not treat missing optional elements such as 瀵嗙骇, 绛惧彂浜? 鑱旂郴浜? 闄勪欢, 鎶勯€? or 鐗堣 as errors unless the document type requires them.
4. Preserve the user's meaning and official tone. Do not invent issuing units, dates, contacts, attachments, or copy recipients unless the user supplies them.
5. For an existing `.docx` format-only edit, use the fast OOXML script and make a new output copy, then run the audit script on the output. Avoid Word COM, LibreOffice rendering, PDF export, or ad-hoc path workarounds unless the user explicitly needs visual QA.
6. For a section-only edit, first extract the target and neighboring paragraphs and inspect `w:numPr` / `w:pStyle`. Do not add a manual heading number to a paragraph that already has Word automatic numbering. If the output should use manual gongwen numbering, clear `w:numPr` and `w:pStyle` first, then write the manual prefix.
7. For a new `.docx` deliverable, use the drafting helper, then inspect the result if high fidelity matters.
8. For compliance checks, report concrete fixes by document part: page setup, title, body, heading levels, attachments, page numbers, signature/date, confidentiality,鑱旂郴浜?鐗堣, punctuation. Mark absent non-required parts as "涓嶉€傜敤", not as errors.

## Fast Existing DOCX Formatter

Use this for the common request: "do not change the original text, keep highlights/comments/remarks, only adjust to 鍏枃 format."

```powershell
& 'C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' `
  'C:\Users\Administrator\.codex\skills\gongwen-format\scripts\fast_format_existing_docx.py' `
  --input 'C:\path\to\input.docx'
```

Defaults:

- Output path: `<input_stem>_鍏枃鏍煎紡.docx`.
- Default mode: `--mode auto`, which formats a real short first paragraph as title, a following parenthesized date/source line as centered subtitle, and numbered heading levels as headings.
- Use `--mode body-only` for plain drafts with no independent title, or when preserving every paragraph as姝ｆ枃 is safer.
- Preserves text, highlights, comments, relationships, images, and other non-document XML parts.
- Applies A4 page setup, 3.7/3.5/2.8/2.6 cm margins, 涓夊彿浠垮畫_GB2312 body text, fixed 28.9 pt line spacing, and first-line indent of two Chinese characters.

Use `--normalize-bold` only if non-heading bold text should be removed.

## Section-Only DOCX Formatter

Use this when the user says only one section should be fixed, for example "only modify （六）..." or "标题序号乱了". It preserves the rest of the file and prevents duplicate visible numbering.

```powershell
& 'C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' `
  'C:\Users\Administrator\.codex\skills\gongwen-format\scripts\format_gongwen_section.py' `
  --input 'C:\path\to\input.docx' `
  --output 'C:\path\to\output.docx' `
  --start '海南省有影响力体育赛事活动奖励措施' `
  --end-prefix '（七）' `
  --h2-prefix '（六）'
```

Critical rule for numbering:

- Gongwen heading numbers are normally literal text: `一、`, `（一）`, `1．`, `（1）`.
- Word may also show automatic numbering through `w:numPr`. This visible number is not in `w:t` text.
- Never combine both. If keeping Word automatic numbering, leave the paragraph text unprefixed. If writing a manual prefix, first remove `w:numPr` and related heading style from that paragraph.
- Before claiming a section is fixed, re-open `word/document.xml` and verify the edited section has no unintended `w:numPr` where manual prefixes were written.

## Applicability Audit

Run this before or after formatting when the user asks whether the file meets the requirements:

```powershell
& 'C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' `
  'C:\Users\Administrator\.codex\skills\gongwen-format\scripts\audit_gongwen_docx.py' `
  --input 'C:\path\to\input.docx'
```

The audit must separate:

- `findings`: applicable elements that are present or basic required rules but do not meet the format.
- `not_applicable`: optional elements not present in this document, such as 闄勪欢銆佸瘑绾с€佽仈绯讳汉銆佹妱閫?鐗堣. Do not call these errors.

## DOCX Draft Helper

Use the bundled script for a basic formatted draft:

```powershell
& 'C:\Users\Administrator\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe' `
  'C:\Users\Administrator\.codex\skills\gongwen-format\scripts\create_gongwen_docx.py' `
  --title '鍏充簬XXXXXXXX鐨勮绀? `
  --body-file 'C:\path\to\body.txt' `
  --issuer 'XXXXXXXX鍏氱粍' `
  --date '2026骞?鏈?0鏃? `
  --output 'C:\path\to\output.docx'
```

Optional fields include `--doc-number`, `--signer`, `--recipient`, `--contact`, `--attachments`, and `--copy-to`.

The helper sets A4 margins, 28.9 pt line spacing, title/body fonts, heading styles, page numbering, signature/date, contacts, attachments, and a simple 鐗堣. It is a drafting aid; final files still need visual review in Word when strict submission formatting is required.

## Formatting Priorities

- Title: centered, 浜屽彿鏂规灏忔爣瀹?intent; place two lines below red-head separator when red-head layout is used.
- Body: 涓夊彿浠垮畫_GB2312 intent, first-line indent 2 Chinese characters, fixed line spacing 28.9 pt.
- Heading levels: 涓€銆?uses 涓夊彿榛戜綋; 锛堜竴锛?uses 涓夊彿妤蜂綋_GB2312; 1锛?and 锛?锛?use 涓夊彿浠垮畫_GB2312.
- Do not use Word auto-numbering for gongwen heading levels unless the user explicitly wants Word-managed numbering; manual heading numbers must not sit on top of `w:numPr`.
- Attachments: after body, blank line, use `闄勪欢锛歚 for one attachment; use numbered `闄勪欢锛?锛?..` for multiple attachments; align wrapped names to the first character of the attachment name.
- Page number: footer outside edge, `鈥?1 鈥擿 style, 瀹嬩綋鍥涘彿; continue page numbers through attachments.
- Signature/date: leave about three blank lines after body; date usually right-indented four Chinese characters. Do not leave signature/date alone on a final page.
- 鐗堣: place on an even page when possible; use 鍥涘彿浠垮畫_GB2312; include 鎶勯€? 鍗板彂鏈哄叧, 鍗板彂鏃ユ湡 where applicable.

## Common Checks

- Verify A4, double-sided intent, left-side double stapling, and margins.
- Use Chinese full-width punctuation and correct title marks: `銆娿€媊 outside, `銆堛€塦 inside.
- Use `鈽卄 between confidentiality level and duration when the document is classified.
- Use 椤垮彿 between same-system agencies and commas between different-system agencies.
- For 涓婃姤鏂囦欢, include contact and phone number under the date when supplied.
