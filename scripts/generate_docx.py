#!/usr/bin/env python3
"""
Generate a clean, zero-template Word (.docx) document for a CCP activist
thought report (入党积极分子思想汇报).

Formatting enforced:
- Blank A4 document (21.0 cm x 29.7 cm), 2.54 cm margins on all four sides
- No header, no footer, no page numbers
- Chinese text: 宋体 (SimSun); English letters & Arabic numerals: Times New Roman
- All text pure black (#000000)
- Centered bold title "思想汇报", top-left salutation "敬爱的党组织：",
  2-character first-line indent for body paragraphs & ending sentence,
  optional "此致 / 敬礼！ / 汇报人 / 日期".
"""

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BLACK = RGBColor(0x00, 0x00, 0x00)
ASCII_SEGMENT_RE = re.compile(r"([A-Za-z0-9]+(?:[.\-/:%][A-Za-z0-9]+)*)")
DATE_LINE_RE = re.compile(r"^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$")
HEADING_RE = re.compile(r"^(?:\*\*|#+)?\s*(?:[一二三四五六七八九十]+[、.．]|（[一二三四五六七八九十]+）|\d+[、.．])")
AI_CLICHES = (
    "赋能",
    "抓手",
    "深耕细作",
    "绘就壮美画卷",
    "书写华彩乐章",
    "注入强劲动能",
)
HALFWIDTH_CJK_RE = re.compile(r"[\u4e00-\u9fff][,()\"'!]|[,()\"'!][\u4e00-\u9fff]")
HAN_CHAR_RE = re.compile(r"[\u4e00-\u9fff]")


def set_run_fonts(run, font_size_pt: float, bold: bool = False, is_ascii: bool = False) -> None:
    run.font.size = Pt(font_size_pt)
    run.font.bold = bold
    run.font.color.rgb = BLACK
    run.font.name = "Times New Roman" if is_ascii else "宋体"

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:hint"), "default" if is_ascii else "eastAsia")


def add_mixed_text(paragraph, text: str, font_size_pt: float, bold: bool = False) -> None:
    parts = ASCII_SEGMENT_RE.split(text)
    for part in parts:
        if not part:
            continue
        is_ascii = bool(ASCII_SEGMENT_RE.fullmatch(part))
        run = paragraph.add_run(part)
        set_run_fonts(run, font_size_pt=font_size_pt, bold=bold, is_ascii=is_ascii)


def set_first_line_indent_chars(paragraph, chars: int, font_size_pt: float) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars * 100))
    # 1 pt = 20 twips; 2 CJK chars ≈ 2 * font_size_pt * 20 twips
    ind.set(qn("w:firstLine"), str(int(round(chars * font_size_pt * 20))))


def configure_paragraph(
    paragraph,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    space_before_pt: float = 0.0,
    space_after_pt: float = 6.0,
    line_spacing: float = 1.5,
    first_line_chars: int = 0,
    font_size_pt: float = 10.5,
) -> None:
    paragraph.alignment = align
    pf = paragraph.paragraph_format
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    pf.line_spacing = line_spacing
    if first_line_chars > 0:
        set_first_line_indent_chars(paragraph, first_line_chars, font_size_pt)


def parse_input_lines(raw_text: str):
    lines = [line.strip() for line in raw_text.splitlines()]
    lines = [line for line in lines if line]

    title = "思想汇报"
    salutation = "敬爱的党组织："
    ending = "恳请党组织在实践中考验我！"
    detected_author = None
    detected_date = None
    body = []

    idx = 0
    if idx < len(lines) and lines[idx].strip("#* ") == "思想汇报":
        idx += 1
    if idx < len(lines) and re.match(r"^敬爱的党(组织|支部)[：:]$", lines[idx]):
        salutation = lines[idx].replace(":", "：")
        idx += 1

    remaining = lines[idx:]
    # Strip trailing signature / date / salutation closings if already present
    while remaining:
        tail = remaining[-1]
        if DATE_LINE_RE.match(tail):
            detected_date = tail
            remaining.pop()
            continue
        if tail.startswith("汇报人：") or tail.startswith("汇报人:"):
            detected_author = tail.split("：", 1)[-1].split(":", 1)[-1].strip()
            remaining.pop()
            continue
        if tail in ("敬礼！", "敬礼", "敬礼!", "此致", "此致敬礼！", "此致敬礼", "此致敬礼!"):
            remaining.pop()
            continue
        if tail.startswith("恳请党组织在实践中考验我"):
            ending = "恳请党组织在实践中考验我！"
            remaining.pop()
            continue
        break

    body = remaining
    return title, salutation, body, ending, detected_author, detected_date


def lint_report(
    salutation: str,
    body: list[str],
    ending: str,
    min_chars: int = 1500,
    max_chars: int = 2200,
    count_mode: str = "all",
) -> list[str]:
    warnings = []
    if salutation != "敬爱的党组织：":
        warnings.append(f"称呼为「{salutation}」，规范建议统一为「敬爱的党组织：」。")

    full_body = "\n".join(body)
    body_and_ending = full_body + ending
    total_chars = len(re.sub(r"\s+", "", body_and_ending))
    pure_han_chars = len(HAN_CHAR_RE.findall(body_and_ending))
    measured = pure_han_chars if count_mode == "han" else total_chars
    unit_label = "纯汉字" if count_mode == "han" else "正文字数"

    if measured < min_chars:
        warnings.append(f"{unit_label}为 {measured} 字，低于 {min_chars} 字下限。")
    elif measured > max_chars:
        warnings.append(f"{unit_label}为 {measured} 字，高于 {max_chars} 字上限。")

    for i, p in enumerate(body, 1):
        if HEADING_RE.match(p):
            warnings.append(f"第 {i} 段检测到编号/加粗小标题「{p[:14]}...」，建议改为无小标题自然段。")
        if HALFWIDTH_CJK_RE.search(p) or '"' in p or "!" in p:
            warnings.append(f"第 {i} 段含英文半角标点（如 , \" ! ()）与中文混用，建议替换为中文全角标点。")
        if "，。" in p or "。。" in p:
            warnings.append(f"第 {i} 段存在标点连用（，。或。。）。")
        if p[-1] not in "。！？：”》":
            warnings.append(f"第 {i} 段末尾缺少结束标点（当前结尾字符：「{p[-1]}」）。")
        for cliché in AI_CLICHES:
            if cliché in p:
                warnings.append(f"第 {i} 段出现高频 AI 套话词「{cliché}」，建议改为朴实表达。")
        if "十八大" in p:
            warnings.append(f"第 {i} 段出现「十八大」表述，请核验是否过时。")
        if "中国特设" in p:
            warnings.append(f"第 {i} 段出现错别字「中国特设」。")

    return warnings


def build_docx(
    output_path: Path,
    title: str,
    salutation: str,
    body: list[str],
    ending: str,
    author: str | None,
    date_str: str | None,
    include_signature: bool,
    font_size_pt: float,
    title_size_pt: float,
) -> None:
    doc = Document()

    # Configure blank A4 page with 2.54 cm margins on all four sides, no header/footer
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(2.54)
        section.right_margin = Cm(2.54)
        section.different_first_page_header_footer = False
        # Explicitly clear header/footer text to guarantee blank header/footer
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
        for p in list(section.header.paragraphs):
            p.text = ""
        for p in list(section.footer.paragraphs):
            p.text = ""

    # Configure Normal style cleanly
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(font_size_pt)
    normal.font.color.rgb = BLACK
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")

    # 1. Title
    p_title = doc.add_paragraph()
    configure_paragraph(
        p_title,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before_pt=0.0,
        space_after_pt=12.0,
        line_spacing=1.5,
        first_line_chars=0,
        font_size_pt=title_size_pt,
    )
    add_mixed_text(p_title, title, font_size_pt=title_size_pt, bold=True)

    # 2. Salutation
    p_sal = doc.add_paragraph()
    configure_paragraph(
        p_sal,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        space_before_pt=0.0,
        space_after_pt=6.0,
        line_spacing=1.5,
        first_line_chars=0,
        font_size_pt=font_size_pt,
    )
    add_mixed_text(p_sal, salutation, font_size_pt=font_size_pt, bold=False)

    # 3. Body paragraphs
    for para_text in body:
        p = doc.add_paragraph()
        configure_paragraph(
            p,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            space_before_pt=0.0,
            space_after_pt=6.0,
            line_spacing=1.5,
            first_line_chars=2,
            font_size_pt=font_size_pt,
        )
        add_mixed_text(p, para_text, font_size_pt=font_size_pt, bold=False)

    # 4. Standard ending sentence
    p_end = doc.add_paragraph()
    configure_paragraph(
        p_end,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
        space_before_pt=0.0,
        space_after_pt=6.0,
        line_spacing=1.5,
        first_line_chars=2,
        font_size_pt=font_size_pt,
    )
    add_mixed_text(p_end, ending, font_size_pt=font_size_pt, bold=False)

    # 5. Optional closing salutation and signature
    if include_signature:
        p_cizhi = doc.add_paragraph()
        configure_paragraph(
            p_cizhi,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            space_before_pt=6.0,
            space_after_pt=0.0,
            line_spacing=1.5,
            first_line_chars=2,
            font_size_pt=font_size_pt,
        )
        add_mixed_text(p_cizhi, "此致", font_size_pt=font_size_pt, bold=False)

        p_jingli = doc.add_paragraph()
        configure_paragraph(
            p_jingli,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            space_before_pt=0.0,
            space_after_pt=6.0,
            line_spacing=1.5,
            first_line_chars=0,
            font_size_pt=font_size_pt,
        )
        add_mixed_text(p_jingli, "敬礼！", font_size_pt=font_size_pt, bold=False)

        if author:
            p_author = doc.add_paragraph()
            configure_paragraph(
                p_author,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                space_before_pt=0.0,
                space_after_pt=0.0,
                line_spacing=1.5,
                first_line_chars=0,
                font_size_pt=font_size_pt,
            )
            add_mixed_text(p_author, f"汇报人：{author}", font_size_pt=font_size_pt, bold=False)

        if date_str:
            p_date = doc.add_paragraph()
            configure_paragraph(
                p_date,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                space_before_pt=0.0,
                space_after_pt=0.0,
                line_spacing=1.5,
                first_line_chars=0,
                font_size_pt=font_size_pt,
            )
            add_mixed_text(p_date, date_str, font_size_pt=font_size_pt, bold=False)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Export a CCP activist thought report to a formatted Word (.docx) file."
    )
    parser.add_argument("--input", "-i", required=True, help="Input UTF-8 text file path")
    parser.add_argument("--output", "-o", required=True, help="Output .docx file path")
    parser.add_argument("--author", help="Reporter name (overrides detected 汇报人)")
    parser.add_argument("--date", help="Report date, e.g. 2026年12月4日 (overrides detected date)")
    parser.add_argument(
        "--no-signature",
        action="store_true",
        help="Omit 此致/敬礼/汇报人/日期 (for handwriting draft mode)",
    )
    parser.add_argument(
        "--font-size",
        type=float,
        default=10.5,
        help="Body font size in pt (default: 10.5 五号; use 12 for 小四)",
    )
    parser.add_argument(
        "--title-size",
        type=float,
        default=18.0,
        help="Title font size in pt (default: 18 小二)",
    )
    parser.add_argument(
        "--min-chars",
        type=int,
        default=1500,
        help="Minimum character count threshold for lint (default: 1500)",
    )
    parser.add_argument(
        "--max-chars",
        type=int,
        default=2200,
        help="Maximum character count threshold for lint (default: 2200)",
    )
    parser.add_argument(
        "--count-mode",
        choices=("all", "han"),
        default="all",
        help="Character counting mode for lint: 'all' (non-whitespace) or 'han' (pure Chinese characters)",
    )
    args = parser.parse_args()

    in_path = Path(args.input)
    if not in_path.exists():
        print(f"ERROR: Input file not found: {in_path}", file=sys.stderr)
        return 1

    raw_text = in_path.read_text(encoding="utf-8")
    title, salutation, body, ending, detected_author, detected_date = parse_input_lines(raw_text)

    if not body:
        print("ERROR: No body paragraphs found in input file.", file=sys.stderr)
        return 1

    author = args.author if args.author is not None else detected_author
    date_str = args.date if args.date is not None else detected_date
    include_signature = not args.no_signature

    out_path = Path(args.output)
    try:
        build_docx(
            output_path=out_path,
            title=title,
            salutation=salutation,
            body=body,
            ending=ending,
            author=author,
            date_str=date_str,
            include_signature=include_signature,
            font_size_pt=args.font_size,
            title_size_pt=args.title_size,
        )
    except PermissionError:
        print(
            f"ERROR: Cannot write to {out_path} (file may be open in Word/WPS; close it or use a new path).",
            file=sys.stderr,
        )
        return 1

    body_and_ending = "".join(body) + ending
    body_chars = len(re.sub(r"\s+", "", body_and_ending))
    pure_han_chars = len(HAN_CHAR_RE.findall(body_and_ending))
    warnings = lint_report(
        salutation,
        body,
        ending,
        min_chars=args.min_chars,
        max_chars=args.max_chars,
        count_mode=args.count_mode,
    )
    print(f"OK: Generated {out_path}")
    print(
        f"Stats: {len(body)} body paragraphs, {body_chars} chars / {pure_han_chars} pure Han chars (body + ending)"
    )
    if warnings:
        print("Lint Warnings:")
        for w in warnings:
            print(f"  - {w}")
    else:
        print("Lint: PASS (no formatting or phrasing issues detected)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
