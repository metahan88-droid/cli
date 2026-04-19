"""
Build DOCX files from markdown source with Claude-branded design.

Palette: warm coral primary, cream accent, soft neutrals.
Typography: Korean-friendly sans-serif headings, clean body.
Structure: styled headings, callouts, tables, code blocks, badges.
"""
from __future__ import annotations

import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor, Emu


# ───────────────────────────── Design tokens ──────────────────────────────

COLOR_PRIMARY = RGBColor(0xC1, 0x5F, 0x3C)       # deep coral
COLOR_PRIMARY_SOFT = RGBColor(0xD9, 0x77, 0x57)  # warm coral
COLOR_CREAM = "F5F1EB"                            # soft cream bg
COLOR_CREAM_DEEP = "EBE3D6"                       # deeper cream
COLOR_TEXT = RGBColor(0x2D, 0x2D, 0x2D)
COLOR_MUTED = RGBColor(0x70, 0x6F, 0x6A)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_CALLOUT_BG = "FFF4EC"
COLOR_CODE_BG = "F3EFE8"
COLOR_TABLE_HEAD_HEX = "C15F3C"
COLOR_TABLE_ALT_HEX = "FAF6F0"
COLOR_BADGE_BG = "FFE8DA"
COLOR_RULE_HEX = "D9B8A3"

FONT_HEADING = "맑은 고딕"
FONT_BODY = "맑은 고딕"
FONT_MONO = "D2Coding"


# ───────────────────────────── XML helpers ────────────────────────────────

def _shade(element, fill_hex: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    element.append(shd)


def _border(pPr_or_tcPr, edge: str, size: int = 6,
            color_hex: str = "C15F3C", style: str = "single") -> None:
    borders = pPr_or_tcPr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        pPr_or_tcPr.append(borders)
    edge_el = OxmlElement(f"w:{edge}")
    edge_el.set(qn("w:val"), style)
    edge_el.set(qn("w:sz"), str(size))
    edge_el.set(qn("w:space"), "4")
    edge_el.set(qn("w:color"), color_hex)
    borders.append(edge_el)


def _cell_border(cell, edge: str, size: int = 4, color_hex: str = "E5DCCE",
                 style: str = "single") -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    edge_el = borders.find(qn(f"w:{edge}"))
    if edge_el is None:
        edge_el = OxmlElement(f"w:{edge}")
        borders.append(edge_el)
    edge_el.set(qn("w:val"), style)
    edge_el.set(qn("w:sz"), str(size))
    edge_el.set(qn("w:space"), "0")
    edge_el.set(qn("w:color"), color_hex)


def _cell_shade(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    _shade(tc_pr, fill_hex)


def _paragraph_shade(paragraph, fill_hex: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    _shade(pPr, fill_hex)


def _set_spacing(paragraph, before: float = 0, after: float = 4,
                 line: float | None = None) -> None:
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE


def _set_run_font(run, name: str = FONT_BODY, size_pt: float = 11,
                  bold: bool = False, italic: bool = False,
                  color: RGBColor | None = None) -> None:
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)


# ───────────────────────────── Inline parsing ─────────────────────────────

INLINE_RE = re.compile(
    r"(\*\*[^*\n]+\*\*)"          # bold
    r"|(\*[^*\n]+\*)"              # italic
    r"|(`[^`\n]+`)"                # inline code
)


def _add_runs(paragraph, text: str, base_size: float = 11,
              base_color: RGBColor = COLOR_TEXT,
              base_bold: bool = False) -> None:
    """Parse inline markdown (**bold**, *italic*, `code`) and add runs."""
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            run = paragraph.add_run(text[pos:m.start()])
            _set_run_font(run, size_pt=base_size, color=base_color, bold=base_bold)
        if m.group(1):  # bold
            run = paragraph.add_run(m.group(1)[2:-2])
            _set_run_font(run, size_pt=base_size, color=base_color, bold=True)
        elif m.group(2):  # italic
            run = paragraph.add_run(m.group(2)[1:-1])
            _set_run_font(run, size_pt=base_size, color=COLOR_PRIMARY, italic=True, bold=base_bold)
        elif m.group(3):  # inline code
            run = paragraph.add_run(m.group(3)[1:-1])
            _set_run_font(run, name=FONT_MONO, size_pt=base_size - 0.5,
                          color=COLOR_PRIMARY, bold=base_bold)
            rPr = run._element.get_or_add_rPr()
            _shade(rPr, COLOR_CODE_BG)
        pos = m.end()
    if pos < len(text):
        run = paragraph.add_run(text[pos:])
        _set_run_font(run, size_pt=base_size, color=base_color, bold=base_bold)


# ───────────────────────────── Block builders ─────────────────────────────

def add_cover(doc: Document, title: str, subtitle: str = "") -> None:
    # Coral top band
    band = doc.add_paragraph()
    _paragraph_shade(band, COLOR_TABLE_HEAD_HEX)
    pPr = band._p.get_or_add_pPr()
    _border(pPr, "bottom", size=0, color_hex=COLOR_TABLE_HEAD_HEX)
    band.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_spacing(band, before=0, after=0)
    brand = band.add_run("  U3 / G2  ·  질적 그래프 탐구  ")
    _set_run_font(brand, size_pt=10, bold=True, color=COLOR_WHITE)

    doc.add_paragraph()  # spacer

    t = doc.add_paragraph()
    _set_spacing(t, before=0, after=6)
    run = t.add_run(title)
    _set_run_font(run, size_pt=26, bold=True, color=COLOR_PRIMARY)

    if subtitle:
        s = doc.add_paragraph()
        _set_spacing(s, before=0, after=12)
        run = s.add_run(subtitle)
        _set_run_font(run, size_pt=13, color=COLOR_MUTED, italic=True)

    # Divider rule
    rule = doc.add_paragraph()
    pPr = rule._p.get_or_add_pPr()
    _border(pPr, "bottom", size=8, color_hex=COLOR_RULE_HEX)
    _set_spacing(rule, before=0, after=12)


def add_heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_paragraph()
    if level == 1:
        _set_spacing(p, before=18, after=8)
        run = p.add_run(text)
        _set_run_font(run, name=FONT_HEADING, size_pt=22, bold=True,
                      color=COLOR_PRIMARY)
        pPr = p._p.get_or_add_pPr()
        _border(pPr, "bottom", size=8, color_hex=COLOR_RULE_HEX)
    elif level == 2:
        _set_spacing(p, before=16, after=6)
        # Orange accent bar via left border
        pPr = p._p.get_or_add_pPr()
        _border(pPr, "left", size=20, color_hex=COLOR_TABLE_HEAD_HEX)
        pf = p.paragraph_format
        pf.left_indent = Pt(8)
        run = p.add_run("  " + text)
        _set_run_font(run, name=FONT_HEADING, size_pt=16, bold=True,
                      color=COLOR_TEXT)
    elif level == 3:
        _set_spacing(p, before=12, after=4)
        run = p.add_run(text)
        _set_run_font(run, name=FONT_HEADING, size_pt=13, bold=True,
                      color=COLOR_PRIMARY_SOFT)
    else:  # level 4+
        _set_spacing(p, before=8, after=3)
        run = p.add_run(text)
        _set_run_font(run, name=FONT_HEADING, size_pt=11.5, bold=True,
                      color=COLOR_MUTED)


def add_body(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    _set_spacing(p, before=2, after=4, line=1.35)
    _add_runs(p, text)


def add_bullet(doc: Document, text: str, level: int = 0) -> None:
    p = doc.add_paragraph()
    _set_spacing(p, before=1, after=2, line=1.3)
    pf = p.paragraph_format
    pf.left_indent = Pt(18 + level * 14)
    pf.first_line_indent = Pt(-10)
    bullet = p.add_run("• " if level == 0 else "◦ ")
    _set_run_font(bullet, size_pt=11, bold=True, color=COLOR_PRIMARY_SOFT)
    _add_runs(p, text)


def add_numbered(doc: Document, text: str, number: int, level: int = 0) -> None:
    p = doc.add_paragraph()
    _set_spacing(p, before=1, after=2, line=1.3)
    pf = p.paragraph_format
    pf.left_indent = Pt(18 + level * 14)
    pf.first_line_indent = Pt(-14)
    num = p.add_run(f"{number}. ")
    _set_run_font(num, size_pt=11, bold=True, color=COLOR_PRIMARY)
    _add_runs(p, text)


def add_callout(doc: Document, lines: list[str]) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.autofit = True
    cell = tbl.cell(0, 0)
    _cell_shade(cell, COLOR_CALLOUT_BG)
    _cell_border(cell, "left", size=24, color_hex=COLOR_TABLE_HEAD_HEX)
    for edge in ("top", "right", "bottom"):
        _cell_border(cell, edge, size=4, color_hex="EFE0D0")
    cell.paragraphs[0].text = ""  # clear default
    p = cell.paragraphs[0]
    _set_spacing(p, before=2, after=2, line=1.35)
    for i, line in enumerate(lines):
        if i > 0:
            p = cell.add_paragraph()
            _set_spacing(p, before=2, after=2, line=1.35)
        run = p.add_run("❝ " if i == 0 else "   ")
        _set_run_font(run, size_pt=13, bold=True, color=COLOR_PRIMARY)
        _add_runs(p, line, base_bold=False)
    # margin row
    doc.add_paragraph()


def add_code_block(doc: Document, lines: list[str]) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.autofit = True
    cell = tbl.cell(0, 0)
    _cell_shade(cell, COLOR_CODE_BG)
    for edge in ("top", "right", "bottom", "left"):
        _cell_border(cell, edge, size=4, color_hex="E5DCCE")
    first = True
    for line in lines:
        if first:
            p = cell.paragraphs[0]
            first = False
        else:
            p = cell.add_paragraph()
        _set_spacing(p, before=0, after=0, line=1.15)
        run = p.add_run(line if line else " ")
        _set_run_font(run, name=FONT_MONO, size_pt=9.5, color=COLOR_TEXT)
    doc.add_paragraph()


def add_hr(doc: Document) -> None:
    p = doc.add_paragraph()
    _set_spacing(p, before=6, after=6)
    pPr = p._p.get_or_add_pPr()
    _border(pPr, "bottom", size=6, color_hex=COLOR_RULE_HEX)


def add_table(doc: Document, header: list[str], rows: list[list[str]]) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(header))
    tbl.autofit = True
    # header
    for i, h in enumerate(header):
        cell = tbl.rows[0].cells[i]
        _cell_shade(cell, COLOR_TABLE_HEAD_HEX)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        _set_spacing(p, before=3, after=3)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        _set_run_font(run, name=FONT_HEADING, size_pt=10.5, bold=True,
                      color=COLOR_WHITE)
        for edge in ("top", "right", "bottom", "left"):
            _cell_border(cell, edge, size=4, color_hex="B25637")
    # body
    for r_idx, row in enumerate(rows):
        shade = COLOR_TABLE_ALT_HEX if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, cell_text in enumerate(row):
            if c_idx >= len(header):
                break
            cell = tbl.rows[r_idx + 1].cells[c_idx]
            _cell_shade(cell, shade)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            _set_spacing(p, before=2, after=2, line=1.25)
            _add_runs(p, cell_text, base_size=10.5)
            for edge in ("top", "right", "bottom", "left"):
                _cell_border(cell, edge, size=3, color_hex="E5DCCE")
    doc.add_paragraph()


# ─────────────────────────── Markdown → DOCX ──────────────────────────────

@dataclass
class Block:
    kind: str  # "heading" / "body" / "bullet" / "numbered" / "callout" / "code" / "hr" / "table"
    level: int = 0
    text: str = ""
    lines: list[str] | None = None
    header: list[str] | None = None
    rows: list[list[str]] | None = None
    number: int = 0


def parse_markdown(md: str) -> list[Block]:
    blocks: list[Block] = []
    lines = md.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Code block
        if stripped.startswith("```"):
            code_lines: list[str] = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            blocks.append(Block(kind="code", lines=code_lines))
            i += 1
            continue

        # Horizontal rule
        if re.fullmatch(r"-{3,}|\*{3,}|_{3,}", stripped):
            blocks.append(Block(kind="hr"))
            i += 1
            continue

        # Heading
        if m := re.match(r"^(#{1,6})\s+(.+?)\s*$", line):
            blocks.append(Block(kind="heading", level=len(m.group(1)),
                                text=m.group(2)))
            i += 1
            continue

        # Blockquote / callout
        if stripped.startswith(">"):
            q_lines: list[str] = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                q_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            # filter blank
            q_lines = [ln for ln in q_lines if ln]
            if q_lines:
                blocks.append(Block(kind="callout", lines=q_lines))
            continue

        # Table (detect | in two consecutive lines with --- separator)
        if "|" in line and i + 1 < len(lines) and re.match(
                r"^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)+\|?\s*$", lines[i + 1]):
            header = [c.strip() for c in line.strip().strip("|").split("|")]
            i += 2
            rows: list[list[str]] = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                rows.append(row)
                i += 1
            blocks.append(Block(kind="table", header=header, rows=rows))
            continue

        # Bulleted list
        if m := re.match(r"^(\s*)[-*]\s+(.+?)\s*$", line):
            indent = len(m.group(1))
            level = 0 if indent < 2 else 1
            blocks.append(Block(kind="bullet", level=level, text=m.group(2)))
            i += 1
            continue

        # Numbered list
        if m := re.match(r"^(\s*)(\d+)\.\s+(.+?)\s*$", line):
            indent = len(m.group(1))
            level = 0 if indent < 2 else 1
            blocks.append(Block(kind="numbered", level=level,
                                number=int(m.group(2)), text=m.group(3)))
            i += 1
            continue

        # Blank line
        if not stripped:
            i += 1
            continue

        # Paragraph — collect until blank/special line
        para_lines: list[str] = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i]
            ns = nxt.strip()
            if (not ns
                    or ns.startswith("#")
                    or ns.startswith("```")
                    or ns.startswith(">")
                    or re.match(r"^\s*[-*]\s+", nxt)
                    or re.match(r"^\s*\d+\.\s+", nxt)
                    or re.fullmatch(r"-{3,}|\*{3,}|_{3,}", ns)
                    or ("|" in nxt and i + 1 < len(lines)
                        and re.match(
                            r"^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)+\|?\s*$",
                            lines[i + 1]))):
                break
            para_lines.append(nxt)
            i += 1
        blocks.append(Block(kind="body", text=" ".join(p.strip()
                                                       for p in para_lines)))
    return blocks


def render(blocks: list[Block], doc: Document) -> None:
    for b in blocks:
        if b.kind == "heading":
            add_heading(doc, b.text, b.level)
        elif b.kind == "body":
            add_body(doc, b.text)
        elif b.kind == "bullet":
            add_bullet(doc, b.text, level=b.level)
        elif b.kind == "numbered":
            add_numbered(doc, b.text, number=b.number, level=b.level)
        elif b.kind == "callout":
            add_callout(doc, b.lines or [])
        elif b.kind == "code":
            add_code_block(doc, b.lines or [])
        elif b.kind == "hr":
            add_hr(doc)
        elif b.kind == "table":
            add_table(doc, b.header or [], b.rows or [])


# ───────────────────────────── Page setup ─────────────────────────────────

def setup_page(doc: Document) -> None:
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
        section.header_distance = Cm(1.0)
        section.footer_distance = Cm(1.0)

    # Default style
    style = doc.styles["Normal"]
    style.font.name = FONT_BODY
    style.font.size = Pt(11)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), FONT_BODY)
    rFonts.set(qn("w:ascii"), FONT_BODY)
    rFonts.set(qn("w:hAnsi"), FONT_BODY)


# ───────────────────────────── Driver ─────────────────────────────────────

FILES: list[tuple[str, str, str]] = [
    ("README.md",
     "U3/G2 질적 그래프 학습자료 패키지",
     "중학교 1학년 「그래프」 단원 · 3차시 모둠 탐구 프로젝트"),
    ("framework-map.md",
     "프레임워크 매핑표",
     "KUSA · 4단계 탐구 · Wathall O→G · 예방 포인트"),
    ("teacher-guide.md",
     "교사용 지도안",
     "3차시 통합 · 발문 · KUSA 매핑 · 예방 개입"),
    ("slides-outline.md",
     "수업 슬라이드 구성안",
     "도입·전개·정리 뼈대와 이미지 명세"),
    ("student/worksheet-session1-analysis.md",
     "1차시 활동지 — 분석·종합 사이클 획득",
     "원통 계열 (얇은·보통·두꺼운 + 2부분 결합)"),
    ("student/worksheet-session2-synthesis.md",
     "2차시 활동지 — 사이클 심화",
     "곡면 용기 (삼각플라스크 · 구 모양)"),
    ("student/worksheet-session3-interpret.md",
     "3차시 활동지 — 메타 자각 · 디지털 · 평가",
     "GeoGebra/Desmos · 수행평가 · 형성평가"),
    ("assessment/formative-items.md",
     "형성평가 문항",
     "유형 A 해석 · 유형 B 작성"),
    ("assessment/performance-task.md",
     "수행평가 과제",
     "새로운 복합 용기 · 채점 루브릭 10점"),
    ("assessment/misconception-diagnostic.md",
     "오개념 진단 문항",
     "L1 · L2 · L3 · ⑨ 진단 4문항"),
    ("assets/container-cards.md",
     "그릇 카드 명세",
     "9종 카드 · 수업 준비물"),
    ("assets/geogebra-desmos-guide.md",
     "GeoGebra · Desmos 활용 안내",
     "3차시 디지털 전이 도구"),
]


def build_one(src_md: Path, out_docx: Path, title: str, subtitle: str) -> None:
    md = src_md.read_text(encoding="utf-8")
    # Strip leading H1 if it matches title to avoid duplication
    lines = md.split("\n")
    first_h1_idx = next(
        (idx for idx, ln in enumerate(lines) if ln.startswith("# ")), None)
    if first_h1_idx is not None:
        lines[first_h1_idx] = ""  # cover already shows title
    md = "\n".join(lines)

    doc = Document()
    setup_page(doc)
    add_cover(doc, title, subtitle)
    blocks = parse_markdown(md)
    render(blocks, doc)
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))


def main() -> None:
    root = Path(__file__).parent
    out_root = root / "docx"
    out_root.mkdir(exist_ok=True)
    for idx, (rel, title, subtitle) in enumerate(FILES, start=1):
        src = root / rel
        # Flat output name: e.g. 01_README.docx
        stem = Path(rel).stem
        out = out_root / f"{idx:02d}_{stem}.docx"
        print(f"Building {out.name} …")
        build_one(src, out, title, subtitle)
    print(f"\nDone. Files written to {out_root}")


if __name__ == "__main__":
    main()
