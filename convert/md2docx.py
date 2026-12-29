# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
md2docx · 마크다운 → 워드 변환기
================================
이 프로젝트의 계획서·기록 md 를 워드로 옮기기 위한 도구.
pandoc 없이 python-docx 만으로 동작한다.

지원
  # ~ ###### 제목        표(| … |)          ``` 코드블록
  - / * / 1. 목록        > 인용             --- 구분선
  **굵게** `코드` [링크](url)

사용법
  python md2docx.py 파일.md                  → 파일.docx
  python md2docx.py 파일.md -o 다른이름.docx
  python md2docx.py *.md                     → 여러 개 한꺼번에
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Cm

BODY_FONT = "맑은 고딕"
MONO_FONT = "D2Coding"          # 없으면 Consolas 로 대체됨
FALLBACK_MONO = "Consolas"

C_HEAD = RGBColor(0x1F, 0x38, 0x64)
C_CODE = RGBColor(0x33, 0x33, 0x33)
C_QUOTE = RGBColor(0x55, 0x55, 0x55)
C_LINK = RGBColor(0x05, 0x63, 0xC1)


# ─────────────────────────────────────────────────────────────────────────────
# 인라인 서식
# ─────────────────────────────────────────────────────────────────────────────

_INLINE = re.compile(
    r"(\*\*.+?\*\*)"          # 굵게
    r"|(`[^`]+`)"             # 코드
    r"|(\[[^\]]+\]\([^)]+\))" # 링크
)


def add_inline(par, text: str, size=10.5, bold=False, color=None,
               mono=False):
    """마크다운 인라인 서식을 런으로 풀어 넣는다."""
    for part in _INLINE.split(text):
        if not part:
            continue
        r = None
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            r = par.add_run(part[1:-1])
            r.font.name = MONO_FONT
            r.font.size = Pt(size - 1)
            r.font.color.rgb = C_CODE
            _set_eastasia(r, MONO_FONT)
            continue
        elif part.startswith("[") and "](" in part:
            label = part[1:part.index("](")]
            r = par.add_run(label)
            r.font.color.rgb = C_LINK
            r.underline = True
        else:
            r = par.add_run(part)
        if r is None:
            continue
        r.font.size = Pt(size)
        r.font.name = MONO_FONT if mono else BODY_FONT
        _set_eastasia(r, MONO_FONT if mono else BODY_FONT)
        if bold:
            r.bold = True
        if color is not None:
            r.font.color.rgb = color


def _set_eastasia(run, font):
    """한글이 서양 폰트로 렌더되는 것을 막는다."""
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), font)


def _shade(cell, hex_color: str):
    tc = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:fill"), hex_color)
    tc.append(sh)


# ─────────────────────────────────────────────────────────────────────────────
# 블록 파싱
# ─────────────────────────────────────────────────────────────────────────────

def is_table_sep(line: str) -> bool:
    s = line.strip()
    return bool(re.fullmatch(r"\|?[\s:\-|]+\|?", s)) and "-" in s


def split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def convert(md_path: Path, out_path: Path):
    doc = Document()

    # 기본 스타일
    st = doc.styles["Normal"]
    st.font.name = BODY_FONT
    st.font.size = Pt(10.5)
    _set_eastasia_style(st, BODY_FONT)
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2.2)
        s.top_margin = s.bottom_margin = Cm(2.0)

    lines = md_path.read_text(encoding="utf-8").split("\n")
    i, n = 0, len(lines)

    while i < n:
        line = lines[i]
        s = line.strip()

        # ── 코드블록 ──
        if s.startswith("```"):
            i += 1
            buf = []
            while i < n and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            tbl = doc.add_table(rows=1, cols=1)
            tbl.style = "Table Grid"
            cell = tbl.rows[0].cells[0]
            _shade(cell, "F5F5F5")
            cell.text = ""
            for k, b in enumerate(buf):
                par = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
                par.paragraph_format.space_after = Pt(0)
                par.paragraph_format.line_spacing = 1.0
                r = par.add_run(b if b.strip() else " ")
                r.font.name = MONO_FONT
                r.font.size = Pt(8.5)
                r.font.color.rgb = C_CODE
                _set_eastasia(r, MONO_FONT)
            doc.add_paragraph()
            continue

        # ── 표 ──
        if s.startswith("|") and i + 1 < n and is_table_sep(lines[i + 1]):
            head = split_row(line)
            i += 2
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                rows.append(split_row(lines[i]))
                i += 1
            ncol = len(head)
            tbl = doc.add_table(rows=1, cols=ncol)
            tbl.style = "Table Grid"
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            for c, h in enumerate(head):
                cell = tbl.rows[0].cells[c]
                cell.text = ""
                _shade(cell, "1F3864")
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(0)
                add_inline(p, h, size=9.5, bold=True,
                           color=RGBColor(0xFF, 0xFF, 0xFF))
            for row in rows:
                cells = tbl.add_row().cells
                for c in range(ncol):
                    cells[c].text = ""
                    p = cells[c].paragraphs[0]
                    p.paragraph_format.space_after = Pt(0)
                    add_inline(p, row[c] if c < len(row) else "", size=9.5)
            doc.add_paragraph()
            continue

        # ── 이미지 ──
        m = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", s)
        if m:
            alt, src = m.group(1), m.group(2)
            ip = (md_path.parent / src).resolve()
            if ip.exists():
                par = doc.add_paragraph()
                par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                par.paragraph_format.space_before = Pt(8)
                par.paragraph_format.space_after = Pt(2)
                # 본문 폭(A4 − 좌우 여백 2.2cm)에 맞춘다
                par.add_run().add_picture(str(ip), width=Cm(16.0))
                if alt:
                    cap = doc.add_paragraph()
                    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cap.paragraph_format.space_after = Pt(10)
                    add_inline(cap, alt, size=9, color=C_QUOTE)
            else:
                print(f"    (이미지 없음: {src})")
            i += 1
            continue

        # ── 제목 ──
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            lv = len(m.group(1))
            txt = m.group(2).strip()
            par = doc.add_paragraph()
            par.paragraph_format.space_before = Pt(16 if lv <= 2 else 10)
            par.paragraph_format.space_after = Pt(5)
            size = {1: 18, 2: 14, 3: 12, 4: 11}.get(lv, 10.5)
            add_inline(par, txt, size=size, bold=True,
                       color=C_HEAD if lv <= 3 else None)
            if lv == 1:
                par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            i += 1
            continue

        # ── 구분선 ──
        if re.fullmatch(r"-{3,}|_{3,}|\*{3,}", s):
            p = doc.add_paragraph()
            pr = p._p.get_or_add_pPr()
            bd = OxmlElement("w:pBdr")
            bo = OxmlElement("w:bottom")
            bo.set(qn("w:val"), "single"); bo.set(qn("w:sz"), "6")
            bo.set(qn("w:color"), "BBBBBB")
            bd.append(bo); pr.append(bd)
            i += 1
            continue

        # ── 인용 ──
        if s.startswith(">"):
            buf = []
            while i < n and lines[i].strip().startswith(">"):
                buf.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            par = doc.add_paragraph()
            par.paragraph_format.left_indent = Cm(0.7)
            par.paragraph_format.space_before = Pt(4)
            par.paragraph_format.space_after = Pt(8)
            pr = par._p.get_or_add_pPr()
            bd = OxmlElement("w:pBdr")
            lf = OxmlElement("w:left")
            lf.set(qn("w:val"), "single"); lf.set(qn("w:sz"), "18")
            lf.set(qn("w:color"), "1F3864"); lf.set(qn("w:space"), "8")
            bd.append(lf); pr.append(bd)
            add_inline(par, " ".join(x.strip() for x in buf if x.strip()),
                       size=10, color=C_QUOTE)
            continue

        # ── 목록 ──
        m = re.match(r"^(\s*)([-*+]|\d+\.)\s+(.*)$", line)
        if m:
            indent = len(m.group(1)) // 2
            txt = m.group(3)
            ordered = bool(re.match(r"\d+\.", m.group(2)))
            par = doc.add_paragraph(
                style="List Number" if ordered else "List Bullet")
            par.paragraph_format.left_indent = Cm(0.6 + 0.5 * indent)
            par.paragraph_format.space_after = Pt(2)
            add_inline(par, txt)
            i += 1
            continue

        # ── 빈 줄 ──
        if not s:
            i += 1
            continue

        # ── 본문 ──
        buf = [line]
        i += 1
        while i < n:
            nx = lines[i].strip()
            if (not nx or nx.startswith(("#", "|", ">", "```"))
                    or re.match(r"^(\s*)([-*+]|\d+\.)\s+", lines[i])
                    or re.fullmatch(r"-{3,}", nx)):
                break
            buf.append(lines[i])
            i += 1
        par = doc.add_paragraph()
        par.paragraph_format.space_after = Pt(6)
        par.paragraph_format.line_spacing = 1.35
        add_inline(par, " ".join(x.strip() for x in buf))

    doc.save(out_path)


def _set_eastasia_style(style, font):
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), font)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--out")
    a = ap.parse_args()

    paths = []
    for f in a.files:
        p = Path(f)
        paths.extend(sorted(Path(".").glob(f)) if "*" in f else [p])

    for p in paths:
        if not p.exists():
            print(f"  없음: {p}")
            continue
        out = Path(a.out) if a.out and len(paths) == 1 else p.with_suffix(".docx")
        convert(p, out)
        print(f"  {p.name}  →  {out.name}  ({out.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    main()
