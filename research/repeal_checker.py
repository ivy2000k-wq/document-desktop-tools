# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
Repeal Checker  —  법안 폐지 여부 자동 판별 도구
────────────────────────────────────────────────
기준일: 2026-05-08
엑셀 구조 (ai규제코딩_폐지여부_URL추가3.xlsx):
  A(1): No.  B(2): ID  C(3): NATION  D(4): STATE  E(5): TITLE
  F(6): SOURCE_URL  G(7): ANNOUNCEMENT_DATE  H(8): ENACTMENT_DATE
  I(9): REPEALED  J(10): EVIDENCE_URL  K(11): REASONING_KR
헤더: 1행  /  데이터: 2행~

설치 패키지:
    pip install customtkinter google-generativeai requests beautifulsoup4 openpyxl
"""

import json
import os
import re
import threading
import time
from datetime import datetime
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
try:
    from PIL import Image, ImageFilter, ImageDraw, ImageTk as _ImageTk
    _PIL_OK = True
except ImportError:
    _PIL_OK = False

import google.generativeai as genai
from google.generativeai.types import HarmCategory, HarmBlockThreshold

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# ── 색상 (검정 + 자개/iridescent) ────────────────────────────────────────────
BG      = "#07070f"
CARD    = "#0d0d1a"
SURFACE = "#141428"
BORDER  = "#252545"
TEXT    = "#ededff"
MUTED   = "#8888bb"
ACCENT  = "#a78bfa"
SUCCESS = "#34d399"
WARNING = "#fbbf24"
DANGER  = "#f87171"

REFERENCE_DATE  = "2026-05-08"
DATA_START_ROW  = 2        # 헤더 1행, 데이터 2행~
COL_NO          = 1        # A: No.
COL_ID          = 2        # B: ID
COL_NATION      = 3        # C: GEO_NATION
COL_STATE       = 4        # D: GEO_STATE
COL_TITLE       = 5        # E: TITLE
COL_SOURCE_URL  = 6        # F: SOURCE_URL
COL_REPEALED    = 9        # I: REPEALED
COL_EVIDENCE    = 10       # J: EVIDENCE_URL
COL_REASONING   = 11       # K: REASONING_KR
COL_CONFIDENCE  = 12       # L: CONFIDENCE
COL_SNIPPET     = 13       # M: SNIPPET_ONLY

CRAWL_TIMEOUT   = 12
MAX_URLS        = 7
MAX_PAGE_CHARS  = 3000
SEARCH_RESULTS  = 7
MIN_CONTENT_LEN = 300      # SOURCE_URL 크롤링 결과가 이 이상이면 Serper 생략

SAFETY_SETTINGS = {
    HarmCategory.HARM_CATEGORY_HARASSMENT:        HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_HATE_SPEECH:       HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_NONE,
}

_FILL_ERR  = PatternFill(fill_type="solid", fgColor="FFEB9C")  # 연노랑 — 오류


# ─────────────────────────────────────────────────────────────────────────────
# 검색 · 크롤링 · Gemini 분석
# ─────────────────────────────────────────────────────────────────────────────

def build_queries(title: str, country: str, state: str = "") -> list[str]:
    t = title.strip()
    loc = f"{state} {country}".strip() if state else country.strip()
    return [
        f'"{t}" repealed abolished revoked withdrawn {loc}',
        f'"{t}" {loc} law bill current status 2025 2026',
        f'"{t}" {loc} legislation expired sunset terminated',
        f'{t} {loc} repeal status site:gov OR site:parliament OR site:congress',
    ]


def serper_search(api_key: str, query: str) -> list[dict]:
    resp = requests.post(
        "https://google.serper.dev/search",
        headers={"X-API-KEY": api_key, "Content-Type": "application/json"},
        json={"q": query, "num": min(SEARCH_RESULTS, 10)},
        timeout=15,
    )
    resp.raise_for_status()
    return [
        {"url": it.get("link", ""), "title": it.get("title", ""), "snippet": it.get("snippet", "")}
        for it in resp.json().get("organic", []) if it.get("link")
    ]


def collect_urls(api_key: str, queries: list[str], log_fn) -> list[dict]:
    seen, results = set(), []
    for q in queries:
        if len(results) >= MAX_URLS:
            break
        try:
            hits = serper_search(api_key, q)
            for h in hits:
                if h["url"] not in seen and len(results) < MAX_URLS:
                    seen.add(h["url"])
                    results.append(h)
        except Exception as e:
            log_fn(f"    검색 오류: {e}")
        time.sleep(0.2)
    return results


_CRAWL_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en,ko;q=0.9,*;q=0.5",
}
_SKIP_TAGS = {"script", "style", "nav", "footer", "header", "aside", "form", "noscript"}


def crawl_page(url: str) -> str | None:
    try:
        r = requests.get(url, headers=_CRAWL_HEADERS, timeout=CRAWL_TIMEOUT, allow_redirects=True)
        if r.status_code != 200:
            return None
        r.encoding = r.apparent_encoding or "utf-8"
        soup = BeautifulSoup(r.text, "html.parser")
        for tag in soup(list(_SKIP_TAGS)):
            tag.decompose()
        body = (
            soup.find("article") or soup.find("main")
            or soup.find(id=re.compile(r"content|main|body", re.I))
            or soup.body
        )
        if not body:
            return None
        text = re.sub(r"\n{3,}", "\n\n", body.get_text(separator="\n", strip=True))
        return text[:MAX_PAGE_CHARS] if text.strip() else None
    except Exception:
        return None


SYSTEM_PROMPT = f"""\
You are a legal research assistant specializing in international legislation status.
Your task: determine whether a given document is currently NOT IN EFFECT as of {REFERENCE_DATE}.

REPEAL = 1 (not in effect) — ANY of the following:
- Formally repealed, abolished, revoked, or rescinded
- Expired or sunset by its own terms
- Bill/proposal that failed to pass, was withdrawn, died in committee, or was vetoed → never became law
- Superseded and explicitly replaced by a successor law that voided the original

REPEAL = 0 (in effect) — ANY of the following:
- Currently in force as enacted law or regulation
- Bill still pending / under legislative review
- Amended but still active
- If evidence is insufficient or ambiguous → default to 0

IMPORTANT — document type matters:
- Guidelines, policies, strategies, action plans, frameworks, white papers:
  NON-BINDING documents. REPEAL = 1 ONLY if the issuing authority explicitly withdrew or cancelled it.
  Being outdated, superseded by a newer version, or simply not referenced anymore does NOT count → default to 0.

Return ONLY valid JSON:
{{
  "repeal": 0 or 1,
  "confidence": "high" | "medium" | "low",
  "evidence_url": "most authoritative URL used as the basis for your judgment",
  "reasoning_korean": "한국어로 판단이유 2-4문장. 원문에서 발췌한 근거 문구를 포함할 것."
}}
"""


def analyze_repeal(
    model,
    title: str,
    nation: str,
    state: str,
    crawled: list[dict],
    source_url: str = "",
) -> dict:
    sources = ""
    for i, item in enumerate(crawled, 1):
        body = item.get("text") or "(크롤링 실패)"
        is_official = source_url and item["url"] == source_url
        label = "【공식 출처】" if is_official else f"Source {i}"
        sources += (
            f"\n=== {label} ===\n"
            f"URL: {item['url']}\n"
            f"Snippet: {item.get('snippet', '')}\n"
            f"Content:\n{body}\n"
        )

    source_note = (
        f"\n[주의] 위 【공식 출처】({source_url})는 이 법안의 원본 페이지입니다. "
        "해당 페이지 내용을 1차 판단 근거로 사용하고, "
        "나머지 출처는 보조 근거로만 활용하세요.\n"
        if source_url else
        "\n[참고] 공식 출처 URL이 없어 웹 검색 결과를 종합하여 판단합니다. "
        "복수 출처를 교차 검증하세요.\n"
    )

    prompt = (
        f"Document Title: {title}\n"
        f"Nation      : {nation}\n"
        f"State/Region: {state or 'N/A'}\n"
        f"Reference Date: {REFERENCE_DATE}\n"
        f"{source_note}"
        f"{sources}\n\n"
        "Return ONLY the JSON object."
    )
    raw = model.generate_content(prompt).text.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    m = re.search(r"\{[\s\S]*\}", raw)
    if not m:
        raise ValueError(f"JSON 없음: {raw[:200]}")
    return json.loads(m.group())


# ─────────────────────────────────────────────────────────────────────────────
# 엑셀 유틸
# ─────────────────────────────────────────────────────────────────────────────


def load_rows(
    path: str,
    num_start: int | None = None,
    num_end: int | None = None,
) -> list[dict]:
    """엑셀에서 처리 행 목록 반환. num_start/num_end 는 A열 No. 기준."""
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = []
    for r in range(DATA_START_ROW, ws.max_row + 1):
        title  = ws.cell(r, COL_TITLE).value
        if not title:
            continue
        no_val = ws.cell(r, COL_NO).value
        try:
            num_int = int(no_val) if no_val is not None else None
        except (ValueError, TypeError):
            num_int = None
        if num_int is None:
            if num_start is not None or num_end is not None:
                continue  # 범위 지정 시 번호 없는 행 제외
        else:
            if num_start is not None and num_int < num_start:
                continue
            if num_end is not None and num_int > num_end:
                continue
        rows.append({
            "row":        r,
            "num":        num_int,
            "title":      str(title).strip(),
            "nation":     str(ws.cell(r, COL_NATION).value).strip()
                          if ws.cell(r, COL_NATION).value else "",
            "state":      str(ws.cell(r, COL_STATE).value).strip()
                          if ws.cell(r, COL_STATE).value else "",
            "source_url": str(ws.cell(r, COL_SOURCE_URL).value).strip()
                          if ws.cell(r, COL_SOURCE_URL).value else "",
        })
    return rows


def get_num_range(path: str) -> tuple[int, int]:
    """엑셀 A열 No.의 최소·최대값 반환."""
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb.active
    nums = []
    for r in range(DATA_START_ROW, ws.max_row + 1):
        val = ws.cell(r, COL_NO).value
        try:
            n = int(val) if val is not None else None
        except (ValueError, TypeError):
            n = None
        if n is not None:
            nums.append(n)
    wb.close()
    return (min(nums), max(nums)) if nums else (1, 1)


SOURCE_METHOD_LABEL = {
    "official":           "[공식URL]",
    "search":             "[웹검색]",
    "search_crawl_fail":  "[웹검색-크롤링실패]",
    "no_results":         "[검색결과없음]",
    "err":                "[오류]",
}


def write_result(
    ws,
    row: int,
    repeal: int | str,
    evidence_url: str = "",
    reasoning_korean: str = "",
    source_method: str = "search",
    confidence: str = "",
):
    tag = SOURCE_METHOD_LABEL.get(source_method, "")

    # I열: REPEALED
    rc = ws.cell(row, COL_REPEALED)
    rc.value = repeal
    rc.alignment = Alignment(horizontal="center", vertical="center")
    if not isinstance(repeal, int):
        rc.fill = _FILL_ERR
        rc.font = Font(bold=True, color="000000")

    # J열: EVIDENCE_URL  (태그 prefix)
    ec = ws.cell(row, COL_EVIDENCE)
    ec.value = f"{tag} {evidence_url}".strip() if evidence_url else tag
    ec.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    # K열: REASONING_KR  (태그 prefix)
    rk = ws.cell(row, COL_REASONING)
    rk.value = f"{tag} {reasoning_korean}".strip() if reasoning_korean else tag
    rk.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    # L열: CONFIDENCE
    cf = ws.cell(row, COL_CONFIDENCE)
    cf.value = confidence
    cf.alignment = Alignment(horizontal="center", vertical="center")

    # M열: SNIPPET_ONLY
    sn = ws.cell(row, COL_SNIPPET)
    sn.value = 1 if source_method == "search_crawl_fail" else ""
    sn.alignment = Alignment(horizontal="center", vertical="center")

    # 행 높이 고정
    ws.row_dimensions[row].height = 15


# ─────────────────────────────────────────────────────────────────────────────
# GUI 컴포넌트
# ─────────────────────────────────────────────────────────────────────────────

def _hex_rgb(h: str) -> tuple:
    return (int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16))


_SPECTRUM = [
    "#e879f9", "#d946ef", "#c084fc", "#a78bfa",
    "#818cf8", "#6366f1", "#60a5fa", "#38bdf8",
    "#22d3ee", "#2dd4bf", "#34d399", "#4ade80",
    "#34d399", "#2dd4bf", "#22d3ee", "#38bdf8",
    "#60a5fa", "#818cf8", "#a78bfa", "#c084fc",
    "#d946ef", "#e879f9",
]
_BEATS = [38, 34, 30, 26, 24, 26, 30, 34, 38, 42, 38]


if _PIL_OK:
    class GlowButton(tk.Canvas):
        """PIL Gaussian blur 기반 iridescent 빛번짐 버튼."""
        _GLOW_PAD    = 22
        _BLUR_RADIUS = 14

        def __init__(self, parent, text: str, command, btn_height: int = 44, font_size: int = 14):
            total_h = btn_height + self._GLOW_PAD * 2
            super().__init__(parent, height=total_h, highlightthickness=0, bg=BG, cursor="hand2")
            self._text      = text
            self._command   = command
            self._btn_h     = btn_height
            self._font_size = font_size
            self._idx       = 0
            self._beat_idx  = 0
            self._job       = None
            self._hovering  = False
            self._intensity = 0.0
            self._disabled  = False
            self._photo     = None   # GC 방지

            self.bind("<Configure>", lambda _: self._draw())
            self.bind("<Enter>",     self._on_enter)
            self.bind("<Leave>",     self._on_leave)
            self.bind("<Button-1>",  self._on_click)

        def _on_enter(self, _=None):
            if self._disabled:
                return
            self._hovering = True
            if self._job is None:
                self._animate()

        def _on_leave(self, _=None):
            self._hovering = False

        def _on_click(self, _=None):
            if not self._disabled:
                self._command()

        def _animate(self):
            if self._hovering:
                self._intensity = min(1.0, self._intensity + 0.18)
            else:
                self._intensity -= 0.11
                if self._intensity <= 0:
                    self._intensity = 0.0
                    self._job = None
                    self._draw()
                    return
            self._draw()
            interval = _BEATS[self._beat_idx % len(_BEATS)]
            self._idx      += 1
            self._beat_idx += 1
            self._job = self.after(interval, self._animate)

        def _draw(self):
            self.delete("all")
            w = self.winfo_width()
            h = self.winfo_height()
            if w <= 1:
                return

            pad = self._GLOW_PAD
            bx0, by0 = pad, pad
            bx1, by1 = w - pad, pad + self._btn_h
            color = _SPECTRUM[self._idx % len(_SPECTRUM)]
            bg_rgb  = _hex_rgb(BG)
            col_rgb = _hex_rgb(color)

            # ── PIL 이미지 합성 ───────────────────────────────────────────────
            img = Image.new("RGB", (w, h), bg_rgb)

            if self._intensity > 0:
                # 버튼 모양을 그린 뒤 Gaussian blur → 빛번짐
                glow = Image.new("RGB", (w, h), bg_rgb)
                ImageDraw.Draw(glow).rectangle([bx0, by0, bx1, by1], fill=col_rgb)
                radius = max(1, int(self._BLUR_RADIUS * self._intensity))
                glow   = glow.filter(ImageFilter.GaussianBlur(radius=radius))
                alpha  = min(1.0, self._intensity * 0.92)
                img    = Image.blend(img, glow, alpha=alpha)

            # 버튼 본체 (선명하게)
            ImageDraw.Draw(img).rectangle([bx0, by0, bx1, by1], fill=col_rgb)

            self._photo = _ImageTk.PhotoImage(img)
            self.create_image(0, 0, anchor="nw", image=self._photo)

            # 텍스트 (canvas로 올림)
            self.create_text(
                (bx0 + bx1) // 2, (by0 + by1) // 2,
                text=self._text, fill="#07070f",
                font=("", self._font_size, "bold"),
            )

        def configure(self, state=None, text=None, **_):
            if state == "disabled":
                self._disabled  = True
                self._hovering  = False
                self._intensity = 0.0
                self._draw()
            elif state == "normal":
                self._disabled = False
            if text is not None:
                self._text = text
                self._draw()

        def cget(self, key):
            if key == "state":
                return "disabled" if self._disabled else "normal"
            return ""

else:
    class GlowButton(ctk.CTkButton):
        """PIL 미설치 시 단색 iridescent 색 순환 fallback."""
        def __init__(self, parent, text: str, command, btn_height: int = 44, font_size: int = 14):
            super().__init__(
                parent, text=text, command=command,
                font=ctk.CTkFont(size=font_size, weight="bold"),
                height=btn_height, corner_radius=8,
                fg_color=ACCENT, hover_color=ACCENT, text_color="#07070f",
            )
            self._idx      = 0
            self._beat_idx = 0
            self._job      = None
            self.bind("<Enter>", self._start)
            self.bind("<Leave>", self._stop)

        def _start(self, _=None):
            if self._job is None and str(self.cget("state")) == "normal":
                self._tick()

        def _stop(self, _=None):
            if self._job:
                self.after_cancel(self._job)
                self._job = None
            self._idx = 0
            super().configure(fg_color=ACCENT)

        def _tick(self):
            super().configure(fg_color=_SPECTRUM[self._idx % len(_SPECTRUM)])
            interval = _BEATS[self._beat_idx % len(_BEATS)]
            self._idx      += 1
            self._beat_idx += 1
            self._job = self.after(interval, self._tick)

        def configure(self, state=None, **kwargs):
            if state == "disabled":
                self._stop()
            if state is not None:
                kwargs["state"] = state
            if kwargs:
                super().configure(**kwargs)


def _sec(parent, text: str):
    ctk.CTkLabel(
        parent, text=text,
        font=ctk.CTkFont(size=11, weight="bold"),
        text_color=MUTED, anchor="w",
    ).pack(fill="x", padx=2, pady=(12, 4))


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(f"Repeal Checker  ·  기준일 {REFERENCE_DATE}")
        self.geometry("740x880")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self._running   = False
        self._stop_req  = False
        self._xlsx_path = ""
        self._num_min   = 1
        self._num_max   = 1
        self._build_ui()

    # ── UI ───────────────────────────────────────────────────────────────────

    def _build_ui(self):
        hdr = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr, text="Repeal Checker",
            font=ctk.CTkFont(size=17, weight="bold"), text_color=TEXT,
        ).pack(side="left", padx=20)
        ctk.CTkLabel(
            hdr, text=f"기준일 {REFERENCE_DATE}  ·  Gemini + Serper.dev",
            font=ctk.CTkFont(size=11), text_color=MUTED,
        ).pack(side="right", padx=20)
        ctk.CTkFrame(self, height=1, fg_color=BORDER, corner_radius=0).pack(fill="x")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=24, pady=14)

        # ── Gemini API Key ────────────────────────────────────────────────────
        _sec(body, "Gemini API Key")
        g_row = ctk.CTkFrame(body, fg_color="transparent")
        g_row.pack(fill="x")
        self.gemini_entry = ctk.CTkEntry(
            g_row, placeholder_text="AIzaSy...", show="•",
            height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
        )
        self.gemini_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self._show_g = False
        self._gbtn = ctk.CTkButton(
            g_row, text="보기", width=52, height=34, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            border_width=1, border_color=BORDER,
            command=lambda: self._toggle(self.gemini_entry, "_show_g", self._gbtn),
        )
        self._gbtn.pack(side="left")

        # ── Serper API Key ────────────────────────────────────────────────────
        _sec(body, "Serper.dev API Key  (가입 시 2,500건 무료  ·  serper.dev/signup)")
        s_row = ctk.CTkFrame(body, fg_color="transparent")
        s_row.pack(fill="x")
        self.skey_entry = ctk.CTkEntry(
            s_row, placeholder_text="serper.dev 대시보드에서 발급한 API Key",
            show="•", height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
        )
        self.skey_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self._show_s = False
        self._sbtn = ctk.CTkButton(
            s_row, text="보기", width=52, height=34, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            border_width=1, border_color=BORDER,
            command=lambda: self._toggle(self.skey_entry, "_show_s", self._sbtn),
        )
        self._sbtn.pack(side="left")

        # ── 엑셀 파일 ────────────────────────────────────────────────────────
        _sec(body, "엑셀 파일  (ai규제코딩_폐지여부_URL추가3.xlsx 권장)")
        xl_row = ctk.CTkFrame(body, fg_color="transparent")
        xl_row.pack(fill="x")
        self.xlsx_entry = ctk.CTkEntry(
            xl_row, placeholder_text="파일을 선택하세요...",
            height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
        )
        self.xlsx_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(
            xl_row, text="찾아보기", width=80, height=34, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=TEXT,
            border_width=1, border_color=BORDER,
            command=self._pick_xlsx,
        ).pack(side="left")

        self.row_count_lbl = ctk.CTkLabel(
            body, text="", font=ctk.CTkFont(size=11), text_color=MUTED, anchor="w",
        )
        self.row_count_lbl.pack(fill="x", padx=2, pady=(3, 0))

        # ── 분석 범위 ─────────────────────────────────────────────────────────
        _sec(body, "분석 범위  (A열 No. 기준 · 비워두면 전체)")
        range_row = ctk.CTkFrame(body, fg_color="transparent")
        range_row.pack(fill="x")

        ctk.CTkLabel(
            range_row, text="시작", width=36,
            font=ctk.CTkFont(size=12), text_color=MUTED,
        ).pack(side="left")
        self.range_start = ctk.CTkEntry(
            range_row, width=90, height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
            placeholder_text="(전체)",
            justify="center",
        )
        self.range_start.pack(side="left", padx=(4, 0))

        ctk.CTkLabel(
            range_row, text="~", width=24,
            font=ctk.CTkFont(size=14), text_color=MUTED,
        ).pack(side="left")

        self.range_end = ctk.CTkEntry(
            range_row, width=90, height=34, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
            placeholder_text="(전체)",
            justify="center",
        )
        self.range_end.pack(side="left", padx=(0, 12))

        self.range_info_lbl = ctk.CTkLabel(
            range_row, text="",
            font=ctk.CTkFont(size=11), text_color=MUTED,
        )
        self.range_info_lbl.pack(side="left")

        # ── 진행 상태 ────────────────────────────────────────────────────────
        prog_card = ctk.CTkFrame(body, fg_color=CARD, corner_radius=10)
        prog_card.pack(fill="x", pady=(14, 0))

        info = ctk.CTkFrame(prog_card, fg_color="transparent")
        info.pack(fill="x", padx=14, pady=(10, 6))

        self.status_lbl = ctk.CTkLabel(
            info, text="대기 중", font=ctk.CTkFont(size=12), text_color=MUTED, anchor="w",
        )
        self.status_lbl.pack(side="left")

        self.count_lbl = ctk.CTkLabel(
            info, text="", font=ctk.CTkFont(size=12, family="Consolas"), text_color=MUTED,
        )
        self.count_lbl.pack(side="right")

        self.prog_bar = ctk.CTkProgressBar(
            prog_card, height=6, corner_radius=3,
            progress_color=ACCENT, fg_color=SURFACE,
        )
        self.prog_bar.set(0)
        self.prog_bar.pack(fill="x", padx=14, pady=(0, 12))

        # ── 버튼 ─────────────────────────────────────────────────────────────
        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", pady=(12, 0))

        self.run_btn = GlowButton(
            btn_row, text="일괄 분석 시작",
            command=self._on_run,
            btn_height=44, font_size=14,
        )
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.stop_btn = ctk.CTkButton(
            btn_row, text="중단", width=80, height=44, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            border_width=1, border_color=BORDER,
            state="disabled", command=self._on_stop,
        )
        self.stop_btn.pack(side="left")

        # ── 로그 ─────────────────────────────────────────────────────────────
        log_hdr = ctk.CTkFrame(body, fg_color="transparent")
        log_hdr.pack(fill="x", pady=(14, 4))
        ctk.CTkLabel(
            log_hdr, text="로그", font=ctk.CTkFont(size=11, weight="bold"), text_color=MUTED,
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            log_hdr, text="지우기", width=52, height=22, corner_radius=6,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            font=ctk.CTkFont(size=11), command=self._clear_log,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            body,
            font=ctk.CTkFont(size=11, family="Consolas"),
            fg_color=CARD, text_color="#adbac7",
            corner_radius=8, border_width=1, border_color=BORDER,
            state="disabled",
        )
        self.log_box.pack(fill="both", expand=True)

    # ── 헬퍼 ─────────────────────────────────────────────────────────────────

    def _toggle(self, entry, flag: str, btn):
        val = not getattr(self, flag)
        setattr(self, flag, val)
        entry.configure(show="" if val else "•")
        btn.configure(text="숨기기" if val else "보기")

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        def _w():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", f"[{ts}]  {msg}\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _w)

    def _set_status(self, text: str, color: str = MUTED):
        self.after(0, lambda: self.status_lbl.configure(text=text, text_color=color))

    def _set_count(self, done: int, total: int):
        self.after(0, lambda: (
            self.count_lbl.configure(text=f"{done} / {total}"),
            self.prog_bar.set(done / total if total else 0),
        ))

    def _pick_xlsx(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            initialdir=str(Path.home() / "Downloads"),
        )
        if not path:
            return
        try:
            n_min, n_max = get_num_range(path)
            rows = load_rows(path)
            has_url = sum(1 for r in rows if r["source_url"])
            self._xlsx_path = path
            self._num_min   = n_min
            self._num_max   = n_max
            self.xlsx_entry.delete(0, "end")
            self.xlsx_entry.insert(0, path)
            self.row_count_lbl.configure(
                text=f"  → {len(rows)}건  (No. {n_min}~{n_max}  ·  SOURCE_URL 있음: {has_url}건)"
            )
            # 범위 입력창 placeholder 갱신
            self.range_start.configure(placeholder_text=str(n_min))
            self.range_end.configure(placeholder_text=str(n_max))
            self.range_info_lbl.configure(text=f"전체 범위: {n_min} ~ {n_max}")
            self._log(f"파일 로드: {Path(path).name}  ({len(rows)}건, No.{n_min}~{n_max}, URL {has_url}건)")
        except Exception as e:
            messagebox.showerror("오류", f"파일 읽기 실패:\n{e}")

    def _parse_range(self) -> tuple[int | None, int | None]:
        """범위 입력창 파싱. 비어있으면 None 반환."""
        def _parse(s: str) -> int | None:
            s = s.strip()
            return int(s) if s.isdigit() else None
        return _parse(self.range_start.get()), _parse(self.range_end.get())

    def _on_stop(self):
        self._stop_req = True
        self._log("중단 요청 — 현재 건 완료 후 정지합니다.")
        self.stop_btn.configure(state="disabled")

    # ── 실행 ─────────────────────────────────────────────────────────────────

    def _on_run(self):
        gemini_key = self.gemini_entry.get().strip()
        skey       = self.skey_entry.get().strip()
        xlsx_path  = self.xlsx_entry.get().strip()

        if not gemini_key:
            messagebox.showwarning("입력 오류", "Gemini API Key를 입력해주세요.")
            return
        if not skey:
            messagebox.showwarning("입력 오류", "Serper.dev API Key를 입력해주세요.")
            return
        if not xlsx_path or not os.path.isfile(xlsx_path):
            messagebox.showwarning("입력 오류", "엑셀 파일을 선택해주세요.")
            return

        num_start, num_end = self._parse_range()
        if num_start is not None and num_end is not None and num_start > num_end:
            messagebox.showwarning("입력 오류", f"시작 번호({num_start})가 종료 번호({num_end})보다 큽니다.")
            return

        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self._running  = True
        self._stop_req = False
        self.prog_bar.set(0)

        threading.Thread(
            target=self._worker,
            args=(gemini_key, skey, xlsx_path, num_start, num_end),
            daemon=True,
        ).start()

    def _worker(
        self,
        gemini_key: str,
        skey: str,
        xlsx_path: str,
        num_start: int | None,
        num_end: int | None,
    ):
        try:
            genai.configure(api_key=gemini_key)
            model = genai.GenerativeModel(
                model_name="gemini-2.5-flash",
                system_instruction=SYSTEM_PROMPT,
                safety_settings=SAFETY_SETTINGS,
                generation_config=genai.GenerationConfig(
                    temperature=0.1, max_output_tokens=8192,
                ),
            )

            wb = openpyxl.load_workbook(xlsx_path)
            ws = wb.active

            # 헤더 보정 (1행)
            if not ws.cell(1, COL_REPEALED).value:
                ws.cell(1, COL_REPEALED).value = "REPEALED"
            if not ws.cell(1, COL_EVIDENCE).value:
                ws.cell(1, COL_EVIDENCE).value = "EVIDENCE_URL"
            if not ws.cell(1, COL_REASONING).value:
                ws.cell(1, COL_REASONING).value = "REASONING_KR"
            if not ws.cell(1, COL_CONFIDENCE).value:
                ws.cell(1, COL_CONFIDENCE).value = "CONFIDENCE"
            if not ws.cell(1, COL_SNIPPET).value:
                ws.cell(1, COL_SNIPPET).value = "SNIPPET_ONLY"

            rows  = load_rows(xlsx_path, num_start, num_end)
            total = len(rows)
            done  = 0
            errs  = 0

            s = num_start if num_start is not None else self._num_min
            e = num_end   if num_end   is not None else self._num_max
            range_str = f"No.{s}~{e}" if (num_start is not None or num_end is not None) else "전체"
            self._log(f"총 {total}건 분석 시작  ({range_str})")
            self._set_status("분석 중...", ACCENT)

            for item in rows:
                if self._stop_req:
                    self._log("사용자 중단.")
                    break

                r          = item["row"]
                num        = item["num"]
                title      = item["title"]
                nation     = item["nation"]
                state      = item["state"]
                source_url = item["source_url"]
                done      += 1

                self._log(f"[{done}/{total}] No.{num}  {title[:55]}")
                self._set_status(f"[{done}/{total}] No.{num} 분석 중...", ACCENT)
                self._set_count(done - 1, total)

                try:
                    crawled       = []
                    source_method = "search"   # 기본값

                    # ── SOURCE_URL 우선 크롤링 ────────────────────────────────
                    _SKIP_OFFICIAL = (
                        source_url.lower().endswith(".pdf") or
                        "zenodo.org" in source_url or
                        "arxiv.org" in source_url
                    ) if source_url else False

                    if source_url and not _SKIP_OFFICIAL:
                        self._log(f"  [공식URL] {source_url[:70]}")
                        text = crawl_page(source_url)
                        if text and len(text) >= MIN_CONTENT_LEN:
                            crawled       = [{"url": source_url, "snippet": "", "text": text}]
                            source_method = "official"
                            self._log(f"  공식URL 크롤링 성공 ({len(text)}자) — Serper 생략")
                        else:
                            self._log("  공식URL 내용 부족 → Serper fallback")
                    elif _SKIP_OFFICIAL:
                        self._log(f"  [공식URL 건너뜀] PDF/아카이브 URL → Serper 검색")

                    # ── Serper 검색 (fallback 또는 SOURCE_URL 없는 경우) ──────
                    if not crawled:
                        queries   = build_queries(title, nation, state)
                        url_items = collect_urls(skey, queries, self._log)
                        self._log(f"  Serper URL {len(url_items)}개 수집")

                        if not url_items:
                            self._log("  ⚠ 검색 결과 없음 → REPEALED=0 (기본값)")
                            write_result(
                                ws, r, 0,
                                evidence_url="",
                                reasoning_korean="검색 결과가 없어 기본값 0으로 처리",
                                source_method="no_results",
                            )
                            self._set_count(done, total)
                            continue

                        for u in url_items:
                            text = crawl_page(u["url"])
                            crawled.append({**u, "text": text})

                        # 크롤링 결과가 전부 None이면 별도 표시
                        has_content = any(c["text"] for c in crawled)
                        source_method = "search" if has_content else "search_crawl_fail"
                        if not has_content:
                            self._log("  ⚠ 수집된 URL 크롤링 전부 실패 — snippet만으로 분석")

                    # ── Gemini 분석 ───────────────────────────────────────────
                    result    = analyze_repeal(model, title, nation, state, crawled, source_url)
                    repeal    = result.get("repeal", 0)
                    conf      = result.get("confidence", "")
                    evurl     = result.get("evidence_url", "")
                    reasoning = result.get("reasoning_korean", "")

                    write_result(ws, r, repeal, evurl, reasoning, source_method, conf)
                    icon = "🔴" if repeal == 1 else "🟢"
                    self._log(f"  {icon} REPEALED={repeal}  신뢰도={conf}  [{SOURCE_METHOD_LABEL[source_method]}]")
                    if reasoning:
                        self._log(f"  근거: {reasoning[:80]}...")

                except Exception as e:
                    errs += 1
                    self._log(f"  ❌ 오류: {e}")
                    write_result(ws, r, "ERR", str(e)[:100], "", source_method="err")

                self._set_count(done, total)

            # 저장
            stem     = Path(xlsx_path).stem
            ts       = datetime.now().strftime("%y%m%d_%H%M%S")
            s_label  = num_start if num_start is not None else self._num_min
            e_label  = num_end   if num_end   is not None else self._num_max
            out      = Path(xlsx_path).parent / f"[{s_label}-{e_label}]_{stem}_repeal_{ts}.xlsx"
            for r_idx in range(1, ws.max_row + 1):
                ws.row_dimensions[r_idx].height = 15
            wb.save(str(out))
            self._log(f"\n✅ 저장 완료 → {out.name}")
            self._set_status(f"완료  {done}건 처리  (오류 {errs}건)", SUCCESS)
            self.after(0, lambda: messagebox.showinfo(
                "완료",
                f"처리 완료\n\n"
                f"분석 범위: {range_str}\n"
                f"처리 건수: {done} / {total}\n"
                f"오류:      {errs}건\n\n"
                f"저장:\n{out}",
            ))

        except Exception as e:
            self._log(f"치명적 오류: {e}")
            self._set_status("오류 발생", DANGER)

        finally:
            self._running = False
            self.after(0, lambda: (
                self.run_btn.configure(state="normal"),
                self.stop_btn.configure(state="disabled"),
            ))


if __name__ == "__main__":
    app = App()
    app.mainloop()
