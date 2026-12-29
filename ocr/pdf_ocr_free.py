# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import os
import fitz
import time
from datetime import datetime

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    _DND_AVAILABLE = True
except Exception:
    _DND_AVAILABLE = False

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

BG       = "#09090b"
CARD_BG  = "#18181b"
S2       = "#27272a"
BORDER   = "#3f3f46"
ACCENT   = "#7c3aed"
ACCHT    = "#6d28d9"
ACCTXT   = "#c4b5fd"
PRI      = "#fafafa"
SEC      = "#a1a1aa"
DIM      = "#52525b"
OK       = "#4ade80"
WARN     = "#fbbf24"
ERR      = "#f87171"

MAX_FILES = 50

ENGINE_LABELS = ["PyMuPDF", "EasyOCR"]
ENGINE_MAP    = {"PyMuPDF": "pymupdf", "EasyOCR": "easyocr"}
ENGINE_HINTS  = {
    "PyMuPDF": "⚡ 텍스트 레이어가 있는 PDF 전용. 즉시 추출되며 원본 텍스트를 손실 없이 가져옵니다.",
    "EasyOCR": "📸 스캔된 이미지 기반 PDF용 (한글/영문 인식). 첫 실행 시 AI 모델(~200MB)이 다운로드됩니다.",
}

# DnD 지원 시 CTk + DnDWrapper 다중 상속, 미지원 시 CTk 단독
if _DND_AVAILABLE:
    _AppBase = type("_AppBase", (ctk.CTk, TkinterDnD.DnDWrapper), {})
else:
    _AppBase = ctk.CTk


class App(_AppBase):
    def __init__(self):
        super().__init__()
        if _DND_AVAILABLE:
            self.TkdndVersion = TkinterDnD._require(self)
        self.title("PDF OCR Pro")
        self.geometry("760x860")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self.is_running       = False
        self.start_time       = None
        self._ocr_reader      = None
        self.last_output_file = None
        self.pdf_queue        = []
        self._build_ui()

    # ── UI ───────────────────────────────────────────────────────────────────

    def _build_ui(self):
        self._header()
        body = ctk.CTkScrollableFrame(self, fg_color="transparent", bg_color="transparent")
        body.pack(fill="both", expand=True, padx=20, pady=10)
        self._section_file(body)
        self._section_engine(body)
        self._section_actions(body)
        self._section_progress_log(body)

    def _create_card(self, parent, title, icon=""):
        card = ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=12, border_width=1, border_color=BORDER)
        card.pack(fill="x", pady=10, padx=5)
        header = ctk.CTkFrame(card, fg_color="transparent")
        header.pack(fill="x", padx=16, pady=(16, 8))
        ctk.CTkLabel(
            header, text=f"{icon}  {title}",
            font=ctk.CTkFont(size=14, weight="bold"), text_color=PRI,
        ).pack(side="left")
        content = ctk.CTkFrame(card, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        return card, header, content

    def _header(self):
        h = ctk.CTkFrame(self, fg_color=BG, corner_radius=0, height=60)
        h.pack(fill="x", pady=(10, 0))
        h.pack_propagate(False)
        ctk.CTkLabel(
            h, text="📄 PDF OCR",
            font=ctk.CTkFont(size=22, weight="bold"), text_color=PRI,
        ).pack(side="left", padx=28)
        pill = ctk.CTkFrame(h, fg_color=S2, corner_radius=99)
        pill.pack(side="right", padx=28, pady=14)
        ctk.CTkLabel(
            pill, text="로컬 · 무료버전",
            font=ctk.CTkFont(size=11, weight="bold"), text_color=SEC,
        ).pack(padx=16, pady=4)

    # ── 파일 섹션 ─────────────────────────────────────────────────────────────

    def _section_file(self, parent):
        _, header, content = self._create_card(parent, "파일 선택", "📂")

        self.count_lbl = ctk.CTkLabel(
            header, text=f"0 / {MAX_FILES}",
            font=ctk.CTkFont(size=13, weight="bold"), text_color=DIM,
        )
        self.count_lbl.pack(side="right")

        # 드롭 존
        self.drop_zone = ctk.CTkFrame(
            content, fg_color=BG, corner_radius=10,
            border_width=2, border_color=BORDER, height=70,
        )
        self.drop_zone.pack(fill="x", pady=(8, 8))
        self.drop_zone.pack_propagate(False)
        drop_lbl = ctk.CTkLabel(
            self.drop_zone,
            text="⬇  여기에 PDF 파일을 끌어다 놓으세요  (최대 50개)",
            font=ctk.CTkFont(size=13), text_color=DIM,
        )
        drop_lbl.place(relx=0.5, rely=0.5, anchor="center")

        if _DND_AVAILABLE:
            for widget in (self.drop_zone, drop_lbl):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)

        # 파일 목록
        self.file_list_frame = ctk.CTkScrollableFrame(
            content, fg_color=BG, corner_radius=8,
            border_width=1, border_color=BORDER, height=120,
        )
        self.file_list_frame.pack(fill="x", pady=(0, 8))

        # 버튼 row
        btn_row = ctk.CTkFrame(content, fg_color="transparent")
        btn_row.pack(fill="x")
        ctk.CTkButton(
            btn_row, text="+ 파일 추가",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38, corner_radius=8,
            fg_color=ACCENT, hover_color=ACCHT, text_color=PRI,
            command=self.select_files,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            btn_row, text="목록 초기화",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38, corner_radius=8,
            fg_color=BG, border_width=1, border_color=BORDER,
            hover_color=S2, text_color=SEC,
            command=self.clear_queue,
        ).pack(side="left")

        self._refresh_file_list()

    def _on_drop(self, event):
        import re
        raw   = event.data.strip()
        paths = re.findall(r"\{([^}]+)\}", raw)
        paths += re.sub(r"\{[^}]+\}", "", raw).split()
        pdfs  = [p for p in paths if p.lower().endswith(".pdf") and os.path.isfile(p)]
        self._add_files(pdfs)

    def select_files(self):
        paths = filedialog.askopenfilenames(filetypes=[("PDF 문서", "*.pdf")])
        if paths:
            self._add_files(list(paths))

    def _add_files(self, paths: list):
        added = 0
        for p in paths:
            if p in self.pdf_queue:
                continue
            if len(self.pdf_queue) >= MAX_FILES:
                self.log(f"⚠ 최대 {MAX_FILES}개 초과 — 나머지 무시됨")
                break
            self.pdf_queue.append(p)
            added += 1
        if added:
            self._refresh_file_list()
            self.log(f"{added}개 파일 추가 (현재 {len(self.pdf_queue)}개)")

    def _refresh_file_list(self):
        for w in self.file_list_frame.winfo_children():
            w.destroy()
        if not self.pdf_queue:
            ctk.CTkLabel(
                self.file_list_frame, text="추가된 파일이 없습니다.",
                font=ctk.CTkFont(size=12), text_color=DIM,
            ).pack(pady=10)
        else:
            for idx, path in enumerate(self.pdf_queue):
                row = ctk.CTkFrame(self.file_list_frame, fg_color="transparent")
                row.pack(fill="x", pady=1)
                ctk.CTkLabel(
                    row, text=f"{idx+1:02d}.  {os.path.basename(path)}",
                    font=ctk.CTkFont(size=12), text_color=SEC, anchor="w",
                ).pack(side="left", fill="x", expand=True)
                ctk.CTkButton(
                    row, text="✕",
                    font=ctk.CTkFont(size=11), width=26, height=22,
                    corner_radius=4, fg_color=BG, hover_color=S2,
                    border_width=1, border_color=BORDER, text_color=DIM,
                    command=lambda p=path: self._remove_file(p),
                ).pack(side="right")

        count = len(self.pdf_queue)
        color = WARN if count >= MAX_FILES else (OK if count > 0 else DIM)
        self.count_lbl.configure(text=f"{count} / {MAX_FILES}", text_color=color)
        if hasattr(self, "open_file_btn"):
            self._disable_action_btns()

    def _remove_file(self, path: str):
        if path in self.pdf_queue:
            self.pdf_queue.remove(path)
            self._refresh_file_list()

    def clear_queue(self):
        self.pdf_queue.clear()
        self._refresh_file_list()
        self.log("파일 목록 초기화됨")

    # ── 엔진 섹션 ─────────────────────────────────────────────────────────────

    def _section_engine(self, parent):
        _, _, content = self._create_card(parent, "엔진 설정", "⚙️")
        self.engine_seg = ctk.CTkSegmentedButton(
            content, values=ENGINE_LABELS,
            font=ctk.CTkFont(size=13, weight="bold"),
            height=40, corner_radius=8, fg_color=BG,
            selected_color=ACCENT, selected_hover_color=ACCHT,
            unselected_color=BG, unselected_hover_color=S2,
            text_color=PRI, text_color_disabled=DIM,
            border_width=1, command=self._on_engine_change,
        )
        self.engine_seg.set("PyMuPDF")
        self.engine_seg.pack(fill="x", pady=(8, 12))
        hint_box = ctk.CTkFrame(content, fg_color=BG, corner_radius=6, border_color=BORDER, border_width=1)
        hint_box.pack(fill="x")
        self.hint_label = ctk.CTkLabel(
            hint_box, text=ENGINE_HINTS["PyMuPDF"],
            font=ctk.CTkFont(size=12), text_color=SEC,
            wraplength=640, justify="left",
        )
        self.hint_label.pack(anchor="w", padx=12, pady=10)

    # ── 실행 섹션 ─────────────────────────────────────────────────────────────

    def _section_actions(self, parent):
        _, _, content = self._create_card(parent, "실행 및 결과", "🚀")
        row = ctk.CTkFrame(content, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        self.run_btn = ctk.CTkButton(
            row, text="텍스트 추출 시작",
            font=ctk.CTkFont(size=15, weight="bold"),
            height=50, corner_radius=8,
            fg_color=ACCENT, hover_color=ACCHT, text_color=PRI,
            command=self.run_ocr,
        )
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.open_file_btn = ctk.CTkButton(
            row, text="📄 결과 열기",
            font=ctk.CTkFont(size=13, weight="bold"),
            width=110, height=50, corner_radius=8,
            fg_color=BG, border_color=BORDER, border_width=1,
            text_color=DIM, state="disabled",
            command=self.open_result_file,
        )
        self.open_file_btn.pack(side="left", padx=(0, 10))
        self.open_dir_btn = ctk.CTkButton(
            row, text="📁 폴더 열기",
            font=ctk.CTkFont(size=13, weight="bold"),
            width=110, height=50, corner_radius=8,
            fg_color=BG, border_color=BORDER, border_width=1,
            text_color=DIM, state="disabled",
            command=self.open_result_folder,
        )
        self.open_dir_btn.pack(side="left")

    # ── 진행 섹션 ─────────────────────────────────────────────────────────────

    def _section_progress_log(self, parent):
        _, header, content = self._create_card(parent, "진행 상황", "📈")
        ctk.CTkButton(
            header, text="로그 지우기",
            font=ctk.CTkFont(size=11),
            width=70, height=24, corner_radius=6,
            fg_color=BG, hover_color=S2,
            border_width=1, border_color=BORDER, text_color=SEC,
            command=self._clear_log,
        ).pack(side="right")
        p_row = ctk.CTkFrame(content, fg_color="transparent")
        p_row.pack(fill="x", pady=(0, 12))
        self.status_lbl = ctk.CTkLabel(
            p_row, text="대기 중...",
            font=ctk.CTkFont(size=13, weight="bold"), text_color=DIM,
        )
        self.status_lbl.pack(side="left")
        self.time_lbl = ctk.CTkLabel(
            p_row, text="00:00:00",
            font=ctk.CTkFont(size=13, family="Courier New", weight="bold"), text_color=DIM,
        )
        self.time_lbl.pack(side="right")
        self.page_lbl = ctk.CTkLabel(
            p_row, text="- / -",
            font=ctk.CTkFont(size=13, weight="bold"), text_color=SEC,
        )
        self.page_lbl.pack(side="right", padx=(0, 20))
        self.pbar = ctk.CTkProgressBar(
            content, height=8, corner_radius=99,
            progress_color=ACCENT, fg_color=BG,
        )
        self.pbar.set(0)
        self.pbar.pack(fill="x", pady=(0, 16))
        self.log_box = ctk.CTkTextbox(
            content,
            font=ctk.CTkFont(size=12, family="Courier New"),
            fg_color=BG, text_color=SEC,
            border_width=1, border_color=BORDER,
            corner_radius=8, height=180, state="disabled",
        )
        self.log_box.pack(fill="both", expand=True)

    # ── 헬퍼 ─────────────────────────────────────────────────────────────────

    def _on_engine_change(self, value):
        self.hint_label.configure(text=ENGINE_HINTS[value])

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"[{ts}] {msg}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def get_unique_path(self, path: str) -> str:
        if not os.path.exists(path):
            return path
        base, ext = os.path.splitext(path)
        i = 1
        while os.path.exists(f"{base}({i}){ext}"):
            i += 1
        return f"{base}({i}){ext}"

    def _tick(self):
        if not self.is_running:
            return
        e = int(time.time() - self.start_time)
        self.time_lbl.configure(text=f"{e//3600:02d}:{(e%3600)//60:02d}:{e%60:02d}")
        self.after(1000, self._tick)

    def _set_status(self, text: str, color: str = SEC):
        self.status_lbl.configure(text=text, text_color=color)

    def _enable_action_btns(self):
        self.open_file_btn.configure(state="normal", text_color=PRI, fg_color=S2, hover_color=BORDER)
        self.open_dir_btn.configure(state="normal", text_color=PRI, fg_color=S2, hover_color=BORDER)

    def _disable_action_btns(self):
        self.last_output_file = None
        self.open_file_btn.configure(state="disabled", text_color=DIM, fg_color=BG)
        self.open_dir_btn.configure(state="disabled", text_color=DIM, fg_color=BG)

    def open_result_file(self):
        if self.last_output_file and os.path.exists(self.last_output_file):
            try:
                os.startfile(self.last_output_file)
            except Exception as e:
                self.log(f"파일 열기 실패: {e}")

    def open_result_folder(self):
        if self.last_output_file and os.path.exists(self.last_output_file):
            try:
                os.startfile(os.path.dirname(self.last_output_file))
            except Exception as e:
                self.log(f"폴더 열기 실패: {e}")

    # ── OCR ──────────────────────────────────────────────────────────────────

    def _ocr_page(self, doc, i: int, engine: str) -> str:
        if engine == "pymupdf":
            return doc[i].get_text()
        import numpy as np
        if self._ocr_reader is None:
            self._set_status("AI 모델 로딩 중...", WARN)
            self.log("EasyOCR 모델 대기 중 (최초 실행 시 다운로드 필요)...")
            import easyocr
            self._ocr_reader = easyocr.Reader(["ko", "en"], gpu=False)
            self.log("모델 로딩 완료!")
        pix = doc[i].get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        if pix.n == 4:
            img = img[:, :, :3]
        return "\n".join(self._ocr_reader.readtext(img, detail=0, paragraph=True))

    # ── 워커 (배치) ───────────────────────────────────────────────────────────

    def _worker(self):
        queue       = list(self.pdf_queue)
        eng         = ENGINE_MAP[self.engine_seg.get()]
        total_files = len(queue)

        self.log(f"총 {total_files}개 파일 처리 시작 / 엔진: {eng.upper()}")
        success = 0

        for file_idx, pdf in enumerate(queue):
            if not self.is_running:
                break
            fname = os.path.basename(pdf)
            self._set_status(f"파일 {file_idx+1}/{total_files}: {fname}", ACCTXT)
            self.log(f"▶ [{file_idx+1}/{total_files}] {fname}")

            try:
                doc         = fitz.open(pdf)
                total_pages = len(doc)
                pages       = []

                for i in range(total_pages):
                    if not self.is_running:
                        break
                    n = i + 1
                    self.page_lbl.configure(text=f"페이지 {n} / {total_pages}")
                    self.pbar.set((file_idx + n / total_pages) / total_files)
                    pages.append(self._ocr_page(doc, i, eng))

                if eng == "pymupdf" and sum(len(t) for t in pages) < total_pages * 10:
                    self.log("  ⚠ 텍스트 레이어 희박 — 스캔본이면 EasyOCR 권장")

                doc.close()

                body = "".join(
                    f"\n──────────────────────────────────────────────────\n[ Page {i+1} ]\n──────────────────────────────────────────────────\n\n{t}\n\n"
                    for i, t in enumerate(pages)
                )
                sfx = "_PyMuPDF.txt" if eng == "pymupdf" else "_EasyOCR.txt"
                out = self.get_unique_path(os.path.splitext(pdf)[0] + sfx)
                with open(out, "w", encoding="utf-8") as f:
                    f.write(body)

                self.last_output_file = out
                self.log(f"  ✅ 저장: {os.path.basename(out)}")
                success += 1

            except ImportError as e:
                self.log(f"  ❌ 라이브러리 누락: {e}")
            except Exception as e:
                self.log(f"  ❌ 오류: {fname} — {e}")

        elapsed = int(time.time() - self.start_time)
        ts = f"{elapsed//3600:02d}:{(elapsed%3600)//60:02d}:{elapsed%60:02d}"

        if self.is_running:
            self.pbar.set(1.0)
            self._set_status(f"완료 ({success}/{total_files}개)", OK)
            self.page_lbl.configure(text=f"소요: {ts}")
            self.log(f"✅ 전체 완료: {success}/{total_files}개 성공 / {ts}")
            if success > 0:
                self._enable_action_btns()
            messagebox.showinfo("완료", f"{success}/{total_files}개 파일 변환 완료\n소요 시간: {ts}")
        else:
            self._set_status("중단됨", WARN)
            self.log("⚠ 사용자 중단")

        self.is_running = False
        self.run_btn.configure(state="normal", text="텍스트 추출 시작")

    def run_ocr(self):
        if not self.pdf_queue:
            messagebox.showwarning("안내", "먼저 변환할 PDF 파일을 추가해주세요.")
            return
        self.run_btn.configure(state="disabled", text="처리 중...")
        self.is_running = True
        self.start_time = time.time()
        self.pbar.set(0)
        self.page_lbl.configure(text="계산 중...")
        self._clear_log()
        self._tick()
        threading.Thread(target=self._worker, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
