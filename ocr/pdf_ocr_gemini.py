# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import os
import fitz  # PyMuPDF
import base64
import time
from datetime import datetime

import google.generativeai as genai
from google.generativeai.types import HarmCategory, HarmBlockThreshold

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# ── 색상 팔레트 ──────────────────────────────────────────────────────────────
BG        = "#0d1117"   # 창 배경
CARD      = "#161b22"   # 카드 배경
SURFACE   = "#21262d"   # 입력창 / 드롭다운
BORDER    = "#30363d"   # 테두리
TEXT      = "#e6edf3"   # 본문
MUTED     = "#8b949e"   # 보조 텍스트
ACCENT    = "#4493f8"   # 포인트 (파랑)
SUCCESS   = "#3fb950"   # 완료 (초록)
WARNING   = "#d29922"   # 경고 (노랑)
DANGER    = "#f85149"   # 오류 (빨강)

MODELS = {
    "gemini-2.5-flash        ·  빠름 / 저비용 / OCR 추천": "gemini-2.5-flash",
    "gemini-2.5-pro          ·  고정확도 / 안정":           "gemini-2.5-pro",
    "gemini-3.1-flash-preview  ·  최신 플래시 (프리뷰)":    "gemini-3.1-flash-preview",
    "gemini-3.1-pro-preview    ·  최신 최고성능 (프리뷰)":  "gemini-3.1-pro-preview",
}

OCR_PROMPT = (
    "이 이미지에 있는 모든 텍스트를 정확하게 추출해줘. "
    "마크다운 서식이나 추가 설명은 생략하고, "
    "문서 본문의 줄바꿈과 구조를 최대한 그대로 유지해서 텍스트만 추출해."
)

SAFETY_SETTINGS = {
    HarmCategory.HARM_CATEGORY_HARASSMENT:        HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_HATE_SPEECH:       HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_NONE,
}


# ── 섹션 라벨 헬퍼 ────────────────────────────────────────────────────────────
def _section_label(parent, text: str):
    ctk.CTkLabel(
        parent, text=text,
        font=ctk.CTkFont(size=11, weight="bold"),
        text_color=MUTED, anchor="w",
    ).pack(fill="x", padx=2, pady=(14, 4))


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("PDF OCR  ·  Gemini")
        self.geometry("660x700")
        self.resizable(False, False)
        self.configure(fg_color=BG)
        self.is_running = False
        self.start_time = None
        self._build_ui()

    # ─── UI ──────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # ── 헤더 ────────────────────────────────────────────────────────────
        hdr = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        ctk.CTkLabel(
            hdr, text="PDF → Text",
            font=ctk.CTkFont(size=18, weight="bold"), text_color=TEXT,
        ).pack(side="left", padx=20, pady=14)

        ctk.CTkLabel(
            hdr, text="Gemini API OCR",
            font=ctk.CTkFont(size=12), text_color=MUTED,
        ).pack(side="right", padx=20)

        # ── 구분선 ──────────────────────────────────────────────────────────
        ctk.CTkFrame(self, height=1, fg_color=BORDER, corner_radius=0).pack(fill="x")

        # ── 본문 ────────────────────────────────────────────────────────────
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=24, pady=16)

        # ── PDF 파일 ────────────────────────────────────────────────────────
        _section_label(body, "PDF 파일")
        file_row = ctk.CTkFrame(body, fg_color="transparent")
        file_row.pack(fill="x")

        self.file_entry = ctk.CTkEntry(
            file_row, placeholder_text="파일을 선택하세요...",
            height=36, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
        )
        self.file_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            file_row, text="찾아보기", width=88, height=36, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=TEXT,
            border_width=1, border_color=BORDER,
            command=self.select_file,
        ).pack(side="left")

        # ── API Key ──────────────────────────────────────────────────────────
        _section_label(body, "Google API Key")
        key_row = ctk.CTkFrame(body, fg_color="transparent")
        key_row.pack(fill="x")

        self.api_entry = ctk.CTkEntry(
            key_row, placeholder_text="AIzaSy...", show="•",
            height=36, corner_radius=8,
            fg_color=SURFACE, border_color=BORDER, text_color=TEXT,
            placeholder_text_color=MUTED,
        )
        self.api_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self._show_key = False
        self.eye_btn = ctk.CTkButton(
            key_row, text="보기", width=58, height=36, corner_radius=8,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            border_width=1, border_color=BORDER,
            command=self._toggle_key,
        )
        self.eye_btn.pack(side="left")

        ctk.CTkLabel(
            body, text="aistudio.google.com/app/apikey",
            font=ctk.CTkFont(size=11), text_color=MUTED, anchor="w",
        ).pack(fill="x", padx=2, pady=(4, 0))

        # ── 모델 선택 ────────────────────────────────────────────────────────
        _section_label(body, "모델")
        self.model_var = ctk.StringVar(value=list(MODELS.keys())[0])
        ctk.CTkOptionMenu(
            body, values=list(MODELS.keys()),
            variable=self.model_var,
            height=36, corner_radius=8,
            fg_color=SURFACE, button_color=BORDER,
            button_hover_color="#3d444d",
            dropdown_fg_color=CARD, dropdown_hover_color=SURFACE,
            text_color=TEXT, dropdown_text_color=TEXT,
        ).pack(fill="x")

        # ── 실행 버튼 ────────────────────────────────────────────────────────
        self.run_btn = ctk.CTkButton(
            body, text="텍스트 추출 시작",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=44, corner_radius=8,
            fg_color=ACCENT, hover_color="#2f81f7",
            text_color="#ffffff",
            command=self.run_ocr,
        )
        self.run_btn.pack(fill="x", pady=(20, 0))

        # ── 진행 상태 ────────────────────────────────────────────────────────
        prog_card = ctk.CTkFrame(body, fg_color=CARD, corner_radius=10)
        prog_card.pack(fill="x", pady=(16, 0))

        info_row = ctk.CTkFrame(prog_card, fg_color="transparent")
        info_row.pack(fill="x", padx=14, pady=(12, 6))

        self.status_label = ctk.CTkLabel(
            info_row, text="준비",
            font=ctk.CTkFont(size=12), text_color=MUTED, anchor="w",
        )
        self.status_label.pack(side="left")

        self.time_label = ctk.CTkLabel(
            info_row, text="",
            font=ctk.CTkFont(size=12, family="Consolas"), text_color=MUTED,
        )
        self.time_label.pack(side="right")

        self.page_label = ctk.CTkLabel(
            info_row, text="",
            font=ctk.CTkFont(size=12), text_color=MUTED,
        )
        self.page_label.pack(side="right", padx=(0, 12))

        self.progress_bar = ctk.CTkProgressBar(
            prog_card, height=6, corner_radius=3,
            progress_color=ACCENT, fg_color=SURFACE,
        )
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", padx=14, pady=(0, 14))

        # ── 로그 ─────────────────────────────────────────────────────────────
        log_hdr = ctk.CTkFrame(body, fg_color="transparent")
        log_hdr.pack(fill="x", pady=(14, 4))

        ctk.CTkLabel(
            log_hdr, text="로그",
            font=ctk.CTkFont(size=11, weight="bold"), text_color=MUTED,
        ).pack(side="left", padx=2)

        ctk.CTkButton(
            log_hdr, text="지우기", width=52, height=22, corner_radius=6,
            fg_color=SURFACE, hover_color=BORDER, text_color=MUTED,
            font=ctk.CTkFont(size=11),
            command=self._clear_log,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            body,
            font=ctk.CTkFont(size=11, family="Consolas"),
            fg_color=CARD, text_color="#adbac7",
            corner_radius=8, border_width=1, border_color=BORDER,
            state="disabled",
        )
        self.log_box.pack(fill="both", expand=True)

    # ─── 헬퍼 ────────────────────────────────────────────────────────────────

    def _toggle_key(self):
        self._show_key = not self._show_key
        self.api_entry.configure(show="" if self._show_key else "•")
        self.eye_btn.configure(text="숨기기" if self._show_key else "보기")

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"[{ts}]  {msg}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if path:
            self.file_entry.delete(0, "end")
            self.file_entry.insert(0, path)
            self.log(f"파일 선택: {os.path.basename(path)}")

    def get_unique_filepath(self, path: str) -> str:
        if not os.path.exists(path):
            return path
        base, ext = os.path.splitext(path)
        count = 1
        while True:
            candidate = f"{base}({count}){ext}"
            if not os.path.exists(candidate):
                return candidate
            count += 1

    def update_timer(self):
        if self.is_running and self.start_time:
            elapsed = int(time.time() - self.start_time)
            h, m, s = elapsed // 3600, (elapsed % 3600) // 60, elapsed % 60
            self.time_label.configure(text=f"{h:02d}:{m:02d}:{s:02d}")
            self.after(1000, self.update_timer)

    def _set_status(self, text: str, color: str = MUTED):
        self.status_label.configure(text=text, text_color=color)

    def _reset_ui(self, status: str, color: str = DANGER):
        self.is_running = False
        self._set_status(status, color)
        self.run_btn.configure(state="normal")

    # ─── OCR 작업 (백그라운드 스레드) ────────────────────────────────────────

    def threaded_ocr(self):
        pdf_path = self.file_entry.get().strip()
        api_key  = self.api_entry.get().strip() or os.environ.get("GOOGLE_API_KEY", "")
        model_id = MODELS[self.model_var.get()]

        if not api_key:
            messagebox.showerror("오류", "Google API 키를 입력해주세요.\n(aistudio.google.com/app/apikey)")
            self._reset_ui("API 키 없음")
            return

        if not os.path.isfile(pdf_path):
            messagebox.showerror("오류", "올바른 PDF 파일을 선택해주세요.")
            self._reset_ui("파일 오류")
            return

        try:
            genai.configure(api_key=api_key)
            model = genai.GenerativeModel(
                model_name=model_id,
                safety_settings=SAFETY_SETTINGS,
                generation_config=genai.GenerationConfig(
                    temperature=0.1,
                    max_output_tokens=8192,
                ),
            )

            self.log(f"모델: {model_id}")
            self.log(f"파일: {os.path.basename(pdf_path)}")
            self._set_status("분석 중...", ACCENT)

            doc = fitz.open(pdf_path)
            total_pages = len(doc)
            self.log(f"총 {total_pages}페이지")

            extracted_text = ""

            for i in range(total_pages):
                page_num = i + 1
                self._set_status(f"페이지 {page_num} / {total_pages}", ACCENT)
                self.page_label.configure(text=f"{page_num} / {total_pages}")
                self.log(f"▶  p.{page_num} 처리 중...")

                page    = doc[i]
                pix     = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
                img_b64 = base64.standard_b64encode(pix.tobytes("png")).decode("utf-8")
                image_part = {"mime_type": "image/png", "data": img_b64}

                while True:
                    try:
                        response = model.generate_content(
                            [{"inline_data": image_part}, OCR_PROMPT]
                        )
                        break
                    except Exception as e:
                        err = str(e).lower()
                        if "429" in err or "quota" in err or "rate" in err:
                            self.log("속도 제한 — 60초 대기 후 재시도...")
                            self._set_status("대기 중...", WARNING)
                            time.sleep(60)
                            self._set_status(f"재시도 중... p.{page_num}", ACCENT)
                        else:
                            raise

                try:
                    page_text = response.text.strip() if response.text else ""
                except ValueError:
                    # response에 유효한 Part가 없음 (SAFETY/MAX_TOKENS/RECITATION 등) —
                    # API 키 문제가 아니라 이 페이지의 응답 자체가 비어있는 것.
                    # finish_reason을 로그에 남겨서 진짜 원인을 알 수 있게 함.
                    try:
                        finish_reason = response.candidates[0].finish_reason
                    except Exception:
                        finish_reason = "알 수 없음"
                    self.log(f"⚠  p.{page_num} 빈 응답 (finish_reason={finish_reason}) — 이 페이지는 건너뜁니다.")
                    page_text = ""

                # 비정상적으로 긴 응답 감지 — 반복/환각 가능성 (실제 페이지 분량을 크게 초과)
                # 자동 판별은 안 하고, 사람이 나중에 검수할 수 있게 표시만 남김
                _ANOMALY_CHARS = 20000
                page_note = ""
                if len(page_text) > _ANOMALY_CHARS:
                    self.log(f"⚠  p.{page_num} 비정상적으로 긴 응답 ({len(page_text):,}자) — 반복/환각 의심, 검수 필요")
                    page_note = f"[⚠ 비정상 길이 의심({len(page_text):,}자) — 검수 필요]\n"

                extracted_text += f"\n--- Page {page_num} ---\n\n{page_note}{page_text}\n\n"
                self.progress_bar.set(page_num / total_pages)
                self.log(f"✓  p.{page_num} 완료  ({len(page_text):,}자)")

            doc.close()

            base_path   = os.path.splitext(pdf_path)[0] + "_OCR_Gemini.txt"
            output_path = self.get_unique_filepath(base_path)
            with open(output_path, "w", encoding="utf-8") as f:
                f.write(extracted_text)

            elapsed = int(time.time() - self.start_time)
            h, m, s = elapsed // 3600, (elapsed % 3600) // 60, elapsed % 60
            time_str = f"{h:02d}:{m:02d}:{s:02d}"

            self.log(f"저장 완료 → {output_path}")
            self._set_status(f"완료  {total_pages}p  [{time_str}]", SUCCESS)
            self.page_label.configure(text="")

            messagebox.showinfo(
                "완료",
                f"변환 완료\n\n"
                f"페이지:  {total_pages}장\n"
                f"시간:    {time_str}\n\n"
                f"저장:\n{output_path}",
            )

        except Exception as e:
            err = str(e)
            err_low = err.lower()
            # 실제 Google 인증 오류 문구만 정밀하게 매칭 (기존 "invalid" 단독 매칭은
            # response.text의 "Invalid operation: ..." 오류까지 인증 실패로 오진했음)
            if any(k in err_low for k in (
                "api key not valid", "api_key_invalid", "unauthenticated",
                "permission_denied", "invalid api key",
            )):
                self.log("API 키 인증 실패")
                messagebox.showerror("인증 오류", "API 키가 유효하지 않습니다.\naistudio.google.com/app/apikey")
                self._reset_ui("인증 실패")
            else:
                self.log(f"오류: {e}")
                messagebox.showerror("오류", f"처리 중 오류:\n{e}")
                self._reset_ui("오류 발생")

        finally:
            self.is_running = False
            self.run_btn.configure(state="normal")

    # ─── 실행 ────────────────────────────────────────────────────────────────

    def run_ocr(self):
        self.run_btn.configure(state="disabled")
        self.is_running  = True
        self.start_time  = time.time()
        self.progress_bar.set(0)
        self.page_label.configure(text="")
        self._clear_log()
        self.update_timer()
        threading.Thread(target=self.threaded_ocr, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
