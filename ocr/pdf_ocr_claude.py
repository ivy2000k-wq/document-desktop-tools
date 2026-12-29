# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import os
import fitz  # PyMuPDF
import anthropic
import base64
import time
from datetime import datetime

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

MODELS = {
    "claude-haiku-4-5  (빠름 · 저비용 · OCR 추천)": "claude-haiku-4-5",
    "claude-sonnet-4-6 (균형 · 고품질)": "claude-sonnet-4-6",
    "claude-opus-4-6   (최고품질 · 고비용)": "claude-opus-4-6",
}

OCR_PROMPT = (
    "이 이미지에 있는 모든 텍스트를 정확하게 추출해줘. "
    "마크다운 서식이나 추가 설명은 생략하고, "
    "문서 본문의 줄바꿈과 구조를 최대한 그대로 유지해서 텍스트만 추출해."
)


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("PDF → Text  |  Claude API OCR")
        self.geometry("720x660")
        self.resizable(False, False)
        self._build_ui()
        self.is_running = False
        self.start_time = None

    # ─── UI Build ────────────────────────────────────────────────────────────

    def _build_ui(self):
        # ── Header ──────────────────────────────────────────────────────────
        header = ctk.CTkFrame(self, fg_color="#0f172a", corner_radius=0, height=64)
        header.pack(fill="x")
        header.pack_propagate(False)

        ctk.CTkLabel(
            header, text="  PDF → Text Extractor",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color="#f1f5f9",
        ).pack(side="left", padx=16, pady=14)

        ctk.CTkLabel(
            header, text="Powered by Claude API  ",
            font=ctk.CTkFont(size=12),
            text_color="#475569",
        ).pack(side="right", padx=16)

        # ── Main content ─────────────────────────────────────────────────────
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=18, pady=14)

        # PDF file row
        file_card = ctk.CTkFrame(content, corner_radius=10, fg_color="#1e293b")
        file_card.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            file_card, text="PDF 파일",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#94a3b8", width=100, anchor="w",
        ).grid(row=0, column=0, padx=(16, 0), pady=14, sticky="w")

        self.file_entry = ctk.CTkEntry(
            file_card, width=430, placeholder_text="PDF 파일을 선택하세요...",
            fg_color="#0f172a", border_color="#334155",
        )
        self.file_entry.grid(row=0, column=1, padx=(8, 8), pady=14)

        ctk.CTkButton(
            file_card, text="찾아보기", width=90,
            fg_color="#334155", hover_color="#475569",
            command=self.select_file,
        ).grid(row=0, column=2, padx=(0, 14), pady=14)

        # API key row
        api_card = ctk.CTkFrame(content, corner_radius=10, fg_color="#1e293b")
        api_card.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            api_card, text="API Key",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#94a3b8", width=100, anchor="w",
        ).grid(row=0, column=0, padx=(16, 0), pady=(14, 4), sticky="w")

        self.api_entry = ctk.CTkEntry(
            api_card, width=430, placeholder_text="sk-ant-...", show="*",
            fg_color="#0f172a", border_color="#334155",
        )
        self.api_entry.grid(row=0, column=1, padx=(8, 8), pady=(14, 4))

        ctk.CTkLabel(
            api_card,
            text="console.anthropic.com/settings/keys 에서 발급",
            font=ctk.CTkFont(size=11), text_color="#475569",
        ).grid(row=1, column=1, sticky="w", padx=(8, 0), pady=(0, 12))

        # Model selector row
        model_card = ctk.CTkFrame(content, corner_radius=10, fg_color="#1e293b")
        model_card.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            model_card, text="모델 선택",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#94a3b8", width=100, anchor="w",
        ).pack(side="left", padx=(16, 0), pady=12)

        self.model_var = ctk.StringVar(value=list(MODELS.keys())[0])
        ctk.CTkOptionMenu(
            model_card, values=list(MODELS.keys()),
            variable=self.model_var, width=440,
            fg_color="#0f172a", button_color="#334155",
            button_hover_color="#475569", dropdown_fg_color="#1e293b",
        ).pack(side="left", padx=(8, 14), pady=12)

        # Run button
        self.run_btn = ctk.CTkButton(
            content, text="⬥  텍스트 추출 시작",
            font=ctk.CTkFont(size=15, weight="bold"),
            height=46, corner_radius=10,
            fg_color="#2563eb", hover_color="#1d4ed8",
            command=self.run_ocr,
        )
        self.run_btn.pack(fill="x", pady=(2, 8))

        # ── Progress card ────────────────────────────────────────────────────
        prog_card = ctk.CTkFrame(content, corner_radius=10, fg_color="#1e293b")
        prog_card.pack(fill="x", pady=(0, 8))

        top = ctk.CTkFrame(prog_card, fg_color="transparent")
        top.pack(fill="x", padx=14, pady=(12, 6))

        self.status_label = ctk.CTkLabel(
            top, text="준비 완료",
            font=ctk.CTkFont(size=13), text_color="#64748b",
        )
        self.status_label.pack(side="left")

        self.time_label = ctk.CTkLabel(
            top, text="",
            font=ctk.CTkFont(size=12, family="Courier New"),
            text_color="#475569",
        )
        self.time_label.pack(side="right")

        self.page_label = ctk.CTkLabel(
            top, text="",
            font=ctk.CTkFont(size=12), text_color="#64748b",
        )
        self.page_label.pack(side="right", padx=(0, 16))

        self.progress_bar = ctk.CTkProgressBar(
            prog_card, height=10, corner_radius=5,
            progress_color="#2563eb", fg_color="#0f172a",
        )
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", padx=14, pady=(0, 14))

        # ── Log area ─────────────────────────────────────────────────────────
        log_card = ctk.CTkFrame(content, corner_radius=10, fg_color="#1e293b")
        log_card.pack(fill="both", expand=True)

        ctk.CTkLabel(
            log_card, text="처리 로그",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#475569",
        ).pack(anchor="w", padx=14, pady=(10, 4))

        self.log_box = ctk.CTkTextbox(
            log_card, height=150,
            font=ctk.CTkFont(size=12, family="Courier New"),
            fg_color="#0f172a", text_color="#94a3b8",
            border_color="#1e293b",
            state="disabled",
        )
        self.log_box.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    # ─── Helpers ─────────────────────────────────────────────────────────────

    def log(self, msg: str, color: str | None = None):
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

    def _set_status(self, text: str, color: str = "#94a3b8"):
        self.status_label.configure(text=text, text_color=color)

    def _reset_ui(self, status: str, color: str = "#ef4444"):
        self.is_running = False
        self._set_status(status, color)
        self.run_btn.configure(state="normal")

    # ─── OCR worker (background thread) ──────────────────────────────────────

    def threaded_ocr(self):
        pdf_path = self.file_entry.get().strip()
        api_key = self.api_entry.get().strip() or os.environ.get("ANTHROPIC_API_KEY", "")
        model_id = MODELS[self.model_var.get()]

        # ── Validation ───────────────────────────────────────────────────────
        if not api_key:
            messagebox.showerror("오류", "Anthropic API 키를 입력해주세요.\n(console.anthropic.com/settings/keys)")
            self._reset_ui("❌  API 키 없음")
            return

        if not os.path.isfile(pdf_path):
            messagebox.showerror("오류", "올바른 PDF 파일을 선택해주세요.")
            self._reset_ui("❌  파일 오류")
            return

        # ── Process ──────────────────────────────────────────────────────────
        try:
            client = anthropic.Anthropic(api_key=api_key)
            self.log(f"모델: {model_id}")
            self.log(f"파일: {os.path.basename(pdf_path)}")
            self._set_status("PDF 분석 중...", "#3b82f6")

            doc = fitz.open(pdf_path)
            total_pages = len(doc)
            self.log(f"총 {total_pages}페이지 감지됨")

            extracted_text = ""

            for i in range(total_pages):
                page_num = i + 1

                # Update UI
                self._set_status(f"페이지 추출 중... ({page_num}/{total_pages})", "#3b82f6")
                self.page_label.configure(text=f"{page_num} / {total_pages}")
                self.log(f"▶  페이지 {page_num}/{total_pages} 처리 중...")

                # Render page → PNG bytes → base64
                page = doc[i]
                pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
                img_b64 = base64.standard_b64encode(pix.tobytes("png")).decode("utf-8")

                # Call Claude with rate-limit auto-retry
                while True:
                    try:
                        response = client.messages.create(
                            model=model_id,
                            max_tokens=4096,
                            messages=[{
                                "role": "user",
                                "content": [
                                    {
                                        "type": "image",
                                        "source": {
                                            "type": "base64",
                                            "media_type": "image/png",
                                            "data": img_b64,
                                        },
                                    },
                                    {"type": "text", "text": OCR_PROMPT},
                                ],
                            }],
                        )
                        break  # success

                    except anthropic.RateLimitError:
                        self.log("⏳  속도 제한 도달 — 60초 대기 후 재시도...")
                        self._set_status(f"속도 제한 대기 중... ({page_num}페이지)", "#f59e0b")
                        time.sleep(60)
                        self._set_status(f"재시도 중... ({page_num}/{total_pages})", "#3b82f6")

                page_text = response.content[0].text if response.content else ""
                extracted_text += f"\n--- Page {page_num} ---\n\n{page_text}\n\n"

                self.progress_bar.set(page_num / total_pages)
                self.log(f"✓  페이지 {page_num} 완료  ({len(page_text):,}자)")

            doc.close()

            # ── Save output ───────────────────────────────────────────────────
            base_path = os.path.splitext(pdf_path)[0] + "_OCR_Claude.txt"
            output_path = self.get_unique_filepath(base_path)

            with open(output_path, "w", encoding="utf-8") as f:
                f.write(extracted_text)

            elapsed = int(time.time() - self.start_time)
            h, m, s = elapsed // 3600, (elapsed % 3600) // 60, elapsed % 60
            time_str = f"{h:02d}:{m:02d}:{s:02d}"

            self.log(f"✅  완료! → {output_path}")
            self._set_status(f"✅  완료! ({total_pages}페이지)  [{time_str}]", "#10b981")
            self.page_label.configure(text="")

            messagebox.showinfo(
                "완료",
                f"변환 완료!\n"
                f"처리 페이지: {total_pages}장\n"
                f"소요 시간:  {time_str}\n\n"
                f"저장 위치:\n{output_path}",
            )

        except anthropic.AuthenticationError:
            self.log("❌  API 키 인증 실패")
            messagebox.showerror("인증 오류", "API 키가 유효하지 않습니다.\nconsole.anthropic.com/settings/keys 에서 확인하세요.")
            self._reset_ui("❌  인증 실패")

        except Exception as e:
            self.log(f"❌  오류: {e}")
            messagebox.showerror("오류", f"처리 중 오류 발생:\n{e}")
            self._reset_ui("❌  오류 발생")

        finally:
            self.is_running = False
            self.run_btn.configure(state="normal")

    # ─── Entry point ──────────────────────────────────────────────────────────

    def run_ocr(self):
        self.run_btn.configure(state="disabled")
        self.is_running = True
        self.start_time = time.time()
        self.progress_bar.set(0)
        self.page_label.configure(text="")

        # Clear log
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

        self.update_timer()
        threading.Thread(target=self.threaded_ocr, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
