# [공개판] 보안 마스킹: 가리거나 대체한 항목은 예시 주소.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
서버 시간 동기화 도구
1단계: 세션 웜업 (브라우저 헤더로 GET)
2단계: 서버 시간 측정 + RTT/2 보정 → 실시간 시계 (0.01초 단위)
"""

import threading
import time
from email.utils import parsedate_to_datetime

import customtkinter as ctk
import requests

_BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8",
}


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("서버 시간 동기화")
        self.geometry("500x560")
        self.resizable(False, False)

        self._session = requests.Session()
        self._session.headers.update(_BROWSER_HEADERS)
        self._offset_sec: float | None = None
        self._clock_running = False

        self._build_ui()

    def _build_ui(self):
        # ── URL 입력 ──────────────────────────────────────────────
        ctk.CTkLabel(self, text="URL", font=ctk.CTkFont(size=12)).pack(
            anchor="w", padx=20, pady=(18, 2))
        self._url_entry = ctk.CTkEntry(self, width=460, height=36,
                                       placeholder_text="https://example.com")
        self._url_entry.pack(padx=20)

        # ── 버튼 ──────────────────────────────────────────────────
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(fill="x", padx=20, pady=10)
        self._btn1 = ctk.CTkButton(btn_frame, text="1단계  사이트 연결", height=36,
                                   command=self._run_step1)
        self._btn1.pack(side="left", expand=True, fill="x", padx=(0, 6))
        self._btn2 = ctk.CTkButton(btn_frame, text="2단계  시간 동기화", height=36,
                                   state="disabled", fg_color="#1f6aa5",
                                   command=self._run_step2)
        self._btn2.pack(side="left", expand=True, fill="x")

        # ── 시계 카드 ─────────────────────────────────────────────
        card = ctk.CTkFrame(self, corner_radius=14)
        card.pack(fill="x", padx=20, pady=(4, 0))

        _cf = ctk.CTkFont(family="Consolas", size=52, weight="bold")
        _cs = ctk.CTkFont(family="Consolas", size=52)  # 구분자용 (얇게)
        clock_row = ctk.CTkFrame(card, fg_color="transparent")
        clock_row.pack(pady=(18, 4))

        self._lbl_h  = ctk.CTkLabel(clock_row, text="--", font=_cf, text_color="#4fc3f7", width=72)
        self._lbl_c1 = ctk.CTkLabel(clock_row, text=":", font=_cs, text_color="#4fc3f7", width=16)
        self._lbl_m  = ctk.CTkLabel(clock_row, text="--", font=_cf, text_color="#4fc3f7", width=72)
        self._lbl_c2 = ctk.CTkLabel(clock_row, text=":", font=_cs, text_color="#4fc3f7", width=16)
        self._lbl_s  = ctk.CTkLabel(clock_row, text="--", font=_cf, text_color="#4fc3f7", width=72)
        self._lbl_c3 = ctk.CTkLabel(clock_row, text=".", font=_cs, text_color="#4fc3f7", width=12)
        self._lbl_cs = ctk.CTkLabel(clock_row, text="--", font=_cf, text_color="#4fc3f7", width=56)
        for w in (self._lbl_h, self._lbl_c1, self._lbl_m, self._lbl_c2,
                  self._lbl_s, self._lbl_c3, self._lbl_cs):
            w.pack(side="left")

        self._offset_label = ctk.CTkLabel(
            card, text="동기화 전",
            font=ctk.CTkFont(size=12), text_color="gray")
        self._offset_label.pack(pady=(0, 14))

        # ── 로그 ──────────────────────────────────────────────────
        ctk.CTkLabel(self, text="로그", font=ctk.CTkFont(size=12)).pack(
            anchor="w", padx=20, pady=(12, 2))
        self._log_box = ctk.CTkTextbox(self, width=460, height=190,
                                       font=ctk.CTkFont(family="Consolas", size=11),
                                       state="disabled")
        self._log_box.pack(padx=20, pady=(0, 16))

    # ── 공통 ──────────────────────────────────────────────────────

    def _log(self, msg: str):
        self._log_box.configure(state="normal")
        self._log_box.insert("end", msg + "\n")
        self._log_box.see("end")
        self._log_box.configure(state="disabled")

    def _get_url(self) -> str | None:
        url = self._url_entry.get().strip()
        if not url:
            self._log("⚠  URL을 입력해 주세요.")
            return None
        return url

    # ── 1단계 ─────────────────────────────────────────────────────

    def _run_step1(self):
        url = self._get_url()
        if not url:
            return
        self._btn1.configure(state="disabled", text="연결 중…")
        threading.Thread(target=self._step1_worker, args=(url,), daemon=True).start()

    def _step1_worker(self, url: str):
        self._log(f"\n▶ 1단계  GET {url}")
        try:
            t1 = time.perf_counter()
            resp = self._session.get(url, timeout=10, allow_redirects=True)
            rtt = (time.perf_counter() - t1) * 1000

            self._log(f"   상태: {resp.status_code}   RTT: {rtt:.0f} ms")
            self._log(f"   최종 URL: {resp.url}")
            for key in ("Server", "Date", "Content-Type"):
                if val := resp.headers.get(key):
                    self._log(f"   {key}: {val[:72]}")
            cookies = len(self._session.cookies)
            self._log(f"   쿠키 {cookies}개 저장됨")
            self._log("   ✓ 완료 — 2단계를 진행하세요.")
            self.after(0, lambda: self._btn2.configure(state="normal"))
        except Exception as e:
            self._log(f"   ✗ {e}")
        finally:
            self.after(0, lambda: self._btn1.configure(
                state="normal", text="1단계  사이트 연결"))

    # ── 2단계 ─────────────────────────────────────────────────────

    def _run_step2(self):
        url = self._get_url()
        if not url:
            return
        self._btn2.configure(state="disabled", text="측정 중…")
        threading.Thread(target=self._step2_worker, args=(url,), daemon=True).start()

    def _step2_worker(self, url: str):
        self._log(f"\n▶ 2단계  HEAD {url}")
        try:
            # 3회 측정, RTT 최솟값 사용
            samples = []
            for i in range(3):
                t1 = time.perf_counter()
                resp = self._session.head(url, timeout=5)
                t2 = time.perf_counter()
                rtt = t2 - t1
                samples.append((rtt, resp))
                self._log(f"   측정 {i+1}/3   RTT {rtt*1000:.1f} ms")

            rtt, resp = min(samples, key=lambda x: x[0])
            date_str = resp.headers.get("Date")

            if not date_str:
                self._log("   Date 헤더 없음 — GET으로 재시도")
                t1 = time.perf_counter()
                resp = self._session.get(url, timeout=5)
                rtt = time.perf_counter() - t1
                date_str = resp.headers.get("Date")

            if not date_str:
                self._log("   ✗ 서버가 Date 헤더를 제공하지 않습니다.")
                return

            server_ts = parsedate_to_datetime(date_str).timestamp()
            corrected_ts = server_ts + rtt / 2
            self._offset_sec = corrected_ts - time.time()

            sign = "+" if self._offset_sec >= 0 else ""
            self._log(f"   서버 Date: {date_str}")
            self._log(f"   RTT(최소): {rtt*1000:.1f} ms")
            self._log(f"   오프셋: {sign}{self._offset_sec*1000:.1f} ms")
            self._log("   ✓ 동기화 완료")

            self.after(0, lambda: self._offset_label.configure(
                text=f"오프셋  {sign}{self._offset_sec*1000:.1f} ms   RTT {rtt*1000:.1f} ms",
                text_color="#aaaaaa"))
            self._start_clock()

        except Exception as e:
            self._log(f"   ✗ {e}")
        finally:
            self.after(0, lambda: self._btn2.configure(
                state="normal", text="2단계  시간 동기화"))

    # ── 실시간 시계 ───────────────────────────────────────────────

    def _start_clock(self):
        self._clock_running = True
        self._tick()

    def _tick(self):
        if not self._clock_running or self._offset_sec is None:
            return
        now = time.time() + self._offset_sec
        total_cs = int(now * 100)
        cs = total_cs % 100
        s  = (total_cs // 100) % 60
        m  = (total_cs // 6000) % 60
        h  = (total_cs // 360000) % 24

        # 색상: 계층별 카운트다운 — 상위 조건이 하위 포함
        _blue, _red = "#4fc3f7", "#ff4444"
        c_mm = _red if h == 23 else _blue
        c_ss = _red if (h == 23 or m == 59) else _blue
        c_cs = _red if (h == 23 or m == 59 or s >= 50) else _blue

        self._lbl_h.configure(text=f"{h:02d}", text_color=_blue)
        self._lbl_c1.configure(text_color=_blue)
        self._lbl_m.configure(text=f"{m:02d}", text_color=c_mm)
        self._lbl_c2.configure(text_color=c_mm)
        self._lbl_s.configure(text=f"{s:02d}", text_color=c_ss)
        self._lbl_c3.configure(text_color=c_cs)
        self._lbl_cs.configure(text=f"{cs:02d}", text_color=c_cs)
        self.after(10, self._tick)


if __name__ == "__main__":
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")
    App().mainloop()
