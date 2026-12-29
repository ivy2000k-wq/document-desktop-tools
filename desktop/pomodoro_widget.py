# [공개판] 보안 마스킹: 검사 결과 가릴 비밀값이나 개인정보가 없었음.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""뽀모도로 위젯 — 단일 링 + 날씨"""
import tkinter as tk
import customtkinter as ctk
import threading, time, json, os, sys, winreg, ctypes, math
from datetime import datetime
from PIL import Image, ImageDraw, ImageTk

try:
    import requests as _req
    _REQ = True
except ImportError:
    _REQ = False

import pystray

try:
    from winotify import Notification as _WiNotif
    _TOAST = True
except Exception:
    _TOAST = False

try:
    import winsound
    _WINSOUND = True
except ImportError:
    _WINSOUND = False

# 중복 실행 방지 — Windows 명명 뮤텍스
_mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "PomodoroWidget_SingleInstance")
if ctypes.windll.kernel32.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
    sys.exit(0)

ctk.set_appearance_mode("dark")

# ── 팔레트 ────────────────────────────────────────────────────────────────────
BG        = "#0f0f13"
SURFACE   = "#17171f"
SURFACE2  = "#1e1e28"
BORDER    = "#2a2a3a"
RED       = "#ef4444"
RED2      = "#dc2626"
WHITE     = "#f1f5f9"
MUTED     = "#64748b"
DIM       = "#334155"
RESET_HI  = "#3a3a50"
TOG_ON    = "#7a8fa6"   # 투명화 토글 ON
TOG_OFF   = "#1e2330"   # 투명화 토글 OFF

# ── 레이아웃 ──────────────────────────────────────────────────────────────────
ROW_BAR     = 54
ROW_SPACER  = 32
ROW_NEXT    = 44
ROW_BTNS    = 42
ROW_WEATHER = 24
ROW_TRAY    = 30

GAUGE_SZ = 184
W = 196
H = ROW_BAR + ROW_SPACER + GAUGE_SZ + ROW_NEXT + 2 + ROW_BTNS + 2 + ROW_WEATHER + 4 + ROW_TRAY + 2

SCALE    = 4          # 렌더 스케일 (6→4, CPU ~절반)
FONT     = "맑은 고딕"
FONT_NUM = "Bahnschrift"

RING_R   = 76
RING_W   = 10
DOT_R    = 7
HIT_PX   = 14

SESSIONS_TO_LONG = 4
CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pomodoro_config.json")
ICON_PATH   = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pomodoro_icon.png")
RUN_KEY     = r"Software\Microsoft\Windows\CurrentVersion\Run"
APP_NAME    = "PomodoroWidget"


# ── 날씨 ──────────────────────────────────────────────────────────────────────
def _wcode_emoji(code):
    c = int(code)
    if c == 113: return "☀"
    if c == 116: return "⛅"
    if c in (119, 122): return "☁"
    if c in (143, 248, 260): return "🌫"
    if c in (200, 386, 389, 392, 395): return "⛈"
    if c in (179, 227, 230, 323, 326, 329, 332, 335, 338,
             350, 362, 365, 368, 371, 374, 377): return "❄"
    if c >= 176: return "🌧"
    return "🌤"

def _fetch_weather():
    if not _REQ: return None
    try:
        r = _req.get("https://wttr.in/?format=j1", timeout=6,
                     headers={"User-Agent": "curl/7.0"})
        d = r.json()
        cc   = d["current_condition"][0]
        area = d["nearest_area"][0]
        city = "?"
        for key in ("areaName", "region", "country"):
            lst = area.get(key, [])
            if lst:
                v = lst[0].get("value", "").strip()
                if v:
                    city = v
                    break
        return {"city": city, "temp": cc["temp_C"],
                "humidity": cc["humidity"], "code": cc["weatherCode"]}
    except Exception:
        return None


# ── 설정 ──────────────────────────────────────────────────────────────────────
def _load_cfg():
    d = {"work_min": 25, "short_min": 5, "long_min": 15,
         "schedule_mode": "manual", "tod_start": "09:00", "tod_end": "18:00",
         "dur_h": 2, "dur_m": 0, "dur_s": 0,
         "widget_x": 80, "widget_y": 80, "autostart": False, "close_action": "quit",
         "auto_fade": True}
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f: d.update(json.load(f))
    except Exception: pass
    return d

def _save_cfg(c):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(c, f, ensure_ascii=False, indent=2)

def _set_autostart(on):
    try:
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE)
        if on:
            _exe = sys.executable
            if _exe.lower().endswith("python.exe"):
                _exe = _exe[:-len("python.exe")] + "pythonw.exe"
            winreg.SetValueEx(k, APP_NAME, 0, winreg.REG_SZ,
                              f'"{_exe}" "{os.path.abspath(__file__)}"')
        else:
            try: winreg.DeleteValue(k, APP_NAME)
            except FileNotFoundError: pass
        winreg.CloseKey(k)
    except Exception as e: print(f"[autostart] 레지스트리 쓰기 실패: {e}")

def _load_icon(size=64):
    """아이콘 반환: PNG 파일 있으면 로드(흰 배경 제거), 없으면 PIL로 자동 생성."""
    if os.path.exists(ICON_PATH):
        img = Image.open(ICON_PATH).convert("RGBA")
        img = img.resize((size, size), Image.LANCZOS)
        data = img.getdata()
        img.putdata([
            (r, g, b, 0) if (r > 200 and g > 200 and b > 200) else (r, g, b, a)
            for r, g, b, a in data
        ])
        return img
    # PNG 없을 때: 빨간 'p' 실루엣 (원 + 왼쪽 접선 stem) 자동 생성
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    RED_C = (239, 68, 68, 255)
    stem_w = max(4, size * 10 // 64)   # stem 폭 (~10px @ 64)
    r      = size * 22 // 64           # bowl 반지름 (~22px @ 64)
    pad    = max(2, size * 4 // 64)    # 상단 여백
    stem_x = pad                       # stem 왼쪽 x
    cx     = stem_x + stem_w + r       # bowl 중심 x (stem 오른쪽 끝에 접선)
    cy     = pad + r                   # bowl 중심 y
    # bowl (원)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=RED_C)
    # stem (세로선 — 원 왼쪽 접선에서 하단까지)
    d.rectangle([stem_x, pad, stem_x + stem_w, size - pad], fill=RED_C)
    return img

def _toast(title, body):
    if not _TOAST: return
    def _r():
        try:
            n = _WiNotif(app_id="뽀모도로", title=title, msg=body)
            n.show()
        except Exception as e:
            print(f"[toast] 알림 실패: {e}")
    threading.Thread(target=_r, daemon=True).start()

_ALARM = r"C:\Windows\Media\Ring02.wav"

def _beep_end():
    if not _WINSOUND: return
    def _play():
        if os.path.exists(_ALARM):
            winsound.PlaySound(_ALARM, winsound.SND_FILENAME | winsound.SND_ASYNC)
        else:
            winsound.PlaySound("Notification.Default", winsound.SND_ALIAS | winsound.SND_ASYNC)
    threading.Thread(target=_play, daemon=True).start()

def _tray_img(frac):
    sz = 64
    im = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
    d  = ImageDraw.Draw(im)
    d.ellipse([6, 6, sz-6, sz-6], outline=(42, 42, 58), width=4)
    if frac > 0:
        d.arc([6, 6, sz-6, sz-6], start=-90, end=-90 + frac*360,
              fill=(239, 68, 68), width=5)
    return im


# ── 렌더 ──────────────────────────────────────────────────────────────────────
def _render_gauge(size, prog, active):
    S  = size * SCALE
    cx = cy = S // 2
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d  = ImageDraw.Draw(im)

    rw = int(RING_W * SCALE)
    r  = int(RING_R * SCALE)
    bb = [cx - r, cy - r, cx + r, cy + r]

    d.arc(bb, start=0, end=360, fill="#1e1e28", width=rw)

    edeg = -90 + max(prog, 0.0) * 360
    if prog > 0.0005:
        col = RED if active else "#5a5a7a"
        d.arc(bb, start=-90, end=edeg, fill=col, width=rw)

    ea    = math.radians(edeg)
    dot_r = r * 0.96
    ex = cx + dot_r * math.cos(ea)
    ey = cy + dot_r * math.sin(ea)
    dr = int(DOT_R * SCALE)
    d.ellipse([ex - dr, ey - dr, ex + dr, ey + dr], fill="#ff7070")
    g = int(dr * 1.8)
    d.ellipse([ex - g, ey - g, ex + g, ey + g],
              outline="#ef444440", width=max(2, dr // 2))

    return ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS))


# ── 위치 보정 — 전체 모니터 범위 확인 ───────────────────────────────────────
def _safe_pos(x, y):
    try:
        from ctypes import wintypes
        rects = []
        def _cb(_hmon, _hdc, lprect, _):
            r = lprect.contents
            rects.append((r.left, r.top, r.right, r.bottom))
            return 1
        _PROC = ctypes.WINFUNCTYPE(
            ctypes.c_bool, ctypes.c_ulong, ctypes.c_ulong,
            ctypes.POINTER(wintypes.RECT), ctypes.c_double)
        ctypes.windll.user32.EnumDisplayMonitors(None, None, _PROC(_cb), 0)
        for ml, mt, mr, mb in rects:
            if ml <= x + W//2 <= mr and mt <= y + H//2 <= mb:
                return x, y
    except Exception:
        pass
    return 100, 100


# ── 앱 ────────────────────────────────────────────────────────────────────────
class App:
    def __init__(self):
        self.cfg = _load_cfg()
        self._init_state()
        self._build_ui()
        self._build_tray()
        self._sched_loop()
        self._weather_loop()
        self.root.mainloop()

    def _init_state(self):
        c = self.cfg
        self.work_sec   = c["work_min"] * 60
        self.short_sec  = c["short_min"] * 60
        self.long_sec   = c["long_min"] * 60
        self.phase      = "work"
        self.session_no = 0
        self.remaining  = float(self.work_sec)
        self.running    = False
        self._last_tick = None
        self._dur_left  = c["dur_h"]*3600 + c["dur_m"]*60 + c["dur_s"]
        self._dot_drag  = False
        self._ox = self._oy = 0
        self._weather   = None
        self._session_start_sec = float(self.work_sec)
        self._last_work_min     = c["work_min"]
        self._nxt_min           = c["short_min"]
        self._reset_state       = 0    # 0=normal, 1=primed
        self._reset_timer_id    = None # 연속클릭 타임아웃
        self._auto_fade         = c.get("auto_fade", True)
        self._fade_id           = None
        self._fade_anim_id      = None

    # ── UI 골격 ───────────────────────────────────────────────────────────────

    def _build_ui(self):
        self.root = ctk.CTk()
        _ico = _load_icon(64)
        if _ico:
            self._icon_photo = ImageTk.PhotoImage(_ico)
            self.root.iconphoto(True, self._icon_photo)
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        self.root.attributes("-alpha", 0.96)
        self.root.configure(fg_color=BG)
        wx, wy = _safe_pos(self.cfg['widget_x'], self.cfg['widget_y'])
        self.root.geometry(f"{W}x{H}+{wx}+{wy}")
        self.root.update_idletasks()
        hwnd  = ctypes.windll.user32.GetParent(self.root.winfo_id())
        style = ctypes.windll.user32.GetWindowLongW(hwnd, -20)
        ctypes.windll.user32.SetWindowLongW(hwnd, -20, style | 0x80)

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, minsize=ROW_BAR)
        self.root.rowconfigure(1, minsize=ROW_SPACER)
        self.root.rowconfigure(2, weight=1)
        self.root.rowconfigure(3, minsize=ROW_NEXT)
        self.root.rowconfigure(4, minsize=ROW_BTNS)
        self.root.rowconfigure(5, minsize=ROW_WEATHER)
        self.root.rowconfigure(6, minsize=ROW_TRAY)

        self._bar()
        self._gauge_area()
        self._next_sess_bar()
        self._btn_area()
        self._weather_bar()
        self._tray_strip()
        self.root.protocol("WM_DELETE_WINDOW", self._close_btn)
        self.root.bind("<Enter>", self._on_hover_enter)
        self.root.bind("<Leave>", self._on_hover_leave)

    # ── 타이틀바 ──────────────────────────────────────────────────────────────

    def _bar(self):
        bar = ctk.CTkFrame(self.root, fg_color=BG, height=ROW_BAR)
        bar.grid(row=0, column=0, sticky="ew")
        bar.grid_propagate(False)
        bar.columnconfigure(0, weight=1)

        # 상단줄: p(빨강)+omodoro  +  ✕
        top = ctk.CTkFrame(bar, fg_color="transparent", height=26)
        top.grid(row=0, column=0, sticky="ew"); top.grid_propagate(False)
        top.columnconfigure(0, weight=1)

        lf = ctk.CTkFrame(top, fg_color="transparent")
        lf.grid(row=0, column=0, sticky="w", padx=(12, 0))
        p_lbl  = ctk.CTkLabel(lf, text="p",
                              font=ctk.CTkFont(family=FONT, size=10), text_color=RED)
        p_lbl.pack(side="left")
        om_lbl = ctk.CTkLabel(lf, text="omodoro",
                              font=ctk.CTkFont(family=FONT, size=10), text_color=MUTED)
        om_lbl.pack(side="left")

        ctk.CTkButton(top, text="—", width=22, height=18, corner_radius=4,
                      fg_color="transparent", hover_color=SURFACE2,
                      text_color=MUTED, font=ctk.CTkFont(size=10),
                      command=self._to_tray).grid(row=0, column=1, padx=(0, 2), sticky="e")
        ctk.CTkButton(top, text="✕", width=22, height=18, corner_radius=4,
                      fg_color="transparent", hover_color=SURFACE2,
                      text_color=MUTED, font=ctk.CTkFont(size=10),
                      command=self._close_btn).grid(row=0, column=2, padx=(0, 8), sticky="e")

        # 하단줄: 투명화 레이블 + 토글 스위치 (우측)
        bot = ctk.CTkFrame(bar, fg_color="transparent", height=20)
        bot.grid(row=1, column=0, sticky="e", padx=(0, 8), pady=(0, 2))
        ctk.CTkLabel(bot, text="투명화",
                     font=ctk.CTkFont(family=FONT, size=9), text_color=MUTED).pack(side="left", padx=(0, 4))
        self._tog_canvas = tk.Canvas(bot, width=36, height=20,
                                     bg=BG, highlightthickness=0, cursor="hand2")
        self._tog_canvas.pack(side="left")
        self._tog_canvas.bind("<ButtonPress-1>", lambda _e: self._toggle_alpha())
        self._draw_toggle()

        for w in (bar, top, lf, p_lbl, om_lbl, bot):
            w.bind("<ButtonPress-1>",   self._drag_start)
            w.bind("<B1-Motion>",       self._drag_move)
            w.bind("<ButtonRelease-1>", self._drag_end)

    def _drag_start(self, e):
        self._ox = e.x_root - self.root.winfo_x()
        self._oy = e.y_root - self.root.winfo_y()

    def _drag_move(self, e):
        self.root.geometry(f"+{e.x_root-self._ox}+{e.y_root-self._oy}")

    def _drag_end(self, *_):
        self.cfg["widget_x"] = self.root.winfo_x()
        self.cfg["widget_y"] = self.root.winfo_y()
        _save_cfg(self.cfg)

    # ── 투명도 페이드 ─────────────────────────────────────────────────────────

    def _on_hover_enter(self, _e):
        self._cancel_fade()
        self.root.attributes("-alpha", 0.96)

    def _on_hover_leave(self, _e):
        px, py = self.root.winfo_pointerxy()
        wx = self.root.winfo_rootx(); wy = self.root.winfo_rooty()
        if wx <= px <= wx + self.root.winfo_width() and \
           wy <= py <= wy + self.root.winfo_height():
            return
        self._schedule_fade()

    def _schedule_fade(self):
        self._cancel_fade()
        if self._auto_fade:   # 자동 페이드가 켜진 경우에만
            self._fade_id = self.root.after(2000, self._start_fade)

    def _cancel_fade(self):
        if self._fade_id:
            self.root.after_cancel(self._fade_id); self._fade_id = None
        if self._fade_anim_id:
            self.root.after_cancel(self._fade_anim_id); self._fade_anim_id = None

    def _start_fade(self):
        self._fade_id = None
        self._fade_step = 0
        self._fade_anim_id = self.root.after(0, self._animate_fade)

    def _animate_fade(self):
        self._fade_anim_id = None
        self._fade_step += 1
        t = self._fade_step / 10
        self.root.attributes("-alpha", max(0.40, 0.96 + (0.40 - 0.96) * t))
        if self._fade_step < 10:
            self._fade_anim_id = self.root.after(100, self._animate_fade)

    def _draw_toggle(self):
        c = self._tog_canvas
        c.delete("all")
        TW, TH = 36, 18
        r = TH // 2
        Y = 1  # 상하 1px 여백
        bg = TOG_ON if self._auto_fade else TOG_OFF
        kx = TW - r if self._auto_fade else r
        c.create_oval(0, Y, TH, Y + TH, fill=bg, outline="")
        c.create_oval(TW - TH, Y, TW, Y + TH, fill=bg, outline="")
        c.create_rectangle(r, Y, TW - r, Y + TH, fill=bg, outline=bg)
        pad = 2
        c.create_oval(kx - r + pad, Y + pad, kx + r - pad, Y + TH - pad, fill=WHITE, outline="")

    def _toggle_alpha(self):
        self._auto_fade = not self._auto_fade
        if not self._auto_fade:
            self._cancel_fade()
            self.root.attributes("-alpha", 0.96)
        self._draw_toggle()

    # ── 게이지 캔버스 ─────────────────────────────────────────────────────────

    def _gauge_area(self):
        self.canvas = tk.Canvas(self.root, width=W, height=GAUGE_SZ,
                                bg=BG, highlightthickness=0)
        self.canvas.grid(row=2, column=0, sticky="nsew")
        self._cx = W // 2
        self._cy = GAUGE_SZ // 2

        self._gimg = self._make_img()
        self._gid  = self.canvas.create_image(self._cx, self._cy, image=self._gimg)

        self._id_badge = self.canvas.create_text(
            self._cx, self._cy - 24,
            text="집중", fill=MUTED, font=(FONT, 10))
        self._id_time = self.canvas.create_text(
            self._cx, self._cy,
            text="25:00", fill=WHITE, font=(FONT_NUM, 30, "bold"))
        self._id_dots = self.canvas.create_text(
            self._cx, self._cy + 28,
            text="○ ○ ○ ○", fill=DIM, font=(FONT, 8))

        self.canvas.bind("<ButtonPress-1>",   self._cv_press)
        self.canvas.bind("<B1-Motion>",       self._cv_move)
        self.canvas.bind("<ButtonRelease-1>", self._cv_rel)
        self.canvas.bind("<Configure>",       self._cv_configure)

    def _cv_configure(self, e):
        self._cx = e.width  // 2
        self._cy = e.height // 2
        self.canvas.coords(self._gid,      self._cx, self._cy)
        self.canvas.coords(self._id_badge, self._cx, self._cy - 24)
        self.canvas.coords(self._id_time,  self._cx, self._cy)
        self.canvas.coords(self._id_dots,  self._cx, self._cy + 28)

    # ── 링 드래그 — 일시정지 상태에서만 ─────────────────────────────────────

    def _near_ring(self, x, y):
        return abs(math.hypot(x - self._cx, y - self._cy) - RING_R) < HIT_PX

    def _cv_press(self, e):
        if self.running: return
        if self._near_ring(e.x, e.y):
            self._dot_drag   = True
            self._drag_angle = self.remaining / 3600 * 360

    def _cv_move(self, e):
        if not self._dot_drag: return
        dx, dy = e.x - self._cx, e.y - self._cy
        raw   = (math.degrees(math.atan2(dy, dx)) + 90) % 360
        delta = raw - self._drag_angle
        if delta >  180: delta -= 360
        if delta < -180: delta += 360
        self._drag_angle = max(0.0, min(360.0, self._drag_angle + delta))
        raw_sec = self._drag_angle / 360 * 3600
        snapped = max(5.0, round(raw_sec / 5) * 5)
        snap_target = self._phase_default_sec()
        if abs(snapped - snap_target) <= 60:  # ±1분 자석 구간 — 임계값 줄이면 스냅 범위 좁아짐
            snapped = float(snap_target)
            self._drag_angle = snap_target / 3600 * 360
        self.remaining = snapped
        self._redraw()

    def _cv_rel(self, *_):
        if not self._dot_drag: return
        self._dot_drag = False
        self._clear_reset_state()   # 드래그 조작 → 더블클릭 연속성 끊기
        if self.phase == "work":
            self.work_sec = int(self.remaining)
        elif self.phase == "short":
            self.short_sec = int(self.remaining)
        else:
            self.long_sec = int(self.remaining)

    # 스냅 기준: 집중 25분·휴식 5분 고정값. cfg 연동 금지 — 사용자가 다음 세션을 변경해도 이 기준점은 바뀌면 안 됨.
    def _phase_default_sec(self):
        return {"work": 1500, "short": 300, "long": 900}[self.phase]

    # ── 다음 세션 미리보기 — 자리별 ▲▼ ──────────────────────────────────────

    def _next_sess_bar(self):
        self._nbar = ctk.CTkFrame(self.root, fg_color=BG, height=ROW_NEXT)
        self._nbar.grid(row=3, column=0, sticky="ew", padx=12, pady=(0, 2))
        self._nbar.grid_propagate(False)

        outer = ctk.CTkFrame(self._nbar, fg_color="transparent")
        outer.pack(side="right", anchor="center")

        self._nbar_lbl = ctk.CTkLabel(
            outer, text="휴식시간",
            font=ctk.CTkFont(family=FONT, size=9), text_color=MUTED)
        self._nbar_lbl.pack(side="left", padx=(0, 4), anchor="center")

        ab = dict(width=16, height=10, corner_radius=2,
                  fg_color="transparent", hover_color=SURFACE2,
                  text_color=MUTED, font=ctk.CTkFont(size=7))
        dl = dict(font=ctk.CTkFont(family=FONT_NUM, size=12), text_color=MUTED, width=14)

        # 십의 자리
        tc = ctk.CTkFrame(outer, fg_color="transparent")
        tc.pack(side="left", padx=1)
        ctk.CTkButton(tc, text="▲", command=self._nxt_tens_up, **ab).pack()
        self._nbar_tens = ctk.CTkLabel(tc, text="0", **dl)
        self._nbar_tens.pack()
        ctk.CTkButton(tc, text="▼", command=self._nxt_tens_dn, **ab).pack()

        # 일의 자리
        uc = ctk.CTkFrame(outer, fg_color="transparent")
        uc.pack(side="left", padx=1)
        ctk.CTkButton(uc, text="▲", command=self._nxt_units_up, **ab).pack()
        self._nbar_units = ctk.CTkLabel(uc, text="5", **dl)
        self._nbar_units.pack()
        ctk.CTkButton(uc, text="▼", command=self._nxt_units_dn, **ab).pack()

        # 분 suffix
        ctk.CTkLabel(outer, text="분",
                     font=ctk.CTkFont(family=FONT, size=9), text_color=MUTED).pack(
                     side="left", padx=(2, 0), anchor="center")

    def _nxt_tens_up(self):
        cap = 30 if self.phase == "work" else 60
        self._nxt_min = min(cap, self._nxt_min + 10)
        self._clear_reset_state()
        self._update_next_bar()

    def _nxt_tens_dn(self):
        self._nxt_min = max(1, self._nxt_min - 10)
        self._clear_reset_state()
        self._update_next_bar()

    def _nxt_units_up(self):
        cap = 30 if self.phase == "work" else 60
        self._nxt_min = min(cap, self._nxt_min + 1)
        self._clear_reset_state()
        self._update_next_bar()

    def _nxt_units_dn(self):
        self._nxt_min = max(1, self._nxt_min - 1)
        self._clear_reset_state()
        self._update_next_bar()

    def _update_next_bar(self):
        if not hasattr(self, "_nbar"): return
        lbl = "휴식시간" if self.phase == "work" else "다음 집중"
        self._nbar_lbl.configure(text=lbl)
        self._nbar_tens.configure(text=str(self._nxt_min // 10))
        self._nbar_units.configure(text=str(self._nxt_min % 10))

    def _reset_nxt_min(self):
        if self.phase == "work":
            next_no = self.session_no + 1
            if next_no % SESSIONS_TO_LONG == 0:
                self._nxt_min = self.long_sec // 60
            else:
                self._nxt_min = self.short_sec // 60
        else:
            self._nxt_min = self._last_work_min
        self._update_next_bar()

    # ── 버튼 영역 ─────────────────────────────────────────────────────────────

    def _btn_area(self):
        frm = ctk.CTkFrame(self.root, fg_color=BG, height=ROW_BTNS)
        frm.grid(row=4, column=0, sticky="ew", padx=14, pady=(0, 0))
        frm.grid_propagate(False)
        b = dict(width=36, height=30, corner_radius=8,
                 fg_color=SURFACE2, hover_color=BORDER,
                 text_color=WHITE, font=ctk.CTkFont(size=13))
        self.btn_play = ctk.CTkButton(frm, text="▶", command=self._toggle, **b)
        self.btn_play.pack(side="left", padx=(0, 4))
        ctk.CTkButton(frm, text="⏭", command=self._skip, **b).pack(side="left", padx=(0, 4))
        self.btn_reset = ctk.CTkButton(frm, text="↺", command=self._reset, **b)
        self.btn_reset.pack(side="left")
        ctk.CTkButton(frm, text="⚙", command=self._settings, **b).pack(side="right")

    # ── 날씨 바 ──────────────────────────────────────────────────────────────

    def _weather_bar(self):
        self._wbar = ctk.CTkFrame(self.root, fg_color=SURFACE,
                                  height=ROW_WEATHER, corner_radius=0)
        self._wbar.grid(row=5, column=0, sticky="ew", pady=(4, 0))
        self._wbar.grid_propagate(False)
        self._wlbl = ctk.CTkLabel(
            self._wbar, text="날씨 불러오는 중…",
            font=ctk.CTkFont(family=FONT, size=10), text_color=MUTED)
        self._wlbl.pack(expand=True)

    def _weather_loop(self):
        def _fetch():
            w = _fetch_weather()
            self._weather = w
            self.root.after(0, self._update_wbar)
        threading.Thread(target=_fetch, daemon=True).start()
        self.root.after(15 * 60 * 1000, self._weather_loop)

    def _update_wbar(self):
        w = self._weather
        if w is None:
            self._wlbl.configure(text="날씨 정보 없음", text_color=DIM)
            return
        emoji = _wcode_emoji(w["code"])
        city  = w["city"][:10]
        self._wlbl.configure(
            text=f"{emoji} {city}  {w['temp']}°C  💧{w['humidity']}%",
            text_color=MUTED)

    def _tray_strip(self):
        ctk.CTkButton(
            self.root, text="▾  트레이로 숨기기",
            command=self._to_tray,
            height=ROW_TRAY, corner_radius=0,
            fg_color=SURFACE2, hover_color=BORDER,
            border_width=1, border_color=BORDER,
            text_color=WHITE,
            font=ctk.CTkFont(family=FONT, size=10),
        ).grid(row=6, column=0, sticky="ew", pady=(2, 0))

    def _close_btn(self):
        if self.cfg.get("close_action", "quit") == "tray": self._to_tray()
        else: self._quit()

    # ── 타이머 로직 ───────────────────────────────────────────────────────────

    def _toggle(self):
        self._clear_reset_state()   # play/pause → 더블클릭 연속성 끊기
        self.running = not self.running
        if self.running:
            self._session_start_sec = self.remaining
            self._last_tick = time.time()
            self.btn_play.configure(text="⏸")
            self._tick()
        else:
            self.btn_play.configure(text="▶")

    def _skip(self):
        was = self.running; self.running = False
        self._clear_reset_state()
        self._next_phase()
        self._reset_nxt_min()
        if was:
            self.running = True; self._last_tick = time.time()
            self.btn_play.configure(text="⏸"); self._tick()

    def _reset(self):
        self.running = False
        self.btn_play.configure(text="▶")
        if self._reset_state == 0:
            # 1번: 현재 페이즈 기본값으로 리셋, 버튼 밝게
            self.remaining = float(self._phase_sec())
            self._reset_state = 1
            self.btn_reset.configure(fg_color=RESET_HI)
            # 1.5초 안에 두 번째 클릭 없으면 자동 해제
            self._reset_timer_id = self.root.after(1500, self._clear_reset_state)
        else:
            # 2번 (연속): config 원본값으로 완전 리셋
            self.work_sec  = self.cfg["work_min"]  * 60
            self.short_sec = self.cfg["short_min"] * 60
            self.long_sec  = self.cfg["long_min"]  * 60
            self.remaining = float(self._phase_sec())
            self._clear_reset_state()
        self._redraw()

    def _clear_reset_state(self):
        self._reset_state = 0
        if self._reset_timer_id:
            self.root.after_cancel(self._reset_timer_id)
            self._reset_timer_id = None
        if hasattr(self, "btn_reset"):
            self.btn_reset.configure(fg_color=SURFACE2)

    def _next_phase(self):
        if self.phase == "work":
            self.session_no += 1
            self.phase = "long" if self.session_no % SESSIONS_TO_LONG == 0 else "short"
        else:
            self.phase = "work"
        self.remaining = float(self._phase_sec())
        self._redraw()

    def _phase_sec(self):
        return {"work": self.work_sec,
                "short": self.short_sec,
                "long":  self.long_sec}[self.phase]

    def _tick(self):
        if not self.running: return
        now = time.time()
        self.remaining -= now - self._last_tick
        self._last_tick = now
        if self.remaining <= 0:
            self.remaining = 0; self._redraw(); self._on_end(); return
        self._redraw()
        self.root.after(100, self._tick)

    def _on_end(self):
        self.running = False; self.btn_play.configure(text="▶")
        self._clear_reset_state()
        _beep_end()

        if self.phase == "work":
            self._last_work_min = max(1, round(self._session_start_sec / 60))
            next_no = self.session_no + 1
            if next_no % SESSIONS_TO_LONG == 0:
                self.long_sec = self._nxt_min * 60
            else:
                self.short_sec = self._nxt_min * 60
        else:
            self.work_sec = self._nxt_min * 60

        label = {"work": "집중 완료", "short": "휴식 완료",
                 "long": "긴 휴식 완료"}[self.phase]
        _toast(label, "다음 세션을 자동으로 시작합니다.")

        self._next_phase()
        self._reset_nxt_min()
        self._cancel_fade()
        self.root.attributes("-alpha", 0.96)
        self.running = True; self._last_tick = time.time()
        self.btn_play.configure(text="⏸")
        self.root.after(0, self._tick)

    # ── 렌더 ─────────────────────────────────────────────────────────────────

    def _make_img(self):
        prog = min(1.0, max(0.0, self.remaining / 3600))
        return _render_gauge(GAUGE_SZ, prog, self.running)

    def _redraw(self):
        self._gimg = self._make_img()
        self.canvas.itemconfig(self._gid, image=self._gimg)

        m, s = divmod(int(self.remaining), 60)
        self.canvas.itemconfig(self._id_time,  text=f"{m:02d}:{s:02d}")

        badge = {"work": "집중", "short": "휴식", "long": "긴 휴식"}[self.phase]
        self.canvas.itemconfig(self._id_badge, text=badge,
                               fill=WHITE if self.running else MUTED)

        done = self.session_no % SESSIONS_TO_LONG
        dots = " ".join("●" if i < done else "○" for i in range(SESSIONS_TO_LONG))
        self.canvas.itemconfig(self._id_dots, text=dots,
                               fill=RED if done > 0 else DIM)

        try:
            ps = self._phase_sec()
            self._ticon.icon = _tray_img(1.0 - self.remaining / ps if ps else 0)
        except Exception as e: print(f"[tray] 아이콘 업데이트 실패: {e}")

    # ── 스케줄 ────────────────────────────────────────────────────────────────

    def _sched_loop(self):
        mode = self.cfg.get("schedule_mode", "manual")
        if mode == "time_of_day":
            now = datetime.now().strftime("%H:%M")
            in_w = self.cfg["tod_start"] <= now < self.cfg["tod_end"]
            if in_w and not self.running: self._toggle()
            elif not in_w and self.running: self._toggle()
        elif mode == "duration" and self.running:
            self._dur_left -= 1
            if self._dur_left <= 0:
                self.running = False; self.btn_play.configure(text="▶")
                _toast("종료", "지정 시간이 모두 지났습니다.")
        self.root.after(1000, self._sched_loop)

    # ── 트레이 ────────────────────────────────────────────────────────────────

    def _build_tray(self):
        menu = pystray.Menu(
            pystray.MenuItem("시작/정지", lambda: self.root.after(0, self._toggle)),
            pystray.MenuItem("다음 세션", lambda: self.root.after(0, self._skip)),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("위젯 보기", lambda: self.root.after(0, self._show),
                             default=True),
            pystray.MenuItem("종료",      lambda: self.root.after(0, self._quit)),
        )
        self._ticon = pystray.Icon(APP_NAME, _load_icon(64) or _tray_img(1.0), APP_NAME, menu)
        threading.Thread(target=self._ticon.run, daemon=True).start()

    def _to_tray(self): self.root.withdraw()
    def _show(self):    self.root.deiconify(); self.root.attributes("-topmost", True)

    # ── 설정 ─────────────────────────────────────────────────────────────────

    def _settings(self):
        if hasattr(self, "_sw") and self._sw.winfo_exists():
            self._sw.lift(); return
        win = ctk.CTkToplevel(self.root)
        win.title("설정"); win.geometry("300x620")
        win.resizable(False, False); win.attributes("-topmost", True)
        win.configure(fg_color=BG); self._sw = win

        def sec(t):
            ctk.CTkLabel(win, text=t,
                         font=ctk.CTkFont(family=FONT, size=11, weight="bold"),
                         text_color=MUTED).pack(anchor="w", padx=18, pady=(14, 4))

        def spin_row(par, lbl, val, lo, hi):
            f = ctk.CTkFrame(par, fg_color="transparent"); f.pack(fill="x", padx=18, pady=2)
            ctk.CTkLabel(f, text=lbl, font=ctk.CTkFont(family=FONT, size=12),
                         text_color=WHITE, width=90, anchor="w").pack(side="left")
            v = tk.IntVar(value=val)
            tk.Spinbox(f, from_=lo, to=hi, textvariable=v, width=5,
                       bg=SURFACE2, fg=WHITE, insertbackground=WHITE,
                       buttonbackground=SURFACE2, relief="flat",
                       font=(FONT, 11)).pack(side="left", padx=6)
            return v

        sec("⏱  타이머 (분)")
        sv_w = spin_row(win, "집중",     self.cfg["work_min"],  1, 60)
        sv_s = spin_row(win, "짧은 휴식", self.cfg["short_min"], 1, 60)
        sv_l = spin_row(win, "긴 휴식",  self.cfg["long_min"],  1, 60)

        sec("📅  스케줄")
        mode_var = tk.StringVar(value=self.cfg.get("schedule_mode", "manual"))
        lmap = {"manual": "수동", "time_of_day": "시각", "duration": "시간"}
        vmap = {v: k for k, v in lmap.items()}
        seg = ctk.CTkSegmentedButton(
            win, values=list(lmap.values()),
            font=ctk.CTkFont(family=FONT, size=11),
            fg_color=SURFACE2, selected_color=RED, selected_hover_color=RED2,
            unselected_color=SURFACE2, unselected_hover_color=BORDER,
            text_color=WHITE, height=30,
            command=lambda v: (mode_var.set(vmap[v]), _tf()))
        seg.set(lmap[self.cfg.get("schedule_mode", "manual")])
        seg.pack(fill="x", padx=18, pady=(4, 8))

        tod_f = ctk.CTkFrame(win, fg_color="transparent"); tod_f.pack(fill="x", padx=18)
        ctk.CTkLabel(tod_f, text="시작", font=ctk.CTkFont(family=FONT, size=11),
                     text_color=MUTED).pack(side="left")
        tod_s = ctk.CTkEntry(tod_f, width=54, height=26,
                             font=ctk.CTkFont(family=FONT, size=11),
                             fg_color=SURFACE2, border_width=0, text_color=WHITE)
        tod_s.insert(0, self.cfg.get("tod_start", "09:00")); tod_s.pack(side="left", padx=4)
        ctk.CTkLabel(tod_f, text="종료", font=ctk.CTkFont(family=FONT, size=11),
                     text_color=MUTED).pack(side="left", padx=(8, 0))
        tod_e = ctk.CTkEntry(tod_f, width=54, height=26,
                             font=ctk.CTkFont(family=FONT, size=11),
                             fg_color=SURFACE2, border_width=0, text_color=WHITE)
        tod_e.insert(0, self.cfg.get("tod_end", "18:00")); tod_e.pack(side="left", padx=4)

        dur_f = ctk.CTkFrame(win, fg_color="transparent")
        dur_f.pack(fill="x", padx=18, pady=(6, 0))
        dh = spin_row(dur_f, "h", self.cfg.get("dur_h", 2), 0, 23)
        dm = spin_row(dur_f, "m", self.cfg.get("dur_m", 0), 0, 59)
        ds = spin_row(dur_f, "s", self.cfg.get("dur_s", 0), 0, 59)

        def _tf():
            m = mode_var.get()
            for w in tod_f.winfo_children():
                try: w.configure(state="normal" if m == "time_of_day" else "disabled")
                except: pass
            for row in dur_f.winfo_children():
                wl = row.winfo_children() if hasattr(row, "winfo_children") else [row]
                for w in wl:
                    try: w.configure(state="normal" if m == "duration" else "disabled")
                    except: pass
        _tf()

        sec("✕  닫기 동작")
        cmap = {"트레이로 숨기기": "tray", "완전 종료": "quit"}
        cv = tk.StringVar(value={v: k for k, v in cmap.items()}.get(
            self.cfg.get("close_action", "quit"), "완전 종료"))
        ctk.CTkOptionMenu(
            win, variable=cv, values=list(cmap.keys()),
            fg_color=SURFACE2, button_color=BORDER, button_hover_color=MUTED,
            text_color=WHITE, font=ctk.CTkFont(family=FONT, size=11), height=28,
        ).pack(fill="x", padx=18, pady=4)

        sec("🚀  시작 프로그램")
        av = tk.BooleanVar(value=self.cfg.get("autostart", False))
        ctk.CTkCheckBox(win, text="OS 부팅 시 자동 실행", variable=av,
                        font=ctk.CTkFont(family=FONT, size=12), text_color=WHITE,
                        fg_color=RED, hover_color=RED2, border_color=BORDER,
                        ).pack(anchor="w", padx=18, pady=4)

        def _save():
            self.cfg.update({
                "work_min": sv_w.get(), "short_min": sv_s.get(), "long_min": sv_l.get(),
                "schedule_mode": mode_var.get(),
                "tod_start": tod_s.get(), "tod_end": tod_e.get(),
                "dur_h": dh.get(), "dur_m": dm.get(), "dur_s": ds.get(),
                "autostart": av.get(), "close_action": cmap[cv.get()],
            })
            self.work_sec  = self.cfg["work_min"]  * 60
            self.short_sec = self.cfg["short_min"] * 60
            self.long_sec  = self.cfg["long_min"]  * 60
            self._dur_left = (self.cfg["dur_h"]*3600 +
                              self.cfg["dur_m"]*60 + self.cfg["dur_s"])
            _set_autostart(self.cfg["autostart"])
            _save_cfg(self.cfg)
            if not self.running:
                self.remaining = float(self._phase_sec()); self._redraw()
            self._reset_nxt_min()
            self._clear_reset_state()
            win.destroy()

        ctk.CTkButton(
            win, text="저장", command=_save,
            height=36, corner_radius=10,
            fg_color=RED, hover_color=RED2,
            font=ctk.CTkFont(family=FONT, size=13, weight="bold"),
            text_color=WHITE,
        ).pack(fill="x", padx=18, pady=14)

    # ── 종료 ─────────────────────────────────────────────────────────────────

    def _quit(self):
        try: self._ticon.stop()
        except Exception: pass
        self.cfg.update({
            "widget_x": self.root.winfo_x(),
            "widget_y": self.root.winfo_y(),
            "work_min":  max(1, round(self.work_sec  / 60)),
            "short_min": max(1, round(self.short_sec / 60)),
            "long_min":  max(1, round(self.long_sec  / 60)),
            "auto_fade": self._auto_fade,
        })
        _save_cfg(self.cfg)
        self.root.destroy()


if __name__ == "__main__":
    App()
