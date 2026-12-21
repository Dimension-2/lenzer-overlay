import json
import threading
import time
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, ttk

import pyautogui
import pyperclip
from openpyxl import Workbook, load_workbook

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.015
pyautogui.MINIMUM_DURATION = 0.0

EXCEL_FILE = Path("results.xlsx")

ACTIONS = [
    "Click",
    "Double Click",
    "Triple Click",
    "Right Click",
    "Double Click + Backspace",
    "Clear + Backspace",
    "Click + Copy",
    "Select All + Copy",
    "Paste Text",
    "Paste Excel Row",
    "Type Text",
    "Key Press",
    "Scroll",
    "Swipe / Drag",
    "Wait",
]

ACTION_COLORS = {
    "Click": "#eab308",
    "Double Click": "#ca8a04",
    "Triple Click": "#a16207",
    "Right Click": "#111827",
    "Double Click + Backspace": "#d97706",
    "Clear + Backspace": "#dc2626",
    "Click + Copy": "#2563eb",
    "Select All + Copy": "#1d4ed8",
    "Paste Text": "#7c3aed",
    "Paste Excel Row": "#059669",
    "Type Text": "#4f46e5",
    "Key Press": "#374151",
    "Scroll": "#0d9488",
    "Swipe / Drag": "#ea580c",
    "Wait": "#6b7280",
}

THEME = {
    "bg": "#f4f6f8",
    "surface": "#ffffff",
    "surface_alt": "#f9fafb",
    "border": "#e5e7eb",
    "border_strong": "#d1d5db",
    "ink": "#0f172a",
    "muted": "#64748b",
    "yellow": "#facc15",
    "yellow_hover": "#eab308",
    "yellow_soft": "#fef9c3",
    "danger_bg": "#fef2f2",
    "danger_hover": "#fee2e2",
    "danger_fg": "#b91c1c",
    "success_bg": "#dcfce7",
    "success_fg": "#166534",
}


def pick_font_family(root: tk.Tk, candidates: tuple[str, ...], fallback: str) -> str:
    try:
        available = {f.lower(): f for f in tkfont.families(root)}
        for name in candidates:
            if name.lower() in available:
                return available[name.lower()]
    except Exception:
        pass
    return fallback


def draw_lenzer_logo(canvas: tk.Canvas, size: int = 34, yellow: str = THEME["yellow"], ink: str = THEME["ink"]):
    canvas.delete("all")
    canvas.config(width=size, height=size)
    pad = max(2, size * 0.08)
    r = (size - pad * 2) / 2
    cx = cy = size / 2

    canvas.create_oval(cx - r, cy - r, cx + r, cy + r, fill=yellow, outline=ink, width=2)
    ir = r * 0.56
    canvas.create_oval(
        cx - ir + size * 0.06, cy - ir,
        cx + ir + size * 0.06, cy + ir,
        fill=ink, outline="",
    )
    fr = max(2, size * 0.11)
    canvas.create_oval(
        cx - fr - size * 0.08, cy - fr - size * 0.05,
        cx + fr - size * 0.08, cy + fr - size * 0.05,
        fill="#ffffff", outline="",
    )


class AnimatedButton(tk.Canvas):
    """Crisp pill/rounded button with smooth hover & press feedback."""

    def __init__(
        self,
        parent,
        text: str,
        command,
        bg: str = THEME["surface_alt"],
        hover_bg: str = "#e5e7eb",
        fg: str = THEME["ink"],
        border: str = THEME["border"],
        font=("Segoe UI", 9, "bold"),
        height: int = 34,
        padx: int = 12,
        radius: int = 8,
    ):
        approx_w = max(56, len(text) * 8 + padx * 2)
        super().__init__(
            parent,
            width=approx_w,
            height=height,
            bg=parent.cget("bg"),
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.text = text
        self.command = command
        self.base_bg = bg
        self.hover_bg = hover_bg
        self.fg = fg
        self.border = border
        self.font = font
        self.radius = radius
        self.enabled = True
        self._hover = False
        self._pressed = False
        self._fill_t = 0.0
        self._anim_id = None

        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self._redraw()

    def set_enabled(self, enabled: bool):
        self.enabled = enabled
        self.configure(cursor="hand2" if enabled else "arrow")
        if not enabled:
            self._hover = False
            self._pressed = False
        self._redraw()

    def set_style(
        self,
        text: str | None = None,
        bg: str | None = None,
        hover_bg: str | None = None,
        fg: str | None = None,
        border: str | None = None,
    ):
        if text is not None:
            self.text = text
        if bg is not None:
            self.base_bg = bg
        if hover_bg is not None:
            self.hover_bg = hover_bg
        if fg is not None:
            self.fg = fg
        if border is not None:
            self.border = border
        self._redraw()

    def _on_enter(self, _e):
        if not self.enabled:
            return
        self._hover = True
        self._start_anim()

    def _on_leave(self, _e):
        self._hover = False
        self._pressed = False
        self._start_anim()

    def _on_press(self, _e):
        if not self.enabled:
            return
        self._pressed = True
        self._redraw()

    def _on_release(self, e):
        was_pressed = self._pressed
        self._pressed = False
        self._redraw()
        if self.enabled and was_pressed and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height():
            if callable(self.command):
                self.command()

    def _start_anim(self):
        if self._anim_id is not None:
            return
        self._step_anim()

    def _step_anim(self):
        target = 1.0 if self._hover else 0.0
        diff = target - self._fill_t
        if abs(diff) < 0.08:
            self._fill_t = target
            self._anim_id = None
            self._redraw()
            return
        self._fill_t += diff * 0.35
        self._redraw()
        self._anim_id = self.after(18, self._step_anim)

    @staticmethod
    def _mix_hex(c1: str, c2: str, t: float) -> str:
        c1 = c1.lstrip("#")
        c2 = c2.lstrip("#")
        if len(c1) != 6 or len(c2) != 6:
            return c2 if t >= 0.5 else c1
        r1, g1, b1 = int(c1[0:2], 16), int(c1[2:4], 16), int(c1[4:6], 16)
        r2, g2, b2 = int(c2[0:2], 16), int(c2[2:4], 16), int(c2[4:6], 16)
        r = int(r1 + (r2 - r1) * t)
        g = int(g1 + (g2 - g1) * t)
        b = int(b1 + (b2 - b1) * t)
        return f"#{r:02x}{g:02x}{b:02x}"

    def _round_rect(self, x1, y1, x2, y2, r, **kwargs):
        r = min(r, (x2 - x1) / 2, (y2 - y1) / 2)
        pts = [
            x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
            x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
            x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
        ]
        return self.create_polygon(pts, smooth=True, splinesteps=12, **kwargs)

    def _redraw(self):
        self.delete("all")
        w = max(24, self.winfo_width())
        h = max(20, self.winfo_height())
        fill = self._mix_hex(self.base_bg, self.hover_bg, self._fill_t)
        if not self.enabled:
            fill = "#f1f5f9"
        y_off = 1 if self._pressed else 0
        self._round_rect(1, 1 + y_off, w - 1, h - 1 + y_off, self.radius, fill=fill, outline=self.border, width=1)
        fg = "#94a3b8" if not self.enabled else self.fg
        self.create_text(w / 2, h / 2 + y_off, text=self.text, fill=fg, font=self.font)


def append_excel_row(values: list[str], excel_path: Path = EXCEL_FILE):
    if excel_path.exists():
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(["Copied Data 1", "Copied Data 2", "Copied Data 3"])
    ws.append(values)
    wb.save(excel_path)


def read_excel_rows(excel_path: Path = EXCEL_FILE) -> list[list[str]]:
    if not excel_path.exists():
        return []
    wb = load_workbook(excel_path, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if any(v is not None and str(v).strip() != "" for v in row):
            rows.append(["" if v is None else str(v) for v in row])
    return rows


class PointerBadge(tk.Toplevel):
    def __init__(self, master, step_idx: int, action: str, size: int, x: int, y: int, selected: bool, on_drag_end, on_select, font_ui: str):
        super().__init__(master)
        self.step_idx = step_idx
        self.action = action
        self.size = size
        self.font_ui = font_ui
        self.active = False
        self.selected = selected
        self.phase = 0.0
        self.paused_anim = False
        self.on_drag_end = on_drag_end
        self.on_select = on_select
        self._drag_dx = 0
        self._drag_dy = 0
        self._dragging = False
        self._after_id = None

        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self._transparent = "#010203"
        self.configure(bg=self._transparent)
        try:
            self.attributes("-transparentcolor", self._transparent)
        except tk.TclError:
            pass

        self.canvas = tk.Canvas(self, bg=self._transparent, highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.set_size(size, x, y)

        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_motion)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)

        self._draw()
        self._schedule_animate()

    def _schedule_animate(self):
        if self.winfo_exists() and not self.paused_anim:
            self._after_id = self.after(90, self._animate)

    def set_paused(self, paused: bool):
        self.paused_anim = paused
        if paused and self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        elif not paused:
            self._draw()
            self._schedule_animate()

    def destroy(self):
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        super().destroy()

    def set_size(self, size: int, cx: int | None = None, cy: int | None = None):
        if cx is None or cy is None:
            cx, cy = self.center()
        self.size = max(16, min(80, int(size)))
        pad = 12
        dim = self.size + pad * 2
        self.canvas.config(width=dim, height=dim)
        self.move_center(cx, cy)
        self._draw()

    def center(self):
        pad = 12
        dim = self.size + pad * 2
        w = self.winfo_width() or dim
        h = self.winfo_height() or dim
        return self.winfo_x() + w // 2, self.winfo_y() + h // 2

    def move_center(self, cx: int, cy: int):
        pad = 12
        dim = self.size + pad * 2
        self.geometry(f"{dim}x{dim}+{int(cx - dim // 2)}+{int(cy - dim // 2)}")

    def configure_badge(self, step_idx: int, action: str, size: int, pos: tuple[int, int], active: bool, selected: bool):
        size_changed = int(size) != self.size
        self.step_idx = step_idx
        self.action = action
        self.active = active
        self.selected = selected
        if size_changed:
            self.set_size(size, pos[0], pos[1])
        else:
            self.move_center(pos[0], pos[1])
            self._draw()

    def _color(self):
        return "#16a34a" if self.active else ACTION_COLORS.get(self.action, "#eab308")

    def _draw(self):
        self.canvas.delete("all")
        pad = 12
        dim = self.size + pad * 2
        cx = cy = dim / 2
        r = self.size / 2
        fill = self._color()

        pulse = (0.5 - abs(self.phase - 0.5)) * 2.0
        ring_r = r + (2 + pulse * (7 if self.active else (5 if self.selected else 2)))
        ring_color = "#16a34a" if self.active else (THEME["ink"] if self.selected else fill)
        ring_width = 3 if (self.active or self.selected) else 1

        self.canvas.create_oval(cx - ring_r, cy - ring_r, cx + ring_r, cy + ring_r, outline=ring_color, width=ring_width)
        self.canvas.create_oval(
            cx - r, cy - r, cx + r, cy + r,
            fill=fill, outline=THEME["ink"] if self.selected else "#ffffff",
            width=3 if self.selected else 2,
        )
        dot_r = max(2, int(self.size * 0.08))
        self.canvas.create_oval(cx - dot_r, cy - dot_r, cx + dot_r, cy + dot_r, fill="#ffffff", outline="")
        font_sz = max(8, int(self.size * 0.34))
        text_fg = "#ffffff" if fill != "#eab308" else THEME["ink"]
        self.canvas.create_text(cx, cy - r * 0.26, text=f"{self.step_idx + 1}", fill=text_fg, font=(self.font_ui, font_sz, "bold"))

    def _animate(self):
        if not self.winfo_exists() or self.paused_anim:
            return
        step = 0.14 if self.active else (0.09 if self.selected else 0.05)
        self.phase = (self.phase + step) % 1.0
        self._draw()
        self._schedule_animate()

    def _on_press(self, event):
        self._dragging = False
        self._drag_dx = event.x
        self._drag_dy = event.y
        self.on_select(self.step_idx)

    def _on_motion(self, event):
        self._dragging = True
        nx = self.winfo_x() + (event.x - self._drag_dx)
        ny = self.winfo_y() + (event.y - self._drag_dy)
        self.geometry(f"+{nx}+{ny}")

    def _on_release(self, _event):
        cx, cy = self.center()
        self.on_drag_end(self.step_idx, (int(cx), int(cy)), moved=self._dragging)
        self._dragging = False


class TopStepperTray(tk.Toplevel):
    """Thin top-center stepper bar with smooth animated fill and auto-scaling checkpoints."""

    def __init__(self, master, app):
        super().__init__(master)
        self.app = app
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg=THEME["ink"])

        width = min(780, max(460, int(self.winfo_screenwidth() * 0.50)))
        height = 58
        x = max(0, (self.winfo_screenwidth() - width) // 2)
        self.geometry(f"{width}x{height}+{x}+6")

        outer = tk.Frame(self, bg=THEME["yellow"], padx=1, pady=1)
        outer.pack(fill="both", expand=True)
        bar = tk.Frame(outer, bg=THEME["surface"], padx=10, pady=5)
        bar.pack(fill="both", expand=True)

        self.loop_lbl = tk.Label(bar, text="L1", fg=THEME["ink"], bg=THEME["yellow"], font=(app.font_mono, 9, "bold"), padx=7, pady=2)
        self.loop_lbl.pack(side="left", padx=(0, 8))

        self.stepper = tk.Canvas(bar, height=44, bg=THEME["surface"], highlightthickness=0)
        self.stepper.pack(side="left", fill="both", expand=True, padx=(0, 8))

        self.pct_lbl = tk.Label(bar, text="0%", fg=THEME["ink"], bg=THEME["surface_alt"], font=(app.font_mono, 9, "bold"), padx=7, pady=2)
        self.pct_lbl.pack(side="left", padx=(0, 6))

        self.run_btn = AnimatedButton(bar, "Run", app.start_run, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(app.font_ui, 8, "bold"), height=28, padx=10, radius=6)
        self.run_btn.pack(side="left", padx=(0, 4))

        self.stop_btn = AnimatedButton(bar, "Stop", app.stop_run, bg=THEME["ink"], hover_bg="#1e293b", fg="#ffffff", border=THEME["ink"], font=(app.font_ui, 8, "bold"), height=28, padx=10, radius=6)
        self.stop_btn.set_enabled(False)
        self.stop_btn.pack(side="left", padx=(0, 4))

        AnimatedButton(bar, "UI", app.focus_main, bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["ink"], border=THEME["border"], font=(app.font_ui, 8, "bold"), height=28, padx=8, radius=6).pack(side="left")

        self.stepper.bind("<Configure>", lambda _e: self.redraw())
        self._current_step = 0
        self._total_steps = 0
        self._loop_num = 1
        self._running = False
        self._anim_ratio = 0.0
        self._anim_id = None

    def destroy(self):
        if self._anim_id is not None:
            try:
                self.after_cancel(self._anim_id)
            except tk.TclError:
                pass
            self._anim_id = None
        super().destroy()

    def update_state(self, current_step: int, total_steps: int, loop_num: int, running: bool):
        self._current_step = max(0, current_step)
        self._total_steps = max(0, total_steps)
        self._loop_num = max(1, loop_num)
        self._running = running

        self.loop_lbl.config(text=f"L{self._loop_num}")
        self.run_btn.set_enabled(not running)
        self.stop_btn.set_enabled(running)
        pct = int((self._current_step / self._total_steps) * 100) if self._total_steps > 0 else 0
        self.pct_lbl.config(text=f"{pct}%")
        self._start_fill_anim()

    def _start_fill_anim(self):
        if self._anim_id is not None:
            return
        self._step_fill_anim()

    def _step_fill_anim(self):
        target = (self._current_step / self._total_steps) if self._total_steps > 0 else 0.0
        diff = target - self._anim_ratio
        if abs(diff) < 0.015:
            self._anim_ratio = target
            self._anim_id = None
            self.redraw()
            return
        self._anim_ratio += diff * 0.28
        self.redraw()
        self._anim_id = self.after(18, self._step_fill_anim)

    def redraw(self):
        c = self.stepper
        c.delete("all")
        w = max(120, c.winfo_width())
        cy = 15

        total = self._total_steps
        cur = min(self._current_step, total)
        if total <= 0:
            c.create_line(14, cy, w - 14, cy, fill=THEME["border"], width=4, capstyle="round")
            c.create_text(w / 2, cy + 17, text="0%", fill=THEME["muted"], font=(self.app.font_ui, 8))
            return

        if total <= 8:
            indices = list(range(total))
            compact = False
        else:
            window = 7
            start = max(0, min(cur - 1 - window // 2, total - window))
            indices = list(range(start, start + window))
            compact = True

        margin = 16
        span = max(20, w - margin * 2)
        count = len(indices)
        coords = [margin + (span * i / (count - 1)) if count > 1 else w / 2 for i in range(count)]

        c.create_line(coords[0], cy, coords[-1], cy, fill=THEME["border"], width=4, capstyle="round")

        fill_x = coords[0] + (coords[-1] - coords[0]) * max(0.0, min(1.0, self._anim_ratio))
        if fill_x > coords[0]:
            c.create_line(coords[0], cy, fill_x, cy, fill=THEME["yellow_hover"], width=4, capstyle="round")

        for i, step_idx in enumerate(indices):
            x = coords[i]
            done = (step_idx + 1) < cur
            now = (step_idx + 1) == cur
            r = 7.5 if now else 6
            outer = "#16a34a" if now else (THEME["yellow_hover"] if done else "#94a3b8")
            inner = THEME["yellow_hover"] if done else ("#16a34a" if now else THEME["surface"])
            c.create_oval(x - r, cy - r, x + r, cy + r, fill=outer, outline=outer, width=2)
            c.create_oval(x - r + 3, cy - r + 3, x + r - 3, cy + r - 3, fill=inner, outline="")

            pct = int(((step_idx + 1) / total) * 100)
            label = f"#{step_idx + 1}" if compact else f"{pct}%"
            c.create_text(
                x, cy + 18, text=label,
                fill=THEME["ink"] if now else THEME["muted"],
                font=(self.app.font_ui, 7, "bold" if now else "normal"),
            )


class LenzerOverlayApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.font_ui = pick_font_family(root, ("Bahnschrift", "Segoe UI Variable Display", "Segoe UI", "Helvetica Neue"), "TkDefaultFont")
        self.font_mono = pick_font_family(root, ("JetBrains Mono", "Cascadia Code", "Consolas"), "TkFixedFont")

        self.root.title("LENZER Overlay Pro")
        self.root.configure(bg=THEME["bg"])
        self.root.geometry("620x910")
        self.root.minsize(540, 700)

        self.is_running = False
        self.stop_event = threading.Event()
        self.top_tray: TopStepperTray | None = None
        self.badges: list[PointerBadge] = []
        self.badges_visible = True
        self.active_tab = "runner"
        self.current_loop = 1
        self.excel_rows = read_excel_rows()
        self.excel_row_idx = 0
        self._pulse_phase = 0.0
        self._progress_ratio = 0.0

        sw = max(800, self.root.winfo_screenwidth())
        sh = max(600, self.root.winfo_screenheight())
        bx, by = int(sw * 0.45), int(sh * 0.35)

        self.steps = [
            {"action": "Click", "scroll": -5, "scroll_h": 0, "text": "", "key": "enter", "delay_ms": 40, "pos": (bx, by), "end_pos": (bx + 120, by)},
            {"action": "Click + Copy", "scroll": -5, "scroll_h": 0, "text": "", "key": "enter", "delay_ms": 120, "pos": (bx + 50, by + 40), "end_pos": (bx + 170, by + 40)},
            {"action": "Scroll", "scroll": -5, "scroll_h": 0, "text": "", "key": "enter", "delay_ms": 40, "pos": (bx + 100, by + 80), "end_pos": (bx + 220, by + 80)},
            {"action": "Paste Excel Row", "scroll": -5, "scroll_h": 0, "text": "", "key": "enter", "delay_ms": 50, "pos": (bx + 150, by + 120), "end_pos": (bx + 270, by + 120)},
        ]
        self.selected_index = 0

        self._build_ui()
        self._sync_badges()
        self.select_step(self.selected_index)
        self._animate_status_pulse()

        self.root.bind("<Escape>", lambda _e: self.stop_run())
        self.root.bind("<F5>", lambda _e: self.start_run())
        self.root.bind("<Control-Shift-C>", lambda _e: self.capture_cursor_for_selected())
        self.root.bind("<Delete>", lambda _e: self.delete_selected())

    def open_about_modal(self):
        win = tk.Toplevel(self.root)
        win.title("About LENZER")
        win.configure(bg=THEME["surface"])
        win.attributes("-topmost", True)
        win.resizable(False, False)

        logo = tk.Canvas(win, bg=THEME["surface"], highlightthickness=0)
        logo.pack(pady=(18, 8))
        draw_lenzer_logo(logo, size=64)

        tk.Label(win, text="LENZER Overlay Pro", bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 14, "bold")).pack()
        tk.Label(win, text="Made by ARMAGHAN ALI", bg=THEME["surface"], fg="#334155", font=(self.font_ui, 10, "bold")).pack(pady=(4, 2))
        tk.Label(win, text="armaghanali304@gmail.com", bg=THEME["surface"], fg=THEME["muted"], font=(self.font_mono, 9)).pack(pady=(0, 14))

        AnimatedButton(win, "Close", win.destroy, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 9, "bold"), height=32, padx=18, radius=7).pack(pady=(0, 16))

    @staticmethod
    def _gap_type_label(delay_ms: int) -> str:
        if delay_ms <= 20:
            return "Turbo"
        if delay_ms <= 80:
            return "Fast"
        if delay_ms <= 250:
            return "Safe"
        return "Custom"

    def _sync_gap_button(self, step: dict | None):
        if not hasattr(self, "gap_btn"):
            return
        if not step:
            self.gap_btn.set_style(text="Gap: --", bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["muted"], border=THEME["border"])
            return
        ms = int(step.get("delay_ms", 40))
        kind = self._gap_type_label(ms)
        bg = THEME["success_bg"] if kind == "Turbo" else (THEME["yellow_soft"] if kind == "Fast" else "#e0e7ff")
        hover = "#bbf7d0" if kind == "Turbo" else ("#fef08a" if kind == "Fast" else "#c7d2fe")
        self.gap_btn.set_style(text=f"Gap: {ms}ms ({kind})", bg=bg, hover_bg=hover, fg=THEME["ink"], border=THEME["border_strong"])

    def cycle_step_gap(self):
        if not (0 <= self.selected_index < len(self.steps)):
            return
        presets = [15, 40, 120, 350]
        cur = int(self.steps[self.selected_index].get("delay_ms", 40))
        nxt = next((p for p in presets if p > cur), presets[0])
        self.steps[self.selected_index]["delay_ms"] = nxt
        self.delay_var.set(nxt)
        self._refresh_view(active_idx=self.selected_index)

    def open_gap_popup(self):
        if not (0 <= self.selected_index < len(self.steps)):
            return
        pop = tk.Toplevel(self.root)
        pop.title("Step Time Gap")
        pop.configure(bg=THEME["surface"])
        pop.attributes("-topmost", True)
        pop.resizable(False, False)

        tk.Label(pop, text="Gap after step (ms)", bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 10, "bold")).pack(padx=18, pady=(14, 6))
        var = tk.IntVar(value=int(self.steps[self.selected_index].get("delay_ms", 40)))
        entry = tk.Entry(pop, textvariable=var, bg=THEME["surface_alt"], fg=THEME["ink"], relief="solid", bd=1, width=14, font=(self.font_mono, 10), justify="center")
        entry.pack(padx=18, pady=(0, 8))
        entry.focus_set()

        apply_all_var = tk.BooleanVar(value=False)
        tk.Checkbutton(pop, text="Apply to all steps", variable=apply_all_var, bg=THEME["surface"], fg=THEME["ink"], activebackground=THEME["surface"], font=(self.font_ui, 9)).pack(pady=(0, 10))

        def apply():
            try:
                ms = max(0, min(10000, int(var.get())))
            except (tk.TclError, ValueError):
                ms = 40
            if apply_all_var.get():
                for step in self.steps:
                    step["delay_ms"] = ms
            else:
                self.steps[self.selected_index]["delay_ms"] = ms
            self.delay_var.set(ms)
            self._refresh_view(active_idx=self.selected_index)
            pop.destroy()

        AnimatedButton(pop, "Apply Gap", apply, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 9, "bold"), height=32, padx=16, radius=7).pack(pady=(0, 14))

    def _build_ui(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TCombobox", fieldbackground=THEME["surface_alt"], background=THEME["surface"], foreground=THEME["ink"], bordercolor=THEME["border"], font=(self.font_ui, 9))

        nav = tk.Frame(self.root, bg=THEME["surface"], highlightbackground=THEME["border"], highlightthickness=1, height=62)
        nav.pack(fill="x")
        nav.pack_propagate(False)

        brand = tk.Frame(nav, bg=THEME["surface"])
        brand.pack(side="left", padx=(14, 12))
        logo = tk.Canvas(brand, bg=THEME["surface"], highlightthickness=0, cursor="hand2")
        logo.pack(side="left", padx=(0, 8))
        draw_lenzer_logo(logo, size=34)
        logo.bind("<Button-1>", lambda _e: self.open_about_modal())

        credit_box = tk.Frame(brand, bg=THEME["surface"], cursor="hand2")
        credit_box.pack(side="left")
        lbl_name = tk.Label(credit_box, text="LENZER", bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 12, "bold"), cursor="hand2")
        lbl_name.pack(anchor="w")
        lbl_credit = tk.Label(credit_box, text="ARMAGHAN ALI • armaghanali304@gmail.com", bg=THEME["surface"], fg=THEME["muted"], font=(self.font_mono, 7), cursor="hand2")
        lbl_credit.pack(anchor="w")
        for w in (credit_box, lbl_name, lbl_credit):
            w.bind("<Button-1>", lambda _e: self.open_about_modal())

        self.nav_btns = {}
        for key, label in [("runner", "Runner"), ("actions", "Actions"), ("excel", "Excel"), ("profiles", "Profiles")]:
            b = AnimatedButton(
                nav, label, lambda k=key: self.switch_tab(k),
                bg=THEME["yellow"] if key == "runner" else THEME["surface"],
                hover_bg=THEME["yellow_hover"] if key == "runner" else THEME["surface_alt"],
                fg=THEME["ink"] if key == "runner" else THEME["muted"],
                border=THEME["yellow"] if key == "runner" else THEME["surface"],
                font=(self.font_ui, 9, "bold"), height=34, padx=11, radius=8,
            )
            b.pack(side="left", padx=(0, 4))
            self.nav_btns[key] = b

        right_nav = tk.Frame(nav, bg=THEME["surface"])
        right_nav.pack(side="right", padx=12)

        self.pulse_canvas = tk.Canvas(right_nav, width=78, height=28, bg=THEME["surface_alt"], highlightthickness=1, highlightbackground=THEME["border"])
        self.pulse_canvas.pack(side="left", padx=(0, 6))

        AnimatedButton(right_nav, "Top Tray", self.toggle_top_tray, bg=THEME["ink"], hover_bg="#1e293b", fg="#ffffff", border=THEME["ink"], font=(self.font_ui, 8, "bold"), height=30, padx=10, radius=7).pack(side="left")

        self.progress_canvas = tk.Canvas(self.root, height=4, bg=THEME["border"], highlightthickness=0)
        self.progress_canvas.pack(fill="x")
        self.progress_canvas.bind("<Configure>", lambda _e: self._draw_progress_bar())

        outer = tk.Frame(self.root, bg=THEME["bg"])
        outer.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(outer, bg=THEME["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical", command=self.canvas.yview)
        self.body = tk.Frame(self.canvas, bg=THEME["bg"])
        self.body.bind("<Configure>", lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        win_id = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfig(win_id, width=e.width))
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        kpi_row = tk.Frame(self.body, bg=THEME["bg"])
        kpi_row.pack(fill="x", padx=16, pady=(14, 10))
        self.kpi_state = self._make_kpi(kpi_row, "ACTIVE STATE", "01 / 04", THEME["yellow_soft"])
        self.kpi_loop = self._make_kpi(kpi_row, "LOOP ROUND", "1", THEME["surface_alt"])
        self.kpi_excel = self._make_kpi(kpi_row, "EXCEL ROWS", str(len(self.excel_rows)), THEME["surface_alt"])

        self.tab_frames = {}
        for k in ("runner", "actions", "excel", "profiles"):
            self.tab_frames[k] = tk.Frame(self.body, bg=THEME["bg"])

        self._build_runner_tab(self.tab_frames["runner"])
        self._build_actions_tab(self.tab_frames["actions"])
        self._build_excel_tab(self.tab_frames["excel"])
        self._build_profiles_tab(self.tab_frames["profiles"])
        self.switch_tab("runner")

    def _animate_status_pulse(self):
        self._pulse_phase = (self._pulse_phase + (0.16 if self.is_running else 0.05)) % 1.0
        c = self.pulse_canvas
        c.delete("all")
        dot_color = "#16a34a" if self.is_running else "#94a3b8"
        label = "LIVE" if self.is_running else "IDLE"
        r = 4 + (1.5 if self.is_running else 0.4) * (0.5 - abs(self._pulse_phase - 0.5)) * 2.0
        c.create_oval(14 - r, 14 - r, 14 + r, 14 + r, fill=dot_color, outline="")
        c.create_text(46, 14, text=label, fill=THEME["ink"], font=(self.font_mono, 8, "bold"))
        self.root.after(70, self._animate_status_pulse)

    def _draw_progress_bar(self):
        c = self.progress_canvas
        c.delete("all")
        w = max(1, c.winfo_width())
        fill_w = int(w * max(0.0, min(1.0, self._progress_ratio)))
        if fill_w > 0:
            c.create_rectangle(0, 0, fill_w, 4, fill=THEME["yellow_hover"], outline="")

    def _make_kpi(self, parent, title: str, value: str, accent_bg: str):
        f = tk.Frame(parent, bg=THEME["surface"], highlightbackground=THEME["border"], highlightthickness=1, padx=14, pady=10)
        f.pack(side="left", fill="x", expand=True, padx=(0, 8))
        tk.Label(f, text=title, bg=THEME["surface"], fg=THEME["muted"], font=(self.font_ui, 7, "bold")).pack(anchor="w")
        lbl = tk.Label(f, text=value, bg=accent_bg, fg=THEME["ink"], font=(self.font_mono, 12, "bold"), padx=8, pady=3)
        lbl.pack(anchor="w", pady=(4, 0))
        return lbl

    def switch_tab(self, key: str):
        self.active_tab = key
        for f in self.tab_frames.values():
            f.pack_forget()
        self.tab_frames[key].pack(fill="both", expand=True, padx=16, pady=(0, 16))
        for k, btn in self.nav_btns.items():
            active = k == key
            btn.set_style(
                bg=THEME["yellow"] if active else THEME["surface"],
                hover_bg=THEME["yellow_hover"] if active else THEME["surface_alt"],
                fg=THEME["ink"] if active else THEME["muted"],
                border=THEME["yellow"] if active else THEME["surface"],
            )

    def _card(self, parent, title: str):
        f = tk.Frame(parent, bg=THEME["surface"], highlightbackground=THEME["border"], highlightthickness=1, padx=14, pady=12)
        f.pack(fill="x", pady=(0, 10))
        tk.Label(f, text=title, bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 9, "bold")).pack(anchor="w", pady=(0, 8))
        return f

    def _build_runner_tab(self, parent):
        c1 = self._card(parent, "ACTIVE STEP & CONTROLS")
        row = tk.Frame(c1, bg=THEME["surface"])
        row.pack(fill="x")
        self.coord_lbl = tk.Label(row, text="POS: (0, 0) -> END: (0, 0)", bg=THEME["surface_alt"], fg=THEME["ink"], font=(self.font_mono, 8, "bold"), padx=10, pady=6)
        self.coord_lbl.pack(side="left")
        AnimatedButton(row, "Capture  Ctrl+Shift+C", self.capture_cursor_for_selected, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 8, "bold"), height=28, padx=10, radius=7).pack(side="right")

        gap_bar = tk.Frame(c1, bg=THEME["surface"])
        gap_bar.pack(fill="x", pady=(10, 0))
        self.gap_btn = AnimatedButton(gap_bar, "Gap: 40ms (Fast)", self.cycle_step_gap, bg=THEME["yellow_soft"], hover_bg="#fef08a", fg=THEME["ink"], border=THEME["border_strong"], font=(self.font_mono, 8, "bold"), height=32, padx=10, radius=7)
        self.gap_btn.pack(side="left", padx=(0, 6))
        AnimatedButton(gap_bar, "Set Gap ms", self.open_gap_popup, bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["ink"], border=THEME["border"], font=(self.font_ui, 8, "bold"), height=32, padx=10, radius=7).pack(side="left")
        AnimatedButton(gap_bar, "Delete Step", self.delete_selected, bg=THEME["danger_bg"], hover_bg=THEME["danger_hover"], fg=THEME["danger_fg"], border="#fecaca", font=(self.font_ui, 8, "bold"), height=32, padx=12, radius=7).pack(side="right")

        run_bar = tk.Frame(c1, bg=THEME["surface"])
        run_bar.pack(fill="x", pady=(10, 0))
        self.run_btn = AnimatedButton(run_bar, "Run  (F5)", self.start_run, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 10, "bold"), height=40, padx=16, radius=9)
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.stop_btn = AnimatedButton(run_bar, "Stop  (Esc)", self.stop_run, bg=THEME["ink"], hover_bg="#1e293b", fg="#ffffff", border=THEME["ink"], font=(self.font_ui, 10, "bold"), height=40, padx=16, radius=9)
        self.stop_btn.set_enabled(False)
        self.stop_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.dots_btn = AnimatedButton(run_bar, "Hide Dots", self.toggle_badges, bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["ink"], border=THEME["border"], font=(self.font_ui, 9, "bold"), height=40, padx=12, radius=9)
        self.dots_btn.pack(side="left")

        c2 = self._card(parent, "SPEED, SIZE & LOOPS")
        self.speed_var = tk.DoubleVar(value=2.0)
        self._slider(c2, "Speed Multiplier", 0.5, 5.0, 0.25, self.speed_var, lambda v: f"{float(v):.2f}x")
        self.size_var = tk.IntVar(value=32)
        self._slider(c2, "Badge Size", 16, 72, 1, self.size_var, lambda v: f"{int(float(v))} px", on_change=self._on_size_change)

        opt = tk.Frame(c2, bg=THEME["surface"])
        opt.pack(fill="x", pady=(8, 0))
        self.hide_on_run_var = tk.BooleanVar(value=True)
        tk.Checkbutton(opt, text="Auto-hide dots during run", variable=self.hide_on_run_var, bg=THEME["surface"], fg=THEME["muted"], activebackground=THEME["surface"], font=(self.font_ui, 8)).pack(side="left")
        tk.Label(opt, text="Loops:", bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 8, "bold")).pack(side="left", padx=(16, 4))
        self.loops_var = tk.IntVar(value=1)
        tk.Spinbox(opt, from_=1, to=9999, textvariable=self.loops_var, width=6, bg=THEME["surface_alt"], fg=THEME["ink"], relief="solid", bd=1, font=(self.font_mono, 9)).pack(side="left")

        c3 = self._card(parent, "SEQUENCE")
        btns = tk.Frame(c3, bg=THEME["surface"])
        btns.pack(fill="x", pady=(0, 8))
        for txt, cmd, danger, highlight in [
            ("+ Before", lambda: self.insert_step_relative(-1), False, True),
            ("+ After", lambda: self.insert_step_relative(1), False, True),
            ("+ End", lambda: self.add_action("Click"), False, False),
            ("Up", lambda: self.move_selected(-1), False, False),
            ("Down", lambda: self.move_selected(1), False, False),
            ("Delete", self.delete_selected, True, False),
        ]:
            AnimatedButton(
                btns, txt, cmd,
                bg=THEME["danger_bg"] if danger else (THEME["yellow_soft"] if highlight else THEME["surface_alt"]),
                hover_bg=THEME["danger_hover"] if danger else ("#fef08a" if highlight else "#e5e7eb"),
                fg=THEME["danger_fg"] if danger else THEME["ink"],
                border="#fecaca" if danger else (THEME["border_strong"] if highlight else THEME["border"]),
                font=(self.font_ui, 8, "bold"), height=28, padx=7, radius=6,
            ).pack(side="left", padx=(0, 4))

        self.seq_list = tk.Listbox(
            c3, bg=THEME["surface_alt"], fg=THEME["ink"],
            selectbackground=THEME["yellow"], selectforeground=THEME["ink"],
            relief="solid", bd=1, font=(self.font_mono, 9), height=11,
            activestyle="none", exportselection=False,
        )
        self.seq_list.pack(fill="x")
        self.seq_list.bind("<<ListboxSelect>>", self._on_list_select)

    def _slider(self, parent, label, frm, to, res, var, fmt, on_change=None):
        hdr = tk.Frame(parent, bg=THEME["surface"])
        hdr.pack(fill="x")
        tk.Label(hdr, text=label, bg=THEME["surface"], fg=THEME["ink"], font=(self.font_ui, 8, "bold")).pack(side="left")
        lbl = tk.Label(hdr, text=fmt(var.get()), bg=THEME["surface"], fg=THEME["ink"], font=(self.font_mono, 8, "bold"))
        lbl.pack(side="right")

        def cb(val):
            lbl.config(text=fmt(val))
            if on_change:
                on_change(val)

        tk.Scale(
            parent, from_=frm, to=to, resolution=res, orient="horizontal", variable=var,
            bg=THEME["surface"], fg=THEME["ink"], highlightthickness=0, troughcolor=THEME["surface_alt"],
            activebackground=THEME["yellow_hover"], command=cb,
        ).pack(fill="x")

    def _build_actions_tab(self, parent):
        c = self._card(parent, "STEP EDITOR")
        self.action_var = tk.StringVar(value="Click")
        self.scroll_var = tk.IntVar(value=-5)
        self.scroll_h_var = tk.IntVar(value=0)
        self.delay_var = tk.IntVar(value=40)
        self.key_var = tk.StringVar(value="enter")
        self.text_var = tk.StringVar()

        r1 = tk.Frame(c, bg=THEME["surface"])
        r1.pack(fill="x", pady=4)
        tk.Label(r1, text="Action", bg=THEME["surface"], fg=THEME["muted"], width=10, anchor="w", font=(self.font_ui, 9)).pack(side="left")
        combo = ttk.Combobox(r1, textvariable=self.action_var, values=ACTIONS, state="readonly", width=26)
        combo.pack(side="left")
        combo.bind("<<ComboboxSelected>>", lambda _e: self.update_selected_step())

        r2 = tk.Frame(c, bg=THEME["surface"])
        r2.pack(fill="x", pady=4)
        for lbl, var, w in [("Scroll V", self.scroll_var, 6), ("Scroll H", self.scroll_h_var, 6), ("Delay ms", self.delay_var, 6)]:
            tk.Label(r2, text=lbl, bg=THEME["surface"], fg=THEME["muted"], font=(self.font_ui, 8)).pack(side="left", padx=(0, 3))
            tk.Spinbox(r2, from_=-100, to=2000, textvariable=var, width=w, bg=THEME["surface_alt"], fg=THEME["ink"], relief="solid", bd=1, font=(self.font_mono, 9)).pack(side="left", padx=(0, 10))

        r3 = tk.Frame(c, bg=THEME["surface"])
        r3.pack(fill="x", pady=4)
        tk.Label(r3, text="Key", bg=THEME["surface"], fg=THEME["muted"], width=10, anchor="w", font=(self.font_ui, 9)).pack(side="left")
        tk.Entry(r3, textvariable=self.key_var, bg=THEME["surface_alt"], fg=THEME["ink"], relief="solid", bd=1, width=14, font=(self.font_mono, 9)).pack(side="left", padx=(0, 8))
        tk.Label(r3, text="Text", bg=THEME["surface"], fg=THEME["muted"], font=(self.font_ui, 9)).pack(side="left", padx=(0, 4))
        tk.Entry(r3, textvariable=self.text_var, bg=THEME["surface_alt"], fg=THEME["ink"], relief="solid", bd=1, font=(self.font_ui, 9)).pack(side="left", fill="x", expand=True)

        br = tk.Frame(c, bg=THEME["surface"])
        br.pack(fill="x", pady=(10, 0))
        AnimatedButton(br, "Insert Before", lambda: self.insert_step_relative(-1), bg=THEME["yellow_soft"], hover_bg="#fef08a", fg=THEME["ink"], border=THEME["border_strong"], font=(self.font_ui, 9, "bold"), height=34, radius=8).pack(side="left", fill="x", expand=True, padx=(0, 6))
        AnimatedButton(br, "Insert After", lambda: self.insert_step_relative(1), bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 9, "bold"), height=34, radius=8).pack(side="left", fill="x", expand=True, padx=(0, 6))
        AnimatedButton(br, "Update Step", self.update_selected_step, bg=THEME["ink"], hover_bg="#1e293b", fg="#ffffff", border=THEME["ink"], font=(self.font_ui, 9, "bold"), height=34, radius=8).pack(side="left", fill="x", expand=True, padx=(0, 6))
        AnimatedButton(br, "Capture End", self.capture_swipe_end, bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["ink"], border=THEME["border"], font=(self.font_ui, 9, "bold"), height=34, radius=8).pack(side="left", fill="x", expand=True)

    def _build_excel_tab(self, parent):
        c = self._card(parent, "RESULTS.XLSX BRIDGE")
        self.excel_status = tk.Label(c, text=f"File: {EXCEL_FILE.resolve()} | Rows: {len(self.excel_rows)}", bg=THEME["surface"], fg=THEME["muted"], font=(self.font_mono, 8), anchor="w")
        self.excel_status.pack(fill="x", pady=(0, 8))
        row = tk.Frame(c, bg=THEME["surface"])
        row.pack(fill="x")
        AnimatedButton(row, "Reload Rows", self.reload_excel, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 8, "bold"), height=32, padx=12, radius=7).pack(side="left", padx=(0, 8))
        AnimatedButton(row, "Reset Row Pointer", self.reset_excel_ptr, bg=THEME["surface_alt"], hover_bg="#e5e7eb", fg=THEME["ink"], border=THEME["border"], font=(self.font_ui, 8, "bold"), height=32, padx=12, radius=7).pack(side="left")
        self.log_excel_var = tk.BooleanVar(value=True)
        tk.Checkbutton(c, text="Append copied values to results.xlsx automatically", variable=self.log_excel_var, bg=THEME["surface"], fg=THEME["ink"], activebackground=THEME["surface"], font=(self.font_ui, 9)).pack(anchor="w", pady=(10, 0))

    def _build_profiles_tab(self, parent):
        c = self._card(parent, "SEQUENCE PROFILES (JSON)")
        row = tk.Frame(c, bg=THEME["surface"])
        row.pack(fill="x")
        AnimatedButton(row, "Save Profile", self.save_profile, bg=THEME["yellow"], hover_bg=THEME["yellow_hover"], fg=THEME["ink"], border=THEME["yellow"], font=(self.font_ui, 9, "bold"), height=34, padx=14, radius=8).pack(side="left", padx=(0, 8))
        AnimatedButton(row, "Load Profile", self.load_profile, bg=THEME["ink"], hover_bg="#1e293b", fg="#ffffff", border=THEME["ink"], font=(self.font_ui, 9, "bold"), height=34, padx=14, radius=8).pack(side="left", padx=(0, 8))
        AnimatedButton(row, "Clear Steps", self.clear_all, bg=THEME["danger_bg"], hover_bg=THEME["danger_hover"], fg=THEME["danger_fg"], border="#fecaca", font=(self.font_ui, 9, "bold"), height=34, padx=14, radius=8).pack(side="left")

    def focus_main(self):
        self.root.deiconify()
        self.root.lift()

    def toggle_top_tray(self):
        if self.top_tray is not None and self.top_tray.winfo_exists():
            self.top_tray.destroy()
            self.top_tray = None
            return
        self.top_tray = TopStepperTray(self.root, self)
        cur = (self.selected_index + 1) if self.selected_index >= 0 else 0
        self.top_tray.update_state(cur, len(self.steps), self.current_loop, self.is_running)

    def reload_excel(self):
        self.excel_rows = read_excel_rows()
        self.excel_row_idx = 0
        self.kpi_excel.config(text=str(len(self.excel_rows)))
        self.excel_status.config(text=f"File: {EXCEL_FILE.resolve()} | Rows: {len(self.excel_rows)}")

    def reset_excel_ptr(self):
        self.excel_row_idx = 0

    def save_profile(self):
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON", "*.json")])
        if path:
            Path(path).write_text(json.dumps(self.steps, indent=2), encoding="utf-8")

    def load_profile(self):
        path = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if path:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if isinstance(data, list):
                self.steps = data
                self.selected_index = 0 if data else -1
                self._sync_badges()
                self._refresh_view()

    def _on_size_change(self, val):
        size = int(float(val))
        for i, b in enumerate(self.badges):
            if i < len(self.steps) and b.winfo_exists():
                pos = self.steps[i].get("pos") or (300, 300)
                b.set_size(size, pos[0], pos[1])

    def _on_list_select(self, _e):
        sel = self.seq_list.curselection()
        if sel:
            self.select_step(int(sel[0]))

    def select_step(self, idx: int, active_idx: int = -1):
        if 0 <= idx < len(self.steps):
            self.selected_index = idx
            s = self.steps[idx]
            self.action_var.set(s.get("action", "Click"))
            self.scroll_var.set(int(s.get("scroll", -5)))
            self.scroll_h_var.set(int(s.get("scroll_h", 0)))
            self.delay_var.set(int(s.get("delay_ms", 40)))
            self.key_var.set(s.get("key", "enter"))
            self.text_var.set(s.get("text", ""))
        else:
            self.selected_index = -1
        self._refresh_view(active_idx=active_idx)

    def _on_badge_drag_end(self, idx: int, pos: tuple[int, int], moved: bool):
        if 0 <= idx < len(self.steps):
            if moved:
                self.steps[idx]["pos"] = pos
            self.select_step(idx)

    def _sync_badges(self, active_idx: int = -1):
        if not self.badges_visible:
            for b in self.badges:
                if b.winfo_exists():
                    b.withdraw()
            return

        size = int(self.size_var.get())
        while len(self.badges) > len(self.steps):
            self.badges.pop().destroy()

        for i, s in enumerate(self.steps):
            pos = tuple(s.get("pos") or (300 + i * 24, 260 + i * 24))
            selected = i == self.selected_index
            active = i == active_idx
            if i < len(self.badges) and self.badges[i].winfo_exists():
                b = self.badges[i]
                b.deiconify()
                b.configure_badge(i, s["action"], size, pos, active, selected)
            else:
                b = PointerBadge(self.root, i, s["action"], size, pos[0], pos[1], selected, self._on_badge_drag_end, lambda idx: self.select_step(idx), self.font_ui)
                self.badges.append(b)

    def toggle_badges(self):
        self.badges_visible = not self.badges_visible
        self.dots_btn.set_style(text="Hide Dots" if self.badges_visible else "Show Dots")
        self._sync_badges()

    def capture_cursor_for_selected(self):
        if 0 <= self.selected_index < len(self.steps):
            p = pyautogui.position()
            self.steps[self.selected_index]["pos"] = (int(p.x), int(p.y))
            self._sync_badges()
            self._refresh_view()

    def capture_swipe_end(self):
        if 0 <= self.selected_index < len(self.steps):
            p = pyautogui.position()
            self.steps[self.selected_index]["end_pos"] = (int(p.x), int(p.y))
            self._refresh_view()

    def _build_new_step(self, action: str, pos: tuple[int, int]) -> dict:
        return {
            "action": action,
            "scroll": int(self.scroll_var.get()),
            "scroll_h": int(self.scroll_h_var.get()),
            "text": self.text_var.get(),
            "key": self.key_var.get().strip() or "enter",
            "delay_ms": int(self.delay_var.get()),
            "pos": pos,
            "end_pos": (pos[0] + 150, pos[1]),
        }

    def insert_step_relative(self, offset: int):
        action = self.action_var.get() or "Click"
        if not self.steps:
            self.add_action(action)
            return

        anchor_idx = self.selected_index if 0 <= self.selected_index < len(self.steps) else len(self.steps) - 1
        insert_at = max(0, min(len(self.steps), anchor_idx + (0 if offset < 0 else 1)))

        anchor_pos = tuple(self.steps[anchor_idx].get("pos") or (400, 300))
        if insert_at < len(self.steps):
            next_pos = tuple(self.steps[insert_at].get("pos") or anchor_pos)
            pos = ((anchor_pos[0] + next_pos[0]) // 2, (anchor_pos[1] + next_pos[1]) // 2)
        else:
            pos = (anchor_pos[0] + 36, anchor_pos[1] + 28)

        self.steps.insert(insert_at, self._build_new_step(action, pos))
        self.selected_index = insert_at
        self._sync_badges()
        self._refresh_view()

    def add_selected_action(self):
        self.add_action(self.action_var.get())

    def add_action(self, action: str):
        p = pyautogui.position()
        pos = (int(p.x), int(p.y))
        self.steps.append(self._build_new_step(action, pos))
        self.selected_index = len(self.steps) - 1
        self._sync_badges()
        self._refresh_view()

    def update_selected_step(self):
        if 0 <= self.selected_index < len(self.steps):
            s = self.steps[self.selected_index]
            s["action"] = self.action_var.get()
            s["scroll"] = int(self.scroll_var.get())
            s["scroll_h"] = int(self.scroll_h_var.get())
            s["text"] = self.text_var.get()
            s["key"] = self.key_var.get().strip() or "enter"
            s["delay_ms"] = int(self.delay_var.get())
            self._sync_badges()
            self._refresh_view()

    def move_selected(self, delta: int):
        i, j = self.selected_index, self.selected_index + delta
        if 0 <= i < len(self.steps) and 0 <= j < len(self.steps):
            self.steps[i], self.steps[j] = self.steps[j], self.steps[i]
            self.selected_index = j
            self._sync_badges()
            self._refresh_view()

    def delete_selected(self):
        if 0 <= self.selected_index < len(self.steps):
            self.steps.pop(self.selected_index)
            self.selected_index = min(self.selected_index, len(self.steps) - 1)
            self._sync_badges()
            self._refresh_view()

    def clear_all(self):
        self.steps.clear()
        self.selected_index = -1
        self._sync_badges()
        self._refresh_view()

    def _refresh_view(self, active_idx: int = -1):
        total = len(self.steps)
        disp = active_idx if active_idx >= 0 else self.selected_index
        cur = (disp + 1) if disp >= 0 else 0
        self.kpi_state.config(text=f"{cur:02d} / {total:02d}")
        self.kpi_loop.config(text=str(self.current_loop))
        self._progress_ratio = (cur / total) if total > 0 else 0.0
        self._draw_progress_bar()

        if 0 <= disp < total:
            s = self.steps[disp]
            self.coord_lbl.config(text=f"POS: {tuple(s.get('pos') or (0, 0))} -> END: {tuple(s.get('end_pos') or (0, 0))}")
            self._sync_gap_button(s)
        else:
            self.coord_lbl.config(text="POS: (0, 0) -> END: (0, 0)")
            self._sync_gap_button(None)

        self.seq_list.delete(0, tk.END)
        for i, s in enumerate(self.steps, start=1):
            ms = int(s.get("delay_ms", 40))
            kind = self._gap_type_label(ms)
            self.seq_list.insert(
                tk.END,
                f"#{i:02d}  {s['action']:<22} [{ms:>3}ms {kind:<6}] @ {tuple(s.get('pos') or (0, 0))}",
            )
        if 0 <= self.selected_index < total:
            self.seq_list.selection_set(self.selected_index)

        if self.top_tray is not None and self.top_tray.winfo_exists():
            self.top_tray.update_state(cur, total, self.current_loop, self.is_running)

    def start_run(self):
        if self.is_running or not self.steps:
            return
        self.is_running = True
        self.stop_event.clear()
        self.run_btn.set_enabled(False)
        self.stop_btn.set_enabled(True)
        for b in self.badges:
            b.set_paused(True)
            if self.hide_on_run_var.get() and b.winfo_exists():
                b.withdraw()
        threading.Thread(target=self._run_worker, daemon=True).start()

    def stop_run(self):
        self.stop_event.set()

    def _run_worker(self):
        loops = max(1, int(self.loops_var.get()))
        speed = max(0.25, float(self.speed_var.get()))
        copied_buffer: list[str] = []

        try:
            for loop_num in range(1, loops + 1):
                if self.stop_event.is_set():
                    break
                self.current_loop = loop_num
                copied_buffer.clear()

                for idx, s in enumerate(self.steps):
                    if self.stop_event.is_set():
                        break
                    self.selected_index = idx
                    self.root.after(0, lambda i=idx: self._refresh_view(active_idx=i))

                    action = s["action"]
                    pos = s.get("pos")
                    end_pos = s.get("end_pos")

                    if pos and action != "Swipe / Drag":
                        pyautogui.moveTo(pos[0], pos[1], duration=0.0)

                    if action == "Click":
                        pyautogui.click()
                    elif action == "Double Click":
                        pyautogui.doubleClick()
                    elif action == "Triple Click":
                        pyautogui.tripleClick()
                    elif action == "Right Click":
                        pyautogui.rightClick()
                    elif action == "Double Click + Backspace":
                        pyautogui.doubleClick()
                        pyautogui.press("backspace")
                    elif action == "Clear + Backspace":
                        pyautogui.hotkey("ctrl", "a")
                        pyautogui.press("backspace")
                    elif action == "Click + Copy":
                        pyautogui.click()
                        pyautogui.hotkey("ctrl", "c")
                        time.sleep(0.05)
                        copied_buffer.append(pyperclip.paste().strip())
                    elif action == "Select All + Copy":
                        pyautogui.hotkey("ctrl", "a")
                        pyautogui.hotkey("ctrl", "c")
                        time.sleep(0.05)
                        copied_buffer.append(pyperclip.paste().strip())
                    elif action == "Paste Text":
                        if s.get("text"):
                            pyperclip.copy(s["text"])
                        pyautogui.hotkey("ctrl", "v")
                    elif action == "Paste Excel Row":
                        if self.excel_rows:
                            row = self.excel_rows[self.excel_row_idx % len(self.excel_rows)]
                            self.excel_row_idx += 1
                            val = row[0] if row else ""
                            pyperclip.copy(val)
                            pyautogui.hotkey("ctrl", "v")
                    elif action == "Type Text":
                        pyautogui.write(s.get("text", ""), interval=0.0)
                    elif action == "Key Press":
                        pyautogui.press(s.get("key", "enter"))
                    elif action == "Scroll":
                        v = int(s.get("scroll", -5)) * 120
                        h = int(s.get("scroll_h", 0)) * 120
                        if v:
                            pyautogui.scroll(v)
                        if h and hasattr(pyautogui, "hscroll"):
                            pyautogui.hscroll(h)
                    elif action == "Swipe / Drag" and pos and end_pos:
                        pyautogui.moveTo(pos[0], pos[1], duration=0.0)
                        pyautogui.mouseDown()
                        pyautogui.moveTo(end_pos[0], end_pos[1], duration=max(0.04, 0.18 / speed))
                        pyautogui.mouseUp()
                    elif action == "Wait":
                        time.sleep(max(0.01, int(s.get("delay_ms", 250)) / 1000.0))

                    extra = max(0.0, int(s.get("delay_ms", 40)) / 1000.0) / speed
                    if extra > 0:
                        time.sleep(min(extra, 1.0))

                if copied_buffer and self.log_excel_var.get():
                    append_excel_row(copied_buffer)
                    self.root.after(0, self.reload_excel)
        except pyautogui.FailSafeException:
            pass
        finally:
            self.root.after(0, self._finish_run)

    def _finish_run(self):
        self.is_running = False
        self.stop_event.clear()
        self.run_btn.set_enabled(True)
        self.stop_btn.set_enabled(False)
        self._sync_badges()
        for b in self.badges:
            b.set_paused(False)
        self._refresh_view(active_idx=-1)


if __name__ == "__main__":
    root = tk.Tk()
    LenzerOverlayApp(root)
    root.mainloop()