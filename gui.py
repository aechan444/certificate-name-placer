"""
gui.py
------
The Certificate Name Placer window.

Layout
    ┌──────────── header ─────────────────────────────────────────────┐
    │ 1 Certificate  │  ‹ › name             − 100% + Fit │  Design   │
    │ 2 Names        │                                    │  (+ More  │
    │ 3 Save         │          preview canvas            │  options) │
    │ [Generate]     │                                    │           │
    └────────────────┴────────────────────────────────────┴───────────┘

The preview canvas shows the template and the name layer produced by
``certificate_processor.render_name`` - the very same function used for the
exported files - so the preview matches the output exactly.
"""

from __future__ import annotations

import contextlib
import json
import math
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image, ImageTk

from certificate_processor import (BatchGenerator, ExportOptions, RenderedText, Template, TemplateError,
                                   TextStyle, find_conflicts, load_template, plan_outputs, prepare_text,
                                   render_name, safe_filename, text_width)
from excel_handler import Column, ExcelError, NameList, Sheet, Workbook, load_workbook
from font_manager import BOLD_SIMULATED, FontFace, FontManager, default_font_face, is_bold_style
from widgets import (ChoiceDialog, Collapsible, Dialog, FileChip, FontPickerDialog, HelpDialog, NumberField,
                     ProgressDialog, SectionHeader, SliderField, SwatchPicker, Theme, Tooltip, checkbox, divider,
                     entry, F, field_label, ghost_button, icon, icon_button, label, option_menu, primary_button,
                     secondary_button, segmented, shorten, soft_button, styled_listbox, switch)

APP_NAME = "Certificate Name Placer"
APP_VERSION = "1.0.0"
SAMPLE_NAME = "Juan Dela Cruz"
NONE_COLUMN = "(none)"
NAME_COLORS = ["#111827", "#1E3A8A", "#7F1D1D", "#14532D", "#B08D2F", "#FFFFFF"]
OUTLINE_COLORS = ["#FFFFFF", "#111827", "#B08D2F", "#1E3A8A", "#7F1D1D"]
SHADOW_COLORS = ["#000000", "#374151", "#9CA3AF", "#FFFFFF"]
CANVAS_HINT = "Click to place the name · drag to move it"
CASE_LABELS = {"original": "As typed in Excel", "upper": "UPPERCASE", "title": "Title Case"}
H_LABELS = {"left": "Left", "center": "Center", "right": "Right"}
V_LABELS = {"top": "Top", "middle": "Middle", "baseline": "Baseline", "bottom": "Bottom"}


# ==========================================================================
# Helpers
# ==========================================================================
def resource_path(relative: str) -> str:
    """Path to a bundled file, both when run as a script and as a PyInstaller .exe."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)


def app_data_dir() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(base, "CertificateNamePlacer")
    os.makedirs(path, exist_ok=True)
    return path


def open_in_file_manager(path: str) -> None:
    try:
        if sys.platform == "win32":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as exc:
        messagebox.showerror(APP_NAME, f"The folder could not be opened:\n{exc}")


class SettingsStore:
    """Remembers the design and export choices between uses (settings.json)."""

    def __init__(self):
        self.path = os.path.join(app_data_dir(), "settings.json")
        try:
            with open(self.path, "r", encoding="utf-8") as fh:
                self.data = json.load(fh)
            if not isinstance(self.data, dict):
                self.data = {}
        except Exception:
            self.data = {}

    def save(self) -> None:
        try:
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(self.data, fh, indent=2)
            os.replace(tmp, self.path)
        except Exception:
            pass


# ==========================================================================
# Preview canvas
# ==========================================================================
class PreviewCanvas(ctk.CTkFrame):
    """Zoomable, scrollable certificate preview with a draggable name."""

    PAD = 28
    MIN_ZOOM, MAX_ZOOM = 0.03, 4.0
    AREA_COLOR = "#47CD89"          # soft green dashed "width" box

    def __init__(self, master, on_move, on_move_end, on_cursor, on_zoom, on_nudge, on_upload):
        super().__init__(master, fg_color=Theme.CANVAS, corner_radius=0)
        self.on_move, self.on_move_end, self.on_cursor = on_move, on_move_end, on_cursor
        self.on_zoom, self.on_nudge = on_zoom, on_nudge
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(self, bg=Theme.CANVAS, highlightthickness=0, bd=0,
                                xscrollincrement=1, yscrollincrement=1)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vbar = ctk.CTkScrollbar(self, orientation="vertical", command=self.canvas.yview,
                                     button_color="#C3CAD5", button_hover_color=Theme.SUBTLE)
        self.hbar = ctk.CTkScrollbar(self, orientation="horizontal", command=self.canvas.xview,
                                     button_color="#C3CAD5", button_hover_color=Theme.SUBTLE)
        self.vbar.grid(row=0, column=1, sticky="ns")
        self.hbar.grid(row=1, column=0, sticky="ew")
        self.canvas.configure(xscrollcommand=self._xscroll, yscrollcommand=self._yscroll)

        self.image: Image.Image | None = None
        self.zoom = 1.0
        self.fit_mode = True
        self.ox = self.oy = 0
        self.scroll_w = self.scroll_h = 1
        self.rt: RenderedText | None = None
        self.style: TextStyle | None = None
        self.show_guides = True
        self._drag = None
        self._bg_photo = self._ov_photo = None
        self._bg_key = self._ov_key = None
        self._bg_job = None

        c = self.canvas
        self._shadow_item = c.create_rectangle(0, 0, 0, 0, fill="#CBD2DC", outline="", state="hidden")
        self._page_item = c.create_rectangle(0, 0, 0, 0, fill="#FFFFFF", outline="", state="hidden")
        self._bg_item = c.create_image(0, 0, anchor="nw", state="hidden")
        self._area_item = c.create_rectangle(0, 0, 0, 0, outline=self.AREA_COLOR, width=1, dash=(3, 5),
                                             state="hidden")
        self._ov_item = c.create_image(0, 0, anchor="nw", state="hidden")
        self._box_item = c.create_rectangle(0, 0, 0, 0, outline=Theme.ACCENT, width=1, state="hidden")
        self._cross_h = c.create_line(0, 0, 0, 0, fill=Theme.ACCENT, width=1, state="hidden")
        self._cross_v = c.create_line(0, 0, 0, 0, fill=Theme.ACCENT, width=1, state="hidden")
        self._dot = c.create_oval(0, 0, 0, 0, fill="#FFFFFF", outline=Theme.ACCENT, width=2, state="hidden")
        self._hover = False

        c.bind("<Configure>", self._on_configure)
        c.bind("<ButtonPress-1>", self._on_press)
        c.bind("<B1-Motion>", self._on_drag)
        c.bind("<ButtonRelease-1>", self._on_release)
        c.bind("<Motion>", self._on_motion)
        c.bind("<Leave>", self._on_leave)
        c.bind("<MouseWheel>", self._on_wheel)
        for key, dx, dy in (("Left", -1, 0), ("Right", 1, 0), ("Up", 0, -1), ("Down", 0, 1)):
            c.bind(f"<{key}>", lambda e, dx=dx, dy=dy: self._nudge(dx, dy))
            c.bind(f"<Shift-{key}>", lambda e, dx=dx, dy=dy: self._nudge(dx * 10, dy * 10))

        # Friendly empty state shown until a template is loaded
        self.empty = ctk.CTkFrame(self, fg_color=Theme.PANEL, corner_radius=16, border_width=1,
                                  border_color=Theme.BORDER)
        img = icon("upload", 34, Theme.ACCENT)
        ctk.CTkLabel(self.empty, text="" if img else "⬆", image=img, width=64, height=64, corner_radius=32,
                     fg_color=Theme.ACCENT_SOFT).pack(pady=(30, 12))
        label(self.empty, "Start with your blank certificate", size=18, weight="bold",
              color=Theme.TEXT, anchor="center").pack(padx=40)
        label(self.empty, "Upload the certificate design without any name on it.\n"
                          "PNG, JPG or PDF files are supported.", size=13, color=Theme.MUTED,
              anchor="center", justify="center").pack(padx=40, pady=(6, 18))
        primary_button(self.empty, "Upload certificate template", on_upload, icon_name="upload",
                       width=240, height=40).pack(pady=(0, 30))
        self.empty.place(relx=0.5, rely=0.5, anchor="center")

    # -------------------------------------------------------------- public
    def set_template(self, image: Image.Image) -> None:
        self.image = image
        self._bg_key = None
        self._ov_key = None
        self.fit_mode = True
        self.empty.place_forget()
        for item in (self._shadow_item, self._page_item, self._bg_item):
            self.canvas.itemconfigure(item, state="normal")
        self.after_idle(self._relayout)

    def set_overlay(self, rt: RenderedText | None, style: TextStyle) -> None:
        self.rt, self.style = rt, style
        self._ov_key = None
        self._render_overlay()
        self._draw_guides()

    def refresh_positions(self) -> None:
        """Move the name layer + guides after X/Y changed (no re-render)."""
        self._position_overlay()
        self._draw_guides()

    def set_show_guides(self, show: bool) -> None:
        self.show_guides = show
        self._draw_guides()

    def zoom_fit(self) -> None:
        if self.image is None:
            return
        self.fit_mode = True
        self._relayout()

    def zoom_by(self, factor: float) -> None:
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.zoom_at(self.zoom * factor, w / 2, h / 2)

    def zoom_actual(self) -> None:
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.zoom_at(1.0, w / 2, h / 2)

    def zoom_at(self, new_zoom: float, ex: float, ey: float) -> None:
        if self.image is None:
            return
        new_zoom = max(self.MIN_ZOOM, min(self.MAX_ZOOM, new_zoom))
        tx, ty = self.to_template(self.canvas.canvasx(ex), self.canvas.canvasy(ey))
        self.fit_mode = False
        self.zoom = new_zoom
        self._layout()
        cx, cy = self.ox + tx * self.zoom, self.oy + ty * self.zoom
        self.canvas.xview_moveto(max(0.0, cx - ex) / self.scroll_w)
        self.canvas.yview_moveto(max(0.0, cy - ey) / self.scroll_h)
        self._redraw()
        self.on_zoom(self.zoom)

    def to_template(self, cx: float, cy: float) -> tuple[float, float]:
        return (cx - self.ox) / self.zoom, (cy - self.oy) / self.zoom

    def to_canvas(self, x: float, y: float) -> tuple[float, float]:
        return self.ox + x * self.zoom, self.oy + y * self.zoom

    # -------------------------------------------------------------- layout
    def _on_configure(self, _e=None) -> None:
        self._relayout()

    def _relayout(self) -> None:
        if self.image is None:
            return
        if self.fit_mode:
            cw, ch = max(1, self.canvas.winfo_width()), max(1, self.canvas.winfo_height())
            z = min((cw - 2 * self.PAD) / self.image.width, (ch - 2 * self.PAD) / self.image.height)
            self.zoom = max(self.MIN_ZOOM, min(self.MAX_ZOOM, z))
            self.on_zoom(self.zoom)
        self._layout()
        self._redraw()

    def _layout(self) -> None:
        cw, ch = max(1, self.canvas.winfo_width()), max(1, self.canvas.winfo_height())
        iw, ih = round(self.image.width * self.zoom), round(self.image.height * self.zoom)
        self.scroll_w = max(cw, iw + 2 * self.PAD)
        self.scroll_h = max(ch, ih + 2 * self.PAD)
        self.ox, self.oy = (self.scroll_w - iw) // 2, (self.scroll_h - ih) // 2
        self.canvas.configure(scrollregion=(0, 0, self.scroll_w, self.scroll_h))
        self.canvas.coords(self._page_item, self.ox, self.oy, self.ox + iw, self.oy + ih)
        self.canvas.coords(self._shadow_item, self.ox + 3, self.oy + 4, self.ox + iw + 3, self.oy + ih + 4)

    def _redraw(self) -> None:
        self._bg_key = None
        self._render_background()
        self._render_overlay()
        self._draw_guides()

    def _xscroll(self, first, last) -> None:
        self._autohide(self.hbar, first, last, row=1, column=0)
        self._schedule_background()

    def _yscroll(self, first, last) -> None:
        self._autohide(self.vbar, first, last, row=0, column=1)
        self._schedule_background()

    @staticmethod
    def _autohide(bar, first, last, row, column) -> None:
        bar.set(first, last)
        if float(first) <= 0.0 and float(last) >= 1.0:
            bar.grid_remove()
        else:
            bar.grid(row=row, column=column, sticky="ns" if column == 1 else "ew")

    def _schedule_background(self) -> None:
        if self._bg_job is None:
            self._bg_job = self.after_idle(self._run_background)

    def _run_background(self) -> None:
        self._bg_job = None
        self._render_background()

    # ----------------------------------------------------------- rendering
    def _render_background(self) -> None:
        """Draw only the visible part of the template at the current zoom (fast at any size)."""
        if self.image is None:
            return
        c, z = self.canvas, self.zoom
        cw, ch = c.winfo_width(), c.winfo_height()
        vx0, vy0 = c.canvasx(0), c.canvasy(0)
        iw, ih = self.image.width * z, self.image.height * z
        x0, y0 = max(vx0, self.ox), max(vy0, self.oy)
        x1, y1 = min(vx0 + cw, self.ox + iw), min(vy0 + ch, self.oy + ih)
        if x1 - x0 < 1 or y1 - y0 < 1:
            c.itemconfigure(self._bg_item, state="hidden")
            return
        x0, y0, x1, y1 = math.floor(x0), math.floor(y0), math.ceil(x1), math.ceil(y1)
        box = (max(0.0, (x0 - self.ox) / z), max(0.0, (y0 - self.oy) / z),
               min(float(self.image.width), (x1 - self.ox) / z), min(float(self.image.height), (y1 - self.oy) / z))
        size = (max(1, x1 - x0), max(1, y1 - y0))
        key = (tuple(round(v, 2) for v in box), size)
        if key != self._bg_key:
            if z < 1:
                img = self.image.resize(size, Image.LANCZOS, box=box, reducing_gap=2.0 if z < 0.5 else None)
            else:
                img = self.image.resize(size, Image.BILINEAR if z < 2.5 else Image.NEAREST, box=box)
            if img.mode == "RGBA":
                bg = Image.new("RGB", img.size, "white")
                bg.paste(img, mask=img.getchannel("A"))
                img = bg
            self._bg_photo = ImageTk.PhotoImage(img)
            c.itemconfigure(self._bg_item, image=self._bg_photo, state="normal")
            self._bg_key = key
        c.coords(self._bg_item, x0, y0)

    def _render_overlay(self) -> None:
        c = self.canvas
        if self.image is None or self.rt is None:
            c.itemconfigure(self._ov_item, state="hidden")
            return
        z = self.zoom
        key = (id(self.rt), round(z, 6))
        if key != self._ov_key:
            src = self.rt.image
            w, h = max(1, round(src.width * z)), max(1, round(src.height * z))
            if w * h > 60_000_000:          # absurdly large at extreme zoom: skip
                c.itemconfigure(self._ov_item, state="hidden")
                return
            img = src if (w, h) == src.size else src.resize((w, h), Image.LANCZOS if z < 1 else Image.BICUBIC)
            self._ov_photo = ImageTk.PhotoImage(img)
            c.itemconfigure(self._ov_item, image=self._ov_photo, state="normal")
            self._ov_key = key
        self._position_overlay()

    def _offset(self) -> tuple[float, float]:
        if self.rt is None or self.style is None:
            return 0.0, 0.0
        return self.style.x - self.rt.anchor_x, self.style.y - self.rt.anchor_y

    def _position_overlay(self) -> None:
        if self.rt is None:
            return
        dx, dy = self._offset()
        x, y = self.to_canvas(self.rt.left + dx, self.rt.top + dy)
        self.canvas.coords(self._ov_item, round(x), round(y))

    def _ink_canvas_box(self, grow: float = 0.0):
        dx, dy = self._offset()
        l, t, r, b = self.rt.ink
        x0, y0 = self.to_canvas(l + dx, t + dy)
        x1, y1 = self.to_canvas(r + dx, b + dy)
        return x0 - grow, y0 - grow, x1 + grow, y1 + grow

    def _draw_guides(self) -> None:
        c = self.canvas
        items = (self._area_item, self._box_item, self._cross_h, self._cross_v, self._dot)
        if self.image is None or self.style is None or not self.show_guides:
            for it in items:
                c.itemconfigure(it, state="hidden")
            return
        st = self.style
        # The handles (frame around the name + the X/Y point) only appear while the
        # mouse is on the name or dragging it, so the certificate stays clean.
        handles = "normal" if (self._hover or self._drag) else "hidden"
        ax, ay = self.to_canvas(st.x, st.y)
        c.coords(self._cross_h, ax - 9, ay, ax + 10, ay)
        c.coords(self._cross_v, ax, ay - 9, ax, ay + 10)
        c.coords(self._dot, ax - 3, ay - 3, ax + 3, ay + 3)
        for it in (self._cross_h, self._cross_v, self._dot):
            c.itemconfigure(it, state=handles)
        if self.rt is None:
            c.itemconfigure(self._box_item, state="hidden")
            c.itemconfigure(self._area_item, state="hidden")
            return
        c.coords(self._box_item, *self._ink_canvas_box(grow=5))
        c.itemconfigure(self._box_item, state=handles)
        if st.area_enabled and st.max_width > 0:
            dx, dy = self._offset()
            mw = st.max_width
            left = st.x - {"left": 0.0, "center": mw / 2, "right": mw}.get(st.h_align, mw / 2)
            top = self.rt.baseline + dy - self.rt.ascent
            bottom = self.rt.baseline + dy + self.rt.descent
            x0, y0 = self.to_canvas(left, top)
            x1, y1 = self.to_canvas(left + mw, bottom)
            c.coords(self._area_item, x0, y0 - 6, x1, y1 + 6)
            c.itemconfigure(self._area_item, state="normal",
                            outline=Theme.DANGER if self.rt.overflow else self.AREA_COLOR)
        else:
            c.itemconfigure(self._area_item, state="hidden")
        c.tag_raise(self._box_item)
        for it in (self._cross_h, self._cross_v, self._dot):
            c.tag_raise(it)

    # ------------------------------------------------------------- mouse
    def _hit_text(self, cx: float, cy: float) -> bool:
        if self.rt is None:
            return False
        x0, y0, x1, y1 = self._ink_canvas_box(grow=8)
        return x0 <= cx <= x1 and y0 <= cy <= y1

    def _inside_page(self, tx: float, ty: float) -> bool:
        return self.image is not None and 0 <= tx <= self.image.width and 0 <= ty <= self.image.height

    def _on_press(self, e) -> None:
        self.canvas.focus_set()
        if self.image is None or self.style is None:
            return
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        tx, ty = self.to_template(cx, cy)
        if self._hit_text(cx, cy):
            self._drag = (cx, cy, self.style.x, self.style.y)
        elif self._inside_page(tx, ty):
            nx, ny = round(tx), round(ty)
            self.on_move(nx, ny)                     # click = place the name here
            self._drag = (cx, cy, nx, ny)            # ...and keep dragging if the mouse moves
        else:
            return
        self.canvas.configure(cursor="fleur")

    def _on_drag(self, e) -> None:
        if not self._drag or self.image is None:
            return
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        sx, sy, x0, y0 = self._drag
        nx = round(x0 + (cx - sx) / self.zoom)
        ny = round(y0 + (cy - sy) / self.zoom)
        nx = max(0, min(self.image.width, nx))
        ny = max(0, min(self.image.height, ny))
        self.on_move(nx, ny)
        self.on_cursor((nx, ny))

    def _on_release(self, e) -> None:
        if self._drag:
            self._drag = None
            self.on_move_end()
        self.canvas.configure(cursor="")
        self._on_motion(e)

    def _on_leave(self, _e=None) -> None:
        self.on_cursor(None)
        if self._hover and not self._drag:
            self._hover = False
            self._draw_guides()

    def _on_motion(self, e) -> None:
        if self.image is None:
            return
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        tx, ty = self.to_template(cx, cy)
        hit = self._hit_text(cx, cy)
        if hit != self._hover:
            self._hover = hit
            self._draw_guides()
        if hit:
            cursor = "fleur"
        elif self._inside_page(tx, ty):
            cursor = "tcross"
        else:
            cursor = ""
        if self.canvas.cget("cursor") != cursor:
            self.canvas.configure(cursor=cursor)
        self.on_cursor((tx, ty) if self._inside_page(tx, ty) else None)

    def _on_wheel(self, e):
        if self.image is None:
            return "break"
        if e.state & 0x0004:                          # Ctrl + wheel = zoom at the mouse
            self.zoom_at(self.zoom * (1.15 if e.delta > 0 else 1 / 1.15), e.x, e.y)
        elif e.state & 0x0001:                        # Shift + wheel = scroll sideways
            self.canvas.xview_scroll(int(-e.delta / 2), "units")
        else:
            self.canvas.yview_scroll(int(-e.delta / 2), "units")
        return "break"

    def _nudge(self, dx: int, dy: int):
        self.on_nudge(dx, dy)
        return "break"


# ==========================================================================
# Main window
# ==========================================================================
class App(ctk.CTk):
    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        super().__init__(fg_color=Theme.BG)
        self.title(APP_NAME)
        self._set_icons()
        self.minsize(1040, 600)
        self._place_window()

        self.settings = SettingsStore()
        self.fonts = FontManager(cache_file=os.path.join(app_data_dir(), "font_cache.json"))
        self.fonts.start_background_scan()

        self.template: Template | None = None
        self.ref_size: tuple[int, int] | None = None   # template size the style coordinates belong to
        self.workbook: Workbook | None = None
        self.sheet: Sheet | None = None
        self.columns: list[Column] = []
        self.name_list = NameList()
        self.current_index = 0
        self.test_text = ""
        self.output_dir = ""
        self.output_dir_chosen = False
        self.last_render: RenderedText | None = None
        self._preview_job = None
        self._save_job = None
        self._suspend = False

        self._generating: threading.Event | None = None   # cancel flag while generating

        self.style = self._initial_style()
        self._build_ui()
        self._sync_controls()
        self._set_output_dir(self._default_output_dir(), chosen=False)
        self._update_example()
        self._refresh_states()
        self._poll_fonts()
        self._bind_shortcuts()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------------------------------------------------------- setup
    def _set_icons(self) -> None:
        ico = resource_path(os.path.join("assets", "app_icon.ico"))
        png = resource_path(os.path.join("assets", "app_icon.png"))
        if sys.platform == "win32" and os.path.isfile(ico):
            try:
                self.iconbitmap(ico)
                Dialog.icon_path = ico
            except tk.TclError:
                pass
        if os.path.isfile(png):
            try:
                self._icon_photo = ImageTk.PhotoImage(Image.open(png))
                self.iconphoto(True, self._icon_photo)
            except Exception:
                pass

    def _place_window(self) -> None:
        """Open centred at a size that fits the screen; maximized on Windows."""
        try:
            scaling = ctk.ScalingTracker.get_window_scaling(self) or 1.0
        except Exception:
            scaling = 1.0
        sw, sh = self.winfo_screenwidth() / scaling, self.winfo_screenheight() / scaling   # logical px
        w, h = int(min(1440, sw * 0.92)), int(min(900, sh * 0.86))
        x, y = int((sw - w) / 2 * scaling), int(max(0, (sh - h) / 3) * scaling)
        self.geometry(f"{w}x{h}+{x}+{y}")
        if sys.platform == "win32":
            self.after(0, lambda: self.state("zoomed"))

    def _initial_style(self) -> TextStyle:
        data = self.settings.data
        style = TextStyle.from_dict(data.get("style"))
        style.auto_shrink = True            # "Fit long names" always shrinks (one simple switch)
        ref = data.get("ref_size")
        if isinstance(ref, list) and len(ref) == 2 and all(isinstance(v, (int, float)) and v > 0 for v in ref):
            self.ref_size = (int(ref[0]), int(ref[1]))
        if style.font_path and os.path.isfile(style.font_path):
            self.fonts.register_face(FontFace(style.font_family, style.font_style if not style.faux_bold
                                              else "Regular", style.font_path, style.font_index))
        else:
            face = default_font_face()
            style.font_family, style.font_style = face.family, face.style
            style.font_path, style.font_index, style.faux_bold = face.path, face.index, False
        return style

    def _bind_shortcuts(self) -> None:
        self.bind_all("<Control-o>", lambda e: self.choose_template())
        self.bind_all("<Control-l>", lambda e: self.choose_excel())
        self.bind_all("<Control-g>", lambda e: self.generate())
        self.bind_all("<Control-plus>", lambda e: self.canvas.zoom_by(1.25))
        self.bind_all("<Control-equal>", lambda e: self.canvas.zoom_by(1.25))
        self.bind_all("<Control-minus>", lambda e: self.canvas.zoom_by(0.8))
        self.bind_all("<Control-0>", lambda e: self.canvas.zoom_fit())
        self.bind_all("<Prior>", lambda e: self.step_recipient(-1))
        self.bind_all("<Next>", lambda e: self.step_recipient(1))

    # ================================================================ layout
    PADX = (18, 14)

    def _build_ui(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self._build_header()
        self._build_left()
        self._build_center()
        self._build_right()

    def _scroll_panel(self, parent) -> ctk.CTkScrollableFrame:
        """A scrollable side panel whose scrollbar only appears when it is needed."""
        sf = ctk.CTkScrollableFrame(parent, fg_color=Theme.PANEL, corner_radius=0,
                                    scrollbar_button_color=Theme.BORDER,
                                    scrollbar_button_hover_color=Theme.SUBTLE)
        sf.grid(row=0, column=0, sticky="nsew")
        sf.grid_columnconfigure(0, weight=1)
        bar = getattr(sf, "_scrollbar", None)
        canvas = getattr(sf, "_parent_canvas", None)
        if bar is not None and canvas is not None:
            def on_scroll(first, last, bar=bar):
                bar.set(first, last)
                if float(first) <= 0.0 and float(last) >= 1.0:
                    bar.grid_remove()
                else:
                    bar.grid()
            canvas.configure(yscrollcommand=on_scroll)
        return sf

    @staticmethod
    def _form(parent) -> ctk.CTkFrame:
        """Two-column form: small label on the left, control on the right."""
        f = ctk.CTkFrame(parent, fg_color="transparent")
        f.grid_columnconfigure(0, minsize=62)
        f.grid_columnconfigure(1, weight=1)
        return f

    @staticmethod
    def _row(form, row: int, text: str, widget, pady=5, sticky="ew"):
        lab = label(form, text, size=13, color=Theme.MUTED)
        lab.grid(row=row, column=0, sticky="w", pady=pady)
        widget.grid(row=row, column=1, sticky=sticky, pady=pady)
        return lab

    @staticmethod
    def _subheading(parent, text: str):
        return label(parent, text, size=12, weight="bold", color=Theme.TEXT_2)

    def _build_header(self) -> None:
        bar = ctk.CTkFrame(self, fg_color=Theme.PANEL, corner_radius=0, height=52)
        bar.grid(row=0, column=0, columnspan=3, sticky="ew")
        bar.grid_columnconfigure(1, weight=1)
        logo_path = resource_path(os.path.join("assets", "app_icon.png"))
        if os.path.isfile(logo_path):
            logo = Image.open(logo_path)
            self._logo = ctk.CTkImage(light_image=logo, dark_image=logo, size=(28, 28))
            ctk.CTkLabel(bar, text="", image=self._logo).grid(row=0, column=0, padx=(18, 10), pady=11)
        label(bar, APP_NAME, size=15, weight="bold", color=Theme.TEXT).grid(row=0, column=1, sticky="w")
        ghost_button(bar, "Help", lambda: HelpDialog(self), icon_name="help", color=Theme.TEXT_2,
                     width=84, height=32).grid(row=0, column=2, padx=(8, 14))
        ctk.CTkFrame(self, fg_color=Theme.BORDER, height=1, corner_radius=0).grid(
            row=0, column=0, columnspan=3, sticky="sew")

    # ------------------------------------------------------------ left side
    def _build_left(self) -> None:
        side = ctk.CTkFrame(self, fg_color=Theme.PANEL, corner_radius=0, width=316)
        side.grid(row=1, column=0, sticky="nsw")
        side.grid_propagate(False)
        side.grid_rowconfigure(0, weight=1)
        side.grid_columnconfigure(0, weight=1)
        scroll = self.left_scroll = self._scroll_panel(side)
        P = self.PADX

        # ---- 1. Certificate ----------------------------------------------
        self.sec_template = SectionHeader(scroll, 1, "Certificate")
        self.sec_template.grid(row=0, column=0, sticky="ew", padx=P, pady=(16, 10))
        b = ctk.CTkFrame(scroll, fg_color="transparent")
        b.grid(row=1, column=0, sticky="ew", padx=P)
        b.grid_columnconfigure(0, weight=1)
        self.tpl_upload = soft_button(b, "Upload certificate", self.choose_template, icon_name="upload")
        self.tpl_upload.grid(row=0, column=0, sticky="ew")
        self.tpl_caption = label(b, "The blank design: PNG, JPG or PDF", size=12, color=Theme.MUTED)
        self.tpl_caption.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.tpl_chip = FileChip(b, "picture", self.choose_template)
        self.tpl_page_row = ctk.CTkFrame(b, fg_color="transparent")
        field_label(self.tpl_page_row, "PDF page").grid(row=0, column=0, sticky="w", padx=(2, 10))
        self.tpl_page_menu = option_menu(self.tpl_page_row, ["1"], self._on_page_change, width=80)
        self.tpl_page_menu.grid(row=0, column=1)

        divider(scroll).grid(row=2, column=0, sticky="ew", padx=P, pady=14)

        # ---- 2. Names ----------------------------------------------------
        self.sec_names = SectionHeader(scroll, 2, "Names")
        self.sec_names.grid(row=3, column=0, sticky="ew", padx=P, pady=(0, 10))
        b = ctk.CTkFrame(scroll, fg_color="transparent")
        b.grid(row=4, column=0, sticky="ew", padx=P)
        b.grid_columnconfigure(0, weight=1)
        self.xl_upload = soft_button(b, "Upload Excel file", self.choose_excel, icon_name="table")
        self.xl_upload.grid(row=0, column=0, sticky="ew")
        self.xl_caption = label(b, "An .xlsx or .xls list, one person per row", size=12, color=Theme.MUTED)
        self.xl_caption.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.xl_chip = FileChip(b, "table", self.choose_excel)

        self.xl_options = o = ctk.CTkFrame(b, fg_color="transparent")
        o.grid_columnconfigure(0, weight=1)
        menus = self._form(o)
        menus.grid(row=0, column=0, sticky="ew")
        self.sheet_menu = option_menu(menus, [""], self._on_sheet_change, width=190)
        self.sheet_label = self._row(menus, 0, "Sheet", self.sheet_menu, pady=(0, 8))
        self.col_menu = option_menu(menus, [""], lambda v: self._on_columns_change(), width=190)
        self._row(menus, 1, "Column", self.col_menu, pady=(0, 10))
        frame, self.names_box = styled_listbox(o, height=5)
        frame.grid(row=1, column=0, sticky="ew")
        self.names_box.bind("<<ListboxSelect>>", self._on_name_click)
        Tooltip(self.names_box, "Click a name to see it on the certificate")
        self.more_names = Collapsible(o, "More options")
        self.more_names.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        m = self.more_names.body
        self.header_var = tk.BooleanVar(value=True)
        checkbox(m, "First row has column titles", self.header_var, self._on_header_toggle).grid(
            row=0, column=0, sticky="w", pady=(0, 8))
        self.combine_var = tk.BooleanVar(value=False)
        combine = checkbox(m, "Join with other columns", self.combine_var, self._on_combine_toggle)
        combine.grid(row=1, column=0, sticky="w")
        Tooltip(combine, "Use this when first name, middle initial and last name are in separate "
                         "columns. They are joined with a space, e.g. “Juan P. Dela Cruz”.")
        self.combine_row = ctk.CTkFrame(m, fg_color="transparent")
        self.combine_row.grid_columnconfigure(0, weight=1)
        field_label(self.combine_row, "Then add").grid(row=0, column=0, sticky="w")
        self.col2_menu = option_menu(self.combine_row, [NONE_COLUMN], lambda v: self._on_columns_change(),
                                     width=200)
        self.col2_menu.grid(row=1, column=0, sticky="ew", pady=(2, 6))
        field_label(self.combine_row, "And then add").grid(row=2, column=0, sticky="w")
        self.col3_menu = option_menu(self.combine_row, [NONE_COLUMN], lambda v: self._on_columns_change(),
                                     width=200)
        self.col3_menu.grid(row=3, column=0, sticky="ew", pady=(2, 0))

        divider(scroll).grid(row=5, column=0, sticky="ew", padx=P, pady=14)

        # ---- 3. Save -----------------------------------------------------
        self.sec_save = SectionHeader(scroll, 3, "Save")
        self.sec_save.grid(row=6, column=0, sticky="ew", padx=P, pady=(0, 10))
        b = ctk.CTkFrame(scroll, fg_color="transparent")
        b.grid(row=7, column=0, sticky="ew", padx=P, pady=(0, 12))
        b.grid_columnconfigure(0, weight=1)
        folder_row = ctk.CTkFrame(b, fg_color="transparent")
        folder_row.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        folder_row.grid_columnconfigure(0, weight=1)
        self.folder_var = tk.StringVar(value="")
        self.folder_entry = entry(folder_row, width=180, textvariable=self.folder_var)
        self.folder_entry.grid(row=0, column=0, sticky="ew")
        Tooltip(self.folder_entry, "The folder where the certificates are saved")
        self.folder_entry.bind("<FocusOut>", self._on_folder_typed)
        self.folder_entry.bind("<Return>", self._on_folder_typed)
        icon_button(folder_row, "folder", self.choose_output_dir, tooltip="Choose a folder").grid(
            row=0, column=1, padx=(6, 0))
        exp = self.settings.data.get("export", {}) if isinstance(self.settings.data.get("export"), dict) else {}
        self.pdf_var = tk.BooleanVar(value=exp.get("pdf", True))
        self.png_var = tk.BooleanVar(value=exp.get("png", False))
        self.combined_var = tk.BooleanVar(value=exp.get("combined", False))
        self.zip_var = tk.BooleanVar(value=exp.get("zip", False))
        self.number_var = tk.BooleanVar(value=exp.get("number", False))
        types = ctk.CTkFrame(b, fg_color="transparent")
        types.grid(row=3, column=0, sticky="w")
        checkbox(types, "PDF files", self.pdf_var, self._on_export_change).grid(row=0, column=0, padx=(0, 18))
        checkbox(types, "PNG images", self.png_var, self._on_export_change).grid(row=0, column=1)
        self.more_save = Collapsible(b, "More options")
        self.more_save.grid(row=4, column=0, sticky="ew", pady=(6, 0))
        m = self.more_save.body
        for r, (text, var) in enumerate((("One PDF with everyone in it", self.combined_var),
                                         ("A ZIP file of all certificates", self.zip_var),
                                         ("Number the files (001_Name …)", self.number_var))):
            checkbox(m, text, var, self._on_export_change).grid(row=r, column=0, sticky="w", pady=(0, 8))
        self.example_label = label(m, "", size=12, color=Theme.MUTED, wraplength=262)
        self.example_label.grid(row=3, column=0, sticky="w")
        ghost_button(m, "Open folder", self.open_output_dir, icon_name="folder_open", width=120,
                     anchor="w").grid(row=4, column=0, sticky="w", pady=(6, 0))

        # ---- Footer: generate ------------------------------------------
        foot = ctk.CTkFrame(side, fg_color=Theme.PANEL, corner_radius=0)
        foot.grid(row=1, column=0, sticky="ew")
        foot.grid_columnconfigure(0, weight=1)
        ctk.CTkFrame(foot, fg_color=Theme.BORDER, height=1, corner_radius=0).grid(row=0, column=0, sticky="ew")
        self.generate_btn = primary_button(foot, "Generate certificates", self.generate, icon_name="play",
                                           height=44, width=260)
        self.generate_btn.configure(font=F(14, "bold"))
        self.generate_btn.grid(row=1, column=0, sticky="ew", padx=18, pady=(12, 4))
        self.generate_hint = label(foot, "", size=12, color=Theme.MUTED, wraplength=276, anchor="center",
                                   justify="center")
        self.generate_hint.grid(row=2, column=0, sticky="ew", padx=18, pady=(0, 12))
        ctk.CTkFrame(self, fg_color=Theme.BORDER, width=1, corner_radius=0).grid(row=1, column=0, sticky="nse")

    # ---------------------------------------------------------------- center
    def _build_center(self) -> None:
        center = ctk.CTkFrame(self, fg_color=Theme.CANVAS, corner_radius=0)
        center.grid(row=1, column=1, sticky="nsew")
        center.grid_rowconfigure(1, weight=1)
        center.grid_columnconfigure(0, weight=1)

        bar = ctk.CTkFrame(center, fg_color=Theme.PANEL, corner_radius=0, height=48)
        bar.grid(row=0, column=0, sticky="ew")
        bar.grid_propagate(False)                 # same height with or without the controls
        bar.grid_rowconfigure(0, weight=1)
        bar.grid_columnconfigure(1, weight=1)
        # left: ‹ › name   (hidden until a certificate is loaded)
        self.nav_frame = nav = ctk.CTkFrame(bar, fg_color="transparent")
        nav.grid(row=0, column=0, sticky="w", padx=(12, 0))
        self.prev_btn = icon_button(nav, "prev", lambda: self.step_recipient(-1), tooltip="Previous name (Page Up)",
                                    fallback="‹", flat=True)
        self.prev_btn.grid(row=0, column=0)
        self.next_btn = icon_button(nav, "next", lambda: self.step_recipient(1), tooltip="Next name (Page Down)",
                                    fallback="›", flat=True)
        self.next_btn.grid(row=0, column=1, padx=(2, 10))
        self.current_name_label = label(nav, SAMPLE_NAME, size=14, weight="bold", color=Theme.TEXT)
        self.current_name_label.grid(row=0, column=2, sticky="w")
        self.nav_label = label(nav, "", size=12, color=Theme.MUTED)
        self.nav_label.grid(row=0, column=3, sticky="w", padx=(10, 0))
        # middle: hint / mouse position
        self.hint_label = label(bar, "", size=12, color=Theme.SUBTLE)
        self.hint_label.grid(row=0, column=1, sticky="e", padx=(12, 12))
        # right: zoom (hidden until a certificate is loaded)
        self.zoom_frame = zf = ctk.CTkFrame(bar, fg_color="transparent")
        zf.grid(row=0, column=2, sticky="e", padx=(0, 14))
        icon_button(zf, "zoom_out", lambda: self.canvas.zoom_by(0.8), tooltip="Zoom out (Ctrl −)",
                    fallback="−", flat=True).grid(row=0, column=0)
        self.zoom_label = ctk.CTkButton(zf, text="", width=54, height=30, corner_radius=8, fg_color="transparent",
                                        hover_color=Theme.INPUT_HOVER, text_color=Theme.TEXT_2, font=F(12),
                                        command=lambda: self.canvas.zoom_actual())
        self.zoom_label.grid(row=0, column=1)
        Tooltip(self.zoom_label, "Show at actual size (100%)")
        icon_button(zf, "zoom_in", lambda: self.canvas.zoom_by(1.25), tooltip="Zoom in (Ctrl +)",
                    fallback="+", flat=True).grid(row=0, column=2)
        secondary_button(zf, "Fit", lambda: self.canvas.zoom_fit(), width=46, height=30).grid(
            row=0, column=3, padx=(8, 0))
        nav.grid_remove()
        zf.grid_remove()
        ctk.CTkFrame(center, fg_color=Theme.BORDER, height=1, corner_radius=0).grid(row=0, column=0, sticky="sew")

        self.canvas = PreviewCanvas(center, on_move=self._on_canvas_move, on_move_end=self._on_canvas_move_end,
                                    on_cursor=self._on_cursor, on_zoom=self._on_zoom_changed,
                                    on_nudge=self.nudge, on_upload=self.choose_template)
        self.canvas.grid(row=1, column=0, sticky="nsew")

    # ----------------------------------------------------------------- right
    def _build_right(self) -> None:
        side = ctk.CTkFrame(self, fg_color=Theme.PANEL, corner_radius=0, width=316)
        side.grid(row=1, column=2, sticky="nse")
        side.grid_propagate(False)
        side.grid_rowconfigure(0, weight=1)
        side.grid_columnconfigure(0, weight=1)
        ctk.CTkFrame(self, fg_color=Theme.BORDER, width=1, corner_radius=0).grid(row=1, column=2, sticky="nsw")
        scroll = self.right_scroll = self._scroll_panel(side)
        P = self.PADX
        st = self.style

        # ---- The essentials ------------------------------------------------
        label(scroll, "Design", size=15, weight="bold", color=Theme.TEXT).grid(
            row=0, column=0, sticky="w", padx=P, pady=(20, 12))
        form = self._form(scroll)
        form.grid(row=1, column=0, sticky="ew", padx=P)
        self.font_button = ctk.CTkButton(form, text=st.font_family, command=self.open_font_picker, height=32,
                                         width=180, corner_radius=8, fg_color=Theme.INPUT_HOVER,
                                         hover_color=Theme.BORDER, text_color=Theme.TEXT, font=F(13), anchor="w")
        self._row(form, 0, "Font", self.font_button)
        arrow_img = icon("down", 11, Theme.TEXT)
        arrow = ctk.CTkLabel(self.font_button, text="" if arrow_img else "⌄", image=arrow_img, width=14,
                             height=14, fg_color="transparent", text_color=Theme.TEXT)
        arrow.place(relx=1.0, x=-12, rely=0.5, anchor="e")
        arrow.bind("<Button-1>", lambda e: self.open_font_picker())
        Tooltip(self.font_button, "Choose from the fonts on this computer, or add a font file")
        self.style_menu = option_menu(form, [st.font_style], self._on_font_style, width=180)
        self._row(form, 1, "Style", self.style_menu)
        self.size_field = SliderField(form, "", st.font_size, 6, 400, step=1, command=self._on_size,
                                      field_min=1, field_max=5000, field_width=60)
        self._row(form, 2, "Size", self.size_field)
        self.color_picker = SwatchPicker(form, st.color, lambda c: self._set(color=c), presets=NAME_COLORS,
                                         title="Name color")
        self._row(form, 3, "Color", self.color_picker, sticky="w")
        self.align_seg = segmented(form, list(H_LABELS.values()), self._on_h_align)
        self._row(form, 4, "Align", self.align_seg)

        divider(scroll).grid(row=2, column=0, sticky="ew", padx=P, pady=16)

        # ---- Long names ----------------------------------------------------
        fit = ctk.CTkFrame(scroll, fg_color="transparent")
        fit.grid(row=3, column=0, sticky="ew", padx=P)
        fit.grid_columnconfigure(0, weight=1)
        self.fit_var = tk.BooleanVar(value=st.area_enabled)
        fit_switch = switch(fit, "Fit long names", self.fit_var, self._on_fit_toggle)
        fit_switch.grid(row=0, column=0, sticky="w")
        Tooltip(fit_switch, "Long names are made smaller so they never go past the width "
                            "(the dashed box on the certificate).")
        self.fit_body = self._form(fit)
        self.width_field = SliderField(self.fit_body, "", st.max_width or 1000, 20, 4000, step=1,
                                       command=lambda v: self._set(max_width=v), field_min=1, field_max=100000,
                                       field_width=60)
        self._row(self.fit_body, 0, "Width", self.width_field)
        ghost_button(self.fit_body, "Check the longest name", lambda: self.jump_to_extreme(True),
                     icon_name="expand", width=200, anchor="w").grid(row=1, column=0, columnspan=2, sticky="w")
        self.preview_info = label(fit, "", size=12, color=Theme.WARNING, wraplength=262)

        divider(scroll).grid(row=4, column=0, sticky="ew", padx=P, pady=16)

        # ---- Everything else, folded away ---------------------------------
        self.more_design = Collapsible(scroll, "More options")
        self.more_design.grid(row=5, column=0, sticky="ew", padx=P, pady=(0, 20))
        m = self.more_design.body

        f = self._form(m)
        f.grid(row=0, column=0, sticky="ew")
        self.spacing_field = SliderField(f, "", st.letter_spacing, -20, 60, step=1,
                                         command=lambda v: self._set(letter_spacing=v),
                                         field_min=-1000, field_max=5000, field_width=60)
        self._row(f, 0, "Spacing", self.spacing_field)
        self.case_menu = option_menu(f, list(CASE_LABELS.values()), self._on_case, width=180)
        self._row(f, 1, "Letters", self.case_menu)

        self._subheading(m, "Position").grid(row=1, column=0, sticky="w", pady=(16, 6))
        pos = ctk.CTkFrame(m, fg_color="transparent")
        pos.grid(row=2, column=0, sticky="ew")
        pos.grid_columnconfigure((1, 3), weight=1)
        label(pos, "X", size=13, color=Theme.MUTED).grid(row=0, column=0, padx=(0, 8))
        self.x_field = NumberField(pos, st.x, step=1, minimum=0, maximum=100000, width=104,
                                   command=lambda v: self._set_position(x=v))
        self.x_field.grid(row=0, column=1, sticky="w")
        label(pos, "Y", size=13, color=Theme.MUTED).grid(row=0, column=2, padx=(10, 8))
        self.y_field = NumberField(pos, st.y, step=1, minimum=0, maximum=100000, width=104,
                                   command=lambda v: self._set_position(y=v))
        self.y_field.grid(row=0, column=3, sticky="w")
        centers = ctk.CTkFrame(m, fg_color="transparent")
        centers.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        centers.grid_columnconfigure((1, 2), weight=1)
        label(centers, "Center", size=13, color=Theme.MUTED).grid(row=0, column=0, sticky="w", padx=(0, 10))
        b1 = secondary_button(centers, "Left–right", self.center_horizontally, width=90, height=30)
        b1.grid(row=0, column=1, sticky="ew", padx=(0, 4))
        Tooltip(b1, "Center the name between the left and right edges of the page")
        b2 = secondary_button(centers, "Top–bottom", self.center_vertically, width=90, height=30)
        b2.grid(row=0, column=2, sticky="ew", padx=(4, 0))
        Tooltip(b2, "Center the name between the top and bottom of the page")
        vlab = field_label(m, "Which part of the name sits on Y")
        vlab.grid(row=4, column=0, sticky="w", pady=(10, 2))
        Tooltip(vlab, "Choose “Baseline” to make the letters sit exactly on a printed line.")
        self.valign_seg = segmented(m, list(V_LABELS.values()), self._on_v_align)
        self.valign_seg.grid(row=5, column=0, sticky="ew")

        self._subheading(m, "Effects").grid(row=6, column=0, sticky="w", pady=(16, 6))
        self.outline_var = tk.BooleanVar(value=st.outline_enabled)
        switch(m, "Outline", self.outline_var, self._on_outline_toggle).grid(row=7, column=0, sticky="w")
        self.outline_body = self._form(m)
        self.outline_w = SliderField(self.outline_body, "", st.outline_width, 1, 20, step=1,
                                     command=lambda v: self._set(outline_width=v), field_min=1, field_max=500,
                                     field_width=60)
        self._row(self.outline_body, 0, "Size", self.outline_w)
        self.outline_color = SwatchPicker(self.outline_body, st.outline_color,
                                          lambda c: self._set(outline_color=c), presets=OUTLINE_COLORS,
                                          title="Outline color")
        self._row(self.outline_body, 1, "Color", self.outline_color, sticky="w")
        self.shadow_var = tk.BooleanVar(value=st.shadow_enabled)
        switch(m, "Shadow", self.shadow_var, self._on_shadow_toggle).grid(row=9, column=0, sticky="w", pady=(8, 0))
        self.shadow_body = self._form(m)
        self.shadow_off = SliderField(self.shadow_body, "", st.shadow_offset, 0, 40, step=1,
                                      command=lambda v: self._set(shadow_offset=v), field_max=1000, field_width=60)
        self._row(self.shadow_body, 0, "Distance", self.shadow_off)
        self.shadow_blur = SliderField(self.shadow_body, "", st.shadow_blur, 0, 40, step=1,
                                       command=lambda v: self._set(shadow_blur=v), field_max=1000, field_width=60)
        self._row(self.shadow_body, 1, "Softness", self.shadow_blur)
        self.shadow_opacity = SliderField(self.shadow_body, "", st.shadow_opacity * 100, 0, 100, step=1,
                                          command=lambda v: self._set(shadow_opacity=v / 100), field_width=60,
                                          suffix="%")
        self._row(self.shadow_body, 2, "Strength", self.shadow_opacity)
        self.shadow_color = SwatchPicker(self.shadow_body, st.shadow_color, lambda c: self._set(shadow_color=c),
                                         presets=SHADOW_COLORS, title="Shadow color")
        self._row(self.shadow_body, 3, "Color", self.shadow_color, sticky="w")

        self._subheading(m, "Preview").grid(row=11, column=0, sticky="w", pady=(16, 6))
        test_row = ctk.CTkFrame(m, fg_color="transparent")
        test_row.grid(row=12, column=0, sticky="ew")
        test_row.grid_columnconfigure(0, weight=1)
        self.test_entry = entry(test_row, "Type any name to try it…", width=200)
        self.test_entry.grid(row=0, column=0, sticky="ew")
        self.test_entry.bind("<KeyRelease>", self._on_test_typed)
        icon_button(test_row, "close", self.clear_test_text, tooltip="Back to the Excel names",
                    fallback="×").grid(row=0, column=1, padx=(6, 0))
        self.guides_var = tk.BooleanVar(value=True)
        switch(m, "Show guides on the certificate", self.guides_var,
               lambda: self.canvas.set_show_guides(self.guides_var.get())).grid(row=13, column=0, sticky="w",
                                                                                 pady=(10, 0))
        secondary_button(m, "Reset design", self.reset_design, icon_name="reset", width=140, height=30).grid(
            row=14, column=0, sticky="w", pady=(16, 0))

    def _show_option_rows(self) -> None:
        """Show the settings that only matter when their switch is on."""
        for var, body, row, pady in ((self.fit_var, self.fit_body, 1, (8, 0)),
                                     (self.outline_var, self.outline_body, 8, (6, 0)),
                                     (self.shadow_var, self.shadow_body, 10, (6, 0))):
            if var.get():
                body.grid(row=row, column=0, sticky="ew", pady=pady)
            else:
                body.grid_remove()

    def _on_fit_toggle(self) -> None:
        self._show_option_rows()
        self._set(area_enabled=self.fit_var.get(), auto_shrink=True)

    def _on_outline_toggle(self) -> None:
        self._show_option_rows()
        self._set(outline_enabled=self.outline_var.get())

    def _on_shadow_toggle(self) -> None:
        self._show_option_rows()
        self._set(shadow_enabled=self.shadow_var.get())

    # ============================================================ sync helpers
    @contextlib.contextmanager
    def _quiet(self):
        """Update widgets without their callbacks changing the style."""
        old = self._suspend
        self._suspend = True
        try:
            yield
        finally:
            self._suspend = old

    def _sync_controls(self) -> None:
        """Push every value of ``self.style`` into the widgets."""
        st = self.style
        with self._quiet():
            self.font_button.configure(text=shorten(st.font_family, 22))
            self._refresh_style_menu()
            self.size_field.set(st.font_size)
            self.color_picker.set(st.color)
            self.align_seg.set(H_LABELS.get(st.h_align, "Center"))
            self.spacing_field.set(st.letter_spacing)
            self.case_menu.set(CASE_LABELS.get(st.text_case, CASE_LABELS["original"]))
            self.fit_var.set(st.area_enabled)
            self.width_field.set(st.max_width or 1000)
            self.x_field.set(st.x)
            self.y_field.set(st.y)
            self.valign_seg.set(V_LABELS.get(st.v_align, "Middle"))
            self.outline_var.set(st.outline_enabled)
            self.outline_w.set(st.outline_width)
            self.outline_color.set(st.outline_color)
            self.shadow_var.set(st.shadow_enabled)
            self.shadow_off.set(st.shadow_offset)
            self.shadow_blur.set(st.shadow_blur)
            self.shadow_opacity.set(st.shadow_opacity * 100)
            self.shadow_color.set(st.shadow_color)
        self._show_option_rows()

    def _set(self, **changes) -> None:
        """A design control changed: update the style and the preview."""
        if self._suspend:
            return
        for key, value in changes.items():
            setattr(self.style, key, value)
        self.schedule_preview()

    def _set_position(self, x=None, y=None) -> None:
        if self._suspend:
            return
        if x is not None:
            self.style.x = float(x)
        if y is not None:
            self.style.y = float(y)
        self.canvas.refresh_positions()
        self.schedule_preview()

    def _apply_ranges(self) -> None:
        """Adapt slider ranges to the template size."""
        if not self.template:
            return
        w, h = self.template.width, self.template.height
        unit = max(w, h) / 1000.0
        with self._quiet():
            self.size_field.set_range(6, max(200, round(h * 0.25)), field_min=1, field_max=5000)
            self.spacing_field.set_range(-round(20 * unit), round(60 * unit), field_min=-1000, field_max=5000)
            self.width_field.set_range(20, w, field_min=1, field_max=w * 4)
            self.x_field.set_range(0, w)
            self.y_field.set_range(0, h)
            self.outline_w.set_range(1, max(20, round(10 * unit)), field_min=1, field_max=500)
            self.shadow_off.set_range(0, max(20, round(15 * unit)), field_max=1000)
            self.shadow_blur.set_range(0, max(20, round(15 * unit)), field_max=1000)

    # ============================================================== preview
    def schedule_preview(self, delay: int = 12) -> None:
        if self._preview_job is not None:
            self.after_cancel(self._preview_job)
        self._preview_job = self.after(delay, self._update_preview)

    def _preview_text(self) -> str:
        if self.test_text.strip():
            return self.test_text
        if self.name_list.names:
            return self.name_list.names[self.current_index]
        return SAMPLE_NAME

    def _update_preview(self) -> None:
        self._preview_job = None
        text = self._preview_text()
        rt = None
        if self.template is not None:
            try:
                rt = render_name(text, self.style, 1.0)
            except Exception as exc:  # e.g. an unusable font file
                self._set_info(f"Preview problem: {exc}", Theme.DANGER)
        self.last_render = rt
        self.canvas.set_overlay(rt, self.style)
        self._update_preview_labels(rt)
        self._update_example()
        self._schedule_save()

    def _update_preview_labels(self, rt: RenderedText | None) -> None:
        n = len(self.name_list)
        if self.test_text.strip():
            self.nav_label.configure(text="test name")
        elif n:
            self.nav_label.configure(text=f"{self.current_index + 1} of {n}")
        else:
            self.nav_label.configure(text="sample name")
        state = "normal" if n > 1 else "disabled"
        self.prev_btn.configure(state=state)
        self.next_btn.configure(state=state)
        self.current_name_label.configure(text=shorten(prepare_text(self._preview_text(), self.style.text_case), 42))
        if rt is None:
            return                         # keep a "Preview problem" message visible
        if rt.overflow:
            self._set_info("⚠ This name does not fit. Make the width larger or the size smaller.", Theme.DANGER)
        elif rt.shrunk:
            self._set_info(f"This long name is shown smaller to fit (size {rt.font_size} instead of "
                           f"{int(round(self.style.font_size))}).", Theme.MUTED)
        else:
            self._set_info("")

    def _set_info(self, text: str, color: str = Theme.MUTED) -> None:
        """Small message under "Fit long names"; takes no space when empty."""
        self.preview_info.configure(text=text, text_color=color)
        if text:
            self.preview_info.grid(row=2, column=0, sticky="w", pady=(4, 0))
        else:
            self.preview_info.grid_remove()

    def step_recipient(self, delta: int) -> None:
        if not self.name_list.names:
            return
        if self.test_text:
            self.clear_test_text(update=False)
        self.current_index = (self.current_index + delta) % len(self.name_list)
        self._select_in_list(self.current_index)
        self.schedule_preview()

    def jump_to_extreme(self, longest: bool) -> None:
        names = self.name_list.names
        if not names:
            messagebox.showinfo(APP_NAME, "Upload an Excel file first to compare the names.", parent=self)
            return
        size = max(1, int(round(self.style.font_size)))
        widths = [text_width(prepare_text(n, self.style.text_case), self.style, size) for n in names]
        pick = max if longest else min
        index = widths.index(pick(widths))
        if self.test_text:
            self.clear_test_text(update=False)
        self.current_index = index
        self._select_in_list(index)
        self.schedule_preview()

    def _on_test_typed(self, _e=None) -> None:
        self.test_text = self.test_entry.get()
        self.schedule_preview()

    def clear_test_text(self, update: bool = True) -> None:
        self.test_text = ""
        self.test_entry.delete(0, "end")
        self.focus_set()
        if update:
            self.schedule_preview()

    # ======================================================== canvas events
    def _on_canvas_move(self, x: float, y: float) -> None:
        self.style.x, self.style.y = float(x), float(y)
        with self._quiet():
            self.x_field.set(x)
            self.y_field.set(y)
        self.canvas.refresh_positions()

    def _on_canvas_move_end(self) -> None:
        self.schedule_preview()

    def nudge(self, dx: int, dy: int) -> None:
        if not self.template:
            return
        x = max(0, min(self.template.width, round(self.style.x) + dx))
        y = max(0, min(self.template.height, round(self.style.y) + dy))
        self._on_canvas_move(x, y)
        self.schedule_preview(delay=120)

    def _on_cursor(self, pos) -> None:
        if pos is None:
            text = CANVAS_HINT if self.template else ""
        else:
            text = f"X {round(pos[0])}  ·  Y {round(pos[1])}"
        if self.hint_label.cget("text") != text:
            self.hint_label.configure(text=text)

    def _on_zoom_changed(self, zoom: float) -> None:
        self.zoom_label.configure(text=f"{round(zoom * 100)}%")

    def center_horizontally(self) -> None:
        if not self.template:
            return
        self.style.h_align = "center"
        with self._quiet():
            self.align_seg.set("Center")
        self._on_canvas_move(round(self.template.width / 2), self.style.y)
        self.schedule_preview()

    def center_vertically(self) -> None:
        if not self.template:
            return
        self.style.v_align = "middle"
        with self._quiet():
            self.valign_seg.set("Middle")
        self._on_canvas_move(self.style.x, round(self.template.height / 2))
        self.schedule_preview()

    # ==================================================== text control events
    def _on_size(self, value: float) -> None:
        self._set(font_size=max(1.0, float(value)))

    def _on_h_align(self, value: str) -> None:
        key = next((k for k, v in H_LABELS.items() if v == value), "center")
        self._set(h_align=key)

    def _on_v_align(self, value: str) -> None:
        key = next((k for k, v in V_LABELS.items() if v == value), "middle")
        self._set(v_align=key)

    def _on_case(self, value: str) -> None:
        key = next((k for k, v in CASE_LABELS.items() if v == value), "original")
        self._set(text_case=key)

    # ---- fonts ------------------------------------------------------------
    def _refresh_style_menu(self) -> None:
        choices = self.fonts.style_choices(self.style.font_family)
        current = BOLD_SIMULATED if self.style.faux_bold else self.style.font_style
        if current not in choices:
            choices = choices + [current] if choices else [current]
        self.style_menu.configure(values=choices)
        self.style_menu.set(current)

    def _poll_fonts(self) -> None:
        if self.fonts.ready.is_set():
            found = self.fonts.find_family(self.style.font_family)
            if found and found != self.style.font_family:
                self.style.font_family = found
            with self._quiet():
                self._refresh_style_menu()
            return
        self.after(300, self._poll_fonts)

    def apply_font(self, family: str, style_name: str | None = None) -> None:
        """Switch to ``family`` keeping (as far as possible) the current style."""
        choices = self.fonts.style_choices(family)
        if not choices:
            return
        want = style_name or (BOLD_SIMULATED if self.style.faux_bold else self.style.font_style)
        if want in choices:
            pick = want
        elif is_bold_style(want):
            bold = self.fonts.bold_face(family)
            pick = bold.style if bold else (BOLD_SIMULATED if BOLD_SIMULATED in choices else choices[0])
        else:
            regular = self.fonts.regular_face(family)
            pick = regular.style if regular else choices[0]
        self._apply_face(family, pick)

    def _apply_face(self, family: str, style_name: str) -> None:
        if style_name == BOLD_SIMULATED:
            face, faux = self.fonts.regular_face(family), True
        else:
            face, faux = self.fonts.face(family, style_name), False
        if face is None:
            return
        st = self.style
        st.font_family, st.font_style = family, style_name
        st.font_path, st.font_index, st.faux_bold = face.path, face.index, faux
        with self._quiet():
            self.font_button.configure(text=shorten(family, 22))
            self._refresh_style_menu()
        self.schedule_preview()

    def _on_font_style(self, value: str) -> None:
        if self._suspend:
            return
        self._apply_face(self.style.font_family, value)

    def open_font_picker(self) -> None:
        st = self.style
        original = (st.font_family, st.font_style, st.font_path, st.font_index, st.faux_bold)
        dlg = FontPickerDialog(self, self.fonts, st.font_family, self._preview_text(),
                               on_pick=lambda fam: self.apply_font(fam), on_add_font=self.add_font_file)
        self.wait_window(dlg)
        if dlg.result is None:            # cancelled: restore the previous font
            st.font_family, st.font_style, st.font_path, st.font_index, st.faux_bold = original
            with self._quiet():
                self.font_button.configure(text=shorten(st.font_family, 22))
                self._refresh_style_menu()
            self.schedule_preview()
        elif dlg.result != st.font_family:
            self.apply_font(dlg.result)

    def add_font_file(self) -> str | None:
        path = filedialog.askopenfilename(parent=self, title="Choose a font file",
                                          filetypes=[("Font files", "*.ttf *.otf *.ttc"), ("All files", "*.*")])
        if not path:
            return None
        try:
            faces = self.fonts.add_font_file(path)
        except ValueError as exc:
            messagebox.showerror("Font not usable", str(exc), parent=self)
            return None
        face = faces[0]
        self._apply_face(face.family, face.style)
        return face.family

    def reset_design(self) -> None:
        if not messagebox.askyesno(APP_NAME, "Reset the font, size, color and position to the defaults?",
                                   parent=self):
            return
        self.style = TextStyle()
        face = default_font_face()
        self.style.font_family, self.style.font_style = face.family, face.style
        self.style.font_path, self.style.font_index = face.path, face.index
        if self.template:
            self._default_layout(self.template)
        self._sync_controls()
        self.schedule_preview()

    # ============================================================== template
    def choose_template(self) -> None:
        start = self.settings.data.get("last_template_dir") or os.path.expanduser("~")
        path = filedialog.askopenfilename(
            parent=self, title="Choose your blank certificate", initialdir=start,
            filetypes=[("Certificate templates", "*.png *.jpg *.jpeg *.pdf"), ("PNG image", "*.png"),
                       ("JPG image", "*.jpg *.jpeg"), ("PDF document", "*.pdf"),
                       ("Other images", "*.bmp *.tif *.tiff *.webp"), ("All files", "*.*")])
        if path:
            self.settings.data["last_template_dir"] = os.path.dirname(path)
            self._load_template(path, 0)

    def _on_page_change(self, value: str) -> None:
        if self.template and self.template.kind == "pdf":
            try:
                page = int(value) - 1
            except ValueError:
                return
            if page != self.template.page_index:
                self._load_template(self.template.path, page)

    @contextlib.contextmanager
    def _busy(self):
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            yield
        finally:
            self.configure(cursor="")

    def _load_template(self, path: str, page_index: int) -> None:
        try:
            with self._busy():
                tpl = load_template(path, page_index)
        except TemplateError as exc:
            messagebox.showerror("Could not open the template", str(exc), parent=self)
            return
        except Exception as exc:
            messagebox.showerror("Could not open the template", f"Unexpected problem: {exc}", parent=self)
            return
        self._set_template(tpl)

    def _default_layout(self, tpl: Template) -> None:
        st = self.style
        st.x, st.y = round(tpl.width / 2), round(tpl.height * 0.5)
        st.h_align, st.v_align = "center", "middle"
        st.font_size = max(12, round(tpl.height * 0.065))
        st.max_width = round(tpl.width * 0.6)
        st.letter_spacing = 0
        st.outline_width = max(1, round(st.font_size * 0.03))
        st.shadow_offset = max(1, round(st.font_size * 0.03))
        st.shadow_blur = max(1, round(st.font_size * 0.03))

    def _set_template(self, tpl: Template) -> None:
        new_size = (tpl.width, tpl.height)
        if self.ref_size is None:
            self._default_layout(tpl)
        elif self.ref_size != new_size:
            # Keep the same relative design on a template of another size
            self.style = self.style.rescaled(new_size[0] / self.ref_size[0], new_size[1] / self.ref_size[1])
        if not (0 <= self.style.x <= tpl.width and 0 <= self.style.y <= tpl.height):
            self.style.x, self.style.y = round(tpl.width / 2), round(tpl.height / 2)
        if self.style.max_width <= 0:
            self.style.max_width = round(tpl.width * 0.6)
        self.template = tpl
        self.ref_size = new_size

        kind = "PDF" if tpl.kind == "pdf" else os.path.splitext(tpl.path)[1].upper().lstrip(".")
        self.tpl_upload.grid_remove()
        self.tpl_caption.grid_remove()
        self.tpl_chip.grid(row=0, column=0, sticky="ew")
        self.tpl_chip.set(tpl.file_name, f"{kind} · {tpl.width} × {tpl.height} px")
        if tpl.kind == "pdf" and tpl.page_count > 1:
            self.tpl_page_menu.configure(values=[str(i) for i in range(1, tpl.page_count + 1)])
            self.tpl_page_menu.set(str(tpl.page_index + 1))
            self.tpl_page_row.grid(row=1, column=0, sticky="w", pady=(10, 0))
        else:
            self.tpl_page_row.grid_remove()

        self._apply_ranges()
        self._sync_controls()
        self.canvas.set_template(tpl.image)
        self.nav_frame.grid()
        self.zoom_frame.grid()
        self._on_cursor(None)
        self.schedule_preview()
        self._refresh_states()

    # ================================================================= excel
    def choose_excel(self) -> None:
        start = self.settings.data.get("last_excel_dir") or os.path.expanduser("~")
        path = filedialog.askopenfilename(
            parent=self, title="Choose the Excel file with the names", initialdir=start,
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("CSV file", "*.csv"), ("All files", "*.*")])
        if not path:
            return
        self.settings.data["last_excel_dir"] = os.path.dirname(path)
        self.load_excel(path)

    def load_excel(self, path: str) -> None:
        try:
            with self._busy():
                wb = load_workbook(path)
        except ExcelError as exc:
            messagebox.showerror("Could not read the Excel file", str(exc), parent=self)
            return
        except Exception as exc:
            messagebox.showerror("Could not read the Excel file", f"Unexpected problem: {exc}", parent=self)
            return
        self.workbook = wb
        self.xl_upload.grid_remove()
        self.xl_caption.grid_remove()
        self.xl_chip.grid(row=0, column=0, sticky="ew")
        self.xl_chip.set(os.path.basename(path), "Reading…")
        self.xl_options.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        if len(wb.sheets) > 1:
            self.sheet_menu.configure(values=wb.sheet_names)
            self.sheet_label.grid()
            self.sheet_menu.grid()
        else:
            self.sheet_label.grid_remove()
            self.sheet_menu.grid_remove()
        sheet = wb.best_sheet()
        self.sheet_menu.set(sheet.name)
        if not self.output_dir_chosen:
            self._set_output_dir(os.path.normpath(os.path.join(os.path.dirname(path), "Certificates")),
                                 chosen=False)
        self._load_sheet(sheet)

    def _on_sheet_change(self, name: str) -> None:
        if self.workbook:
            self._load_sheet(self.workbook.sheet(name))

    def _load_sheet(self, sheet: Sheet) -> None:
        self.sheet = sheet
        self.header_var.set(sheet.detect_header_index() is not None)
        self._refresh_columns(guess=True)

    def _on_header_toggle(self) -> None:
        if self.sheet:
            self._refresh_columns(guess=True)

    def _refresh_columns(self, guess: bool) -> None:
        sheet = self.sheet
        has_header = self.header_var.get()
        self.columns = sheet.columns(has_header)
        labels = [c.label for c in self.columns] or ["(no columns found)"]
        self.col_menu.configure(values=labels)
        self.col2_menu.configure(values=[NONE_COLUMN] + labels)
        self.col3_menu.configure(values=[NONE_COLUMN] + labels)
        if guess and self.columns:
            picks = sheet.guess_name_columns(self.columns, has_header)
            by_index = {c.index: c.label for c in self.columns}
            self.col_menu.set(by_index.get(picks[0], labels[0]))
            self.col2_menu.set(by_index.get(picks[1], NONE_COLUMN) if len(picks) > 1 else NONE_COLUMN)
            self.col3_menu.set(by_index.get(picks[2], NONE_COLUMN) if len(picks) > 2 else NONE_COLUMN)
            self.combine_var.set(len(picks) > 1)
            if len(picks) > 1:
                self.more_names.set_open(True)        # show the user which columns were joined
            self._on_combine_toggle(update=False)
        elif not self.columns:
            self.col_menu.set(labels[0])
        self._on_columns_change()

    def _on_combine_toggle(self, update: bool = True) -> None:
        if self.combine_var.get():
            self.combine_row.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        else:
            self.combine_row.grid_remove()
        if update:
            self._on_columns_change()

    def _selected_column_indices(self) -> list[int]:
        by_label = {c.label: c.index for c in self.columns}
        result = []
        menus = [self.col_menu] + ([self.col2_menu, self.col3_menu] if self.combine_var.get() else [])
        for menu in menus:
            idx = by_label.get(menu.get())
            if idx is not None and idx not in result:
                result.append(idx)
        return result

    def _on_columns_change(self) -> None:
        if not self.sheet:
            return
        self.name_list = self.sheet.extract_names(self._selected_column_indices(), self.header_var.get())
        self.current_index = 0
        self.names_box.delete(0, "end")
        width = len(str(len(self.name_list)))
        for i, name in enumerate(self.name_list.names, start=1):
            self.names_box.insert("end", f"{i:>{width}}.  {name}")
        if self.name_list.names:
            self._select_in_list(0)
        else:
            self.names_box.insert("end", "No names found in this column.")
        n = len(self.name_list)
        skipped = self.name_list.empty_rows_skipped
        self.xl_chip.set_meta(f"{n} name{'s' if n != 1 else ''}" + (f" · {skipped} blank skipped" if skipped else ""))
        self.schedule_preview()
        self._refresh_states()

    def _select_in_list(self, index: int) -> None:
        self.names_box.selection_clear(0, "end")
        if 0 <= index < self.names_box.size():
            self.names_box.selection_set(index)
            self.names_box.see(index)

    def _on_name_click(self, _e=None) -> None:
        sel = self.names_box.curselection()
        if sel and sel[0] < len(self.name_list):
            self.current_index = sel[0]
            if self.test_text:
                self.clear_test_text(update=False)
            self.schedule_preview()

    # ================================================================ export
    def _set_output_dir(self, path: str, chosen: bool) -> None:
        self.output_dir = path
        self.folder_var.set(path)
        with contextlib.suppress(Exception):
            self.folder_entry._entry.xview_moveto(1.0)     # show the folder name, not "C:\Users…"
        if chosen:
            self.output_dir_chosen = True
        self._refresh_states()

    def _default_output_dir(self) -> str:
        return os.path.join(os.path.expanduser("~"), "Documents", "Certificates")

    def choose_output_dir(self) -> None:
        start = self.output_dir if os.path.isdir(self.output_dir) else (
            os.path.dirname(self.output_dir) if self.output_dir else os.path.expanduser("~"))
        path = filedialog.askdirectory(parent=self, title="Choose where to save the certificates", initialdir=start)
        if path:
            self._set_output_dir(os.path.normpath(path), chosen=True)

    def _on_folder_typed(self, _e=None) -> None:
        typed = self.folder_var.get().strip()
        if typed and typed != self.output_dir:
            self._set_output_dir(os.path.normpath(typed), chosen=True)

    def open_output_dir(self) -> None:
        path = self.output_dir or self._default_output_dir()
        if not os.path.isdir(path):
            if not messagebox.askyesno(APP_NAME, f"The folder does not exist yet:\n{path}\n\nCreate it now?",
                                       parent=self):
                return
            try:
                os.makedirs(path, exist_ok=True)
            except OSError as exc:
                messagebox.showerror(APP_NAME, f"The folder could not be created:\n{exc}", parent=self)
                return
        open_in_file_manager(path)

    def _on_export_change(self) -> None:
        self._update_example()
        self._refresh_states()
        self._schedule_save()

    def _export_options(self) -> ExportOptions:
        return ExportOptions(output_dir=self.output_dir or self._default_output_dir(),
                             save_pdf=self.pdf_var.get(), save_png=self.png_var.get(),
                             combined_pdf=self.combined_var.get(), make_zip=self.zip_var.get(),
                             number_prefix=self.number_var.get())

    def _update_example(self) -> None:
        opts = self._export_options()
        name = self.name_list.names[self.current_index] if self.name_list.names else SAMPLE_NAME
        stem = safe_filename(name)
        if opts.number_prefix:
            digits = max(3, len(str(max(1, len(self.name_list)))))
            stem = f"{(self.current_index + 1 if self.name_list.names else 1):0{digits}d}_{stem}"
        files = [stem + ext for ext in opts.individual_extensions]
        if opts.combined_pdf:
            files.append(opts.combined_name + ".pdf")
        if opts.make_zip:
            files.append(opts.zip_name + ".zip")
        self.example_label.configure(text=("Example: " + ",  ".join(files)) if files else
                                     "Choose at least one type of file to create.")

    # ============================================================= generate
    def _refresh_states(self) -> None:
        has_tpl = self.template is not None
        n = len(self.name_list)
        opts_ok = self.pdf_var.get() or self.png_var.get() or self.combined_var.get()
        self.sec_template.set_done(has_tpl)
        self.sec_names.set_done(n > 0)
        self.sec_save.set_done(opts_ok and has_tpl and n > 0)
        if not has_tpl:
            hint = "First, upload your blank certificate."
        elif not n:
            hint = "Next, upload the Excel file with the names."
        elif not opts_ok:
            hint = "Tick PDF files or PNG images under Save."
        else:
            hint = f"Saves to {self._short_path(self.output_dir or self._default_output_dir())}"
        self.generate_hint.configure(text=hint)
        self.generate_btn.configure(text=f"Generate {n} certificate{'s' if n != 1 else ''}" if n
                                    else "Generate certificates")

    @staticmethod
    def _short_path(path: str, limit: int = 34) -> str:
        """'C:\\Users\\me\\Documents\\Certificates' -> '…\\Documents\\Certificates'."""
        if len(path) <= limit:
            return path
        parts = os.path.normpath(path).split(os.sep)
        tail = os.sep.join(parts[-2:])
        return shorten("…" + os.sep + tail, limit) if len(tail) + 2 > limit else "…" + os.sep + tail

    def generate(self) -> None:
        NumberField.commit_all()             # apply numbers typed without pressing Enter
        self._on_folder_typed()
        missing = []
        if self.template is None:
            missing.append("• Upload your blank certificate (step 1).")
        if not self.name_list.names:
            missing.append("• Upload the Excel file and choose the name column (step 2).")
        opts = self._export_options()
        if not opts.has_output:
            missing.append("• Tick “PDF files” or “PNG images” (step 3).")
        if missing:
            messagebox.showwarning("Almost ready", "Before generating, please:\n\n" + "\n".join(missing), parent=self)
            return
        try:
            os.makedirs(opts.output_dir, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(APP_NAME, f"The output folder could not be created:\n{opts.output_dir}\n\n{exc}",
                                 parent=self)
            return
        if not self.output_dir:
            self._set_output_dir(opts.output_dir, chosen=False)

        names = list(self.name_list.names)
        plan = plan_outputs(names, opts)
        conflicts = find_conflicts(plan, opts)
        if conflicts:
            sample = "\n".join(os.path.basename(p) for p in conflicts[:12])
            if len(conflicts) > 12:
                sample += f"\n… and {len(conflicts) - 12} more"
            dlg = ChoiceDialog(
                self, "Files already exist", f"{len(conflicts)} file{'s' if len(conflicts) != 1 else ''} "
                f"already exist in this folder",
                "Replace them with the new certificates, or keep both by adding a number to the new file names?",
                [("cancel", "Cancel", "secondary"), ("keep", "Keep both", "secondary"),
                 ("replace", "Replace", "primary")], detail=sample)
            self.wait_window(dlg)
            if dlg.result in (None, "cancel"):
                return
            if dlg.result == "keep":
                plan = plan_outputs(names, opts, avoid_existing=True)

        self._save_settings()
        events: queue.Queue = queue.Queue()
        cancel = threading.Event()
        progress = ProgressDialog(self, total=len(plan.items), on_cancel=cancel.set)
        gen = BatchGenerator(self.template, self.style, plan, opts,
                             progress=lambda *a: events.put(("progress", a)), cancel_event=cancel)

        def worker():
            try:
                events.put(("done", gen.run()))
            except Exception as exc:          # unexpected: report instead of hanging
                events.put(("error", exc))

        self._generating = cancel
        threading.Thread(target=worker, daemon=True, name="generator").start()
        self._gen_counts = [0, 0]
        self.after(50, lambda: self._poll_generation(events, progress))

    def _poll_generation(self, events: queue.Queue, dlg: ProgressDialog) -> None:
        last, finished = None, None
        try:
            while True:
                kind, payload = events.get_nowait()
                if kind == "progress":
                    last = payload
                    self._gen_counts[0 if payload[3] else 1] += 1
                else:
                    finished = (kind, payload)
        except queue.Empty:
            pass
        if not dlg.winfo_exists():
            return
        if last:
            done, total, name, _ok, _reason = last
            dlg.update_progress(done, total, name, *self._gen_counts)
        if finished:
            self._generating = None
            kind, payload = finished
            if kind == "done":
                dlg.show_result(payload, lambda: open_in_file_manager(payload.output_dir))
            else:
                dlg.destroy()
                messagebox.showerror(APP_NAME, f"Generation stopped because of an unexpected problem:\n\n{payload}",
                                     parent=self)
            return
        self.after(60, lambda: self._poll_generation(events, dlg))

    # ============================================================== settings
    def _schedule_save(self) -> None:
        if self._save_job is not None:
            self.after_cancel(self._save_job)
        self._save_job = self.after(1500, self._save_settings)

    def _save_settings(self) -> None:
        self._save_job = None
        d = self.settings.data
        d["style"] = self.style.to_dict()
        d["ref_size"] = list(self.ref_size) if self.ref_size else None
        d["export"] = {"pdf": self.pdf_var.get(), "png": self.png_var.get(), "combined": self.combined_var.get(),
                       "zip": self.zip_var.get(), "number": self.number_var.get()}
        self.settings.save()

    def _on_close(self) -> None:
        if self._generating is not None:
            if not messagebox.askyesno(APP_NAME, "Certificates are still being created.\n\n"
                                                 "Stop and close the app?", parent=self):
                return
            self._generating.set()
        try:
            NumberField.commit_all()
            self._save_settings()
        finally:
            self.destroy()
