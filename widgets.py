"""
widgets.py
----------
Look & feel (colours, fonts, icons) and reusable building blocks for the GUI:
section headers, file chips, collapsible sections, number / slider fields,
colour swatches, tooltips and dialogs.
"""

from __future__ import annotations

import os
import sys
import tkinter as tk
import weakref
from tkinter import colorchooser

import customtkinter as ctk
from PIL import Image, ImageColor, ImageDraw, ImageFont


# ==========================================================================
# Theme
# ==========================================================================
class Theme:
    BG = "#F4F6FA"
    PANEL = "#FFFFFF"
    CARD = "#FFFFFF"
    BORDER = "#E4E7EC"
    DIVIDER = "#EEF0F4"
    TEXT = "#101828"
    TEXT_2 = "#344054"
    MUTED = "#667085"
    SUBTLE = "#98A2B3"
    ACCENT = "#2563EB"
    ACCENT_HOVER = "#1D4ED8"
    ACCENT_SOFT = "#EFF4FF"
    ACCENT_SOFT_2 = "#D1E0FF"
    SUCCESS = "#039855"
    SUCCESS_SOFT = "#ECFDF3"
    WARNING = "#B54708"
    WARNING_SOFT = "#FFFAEB"
    DANGER = "#D92D20"
    DANGER_SOFT = "#FEF3F2"
    INPUT = "#F9FAFB"
    INPUT_HOVER = "#F2F4F7"
    SEGMENT = "#EEF1F5"
    CANVAS = "#E6EAF0"
    FAMILY = "Segoe UI" if sys.platform == "win32" else "Helvetica"


def F(size: int = 13, weight: str = "normal") -> ctk.CTkFont:
    return ctk.CTkFont(family=Theme.FAMILY, size=size, weight=weight)


# ==========================================================================
# Icons (drawn from the Windows icon font, no image files needed)
# ==========================================================================
ICON_CODES = {
    "upload": "\uE898", "file": "\uE8A5", "picture": "\uE8B9", "table": "\uE80A",
    "people": "\uE716", "font": "\uE8D2", "palette": "\uE790", "zoom_in": "\uE8A3",
    "zoom_out": "\uE71F", "fit": "\uE9A6", "prev": "\uE76B", "next": "\uE76C",
    "folder": "\uE8B7", "folder_open": "\uE838", "add": "\uE710", "close": "\uE711",
    "check": "\uE73E", "error": "\uE783", "warning": "\uE7BA", "info": "\uE946",
    "reset": "\uE72C", "play": "\uE768", "help": "\uE897", "sliders": "\uE9E9",
    "position": "\uE8B3", "sort": "\uE8CB", "open": "\uE8A7", "expand": "\uE740",
    "edit": "\uE70F", "layers": "\uE81E", "down": "\uE70D", "download": "\uE896",
}
_ICON_FONT_FILES = ("SegoeIcons.ttf", "segmdl2.ttf")
_icon_font_path: str | None = None
_icon_cache: dict = {}


def _find_icon_font() -> str | None:
    global _icon_font_path
    if _icon_font_path is None:
        folder = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        _icon_font_path = next((os.path.join(folder, f) for f in _ICON_FONT_FILES
                                if os.path.isfile(os.path.join(folder, f))), "")
    return _icon_font_path or None


def icon(name: str, size: int = 16, color: str = Theme.TEXT_2) -> ctk.CTkImage | None:
    """A crisp icon image, or None when the icon font is unavailable."""
    key = (name, size, color)
    if key in _icon_cache:
        return _icon_cache[key]
    path = _find_icon_font()
    code = ICON_CODES.get(name)
    result = None
    if path and code:
        try:
            px = size * 4
            font = ImageFont.truetype(path, px)
            img = Image.new("RGBA", (px, px), (0, 0, 0, 0))
            ImageDraw.Draw(img).text((px / 2, px / 2), code, font=font, fill=color, anchor="mm")
            result = ctk.CTkImage(light_image=img, dark_image=img, size=(size, size))
        except Exception:
            result = None
    _icon_cache[key] = result
    return result


# ==========================================================================
# Small factories for consistently styled widgets
# ==========================================================================
def primary_button(master, text, command=None, icon_name=None, height=36, width=140, **kw):
    return ctk.CTkButton(master, text=text, command=command, height=height, width=width,
                         corner_radius=8, fg_color=Theme.ACCENT, hover_color=Theme.ACCENT_HOVER,
                         text_color="#FFFFFF", font=F(13, "bold"),
                         image=icon(icon_name, 16, "#FFFFFF") if icon_name else None, **kw)


def secondary_button(master, text, command=None, icon_name=None, height=34, width=120, **kw):
    return ctk.CTkButton(master, text=text, command=command, height=height, width=width,
                         corner_radius=8, fg_color=Theme.PANEL, hover_color=Theme.INPUT_HOVER,
                         text_color=Theme.TEXT_2, border_width=1, border_color=Theme.BORDER,
                         font=F(13), image=icon(icon_name, 16, Theme.TEXT_2) if icon_name else None, **kw)


def soft_button(master, text, command=None, icon_name=None, height=40, width=200, **kw):
    """Light blue button used for the upload steps (the solid blue is kept for Generate)."""
    return ctk.CTkButton(master, text=text, command=command, height=height, width=width, corner_radius=10,
                         fg_color=Theme.ACCENT_SOFT, hover_color=Theme.ACCENT_SOFT_2, text_color=Theme.ACCENT,
                         border_width=1, border_color=Theme.ACCENT_SOFT_2, font=F(13, "bold"),
                         image=icon(icon_name, 16, Theme.ACCENT) if icon_name else None, **kw)


def divider(master):
    return ctk.CTkFrame(master, fg_color=Theme.DIVIDER, height=1, corner_radius=0)


def shorten(text: str, limit: int) -> str:
    """'a_very_long_file_name.png' -> 'a_very_lo…name.png' (keeps both ends)."""
    if len(text) <= limit:
        return text
    keep = max(2, limit - 1)
    head = (keep + 1) // 2
    tail = keep - head
    return text[:head] + "…" + (text[-tail:] if tail else "")


def fit_text(text: str, font, max_px: float) -> str:
    """Shorten ``text`` in the middle until it fits ``max_px`` (logical pixels)."""
    try:
        if font.measure(text) <= max_px:
            return text
        lo, hi = 2, len(text)
        while lo < hi:                      # longest shortened form that still fits
            mid = (lo + hi + 1) // 2
            if font.measure(shorten(text, mid)) <= max_px:
                lo = mid
            else:
                hi = mid - 1
        return shorten(text, lo)
    except Exception:
        return text


def ghost_button(master, text, command=None, icon_name=None, height=30, width=60, color=Theme.ACCENT, **kw):
    return ctk.CTkButton(master, text=text, command=command, height=height, width=width,
                         corner_radius=8, fg_color="transparent", hover_color=Theme.ACCENT_SOFT,
                         text_color=color, font=F(13),
                         image=icon(icon_name, 16, color) if icon_name else None, **kw)


def icon_button(master, icon_name, command=None, size=32, tooltip=None, fallback="•", flat=False):
    img = icon(icon_name, 16, Theme.TEXT_2)
    btn = ctk.CTkButton(master, text="" if img else fallback, image=img, command=command, width=size, height=size,
                        corner_radius=8, fg_color="transparent" if flat else Theme.PANEL,
                        hover_color=Theme.INPUT_HOVER, border_width=0 if flat else 1, border_color=Theme.BORDER,
                        text_color=Theme.TEXT_2, font=F(14))
    if tooltip:
        Tooltip(btn, tooltip)
    return btn


def option_menu(master, values, command=None, width=200, **kw):
    return ctk.CTkOptionMenu(master, values=values or [""], command=command, width=width, height=32,
                             corner_radius=8, fg_color=Theme.INPUT_HOVER, button_color=Theme.INPUT_HOVER,
                             button_hover_color=Theme.BORDER, text_color=Theme.TEXT,
                             dropdown_fg_color=Theme.PANEL, dropdown_hover_color=Theme.ACCENT_SOFT,
                             dropdown_text_color=Theme.TEXT, font=F(13), dropdown_font=F(13),
                             dynamic_resizing=False, **kw)


def segmented(master, values, command=None, **kw):
    return ctk.CTkSegmentedButton(master, values=values, command=command, height=30, corner_radius=8,
                                  font=F(12), fg_color=Theme.SEGMENT, selected_color=Theme.ACCENT_SOFT_2,
                                  selected_hover_color=Theme.ACCENT_SOFT_2, unselected_color=Theme.SEGMENT,
                                  unselected_hover_color=Theme.BORDER, text_color=Theme.TEXT, **kw)


def checkbox(master, text, variable=None, command=None, **kw):
    return ctk.CTkCheckBox(master, text=text, variable=variable, command=command, font=F(13),
                           text_color=Theme.TEXT_2, fg_color=Theme.ACCENT, hover_color=Theme.ACCENT_HOVER,
                           border_color="#D0D5DD", border_width=2, checkbox_width=20, checkbox_height=20,
                           corner_radius=5, **kw)


_toggle_images: dict = {}


def _toggle_image(on: bool, w: int = 34, h: int = 20) -> ctk.CTkImage:
    """iOS-style switch drawn with Pillow at 4x, so it is smooth at any display scaling."""
    key = (on, w, h)
    if key not in _toggle_images:
        s = 4
        img = Image.new("RGBA", (w * s, h * s), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((0, 0, w * s - 1, h * s - 1), radius=h * s // 2,
                            fill=Theme.ACCENT if on else "#D0D5DD")
        pad = 2 * s
        knob = h * s - 2 * pad
        x0 = w * s - pad - knob if on else pad
        d.ellipse((x0, pad, x0 + knob, pad + knob), fill="#FFFFFF")
        _toggle_images[key] = ctk.CTkImage(light_image=img, dark_image=img, size=(w, h))
    return _toggle_images[key]


class Toggle(ctk.CTkFrame):
    """On/off switch with a label; clicking the switch or the text toggles it."""

    def __init__(self, master, text: str, variable: tk.BooleanVar | None = None, command=None):
        super().__init__(master, fg_color="transparent")
        self.variable = variable if variable is not None else tk.BooleanVar(value=False)
        self.command = command
        self.knob = ctk.CTkLabel(self, text="", image=_toggle_image(False), width=34, height=22)
        self.knob.grid(row=0, column=0)
        self.text_label = label(self, text, size=13, color=Theme.TEXT_2)
        self.text_label.grid(row=0, column=1, padx=(10, 0))
        for w in (self.knob, self.text_label):
            w.bind("<Button-1>", self._click, add=True)
            w.configure(cursor="hand2")
        self.variable.trace_add("write", lambda *a: self._show())
        self._show()

    def _click(self, _e=None) -> None:
        self.variable.set(not self.variable.get())
        if self.command:
            self.command()

    def _show(self) -> None:
        try:
            self.knob.configure(image=_toggle_image(bool(self.variable.get())))
        except tk.TclError:
            pass

    def get(self) -> bool:
        return bool(self.variable.get())


def switch(master, text, variable=None, command=None):
    return Toggle(master, text, variable, command)


def label(master, text="", size=13, weight="normal", color=Theme.TEXT_2, **kw):
    kw.setdefault("anchor", "w")
    kw.setdefault("justify", "left")
    return ctk.CTkLabel(master, text=text, font=F(size, weight), text_color=color, **kw)


def field_label(master, text):
    return label(master, text, size=12, color=Theme.MUTED)


def entry(master, placeholder="", width=200, **kw):
    return ctk.CTkEntry(master, placeholder_text=placeholder, width=width, height=32, corner_radius=8,
                        border_width=1, border_color=Theme.BORDER, fg_color=Theme.INPUT,
                        text_color=Theme.TEXT, placeholder_text_color=Theme.SUBTLE, font=F(13), **kw)


def styled_listbox(master, height=8):
    """A fast, plain Tk listbox styled to match (handles thousands of rows)."""
    frame = ctk.CTkFrame(master, fg_color=Theme.INPUT, corner_radius=8, border_width=1,
                         border_color=Theme.BORDER, height=40)       # grows to fit ``height`` rows
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_rowconfigure(0, weight=1)
    lb = tk.Listbox(frame, height=height, bd=0, relief="flat", highlightthickness=0,
                    activestyle="none", exportselection=False, bg=Theme.INPUT, fg=Theme.TEXT_2,
                    selectbackground=Theme.ACCENT_SOFT_2, selectforeground=Theme.TEXT,
                    font=(Theme.FAMILY, 10))
    lb.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=6)
    sb = ctk.CTkScrollbar(frame, orientation="vertical", command=lb.yview, width=12, height=30,
                          button_color=Theme.BORDER, button_hover_color=Theme.SUBTLE)
    sb.grid(row=0, column=1, sticky="ns", padx=(0, 3), pady=6)
    lb.configure(yscrollcommand=sb.set)

    def wheel(event):
        lb.yview_scroll(int(-event.delta / 40), "units")
        return "break"           # keep the surrounding panel from scrolling too
    lb.bind("<MouseWheel>", wheel)
    return frame, lb


# ==========================================================================
# Section header:  (1) Certificate      ->  (✓) Certificate when done
# ==========================================================================
class SectionHeader(ctk.CTkFrame):
    def __init__(self, master, step: int, title: str):
        super().__init__(master, fg_color="transparent")
        self.step = step
        self.badge = ctk.CTkLabel(self, text=str(step), width=22, height=22, corner_radius=11,
                                  fg_color=Theme.ACCENT_SOFT, text_color=Theme.ACCENT, font=F(12, "bold"))
        self.badge.grid(row=0, column=0, padx=(0, 10))
        self.title_label = label(self, title, size=14, weight="bold", color=Theme.TEXT)
        self.title_label.grid(row=0, column=1, sticky="w")

    def set_done(self, done: bool) -> None:
        self.badge.configure(text="✓" if done else str(self.step),
                             fg_color=Theme.SUCCESS_SOFT if done else Theme.ACCENT_SOFT,
                             text_color=Theme.SUCCESS if done else Theme.ACCENT)


# ==========================================================================
# File chip:  [icon]  file_name.png        Change
#                     PNG · 3508 × 2480
# ==========================================================================
class FileChip(ctk.CTkFrame):
    def __init__(self, master, icon_name: str, on_change, change_text: str = "Change"):
        super().__init__(master, fg_color=Theme.INPUT, corner_radius=10, border_width=1,
                         border_color=Theme.BORDER)
        self.grid_columnconfigure(1, weight=1)
        img = icon(icon_name, 16, Theme.ACCENT)
        ctk.CTkLabel(self, text="" if img else "▣", image=img, width=32, height=32, corner_radius=8,
                     fg_color=Theme.ACCENT_SOFT, text_color=Theme.ACCENT).grid(row=0, column=0, rowspan=2,
                                                                               padx=(10, 10), pady=8)
        self._name_font, self._meta_font = F(13, "bold"), F(12)
        self.name_label = ctk.CTkLabel(self, text="", font=self._name_font, text_color=Theme.TEXT,
                                       anchor="w", height=18, width=20)
        self.name_label.grid(row=0, column=1, sticky="sew", pady=(7, 0))
        self.meta_label = ctk.CTkLabel(self, text="", font=self._meta_font, text_color=Theme.MUTED,
                                       anchor="w", height=18, width=20)
        self.meta_label.grid(row=1, column=1, sticky="new", pady=(0, 7))
        self.change = ghost_button(self, change_text, on_change, width=60, height=28)
        self.change.grid(row=0, column=2, rowspan=2, padx=(4, 8))
        self._name = self._meta = ""
        self._tip = Tooltip(self.name_label, "")
        self.bind("<Configure>", lambda e: self._fit(), add=True)

    def set(self, name: str, meta: str = "") -> None:
        self._name, self._meta = name, meta
        self._tip.text = name
        self._fit()

    def set_meta(self, meta: str) -> None:
        self._meta = meta
        self._fit()

    def _fit(self) -> None:
        try:
            scale = self._get_widget_scaling()
            width = self.winfo_width() / scale
        except Exception:
            width = 1
        avail = (width if width > 50 else 266) - 132      # icon + "Change" + paddings
        self.name_label.configure(text=fit_text(self._name, self._name_font, avail))
        self.meta_label.configure(text=fit_text(self._meta, self._meta_font, avail))


# ==========================================================================
# Collapsible section ("More options")
# ==========================================================================
class Collapsible(ctk.CTkFrame):
    def __init__(self, master, title: str = "More options", open_: bool = False, on_toggle=None):
        super().__init__(master, fg_color="transparent")
        self.grid_columnconfigure(0, weight=1)
        self.title, self._open, self.on_toggle = title, bool(open_), on_toggle
        self.header = ctk.CTkButton(self, text=title, command=self.toggle, height=30, anchor="w",
                                    corner_radius=8, fg_color="transparent", hover_color=Theme.INPUT_HOVER,
                                    text_color=Theme.TEXT_2, font=F(13, "bold"), compound="left")
        self.header.grid(row=0, column=0, sticky="ew")
        self.body = ctk.CTkFrame(self, fg_color="transparent")
        self.body.grid_columnconfigure(0, weight=1)
        self._apply()

    @property
    def is_open(self) -> bool:
        return self._open

    def toggle(self) -> None:
        self.set_open(not self._open)

    def set_open(self, open_: bool) -> None:
        changed = bool(open_) != self._open
        self._open = bool(open_)
        self._apply()
        if changed and self.on_toggle:
            self.on_toggle(self._open)

    def _apply(self) -> None:
        img = icon("down" if self._open else "next", 11, Theme.MUTED)
        arrow = "" if img else ("▾ " if self._open else "▸ ")
        self.header.configure(image=img, text=f"{arrow} {self.title}" if img else arrow + self.title)
        if self._open:
            self.body.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        else:
            self.body.grid_remove()


# ==========================================================================
# Number field:  [ − ][  120  ][ + ]
# ==========================================================================
class NumberField(ctk.CTkFrame):
    _instances: "weakref.WeakSet[NumberField]" = weakref.WeakSet()

    def __init__(self, master, value=0.0, step=1.0, minimum=None, maximum=None, decimals=0,
                 width=118, command=None, suffix="", buttons=True):
        super().__init__(master, fg_color=Theme.INPUT, corner_radius=8, border_width=1,
                         border_color=Theme.BORDER, width=width, height=32)
        self.step, self.minimum, self.maximum = step, minimum, maximum
        self.decimals, self.command, self.suffix = decimals, command, suffix
        self._value = float(value)
        self._repeat_job = None
        self.grid_columnconfigure(1, weight=1)
        btn = dict(width=24, height=24, corner_radius=6, fg_color="transparent",
                   hover_color=Theme.BORDER, text_color=Theme.TEXT_2, font=F(15))
        self.minus = ctk.CTkButton(self, text="−", **btn)
        self.plus = ctk.CTkButton(self, text="+", **btn)
        self.entry = ctk.CTkEntry(self, width=max(40, width - (58 if buttons else 12)), height=26,
                                  border_width=0, fg_color=Theme.INPUT, text_color=Theme.TEXT, font=F(13),
                                  justify="center")
        if buttons:
            self.minus.grid(row=0, column=0, padx=(3, 0), pady=3)
            self.plus.grid(row=0, column=2, padx=(0, 3), pady=3)
        self.entry.grid(row=0, column=1, sticky="ew", padx=0 if buttons else 5, pady=0 if buttons else 3)
        for b, d in ((self.minus, -1), (self.plus, 1)):
            b.bind("<ButtonPress-1>", lambda e, d=d: self._press(d), add=True)
            b.bind("<ButtonRelease-1>", lambda e: self._release(), add=True)
        self.entry.bind("<Return>", self.commit)
        self.entry.bind("<KP_Enter>", self.commit)
        self.entry.bind("<FocusOut>", self.commit)
        self.entry.bind("<Up>", lambda e: self._step(1))
        self.entry.bind("<Down>", lambda e: self._step(-1))
        self.entry.bind("<MouseWheel>", self._wheel)
        self._show()
        NumberField._instances.add(self)

    # public -----------------------------------------------------------------
    def get(self) -> float:
        return self._value

    def set(self, value: float, notify: bool = False) -> None:
        value = self._clamp(float(value))
        value = round(value, self.decimals) if self.decimals else float(round(value))
        changed = value != self._value
        self._value = value
        self._show()
        if notify and changed and self.command:
            self.command(value)

    def set_range(self, minimum=None, maximum=None) -> None:
        self.minimum, self.maximum = minimum, maximum

    def commit(self, _event=None) -> None:
        text = self.entry.get().strip().replace(",", ".")
        if self.suffix and text.endswith(self.suffix):
            text = text[: -len(self.suffix)].strip()
        try:
            value = float(text)
        except ValueError:
            self._show()
            return
        self.set(value, notify=True)

    @classmethod
    def commit_all(cls) -> None:
        for field in list(cls._instances):
            try:
                if field.winfo_exists():
                    field.commit()
            except tk.TclError:
                pass

    # internals --------------------------------------------------------------
    def _clamp(self, v: float) -> float:
        if self.minimum is not None:
            v = max(self.minimum, v)
        if self.maximum is not None:
            v = min(self.maximum, v)
        return v

    def _show(self) -> None:
        v = self._value
        text = f"{v:.{self.decimals}f}" if self.decimals else f"{int(round(v))}"
        if self.suffix:
            text += self.suffix
        self.entry.delete(0, "end")
        self.entry.insert(0, text)

    def _step(self, direction: int):
        self.set(self._value + direction * self.step, notify=True)
        return "break"

    def _wheel(self, event):
        self._step(1 if event.delta > 0 else -1)
        return "break"

    def _press(self, direction: int) -> None:
        self._step(direction)
        self._repeat_job = self.after(400, self._repeat, direction)

    def _repeat(self, direction: int) -> None:
        self._step(direction)
        self._repeat_job = self.after(50, self._repeat, direction)

    def _release(self) -> None:
        if self._repeat_job:
            self.after_cancel(self._repeat_job)
            self._repeat_job = None


# ==========================================================================
# Slider with a number field
# ==========================================================================
class SliderField(ctk.CTkFrame):
    def __init__(self, master, text, value, from_, to, step=1.0, decimals=0, command=None,
                 field_min=None, field_max=None, suffix="", field_width=72):
        super().__init__(master, fg_color="transparent")
        self.command, self.step, self.decimals = command, step, decimals
        self.grid_columnconfigure(0, weight=1)
        self.field = NumberField(self, value=value, step=step, decimals=decimals, width=field_width,
                                 minimum=from_ if field_min is None else field_min,
                                 maximum=to if field_max is None else field_max,
                                 command=self._on_field, suffix=suffix, buttons=False)
        self.slider = ctk.CTkSlider(self, from_=from_, to=to, command=self._on_slide, height=16,
                                    width=200 if text else 100,
                                    button_color=Theme.ACCENT, button_hover_color=Theme.ACCENT_HOVER,
                                    progress_color=Theme.ACCENT, fg_color=Theme.BORDER)
        if text:
            field_label(self, text).grid(row=0, column=0, sticky="w")
            self.field.grid(row=0, column=1, sticky="e")
            self.slider.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        else:                              # compact: [====o=====] [120]
            self.slider.grid(row=0, column=0, sticky="ew")
            self.field.grid(row=0, column=1, sticky="e", padx=(8, 0))
        self._from, self._to = from_, to
        self.slider.set(self._slider_value(value))

    def _slider_value(self, v):
        return min(max(v, self._from), self._to)

    def _on_slide(self, v):
        v = round(v / self.step) * self.step
        self.field.set(v)
        if self.command:
            self.command(self.field.get())

    def _on_field(self, v):
        self.slider.set(self._slider_value(v))
        if self.command:
            self.command(v)

    def get(self) -> float:
        return self.field.get()

    def set(self, v: float) -> None:
        self.field.set(v)
        self.slider.set(self._slider_value(self.field.get()))

    def set_range(self, from_, to, field_min=None, field_max=None) -> None:
        self._from, self._to = from_, to
        self.slider.configure(from_=from_, to=to)
        self.field.set_range(from_ if field_min is None else field_min, to if field_max is None else field_max)
        self.slider.set(self._slider_value(self.field.get()))


# ==========================================================================
# Colour field:  [■] [#1F2937] [Pick…]   + preset swatches
# ==========================================================================
def normalize_color(value: str, fallback: str = "#000000") -> str:
    try:
        r, g, b = ImageColor.getrgb(value.strip())[:3]
        return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        return fallback


class SwatchPicker(ctk.CTkFrame):
    """Round colour swatches plus a '+' swatch that opens the full colour chooser."""

    def __init__(self, master, color="#000000", command=None, presets=(), title="Choose a color", size=20):
        super().__init__(master, fg_color="transparent")
        self.command, self.title = command, title
        self.presets = [normalize_color(c) for c in presets]
        self._color = normalize_color(color)
        ring = size + 8
        self._rings: dict[str, ctk.CTkFrame] = {}
        for i, c in enumerate(self.presets + ["custom"]):
            frame = ctk.CTkFrame(self, width=ring, height=ring, corner_radius=ring // 2, fg_color="transparent",
                                 border_width=0, border_color=Theme.ACCENT)
            frame.grid(row=0, column=i)
            if c == "custom":
                btn = ctk.CTkButton(frame, text="+", width=size, height=size, corner_radius=size // 2,
                                    fg_color=Theme.INPUT_HOVER, hover_color=Theme.BORDER, border_width=1,
                                    border_color=Theme.BORDER, text_color=Theme.MUTED, font=F(13),
                                    command=self.pick)
                self.custom_button = btn
                Tooltip(btn, "More colors…")
            else:
                btn = ctk.CTkButton(frame, text="", width=size, height=size, corner_radius=size // 2,
                                    fg_color=c, hover_color=c, border_width=1, border_color=Theme.BORDER,
                                    command=lambda c=c: self.set(c, notify=True))
            btn.place(relx=0.5, rely=0.5, anchor="center")
            self._rings[c] = frame
        self._show()

    def get(self) -> str:
        return self._color

    def set(self, color: str, notify: bool = False) -> None:
        new = normalize_color(color, self._color)
        changed = new != self._color
        self._color = new
        self._show()
        if notify and changed and self.command:
            self.command(new)

    def pick(self) -> None:
        try:
            result = colorchooser.askcolor(color=self._color, parent=self.winfo_toplevel(), title=self.title)
        except tk.TclError:
            return
        if result and result[1]:
            self.set(result[1], notify=True)

    def _show(self) -> None:
        custom = self._color not in self.presets
        for c, frame in self._rings.items():
            selected = (c == "custom") if custom else (c == self._color)
            frame.configure(border_width=2 if selected else 0)
        if custom:
            self.custom_button.configure(text="", fg_color=self._color, hover_color=self._color)
        else:
            self.custom_button.configure(text="+", fg_color=Theme.INPUT_HOVER, hover_color=Theme.BORDER)


# ==========================================================================
# Tooltip
# ==========================================================================
class Tooltip:
    def __init__(self, widget, text: str, delay: int = 450):
        self.widget, self.text, self.delay = widget, text, delay
        self._job = None
        self._tip = None
        widget.bind("<Enter>", self._schedule, add=True)
        widget.bind("<Leave>", self._hide, add=True)
        widget.bind("<ButtonPress>", self._hide, add=True)

    def _schedule(self, _e=None):
        self._cancel()
        self._job = self.widget.after(self.delay, self._show)

    def _cancel(self):
        if self._job:
            try:
                self.widget.after_cancel(self._job)
            except tk.TclError:
                pass
            self._job = None

    def _show(self):
        if self._tip or not self.text:
            return
        try:
            x = self.widget.winfo_rootx() + 8
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        except tk.TclError:
            return
        self._tip = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.attributes("-topmost", True)
        tk.Label(tw, text=self.text, bg="#101828", fg="#FFFFFF", font=(Theme.FAMILY, 9),
                 padx=8, pady=4, justify="left", wraplength=320).pack()
        tw.wm_geometry(f"+{x}+{y}")

    def _hide(self, _e=None):
        self._cancel()
        if self._tip:
            self._tip.destroy()
            self._tip = None


# ==========================================================================
# Dialogs
# ==========================================================================
class Dialog(ctk.CTkToplevel):
    """Modal dialog centred over its parent window."""

    icon_path: str | None = None

    def __init__(self, master, title: str):
        super().__init__(master, fg_color=Theme.BG)
        self.withdraw()
        self.title(title)
        self.resizable(False, False)
        self.transient(master)
        if Dialog.icon_path and sys.platform == "win32":
            try:
                self.iconbitmap(Dialog.icon_path)
            except tk.TclError:
                pass
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.bind("<Escape>", lambda e: self.on_close())

    def present(self) -> None:
        self.update_idletasks()
        master = self.master
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        try:
            x = master.winfo_rootx() + (master.winfo_width() - w) // 2
            y = master.winfo_rooty() + (master.winfo_height() - h) // 3
        except tk.TclError:
            x, y = 200, 200
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.deiconify()
        self.lift()
        self.focus_force()
        self.after(60, self._grab)

    def _grab(self) -> None:
        try:
            self.grab_set()
        except tk.TclError:
            self.after(60, self._grab)

    def on_close(self) -> None:
        self.destroy()


class ChoiceDialog(Dialog):
    """Message with several buttons. ``result`` is the chosen key (None = closed)."""

    def __init__(self, master, title, heading, message, choices, icon_name="warning",
                 icon_color=Theme.WARNING, detail=None):
        super().__init__(master, title)
        self.result = None
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=24, pady=22)
        body.grid_columnconfigure(1, weight=1)
        img = icon(icon_name, 28, icon_color)
        ctk.CTkLabel(body, text="" if img else "!", image=img, width=36).grid(row=0, column=0, rowspan=2,
                                                                              sticky="n", padx=(0, 14))
        label(body, heading, size=15, weight="bold", color=Theme.TEXT, wraplength=420).grid(row=0, column=1, sticky="w")
        label(body, message, size=13, color=Theme.TEXT_2, wraplength=420).grid(row=1, column=1, sticky="w", pady=(6, 0))
        if detail:
            box = ctk.CTkTextbox(body, height=90, width=420, font=F(12), fg_color=Theme.PANEL,
                                 border_width=1, border_color=Theme.BORDER, text_color=Theme.MUTED, wrap="word",
                                 scrollbar_button_color=Theme.BORDER, scrollbar_button_hover_color=Theme.SUBTLE)
            box.insert("1.0", detail)
            box.configure(state="disabled")
            box.grid(row=2, column=1, sticky="ew", pady=(10, 0))
        row = ctk.CTkFrame(body, fg_color="transparent")
        row.grid(row=3, column=0, columnspan=2, sticky="e", pady=(20, 0))
        for i, (key, text, kind) in enumerate(choices):
            factory = primary_button if kind == "primary" else secondary_button
            factory(row, text, command=lambda k=key: self._choose(k), width=120).grid(row=0, column=i, padx=(8, 0))
        self.present()

    def _choose(self, key):
        self.result = key
        self.destroy()


class FontPickerDialog(Dialog):
    """Searchable list of installed fonts with a live preview."""

    def __init__(self, master, fonts, current_family, sample_text, on_pick, on_add_font):
        super().__init__(master, "Choose a font")
        self.fonts, self.on_pick, self.on_add_font = fonts, on_pick, on_add_font
        self.sample = sample_text or "Juan Dela Cruz"
        self.result = None
        self._shown: list[str] = []
        self._current = current_family
        self._preview_img = None

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=20, pady=18)
        body.grid_columnconfigure(0, weight=1)
        label(body, "Choose a font", size=16, weight="bold", color=Theme.TEXT).grid(row=0, column=0, sticky="w")
        label(body, "Click a font to try it on the certificate. Double-click to choose it.", size=12,
              color=Theme.MUTED).grid(row=1, column=0, sticky="w", pady=(2, 10))
        self.search = entry(body, "Search fonts…", width=480)
        self.search.grid(row=2, column=0, sticky="ew")
        self.search.bind("<KeyRelease>", lambda e: self._filter())
        frame, self.listbox = styled_listbox(body, height=13)
        self.listbox.configure(font=(Theme.FAMILY, 11))
        frame.grid(row=3, column=0, sticky="nsew", pady=(10, 10))
        self.listbox.bind("<<ListboxSelect>>", lambda e: self._on_select())
        self.listbox.bind("<Double-Button-1>", lambda e: self._ok())
        self.listbox.bind("<Return>", lambda e: self._ok())

        preview_box = ctk.CTkFrame(body, fg_color=Theme.PANEL, corner_radius=10, border_width=1,
                                   border_color=Theme.BORDER, height=96)
        preview_box.grid(row=4, column=0, sticky="ew")
        preview_box.grid_propagate(False)
        preview_box.grid_columnconfigure(0, weight=1)
        preview_box.grid_rowconfigure(0, weight=1)
        self.preview = ctk.CTkLabel(preview_box, text="", text_color=Theme.MUTED, font=F(12))
        self.preview.grid(row=0, column=0)
        self.status = label(body, "", size=12, color=Theme.MUTED)
        self.status.grid(row=5, column=0, sticky="w", pady=(8, 0))

        btns = ctk.CTkFrame(body, fg_color="transparent")
        btns.grid(row=6, column=0, sticky="ew", pady=(14, 0))
        btns.grid_columnconfigure(1, weight=1)
        secondary_button(btns, "Add font file…", self._add_font, icon_name="add", width=140).grid(row=0, column=0)
        secondary_button(btns, "Cancel", self.on_close, width=96).grid(row=0, column=2, padx=(8, 0))
        primary_button(btns, "Use this font", self._ok, width=130).grid(row=0, column=3, padx=(8, 0))

        self._reload()
        self.present()
        self.search.focus_set()
        if not self.fonts.ready.is_set():
            self.after(250, self._wait_for_fonts)

    def _wait_for_fonts(self):
        if not self.winfo_exists():
            return
        if self.fonts.ready.is_set():
            self._reload()
        else:
            self.after(250, self._wait_for_fonts)

    def _reload(self, select: str | None = None):
        self._all = self.fonts.families()
        self._filter(select or self._current)
        if self.fonts.ready.is_set():
            self.status.configure(text=f"{len(self._all)} fonts available")
        else:
            self.status.configure(text="Loading the fonts installed on this computer…")

    def _filter(self, select: str | None = None):
        q = self.search.get().strip().lower()
        self._shown = [f for f in self._all if q in f.lower()]
        self.listbox.delete(0, "end")
        for fam in self._shown:
            self.listbox.insert("end", f"{fam}   (your font)" if self.fonts.is_custom(fam) else fam)
        target = select or self._current
        if target in self._shown:
            i = self._shown.index(target)
            self.listbox.selection_set(i)
            self.listbox.see(i)
            self._render_preview(target)

    def _selected(self) -> str | None:
        sel = self.listbox.curselection()
        return self._shown[sel[0]] if sel and sel[0] < len(self._shown) else None

    def _on_select(self):
        fam = self._selected()
        if fam:
            self._current = fam
            self._render_preview(fam)
            self.on_pick(fam)

    def _render_preview(self, family: str):
        face = self.fonts.regular_face(family) or self.fonts.bold_face(family)
        if face is None:
            return
        try:
            font = ImageFont.truetype(face.path, 64, index=face.index)
            text = self.sample
            w = int(font.getlength(text)) + 20
            asc, desc = font.getmetrics()
            img = Image.new("RGBA", (max(10, w), asc + desc + 10), (0, 0, 0, 0))
            ImageDraw.Draw(img).text((10, 5), text, font=font, fill=Theme.TEXT)
            max_w, max_h = 460, 70
            scale = min(max_w / (img.width / 2), max_h / (img.height / 2), 1.0)
            size = (max(1, int(img.width / 2 * scale)), max(1, int(img.height / 2 * scale)))
            self._preview_img = ctk.CTkImage(light_image=img, dark_image=img, size=size)
            self.preview.configure(image=self._preview_img, text="")
        except Exception:
            self.preview.configure(image=None, text="Preview not available for this font")

    def _add_font(self):
        family = self.on_add_font()
        if family:
            self.search.delete(0, "end")
            self._current = family
            self._reload(select=family)

    def _ok(self):
        self.result = self._selected() or self._current
        self.destroy()

    def on_close(self):
        self.result = None
        self.destroy()


class ProgressDialog(Dialog):
    """Progress while generating, then a summary of the results."""

    def __init__(self, master, total: int, on_cancel):
        super().__init__(master, "Generating certificates")
        self.on_cancel = on_cancel
        self.running = True
        self.body = ctk.CTkFrame(self, fg_color="transparent", width=460)
        self.body.pack(fill="both", expand=True, padx=26, pady=24)
        self.body.grid_columnconfigure(0, weight=1)
        label(self.body, "Creating your certificates…", size=16, weight="bold",
              color=Theme.TEXT).grid(row=0, column=0, sticky="w")
        self.count_label = label(self.body, f"0 of {total}", size=13, color=Theme.TEXT_2)
        self.count_label.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.bar = ctk.CTkProgressBar(self.body, width=440, height=10, corner_radius=5,
                                      progress_color=Theme.ACCENT, fg_color=Theme.BORDER)
        self.bar.set(0)
        self.bar.grid(row=2, column=0, sticky="ew", pady=(12, 8))
        self.name_label = label(self.body, " ", size=12, color=Theme.MUTED, wraplength=440)
        self.name_label.grid(row=3, column=0, sticky="w")
        self.tally = label(self.body, "", size=12, color=Theme.TEXT_2)
        self.tally.grid(row=4, column=0, sticky="w", pady=(6, 0))
        self.cancel_btn = secondary_button(self.body, "Cancel", self._cancel, width=100)
        self.cancel_btn.grid(row=5, column=0, sticky="e", pady=(18, 0))
        self.present()

    def update_progress(self, done: int, total: int, name: str, ok: int, failed: int) -> None:
        self.bar.set(done / max(1, total))
        self.count_label.configure(text=f"{done} of {total} certificates")
        self.name_label.configure(text=f"Last: {name}")
        tally = f"✓ {ok} created"
        if failed:
            tally += f"     ✗ {failed} failed"
        self.tally.configure(text=tally)

    def _cancel(self):
        if self.running:
            self.cancel_btn.configure(state="disabled", text="Stopping…")
            self.on_cancel()

    def on_close(self):
        if self.running:
            self._cancel()
        else:
            self.destroy()

    def show_result(self, result, open_folder) -> None:
        """Replace the progress view with a summary."""
        self.running = False
        for w in self.body.winfo_children():
            w.destroy()
        ok, failed = len(result.succeeded), len(result.failed)
        problems = failed or result.extra_errors
        if result.cancelled:
            head, icon_name, color = "Generation stopped", "warning", Theme.WARNING
        elif problems and not ok:
            head, icon_name, color = "No certificates could be created", "error", Theme.DANGER
        elif problems:
            head, icon_name, color = "Finished with some problems", "warning", Theme.WARNING
        else:
            head, icon_name, color = "All certificates are ready!", "check", Theme.SUCCESS
        top = ctk.CTkFrame(self.body, fg_color="transparent")
        top.grid(row=0, column=0, sticky="w")
        img = icon(icon_name, 30, color)
        ctk.CTkLabel(top, text="" if img else "✓", image=img, width=36).grid(row=0, column=0, rowspan=2, padx=(0, 12))
        label(top, head, size=16, weight="bold", color=Theme.TEXT).grid(row=0, column=1, sticky="w")
        sub = f"✓ {ok} created"
        if failed:
            sub += f"    ✗ {failed} failed"
        if result.cancelled:
            sub += f"    ({result.total - ok - failed} not created)"
        label(top, sub, size=13, color=Theme.TEXT_2).grid(row=1, column=1, sticky="w")

        lines = []
        if result.combined_path:
            lines.append(f"Combined PDF: {os.path.basename(result.combined_path)}")
        if result.zip_path:
            lines.append(f"ZIP file: {os.path.basename(result.zip_path)}")
        lines.append(f"Folder: {os.path.normpath(result.output_dir)}")
        label(self.body, "\n".join(lines), size=12, color=Theme.MUTED, wraplength=440).grid(
            row=1, column=0, sticky="w", pady=(14, 0))

        detail = []
        for msg in result.extra_errors:
            detail.append(f"• {msg}")
        if result.failed:
            detail.append("These names could not be created:")
            detail += [f"   ✗ {n} — {why}" for n, why in result.failed]
        if result.overflow:
            detail.append("These names are wider than the width box (check them on the preview):")
            detail += [f"   • {n}" for n in result.overflow]
        if result.shrunk:
            detail.append("These long names were made smaller to fit:")
            detail += [f"   • {n}" for n in result.shrunk]
        if detail:
            box = ctk.CTkTextbox(self.body, height=min(140, 34 + 18 * len(detail)), width=440, font=F(12),
                                 fg_color=Theme.PANEL, border_width=1, border_color=Theme.BORDER,
                                 text_color=Theme.TEXT_2, wrap="word", scrollbar_button_color=Theme.BORDER,
                                 scrollbar_button_hover_color=Theme.SUBTLE)
            box.insert("1.0", "\n".join(detail))
            box.configure(state="disabled")
            box.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        row = ctk.CTkFrame(self.body, fg_color="transparent")
        row.grid(row=3, column=0, sticky="e", pady=(18, 0))
        secondary_button(row, "Close", self.destroy, width=96).grid(row=0, column=0, padx=(0, 8))
        primary_button(row, "Open folder", lambda: (open_folder(), self.destroy()),
                       icon_name="folder_open", width=140).grid(row=0, column=1)


class HelpDialog(Dialog):
    STEPS = [
        ("Upload the blank certificate", "PNG, JPG or PDF. It is never changed, cropped or stretched."),
        ("Upload the Excel file", "Any .xlsx or .xls file with a column of names (CSV also works)."),
        ("Choose the name column", "The app guesses it for you. First/last name columns can be combined."),
        ("Place the name", "Click on the certificate where the name should go. Drag it to fine-tune, "
                           "or use the arrow keys (hold Shift for bigger steps)."),
        ("Style it", "Pick the font, size, color and alignment on the right. Click “Check the longest "
                     "name” to make sure every name fits. Extra settings are under “More options”."),
        ("Generate", "Check the folder and the file type (PDF or PNG), then click Generate."),
    ]

    def __init__(self, master):
        super().__init__(master, "How it works")
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=26, pady=22)
        label(body, "How to make your certificates", size=16, weight="bold", color=Theme.TEXT).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))
        for i, (title, text) in enumerate(self.STEPS, start=1):
            ctk.CTkLabel(body, text=str(i), width=26, height=26, corner_radius=13, fg_color=Theme.ACCENT_SOFT,
                         text_color=Theme.ACCENT, font=F(12, "bold")).grid(row=i, column=0, sticky="n", padx=(0, 12), pady=6)
            cell = ctk.CTkFrame(body, fg_color="transparent")
            cell.grid(row=i, column=1, sticky="w", pady=6)
            label(cell, title, size=13, weight="bold", color=Theme.TEXT).pack(anchor="w")
            label(cell, text, size=12, color=Theme.MUTED, wraplength=400).pack(anchor="w")
        label(body, "Shortcuts:  Ctrl+O template · Ctrl+L Excel list · Ctrl+G generate · "
                    "Ctrl + mouse wheel zoom · Page Up / Page Down previous / next name",
              size=11, color=Theme.MUTED, wraplength=440).grid(row=len(self.STEPS) + 1, column=0, columnspan=2,
                                                               sticky="w", pady=(12, 0))
        primary_button(body, "Got it", self.destroy, width=100).grid(row=len(self.STEPS) + 2, column=0,
                                                                     columnspan=2, sticky="e", pady=(16, 0))
        self.present()
