"""
font_manager.py
---------------
Finds the fonts installed on the computer (and custom .ttf / .otf files the
user adds) and groups them into families with styles, e.g.

    "Times New Roman" -> Regular, Bold, Italic, Bold Italic

Scanning a few hundred font files takes a moment the first time, so results
are cached in the user's settings folder and the scan runs in a background
thread. Rendering never waits for the scan: a TextStyle always stores the
exact font file it uses.
"""

from __future__ import annotations

import json
import os
import sys
import threading
from dataclasses import dataclass

from PIL import ImageFont

FONT_EXTENSIONS = (".ttf", ".otf", ".ttc", ".otc")
_SKIP_FAMILIES = ("mdl2", "fluent icons", "marlett", "segoe ui symbol", "webdings", "wingdings",
                  "holomdl2", "segoe ui emoji", "symbol")
_STYLE_ORDER = ["regular", "normal", "book", "roman", "light", "semilight", "medium", "semibold",
                "demibold", "bold", "extrabold", "black", "italic", "oblique", "light italic",
                "medium italic", "semibold italic", "bold italic", "bold oblique", "black italic"]
BOLD_SIMULATED = "Bold (simulated)"


@dataclass(frozen=True)
class FontFace:
    family: str
    style: str
    path: str
    index: int = 0


def system_font_dirs() -> list[str]:
    dirs: list[str] = []
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs.append(os.path.join(windir, "Fonts"))
        local = os.environ.get("LOCALAPPDATA")
        if local:
            dirs.append(os.path.join(local, "Microsoft", "Windows", "Fonts"))
    elif sys.platform == "darwin":
        dirs += ["/System/Library/Fonts", "/Library/Fonts", os.path.expanduser("~/Library/Fonts")]
    else:
        dirs += ["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
                 os.path.expanduser("~/.local/share/fonts")]
    return [d for d in dirs if os.path.isdir(d)]


def read_font_faces(path: str) -> list[tuple[str, str, int]]:
    """(family, style, index) for every face in a font file. Empty if unreadable."""
    faces = []
    collection = path.lower().endswith((".ttc", ".otc"))
    for idx in range(16 if collection else 1):
        try:
            font = ImageFont.truetype(path, size=12, index=idx)
        except Exception:
            break
        try:
            family, style = font.getname()
        except Exception:
            continue
        if family:
            faces.append((family.strip(), (style or "Regular").strip(), idx))
    return faces


def style_sort_key(style: str):
    s = style.lower()
    return (_STYLE_ORDER.index(s) if s in _STYLE_ORDER else len(_STYLE_ORDER), s)


def is_bold_style(style: str) -> bool:
    s = style.lower()
    return any(w in s for w in ("bold", "black", "heavy")) or style == BOLD_SIMULATED


class FontManager:
    def __init__(self, cache_file: str | None = None):
        self.cache_file = cache_file
        self._lock = threading.Lock()
        self._families: dict[str, dict[str, FontFace]] = {}
        self._custom: set[str] = set()
        self.ready = threading.Event()

    # ------------------------------------------------------------------ scan
    def scan(self) -> None:
        """Scan installed fonts (blocking; run it in a thread)."""
        cache = self._load_cache()
        new_cache: dict[str, dict] = {}
        found: dict[str, dict[str, FontFace]] = {}
        for folder in system_font_dirs():
            for root, _dirs, files in os.walk(folder):
                for fn in files:
                    if not fn.lower().endswith(FONT_EXTENSIONS):
                        continue
                    path = os.path.join(root, fn)
                    try:
                        st = os.stat(path)
                    except OSError:
                        continue
                    entry = cache.get(path)
                    if entry and entry.get("m") == st.st_mtime and entry.get("s") == st.st_size:
                        faces = [tuple(f) for f in entry.get("f", [])]
                    else:
                        faces = read_font_faces(path)
                    new_cache[path] = {"m": st.st_mtime, "s": st.st_size, "f": faces}
                    for family, style, idx in faces:
                        if any(k in family.lower() for k in _SKIP_FAMILIES):
                            continue
                        found.setdefault(family, {}).setdefault(style, FontFace(family, style, path, idx))
        with self._lock:
            for fam, styles in found.items():
                target = self._families.setdefault(fam, {})
                for sty, face in styles.items():
                    target.setdefault(sty, face)
        self._save_cache(new_cache)
        self.ready.set()

    def start_background_scan(self) -> None:
        threading.Thread(target=self._safe_scan, daemon=True, name="font-scan").start()

    def _safe_scan(self) -> None:
        try:
            self.scan()
        except Exception:
            self.ready.set()

    def _load_cache(self) -> dict:
        if not self.cache_file or not os.path.isfile(self.cache_file):
            return {}
        try:
            with open(self.cache_file, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _save_cache(self, data: dict) -> None:
        if not self.cache_file:
            return
        try:
            os.makedirs(os.path.dirname(self.cache_file), exist_ok=True)
            with open(self.cache_file, "w", encoding="utf-8") as fh:
                json.dump(data, fh)
        except Exception:
            pass

    # --------------------------------------------------------------- queries
    def families(self) -> list[str]:
        with self._lock:
            return sorted(self._families, key=str.lower)

    def is_custom(self, family: str) -> bool:
        return family in self._custom

    def styles(self, family: str) -> list[str]:
        with self._lock:
            styles = list(self._families.get(family, {}))
        return sorted(styles, key=style_sort_key)

    def face(self, family: str, style: str) -> FontFace | None:
        with self._lock:
            return self._families.get(family, {}).get(style)

    def regular_face(self, family: str) -> FontFace | None:
        styles = self.styles(family)
        if not styles:
            return None
        non_italic = [s for s in styles if "italic" not in s.lower() and "oblique" not in s.lower()]
        normal = [s for s in non_italic if not is_bold_style(s)]
        pick = (normal or non_italic or styles)[0]
        return self.face(family, pick)

    def bold_face(self, family: str) -> FontFace | None:
        styles = self.styles(family)
        for wanted in ("Bold", "Semibold", "SemiBold", "Demibold", "Black", "Heavy", "ExtraBold"):
            for s in styles:
                if s.lower() == wanted.lower():
                    return self.face(family, s)
        return None

    def style_choices(self, family: str) -> list[str]:
        """Styles for the drop-down; adds a simulated bold when the family has none."""
        styles = self.styles(family)
        if styles and not any(is_bold_style(s) for s in styles):
            styles.append(BOLD_SIMULATED)
        return styles

    def find_family(self, name: str) -> str | None:
        with self._lock:
            if name in self._families:
                return name
            low = name.lower()
            for fam in self._families:
                if fam.lower() == low:
                    return fam
        return None

    # ---------------------------------------------------------------- custom
    def add_font_file(self, path: str) -> list[FontFace]:
        """Register a .ttf/.otf file chosen by the user. Raises ValueError if unreadable."""
        faces = read_font_faces(path)
        if not faces:
            raise ValueError("This file is not a font that can be used (choose a .ttf or .otf file).")
        added = []
        with self._lock:
            for family, style, idx in faces:
                face = FontFace(family, style, path, idx)
                # A custom file always wins over an installed font with the same name.
                self._families.setdefault(family, {})[style] = face
                self._custom.add(family)
                added.append(face)
        return added

    def register_face(self, face: FontFace) -> None:
        """Make a remembered font (e.g. from last session) selectable."""
        if not face.path or not os.path.isfile(face.path):
            return
        with self._lock:
            self._families.setdefault(face.family, {}).setdefault(face.style, face)


def default_font_face() -> FontFace:
    """A good-looking font that exists on almost every Windows PC."""
    fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    for family, style, fn in (
        ("Times New Roman", "Bold", "timesbd.ttf"),
        ("Georgia", "Bold", "georgiab.ttf"),
        ("Arial", "Bold", "arialbd.ttf"),
        ("DejaVu Serif", "Bold", "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"),
    ):
        path = fn if os.path.isabs(fn) else os.path.join(fonts, fn)
        if os.path.isfile(path):
            return FontFace(family, style, path, 0)
    return FontFace("Default", "Regular", "", 0)
