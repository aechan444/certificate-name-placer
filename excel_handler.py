"""
excel_handler.py
----------------
Reads recipient names from spreadsheets (.xlsx / .xlsm / .xls / .csv).

The module is GUI-independent: it only turns a spreadsheet into plain Python
data (sheets -> rows -> text cells) and offers helpers to
  * detect the header row (titles such as "No." / "Full Name"),
  * list the columns,
  * guess which column(s) hold the recipient names,
  * extract the names while skipping empty rows.

Names are kept exactly as typed in the spreadsheet (spelling and
capitalisation are preserved). Only surrounding spaces are removed and runs
of whitespace / line breaks inside a cell are turned into single spaces,
because a certificate name is always printed on one line.
"""

from __future__ import annotations

import csv
import datetime as _dt
import os
import re
import warnings
from dataclasses import dataclass, field

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".xls", ".csv")
HEADER_SCAN_ROWS = 15          # how many rows to look at when finding the header


class ExcelError(Exception):
    """A problem with the spreadsheet, worded for a non-technical user."""


# --------------------------------------------------------------------------
# Data classes
# --------------------------------------------------------------------------
@dataclass
class Column:
    index: int          # 0-based column index
    letter: str         # Excel column letter (A, B, ... AA)
    title: str          # header text, or "Column B" when there is no header

    @property
    def label(self) -> str:
        """Text shown in the column drop-down."""
        if self.title.lower() == f"column {self.letter}".lower():
            return self.title
        return f"{self.title}  (column {self.letter})"


@dataclass
class NameList:
    names: list[str] = field(default_factory=list)
    row_numbers: list[int] = field(default_factory=list)   # Excel row of each name
    empty_rows_skipped: int = 0

    def __len__(self) -> int:
        return len(self.names)


@dataclass
class Sheet:
    name: str
    rows: list[list[str]]          # every row of the sheet, cells as text
    row_numbers: list[int]         # Excel row number of each entry in ``rows``

    # ---- header -----------------------------------------------------------
    def detect_header_index(self) -> int | None:
        """Index (into ``rows``) of the most likely header row.

        Title rows such as "List of Participants" above the real table are
        skipped: the header is the first row that is as wide as the widest of
        the first rows. Returns None when the sheet seems to have no header
        (e.g. a single column that only contains names).
        """
        candidates = [(i, r) for i, r in enumerate(self.rows[:HEADER_SCAN_ROWS * 3]) if _filled(r)]
        candidates = candidates[:HEADER_SCAN_ROWS]
        if not candidates:
            return None
        widest = max(_filled(r) for _, r in candidates)
        first_full = next(i for i, r in candidates if _filled(r) == widest)
        header_row = self.rows[first_full]

        if any(_looks_like_header_word(c) for c in header_row if c):
            return first_full
        # Several text-only cells followed by a row with a different "shape"
        # (e.g. numbers) is also typical for a header.
        non_empty = [c for c in header_row if c]
        if len(non_empty) >= 2 and all(not _is_number(c) for c in non_empty):
            nxt = next((r for i, r in candidates if i > first_full), None)
            if nxt is not None and any(_is_number(c) for c in nxt if c):
                return first_full
        return None

    def first_data_index(self, has_header: bool) -> int:
        if has_header:
            idx = self.detect_header_index()
            if idx is not None:
                return idx + 1
        # first non-empty row
        for i, r in enumerate(self.rows):
            if _filled(r):
                return i
        return len(self.rows)

    # ---- columns ----------------------------------------------------------
    def width(self) -> int:
        return max((len(r) for r in self.rows), default=0)

    def columns(self, has_header: bool) -> list[Column]:
        width = self.width()
        header: list[str] = []
        if has_header:
            idx = self.detect_header_index()
            if idx is not None:
                header = self.rows[idx]
        cols: list[Column] = []
        for c in range(width):
            letter = column_letter(c)
            title = clean_name(header[c]) if c < len(header) and header[c].strip() else f"Column {letter}"
            cols.append(Column(c, letter, title))
        # Drop columns that contain no data at all (below the header)
        start = self.first_data_index(has_header)
        data_rows = self.rows[start:]
        cols = [col for col in cols if any(col.index < len(r) and r[col.index] for r in data_rows)]
        return cols

    # ---- names ------------------------------------------------------------
    def extract_names(self, column_indices: list[int], has_header: bool) -> NameList:
        result = NameList()
        if not column_indices:
            return result
        start = self.first_data_index(has_header)
        for row, row_no in zip(self.rows[start:], self.row_numbers[start:]):
            parts = []
            for ci in column_indices:
                if 0 <= ci < len(row):
                    v = clean_name(row[ci])
                    if v:
                        parts.append(v)
            name = " ".join(parts)
            if name:
                result.names.append(name)
                result.row_numbers.append(row_no)
            else:
                result.empty_rows_skipped += 1
        # Empty rows at the very end of a sheet are not worth reporting.
        trailing = 0
        for row in reversed(self.rows[start:]):
            if any(clean_name(row[ci]) for ci in column_indices if 0 <= ci < len(row)):
                break
            trailing += 1
        result.empty_rows_skipped = max(0, result.empty_rows_skipped - trailing)
        return result

    # ---- guessing ---------------------------------------------------------
    def guess_name_columns(self, columns: list[Column], has_header: bool) -> list[int]:
        """Return the column index (or indices to join) that most likely hold the names.

        * A "Full Name" / "Name" / "Participant" column wins.
        * Otherwise First + Middle + Last name columns are combined.
        * Otherwise the column with the most "name-like" text is used.
        """
        if not columns:
            return []
        full, first, middle, last = [], [], [], []
        for col in columns:
            kind = _classify_header(col.title)
            if kind == "full":
                full.append(col)
            elif kind == "first":
                first.append(col)
            elif kind == "middle":
                middle.append(col)
            elif kind == "last":
                last.append(col)
        if full:
            return [full[0].index]
        if first and last:
            combo = [first[0].index]
            if middle:
                combo.append(middle[0].index)
            combo.append(last[0].index)
            return combo

        # Fallback: score by content
        start = self.first_data_index(has_header)
        sample = self.rows[start:start + 200]
        best, best_score = columns[0].index, -1.0
        for col in columns:
            values = [r[col.index] for r in sample if col.index < len(r) and r[col.index]]
            if not values:
                continue
            name_like = sum(1 for v in values if _looks_like_name(v))
            score = name_like / max(1, len(sample)) + 0.001 * len(values)
            if score > best_score:
                best, best_score = col.index, score
        return [best]


@dataclass
class Workbook:
    path: str
    sheets: list[Sheet]

    @property
    def sheet_names(self) -> list[str]:
        return [s.name for s in self.sheets]

    def sheet(self, name: str) -> Sheet:
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(name)

    def best_sheet(self) -> Sheet:
        """The first sheet that actually contains data."""
        for s in self.sheets:
            if any(_filled(r) for r in s.rows):
                return s
        return self.sheets[0]


# --------------------------------------------------------------------------
# Loading
# --------------------------------------------------------------------------
def load_workbook(path: str) -> Workbook:
    """Read every sheet of a spreadsheet into memory as text.

    Raises ExcelError with a friendly message on any problem.
    """
    if not path or not os.path.isfile(path):
        raise ExcelError("The selected file could not be found.")
    ext = os.path.splitext(path)[1].lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ExcelError(
            "This file type is not supported.\n\nPlease choose an Excel file "
            "(.xlsx or .xls) or a CSV file."
        )
    try:
        if ext in (".xlsx", ".xlsm"):
            sheets = _read_openpyxl(path)
        elif ext == ".xls":
            sheets = _read_xlrd(path)
        else:
            sheets = _read_csv(path)
    except ExcelError:
        raise
    except PermissionError:
        raise ExcelError(
            "The file could not be opened because another program is using it.\n\n"
            "Close the file in Excel and try again."
        ) from None
    except Exception as exc:  # corrupt / mislabelled file
        raise ExcelError(
            "This file could not be read as a spreadsheet. It may be damaged, "
            "password-protected, or saved in a different format than its name suggests.\n\n"
            "Tip: open it in Excel and use File > Save As > Excel Workbook (.xlsx).\n\n"
            f"Details: {exc}"
        ) from None

    sheets = [s for s in sheets if s is not None]
    if not sheets or not any(any(_filled(r) for r in s.rows) for s in sheets):
        raise ExcelError("The spreadsheet is empty. No names were found in any sheet.")
    return Workbook(path=path, sheets=sheets)


def _read_openpyxl(path: str) -> list[Sheet]:
    try:
        import openpyxl
    except ImportError:  # pragma: no cover - dependency missing
        raise ExcelError("The 'openpyxl' package is missing. Run setup.bat again.") from None
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, read_only=False, data_only=True)
    sheets: list[Sheet] = []
    try:
        for ws in wb.worksheets:
            rows, numbers = [], []
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                rows.append(_trim([cell_to_text(v) for v in row]))
                numbers.append(r_idx)
            sheets.append(Sheet(ws.title, rows, numbers))
    finally:
        wb.close()
    return sheets


def _read_xlrd(path: str) -> list[Sheet]:
    try:
        import xlrd
    except ImportError:  # pragma: no cover
        raise ExcelError(
            "Reading old .xls files needs the 'xlrd' package. Run setup.bat again, "
            "or save the file as .xlsx in Excel."
        ) from None
    book = xlrd.open_workbook(path)
    sheets: list[Sheet] = []
    for sh in book.sheets():
        rows, numbers = [], []
        for r in range(sh.nrows):
            cells = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        cells.append(cell_to_text(xlrd.xldate_as_datetime(cell.value, book.datemode)))
                    except Exception:
                        cells.append(cell_to_text(cell.value))
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    cells.append(cell_to_text(bool(cell.value)))
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    cells.append("")
                else:
                    cells.append(cell_to_text(cell.value))
            rows.append(_trim(cells))
            numbers.append(r + 1)
        sheets.append(Sheet(sh.name, rows, numbers))
    return sheets


def _read_csv(path: str) -> list[Sheet]:
    raw = open(path, "rb").read()
    text = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ExcelError("The CSV file uses an unknown text encoding.")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    reader = csv.reader(text.splitlines(), dialect)
    rows, numbers = [], []
    for i, row in enumerate(reader, start=1):
        rows.append(_trim([c for c in row]))
        numbers.append(i)
    name = os.path.splitext(os.path.basename(path))[0]
    return [Sheet(name, rows, numbers)]


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------
_WS_RE = re.compile(r"\s+", re.UNICODE)


def cell_to_text(value) -> str:
    """Convert a raw cell value to text without changing how it reads."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, _dt.datetime):
        if value.time() == _dt.time(0, 0):
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, (_dt.date, _dt.time)):
        return value.isoformat()
    return str(value)


def clean_name(value: str) -> str:
    """Trim a cell and collapse inner whitespace (incl. line breaks / NBSP)."""
    if not value:
        return ""
    return _WS_RE.sub(" ", str(value).replace(" ", " ")).strip()


def column_letter(index: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA."""
    letters = ""
    n = index + 1
    while n:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _trim(cells: list[str]) -> list[str]:
    cells = [c if c is not None else "" for c in cells]
    while cells and not str(cells[-1]).strip():
        cells.pop()
    return cells


def _filled(row: list[str]) -> int:
    return sum(1 for c in row if str(c).strip())


def _is_number(text: str) -> bool:
    try:
        float(str(text).replace(",", ""))
        return True
    except ValueError:
        return False


_HEADER_WORDS = (
    "name", "no", "no.", "#", "number", "num", "id", "email", "e-mail", "first", "last",
    "middle", "surname", "given", "full", "participant", "student", "recipient",
    "awardee", "attendee", "course", "section", "school", "title", "position",
    "address", "contact", "grade", "year", "department", "company", "organization",
    "remarks", "mi", "m.i.", "suffix", "lrn", "sex", "gender", "age", "date",
)


def _norm(text: str) -> str:
    return re.sub(r"[^a-z0-9#]+", " ", str(text).lower()).strip()


def _looks_like_header_word(cell: str) -> bool:
    words = _norm(cell).split()
    if not words:
        return False
    return (any(w in _HEADER_WORDS or w.rstrip("s") in _HEADER_WORDS for w in words)
            or _norm(cell) in _HEADER_WORDS)


def _classify_header(title: str) -> str | None:
    t = _norm(title)
    compact = t.replace(" ", "")
    if not t:
        return None
    if compact in ("firstname", "givenname", "fname", "first") or t.startswith("first name") \
            or t.startswith("given name"):
        return "first"
    if compact in ("middlename", "middleinitial", "mi", "mname", "middle") or t.startswith("middle"):
        return "middle"
    if compact in ("lastname", "surname", "familyname", "lname", "last") or t.startswith("last name") \
            or t.startswith("surname") or t.startswith("family name"):
        return "last"
    excluded = ("school", "company", "course", "event", "file", "user", "nick", "org",
                "business", "team", "group", "program", "department", "username")
    if any(x in t for x in excluded):
        return None
    if any(k in t for k in ("full name", "fullname", "complete name", "name of", "participant",
                             "recipient", "awardee", "attendee", "student", "graduate",
                             "delegate", "trainee", "honoree")):
        return "full"
    if "name" in t.split() or compact in ("name", "names", "pangalan"):
        return "full"
    return None


def _looks_like_name(value: str) -> bool:
    v = value.strip()
    if len(v) < 3 or _is_number(v) or "@" in v:
        return False
    letters = sum(ch.isalpha() for ch in v)
    return letters / len(v) > 0.7 and any(ch.isalpha() for ch in v)
