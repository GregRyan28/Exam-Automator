"""
Exam Automator  —  Birkdale School
===================================
Generates from a single Excel file + optional exam-board timetable PDFs:
  01  Candidate Cards         (4-up landscape, photo box, AA highlighted)
  02  General Timetable       (active exams only, grouped by date)
  03  Individual Timetables   (one page per candidate, their papers only)
  04  Rooming List            (per exam-session, grouped by room)
  05  Signing Sheets          (per room per session, signature column)

Requirements (pip install):
    customtkinter  pdfplumber  reportlab  openpyxl  pandas

Excel workbook sheets required:
  Candidate_List  – Entry_Number, First_Name, Last_Name, Level,
                    Subject1 … SubjectN  (extra subject columns OK)
  Concessions     – Entry_Number, Extra_25, Extra_50, Reader, Scribe,
                    Laptop, Separate_Room, Other_Notes
  Rooms           – Room_Name, Capacity, Is_Special (TRUE/FALSE),
                    Reader, Scribe, Laptop, Separate_Room
  Exam_Boards     – Level (GCSE / A-Level), Subject (abbrev), Board

Board PDFs: tag each as GCSE or A-Level in the GUI.  The script parses
them for exam codes, subject, date, time, and duration.

Supported boards:
  AQA   – A-Level timetable PDFs (text-line parser)
  OCR   – GCSE / Cambridge Nationals (table parser)
  Generic fallback for Edexcel, WJEC, etc.
"""

# ─── stdlib ───────────────────────────────────────────────────────────────────
import os
import re
import traceback
from collections import defaultdict
from datetime import datetime, timedelta

# ─── third-party ──────────────────────────────────────────────────────────────
import customtkinter as ctk
from tkinter import filedialog, messagebox

import pandas as pd
import pdfplumber

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak,
)
from reportlab.pdfgen import canvas as rl_canvas


# ═══════════════════════════════════════════════════════════════════════════════
# CONSTANTS
# ═══════════════════════════════════════════════════════════════════════════════

NAVY  = colors.HexColor("#1a2e5a")
WHITE = colors.white
LGREY = colors.HexColor("#f4f4f7")
MGREY = colors.HexColor("#b0b0b0")
AMBER = colors.HexColor("#fff3cd")
GOLD  = colors.HexColor("#d4a017")
RED   = colors.HexColor("#c0392b")
BLUE  = colors.HexColor("#2c6fad")

# Subject name variants → canonical abbreviation
_SUBJ_NORM = {
    "MATHEMATICS": "MATHS", "MATH": "MATHS", "MATHS": "MATHS",
    "FURTHER MATHEMATICS": "FM", "FURTHER MATHS": "FM", "FM": "FM",
    "ENGLISH LANGUAGE": "ENG", "ENGLISH LITERATURE": "ENG", "ENGLISH": "ENG",
    "ENG": "ENG", "ENGLIT": "ENG", "ENGLAN": "ENG",
    "PHYSICS": "PHYS", "PHYS": "PHYS",
    "CHEMISTRY": "CHEM", "CHEM": "CHEM",
    "BIOLOGY": "BIOL", "BIOL": "BIOL",
    "HISTORY": "HIST", "HIST": "HIST",
    "GEOGRAPHY": "GEOG", "GEOG": "GEOG",
    "COMPUTER SCIENCE": "COMP", "COMPUTING": "COMP", "COMP": "COMP",
    "PSYCHOLOGY": "PSYCH", "PSYCH": "PSYCH", "PSYC": "PSYCH",
    "ECONOMICS": "ECON", "ECON": "ECON",
    "PHYSICAL EDUCATION": "PE", "PE": "PE",
    "LATIN": "LATIN",
    "FRENCH": "FREN", "FREN": "FREN",
    "GERMAN": "GERM", "GERM": "GERM",
    "SPANISH": "SPAN", "SPAN": "SPAN",
    "CHINESE": "CHIN", "CHIN": "CHIN",
    "DESIGN AND TECHNOLOGY": "DT", "DESIGN & TECHNOLOGY": "DT", "DT": "DT",
    "ART": "ART",
    "MUSIC": "MUSIC",
    "DRAMA": "DRAMA",
    "RELIGIOUS STUDIES": "RS", "RS": "RS",
    "BUSINESS STUDIES": "BUS", "BUSINESS": "BUS", "BUS": "BUS",
    "SOCIOLOGY": "SOCIO", "SOCIO": "SOCIO",
    "MEDIA STUDIES": "MEDIA", "MEDIA": "MEDIA",
    "CLASSICAL CIVILISATION": "CLASSCIV", "CLASSCIV": "CLASSCIV",
    "COMBINED SCIENCE": "COMBSCI", "COMBSCI": "COMBSCI",
    "STATISTICS": "STATS", "STATS": "STATS",
    "ANCIENT HISTORY": "ANCH", "ANCH": "ANCH",
    "CLASSICAL GREEK": "GREEK", "GREEK": "GREEK",
    "FOOD PREPARATION AND NUTRITION": "FOOD", "FOOD": "FOOD",
    "CITIZENSHIP STUDIES": "CITZ", "CITZ": "CITZ",
}

_SUBJ_LABEL = {
    "MATHS": "Mathematics",       "FM": "Further Mathematics",
    "ENG": "English",             "PHYS": "Physics",
    "CHEM": "Chemistry",          "BIOL": "Biology",
    "HIST": "History",            "GEOG": "Geography",
    "COMP": "Computer Science",   "PSYCH": "Psychology",
    "ECON": "Economics",          "PE": "Physical Education",
    "LATIN": "Latin",             "FREN": "French",
    "GERM": "German",             "SPAN": "Spanish",
    "CHIN": "Chinese",            "DT": "Design & Technology",
    "ART": "Art",                 "MUSIC": "Music",
    "DRAMA": "Drama",             "RS": "Religious Studies",
    "BUS": "Business Studies",    "SOCIO": "Sociology",
    "MEDIA": "Media Studies",     "CLASSCIV": "Classical Civilisation",
    "COMBSCI": "Combined Science","STATS": "Statistics",
    "ANCH": "Ancient History",    "GREEK": "Classical Greek",
    "FOOD": "Food Prep & Nutrition","CITZ": "Citizenship Studies",
}

_BOARD_NORM = {
    "AQA": "AQA",
    "WJEC": "WJEC", "EDUQAS": "WJEC",
    "EDEXCEL": "EDEXCEL", "PEARSON": "EDEXCEL",
    "OCR": "OCR", "OXFORD CAMBRIDGE": "OCR",
}

_NOT_SUBJECT = {
    "READER", "SCRIBE", "LAPTOP", "EXTRA", "SEPARATE", "ROOM", "TIME",
    "25%", "50%", "ACCESS", "ARRANGEMENT", "ARRANGEMENTS", "NONE", "N/A", "NA", "",
    "EXTRA TIME", "EXTRA 25", "EXTRA 50", "EXTRA25", "EXTRA50",
    "25% EXTRA TIME", "50% EXTRA TIME",
}


# ═══════════════════════════════════════════════════════════════════════════════
# UTILITIES
# ═══════════════════════════════════════════════════════════════════════════════

def clean(v) -> str:
    return str(v).strip() if (v is not None and pd.notna(v)) else ""


def norm_subj(raw: str) -> str:
    s = clean(raw).upper().strip()
    return _SUBJ_NORM.get(s, s)


def norm_level(raw: str) -> str:
    s = clean(raw).upper().replace("-", "").replace(" ", "")
    if "GCSE" in s:
        return "GCSE"
    if "ALEVEL" in s or "ASLEVEL" in s or re.match(r"^A(L|LV|LVL)?$", s):
        return "ALEVEL"
    return s


def norm_board(raw: str) -> str:
    s = clean(raw).upper()
    for k, v in _BOARD_NORM.items():
        if k in s:
            return v
    return s


def is_x(v) -> bool:
    return str(v).strip().upper() in {"X", "Y", "YES", "TRUE", "1"}


def safe_date(d):
    if d is None:
        return None
    try:
        if pd.isna(d):
            return None
    except (TypeError, ValueError):
        pass
    return d


def fmt_date(d) -> str:
    d = safe_date(d)
    if d is None:
        return "—"
    try:
        return d.strftime("%A %d %B %Y")
    except Exception:
        return str(d)


def fmt_date_short(d) -> str:
    d = safe_date(d)
    if d is None:
        return "—"
    try:
        return d.strftime("%d/%m/%Y")
    except Exception:
        return str(d)


def fmt_dur(mins) -> str:
    try:
        m = int(mins)
        return f"{m // 60}h {m % 60:02d}m"
    except (TypeError, ValueError):
        return "—"


def sort_key(d):
    d = safe_date(d)
    if d is None:
        return datetime(2099, 12, 31).date()
    if isinstance(d, datetime):
        return d.date()
    return d


# ═══════════════════════════════════════════════════════════════════════════════
# DATA LOADING  (Excel)
# ═══════════════════════════════════════════════════════════════════════════════

def load_excel(path: str) -> dict:
    xl = pd.read_excel(path, sheet_name=None, dtype=str)
    return {k.strip(): v for k, v in xl.items()}


def build_candidates(sheets: dict) -> pd.DataFrame:
    cand_df = sheets.get("Candidate_List", pd.DataFrame())
    conc_df = sheets.get("Concessions",    pd.DataFrame())
    if cand_df.empty:
        raise ValueError("Candidate_List sheet is empty or missing.")

    meta = {"entry_number", "first_name", "last_name", "level",
            "form", "tutor", "class", "year", "group"}
    subject_cols = [c for c in cand_df.columns if c.strip().lower() not in meta]

    # Concessions lookup keyed by Entry_Number
    con_by_entry: dict[str, dict] = {}
    if not conc_df.empty:
        for _, row in conc_df.iterrows():
            entry = clean(row.get("Entry_Number", ""))
            if entry:
                con_by_entry[entry] = row.to_dict()

    rows = []
    for _, row in cand_df.iterrows():
        entry = clean(row.get("Entry_Number", ""))
        if not entry:
            continue

        first      = clean(row.get("First_Name", ""))
        last       = clean(row.get("Last_Name",  ""))
        level      = clean(row.get("Level",       ""))
        level_norm = norm_level(level)

        subjects = []
        for col in subject_cols:
            raw = clean(row.get(col, ""))
            if not raw or raw.upper() in _NOT_SUBJECT:
                continue
            n = norm_subj(raw)
            if n and n not in subjects:
                subjects.append(n)

        con = con_by_entry.get(entry, {})
        aa = {
            "extra_50": is_x(con.get("Extra_50",      "")),
            "extra_25": is_x(con.get("Extra_25",      "")),
            "reader":   is_x(con.get("Reader",         "")),
            "scribe":   is_x(con.get("Scribe",         "")),
            "laptop":   is_x(con.get("Laptop",         "")),
            "sep_room": is_x(con.get("Separate_Room",  "")),
            "other":    clean(con.get("Other_Notes",   "")),
        }
        aa_parts = []
        if aa["extra_50"]:   aa_parts.append("50% Extra Time")
        elif aa["extra_25"]: aa_parts.append("25% Extra Time")
        if aa["reader"]:     aa_parts.append("Reader")
        if aa["scribe"]:     aa_parts.append("Scribe")
        if aa["laptop"]:     aa_parts.append("Laptop")
        if aa["sep_room"]:   aa_parts.append("Separate Room")
        if aa["other"]:      aa_parts.append(aa["other"])
        aa_summary = ", ".join(aa_parts) if aa_parts else "None"

        display_entry = f"0{entry}" if level_norm == "GCSE" else entry

        rows.append({
            "Entry_Number":    entry,
            "First_Name":      first,
            "Last_Name":       last,
            "Level":           level,
            "Level_Norm":      level_norm,
            "Display_Entry":   display_entry,
            "Subjects":        subjects,
            "Subjects_Display": ", ".join(subjects),
            "AA":              aa,
            "AA_Summary":      aa_summary,
            "Needs_Sep":       aa["reader"] or aa["scribe"] or aa["sep_room"],
        })

    return pd.DataFrame(rows)


def build_board_map(sheets: dict) -> dict:
    """Return {level_norm: {subject_norm: board_norm}}."""
    eb = sheets.get("Exam_Boards", pd.DataFrame())
    bmap: dict[str, dict] = {}
    if eb.empty:
        return bmap
    for _, row in eb.iterrows():
        lv  = norm_level(clean(row.get("Level", "")))
        sub = norm_subj(clean(row.get("Subject", "")))
        brd = norm_board(clean(row.get("Board", "") or row.get("Exam_Board", "")))
        if lv and sub and brd:
            bmap.setdefault(lv, {})[sub] = brd
    return bmap


def load_rooms(sheets: dict) -> pd.DataFrame:
    df = sheets.get("Rooms", pd.DataFrame())
    if df.empty:
        return df
    df = df.copy()
    df["Room_Name"]  = df["Room_Name"].apply(clean)
    df["Capacity"]   = pd.to_numeric(df["Capacity"], errors="coerce").fillna(30).astype(int)
    df["Is_Special"] = df["Is_Special"].apply(is_x)
    df["Has_Reader"] = df.get("Reader",        pd.Series(dtype=str)).apply(is_x)
    df["Has_Scribe"] = df.get("Scribe",         pd.Series(dtype=str)).apply(is_x)
    df["Has_Laptop"] = df.get("Laptop",         pd.Series(dtype=str)).apply(is_x)
    df["Has_Sep"]    = df.get("Separate_Room",  pd.Series(dtype=str)).apply(is_x)
    return df


# ═══════════════════════════════════════════════════════════════════════════════
# PDF PARSER — shared helpers
# ═══════════════════════════════════════════════════════════════════════════════

def _find_date(text: str):
    """Extract a date object from any text string, or return None."""
    m = re.search(
        r"(\d{1,2})\s+"
        r"(January|February|March|April|May|June|July|August|"
        r"September|October|November|December|"
        r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
        r"\s+(\d{4})",
        text, re.IGNORECASE)
    if m:
        for fmt in ("%d %B %Y", "%d %b %Y"):
            try:
                return datetime.strptime(
                    f"{m.group(1)} {m.group(2).capitalize()} {m.group(3)}", fmt
                ).date()
            except ValueError:
                pass
    m = re.search(r"\b(\d{2})/(\d{2})/(\d{4})\b", text)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))).date()
        except ValueError:
            pass
    return None


def _find_duration(text: str) -> int:
    """Return duration in minutes, or 0."""
    m = re.search(
        r"(\d+)\s*h(?:r|our|rs|ours)?\s*(?:(\d+)\s*m(?:in)?)?",
        text, re.IGNORECASE)
    if m:
        return int(m.group(1)) * 60 + (int(m.group(2)) if m.group(2) else 0)
    m = re.search(r"(\d+)\s*(?:min|mins|minutes)", text, re.IGNORECASE)
    if m:
        return int(m.group(1))
    return 0


def _session_to_time(session: str) -> str:
    """Convert 'am'/'pm' to a 24-hr start time string."""
    s = str(session).strip().lower()
    if s == "am":
        return "09:00"
    if s == "pm":
        return "13:30"
    return ""


def _find_subject(text: str, code: str) -> tuple[str, str]:
    """Return (display_name, norm_abbr) from text or code prefix."""
    t = text.upper()
    for full, abbr in sorted(_SUBJ_NORM.items(), key=lambda x: -len(x[0])):
        if full in t:
            return _SUBJ_LABEL.get(abbr, full.title()), abbr
    # Guess from code letters (e.g. "7402" → Biology if subject header says Biology)
    code_up = code.upper()
    prefix_map = {
        "BI": "BIOL", "CH": "CHEM", "PH": "PHYS", "EN": "ENG",
        "HI": "HIST", "GE": "GEOG", "MA": "MATHS", "PS": "PSYCH",
        "PE": "PE",   "CO": "COMP", "EC": "ECON",  "LA": "LATIN",
        "FR": "FREN", "GE": "GERM", "SP": "SPAN",  "DT": "DT",
        "FM": "FM",   "MU": "MUSIC","DR": "DRAMA",  "RS": "RS",
        "SO": "SOCIO","ME": "MEDIA","CS": "COMP",
    }
    for px, abbr in prefix_map.items():
        if re.match(rf"^\d*{re.escape(px)}", code_up):
            return _SUBJ_LABEL.get(abbr, abbr), abbr
    return code, code


# ═══════════════════════════════════════════════════════════════════════════════
# PDF PARSER — AQA  (A-Level text-line parser)
# ═══════════════════════════════════════════════════════════════════════════════
#
# AQA component pages look like this in extracted text:
#
#   Accounting A-level 7127
#   7127/1 Paper 1 Financial Accounting 3h 22 May 2026 am
#   7127/2 Paper 2 Accounting for analysis ... 3h 01 June 2026 am
#   Art and Design (Art, craft and design) A-level 7201
#   7201/X Externally set assignment 10 & 19 15h to Submit by
#   ...
#
# pdfplumber's table extractor only picks up 2 rows per page on these PDFs
# (the column header row and the first subject header).  All component rows
# only exist in the page text, so we parse line-by-line.

_AQA_SUBJ_HEADER = re.compile(
    r"^(.+?)\s+(A-level|AS|Applied General|Level 3|L3)\s+\d{4}",
    re.IGNORECASE,
)
_AQA_CODE_LINE = re.compile(r"^(\d{4}/[0-9A-Z]{1,3})\s+(.*)")
_AQA_SKIP_PAGE = re.compile(r"Week view|version control", re.IGNORECASE)


def _parse_aqa(pdf_path: str, forced_level: str) -> list[dict]:
    exams: list[dict] = []
    seen: set[str] = set()

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            if _AQA_SKIP_PAGE.search(text):
                continue

            current_subj      = ""
            current_subj_norm = ""
            current_level     = forced_level

            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue

                # Subject header: "Biology A-level 7402"
                hm = _AQA_SUBJ_HEADER.match(line)
                if hm:
                    current_subj      = hm.group(1).strip()
                    current_subj_norm = norm_subj(current_subj)
                    lv_tag            = hm.group(2).upper().replace("-", "").replace(" ", "")
                    current_level     = "GCSE" if "GCSE" in lv_tag else forced_level
                    continue

                # Component line: "7127/1 Paper 1 Financial Accounting 3h 22 May 2026 am"
                cm = _AQA_CODE_LINE.match(line)
                if not cm:
                    continue

                code = cm.group(1)
                if code in seen:
                    continue

                rest = cm.group(2)
                dur  = _find_duration(rest)
                dval = _find_date(rest)

                session_time = ""
                tokens = rest.strip().split()
                if tokens and tokens[-1].lower() in ("am", "pm"):
                    session_time = _session_to_time(tokens[-1])

                subj_raw  = current_subj      or code
                subj_norm = current_subj_norm or norm_subj(current_subj)
                if not subj_norm or subj_norm == code:
                    subj_raw, subj_norm = _find_subject(rest, code)

                seen.add(code)
                exams.append({
                    "exam_code":     code,
                    "subject_raw":   subj_raw,
                    "subject_norm":  subj_norm,
                    "date":          dval,
                    "start_time":    session_time,
                    "duration_mins": dur or 90,
                    "board":         "AQA",
                    "level":         current_level,
                })

    return exams


# ═══════════════════════════════════════════════════════════════════════════════
# PDF PARSER — OCR  (GCSE / Cambridge Nationals table parser)
# ═══════════════════════════════════════════════════════════════════════════════
#
# OCR qualification pages have this 5-column table structure:
#   Code  |  Title  |  Duration  |  Day  |  Date/session
#   J247/01 | Paper 1 (Foundation) | 1 h 45 min | Tue | 12 May pm
#
# Subject header rows span the full width, e.g. "Biology A" / "Mathematics".
# Week-view pages and the calendar-index page contain no J/R codes — skipped.

_OCR_CODE_RE   = re.compile(r"^(J\d{3}/\d{1,2}|R\d{3})\b", re.IGNORECASE)
_OCR_DATE_SESS = re.compile(
    r"(\d{1,2})\s+"
    r"(January|February|March|April|May|June|July|August|September|"
    r"October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
    r"(?:\s+(\d{4}))?\s*(am|pm)?",
    re.IGNORECASE,
)
_OCR_WEEK_RE   = re.compile(r"\d+\s*[–\-]\s*\d+\s+(May|June)\s+\(Week", re.IGNORECASE)


def _ocr_date_session(cell: str, year: int = 2026):
    """Parse '12 May pm' → (date_obj, '13:30').  Returns (None, '') on failure."""
    m = _OCR_DATE_SESS.search(cell)
    if not m:
        return None, ""
    day_s = m.group(1)
    mon_s = m.group(2).capitalize()
    yr_s  = m.group(3) or str(year)
    sess  = (m.group(4) or "").lower()
    for fmt in ("%d %B %Y", "%d %b %Y"):
        try:
            d = datetime.strptime(f"{day_s} {mon_s} {yr_s}", fmt).date()
            return d, _session_to_time(sess)
        except ValueError:
            pass
    return None, _session_to_time(sess)


def _parse_ocr(pdf_path: str, forced_level: str) -> list[dict]:
    exams: list[dict] = []
    seen: set[str] = set()

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""

            # Skip week-view pages and the calendar-index page
            if _OCR_WEEK_RE.search(text):
                continue
            if not re.search(r"\b[JR]\d{3}", text, re.IGNORECASE):
                continue

            tables = page.extract_tables()
            if not tables:
                continue

            current_subj      = ""
            current_subj_norm = ""

            for table in tables:
                for row in table:
                    if not row:
                        continue

                    cells     = [str(c).strip() if c else "" for c in row]
                    non_empty = [c for c in cells if c]
                    if not non_empty:
                        continue

                    # Subject header: 1–2 non-empty cells, first cell is NOT a code
                    if len(non_empty) <= 2 and not _OCR_CODE_RE.match(non_empty[0]):
                        cand = non_empty[0]
                        n    = norm_subj(cand)
                        if n and n in _SUBJ_LABEL:
                            current_subj      = cand
                            current_subj_norm = n
                        continue

                    # Component row: find code cell
                    code = ""
                    for c in cells:
                        if _OCR_CODE_RE.match(c.strip()):
                            code = c.strip().upper()
                            # Normalise single-digit suffix: J247/1 → J247/01
                            code = re.sub(
                                r"^([JR]\d{3})/(\d)$",
                                lambda mm: f"{mm.group(1)}/0{mm.group(2)}",
                                code,
                            )
                            break
                    if not code or code in seen:
                        continue

                    # Duration: first cell containing 'h' or 'min'
                    dur = 0
                    for c in cells:
                        d = _find_duration(c)
                        if d:
                            dur = d
                            break

                    # Date + session: scan cells for the date pattern
                    dval = None
                    session_time = ""
                    for c in cells:
                        dv, t = _ocr_date_session(c)
                        if dv:
                            dval, session_time = dv, t
                            break
                        if t and not session_time:
                            session_time = t

                    # Subject from running header; fall back to title cell
                    subj_raw  = current_subj
                    subj_norm = current_subj_norm
                    if not subj_norm:
                        title = cells[1] if len(cells) > 1 else ""
                        subj_raw, subj_norm = _find_subject(
                            current_subj + " " + title, code)

                    seen.add(code)
                    exams.append({
                        "exam_code":     code,
                        "subject_raw":   subj_raw,
                        "subject_norm":  subj_norm,
                        "date":          dval,
                        "start_time":    session_time,
                        "duration_mins": dur or 60,
                        "board":         "OCR",
                        "level":         forced_level,
                    })

    return exams


# ═══════════════════════════════════════════════════════════════════════════════
# PDF PARSER — Generic fallback  (Edexcel, WJEC, unknown)
# ═══════════════════════════════════════════════════════════════════════════════

def _find_exam_code_generic(text: str) -> str:
    """Match Edexcel-style codes (1BI01F, 8HI01A) and 4-digit/component codes."""
    m = re.search(r"\b(\d{4}/[0-9A-Z]{1,3})\b", text)
    if m:
        return m.group(1)
    m = re.search(r"\b([0-9][A-Z]{2,4}[0-9]{2,3}[A-Z0-9\-]{0,4})\b", text)
    if m:
        return m.group(1)
    return ""


def _parse_generic(pdf_path: str, forced_level: str, board: str) -> list[dict]:
    exams: list[dict] = []
    seen: set[str] = set()

    with pdfplumber.open(pdf_path) as pdf:
        current_date  = None
        current_time  = ""
        current_level = forced_level

        for page in pdf.pages:
            text   = page.extract_text() or ""
            tables = page.extract_tables() or []

            for table in tables:
                for row in table:
                    if not row:
                        continue
                    cells    = [str(c).strip() if c else "" for c in row]
                    row_text = " ".join(cells)
                    d = _find_date(row_text)
                    if d:
                        current_date = d
                    code = _find_exam_code_generic(row_text)
                    if not code or code in seen:
                        continue
                    dur = _find_duration(row_text)
                    t   = ""
                    for c in reversed(cells):
                        if c.strip().lower() in ("am", "pm"):
                            t = _session_to_time(c)
                            break
                    subj_raw, subj_norm = _find_subject(row_text, code)
                    seen.add(code)
                    exams.append({
                        "exam_code": code, "subject_raw": subj_raw,
                        "subject_norm": subj_norm, "date": current_date,
                        "start_time": t or current_time,
                        "duration_mins": dur or 90,
                        "board": board, "level": current_level,
                    })

            for line in text.split("\n"):
                line = line.strip()
                if not line:
                    continue
                d = _find_date(line)
                if d:
                    current_date = d
                t = re.search(r"\b(\d{1,2}:\d{2})\b", line)
                if t:
                    current_time = t.group(1)
                code = _find_exam_code_generic(line)
                if not code or code in seen:
                    continue
                dur = _find_duration(line)
                subj_raw, subj_norm = _find_subject(line, code)
                seen.add(code)
                exams.append({
                    "exam_code": code, "subject_raw": subj_raw,
                    "subject_norm": subj_norm, "date": current_date,
                    "start_time": current_time,
                    "duration_mins": dur or 90,
                    "board": board, "level": current_level,
                })

    return exams


# ═══════════════════════════════════════════════════════════════════════════════
# PDF PARSER — public entry point
# ═══════════════════════════════════════════════════════════════════════════════

def parse_board_pdf(pdf_path: str, forced_level: str) -> list[dict]:
    """
    Auto-detect board from filename / first-page text, then dispatch
    to the appropriate parser.  Returns a deduplicated list of exam dicts.
    """
    fn = os.path.basename(pdf_path).upper()

    with pdfplumber.open(pdf_path) as pdf:
        first_text = (pdf.pages[0].extract_text() or "").upper() if pdf.pages else ""

    board = ""
    for k, v in _BOARD_NORM.items():
        if k in fn or k in first_text:
            board = v
            break

    if board == "AQA":
        return _parse_aqa(pdf_path, forced_level)
    if board == "OCR":
        return _parse_ocr(pdf_path, forced_level)
    return _parse_generic(pdf_path, forced_level, board or "UNKNOWN")


# ═══════════════════════════════════════════════════════════════════════════════
# EXAM FILTERING & SESSION COLLAPSING
# ═══════════════════════════════════════════════════════════════════════════════

def filter_active_exams(exams: list[dict], candidates: pd.DataFrame,
                        board_map: dict) -> pd.DataFrame:
    """
    Keep only exams that at least one candidate is sitting.
    Matching: subject_norm + level + board (board check skipped if not mapped).
    """
    if not exams:
        return pd.DataFrame()

    school_needs: dict[tuple, set] = defaultdict(set)
    for _, cand in candidates.iterrows():
        lv = cand["Level_Norm"]
        for sub in cand["Subjects"]:
            brd = board_map.get(lv, {}).get(sub, "")
            school_needs[(lv, sub)].add(brd)

    active = []
    for ex in exams:
        sn = ex["subject_norm"]
        lv = ex.get("level", "")
        bn = ex.get("board", "")
        for (req_lv, req_sub), boards in school_needs.items():
            if req_sub != sn:
                continue
            if lv and req_lv and lv != req_lv:
                continue
            if bn and boards and "" not in boards and bn not in boards:
                continue
            active.append(ex)
            break

    if not active:
        return pd.DataFrame()

    df = pd.DataFrame(active)
    df["date"] = df["date"].apply(lambda d: pd.Timestamp(d) if d else pd.NaT)
    df["_sk"]  = df["date"].apply(sort_key)
    df = df.sort_values(["_sk", "start_time"]).drop(columns=["_sk"])
    return df.reset_index(drop=True)


def candidate_sits(cand, ex) -> bool:
    """True if this candidate sits this exam component."""
    sn = ex.get("subject_norm", "") if hasattr(ex, "get") else ex["subject_norm"]
    lv = ex.get("level", "")        if hasattr(ex, "get") else ex["level"]
    cand_lv   = cand.get("Level_Norm", "") if hasattr(cand, "get") else cand["Level_Norm"]
    cand_subs = cand.get("Subjects",  [])  if hasattr(cand, "get") else cand["Subjects"]
    if isinstance(cand_subs, str):
        cand_subs = [s.strip() for s in cand_subs.split(",")]
    if sn not in cand_subs:
        return False
    if lv and cand_lv and lv != cand_lv:
        return False
    return True


def make_sessions(exams_df: pd.DataFrame) -> pd.DataFrame:
    """
    Collapse component papers of the same subject+level+board+date+time into
    one session row.  all_codes lists every component code for that session.
    """
    if exams_df.empty:
        return exams_df.copy()

    df = exams_df.copy()
    df["_ds"] = df["date"].apply(
        lambda d: d.strftime("%Y-%m-%d") if pd.notna(d) and d is not None else "TBC")

    sessions = []
    for _, grp in df.groupby(
            ["subject_norm", "level", "board", "start_time", "_ds"],
            sort=False, dropna=False):
        rep = grp.iloc[0].to_dict()
        rep["all_codes"] = ", ".join(grp["exam_code"].dropna().astype(str).tolist())
        lv_label = {"GCSE": "GCSE", "ALEVEL": "A-Level"}.get(
            str(rep.get("level", "")), str(rep.get("level", "")))
        subj = _SUBJ_LABEL.get(rep.get("subject_norm", ""), rep.get("subject_norm", ""))
        rep["session_label"] = f"{subj} ({lv_label})" if lv_label else subj
        sessions.append(rep)

    out = pd.DataFrame(sessions).drop(columns=["_ds"], errors="ignore")
    out["_sk"] = out["date"].apply(sort_key)
    out = out.sort_values(["_sk", "start_time"]).drop(columns=["_sk"])
    return out.reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════════════════════
# ROOM ALLOCATOR
# ═══════════════════════════════════════════════════════════════════════════════

class RoomAllocator:
    """
    Priority:
      1. Needs separate room (Reader / Scribe / Sep) → G21, G23, G22, any special
      2. Needs laptop only                           → T11, any laptop room
      3. Extra time only                             → SHXT, SH
      4. No AA                                       → SH, SHXT
      Overflow labels are returned if all suitable rooms are full.
    """

    def __init__(self, rooms_df: pd.DataFrame):
        self._rooms: dict[str, dict] = {}
        self._used:  dict[str, dict] = defaultdict(lambda: defaultdict(int))

        if rooms_df is None or rooms_df.empty:
            defaults = [
                ("G21",  1,   True,  True),
                ("G22",  30,  True,  True),
                ("G23",  1,   True,  True),
                ("SH",   200, False, False),
                ("SHXT", 50,  False, False),
                ("T11",  10,  False, True),
            ]
            for name, cap, sep, laptop in defaults:
                self._rooms[name] = {"cap": cap, "sep": sep, "laptop": laptop}
        else:
            for _, r in rooms_df.iterrows():
                name = clean(r["Room_Name"])
                if not name:
                    continue
                self._rooms[name] = {
                    "cap":    int(r.get("Capacity", 30)),
                    "sep":    bool(r.get("Is_Special", False)),
                    "laptop": bool(r.get("Has_Laptop", False)),
                }

    def _free(self, sk: str, room: str) -> int:
        return self._rooms.get(room, {}).get("cap", 0) - self._used[sk][room]

    def _take(self, sk: str, room: str) -> str:
        self._used[sk][room] += 1
        return room

    def assign(self, session_key: str, aa: dict) -> str:
        needs_sep    = aa.get("reader") or aa.get("scribe") or aa.get("sep_room")
        needs_laptop = aa.get("laptop")
        extra_time   = aa.get("extra_25") or aa.get("extra_50")

        if needs_sep:
            for name in ("G21", "G23", "G22"):
                if name in self._rooms and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            for name in sorted(self._rooms):
                if self._rooms[name]["sep"] and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            return "⚠ OVERFLOW-SEP (arrange separately)"

        if needs_laptop:
            for name in ("T11",):
                if name in self._rooms and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            for name in sorted(self._rooms):
                if self._rooms[name]["laptop"] and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            return "⚠ OVERFLOW-LAPTOP (arrange separately)"

        if extra_time:
            for name in ("SHXT", "SH"):
                if name in self._rooms and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            for name in sorted(self._rooms):
                if not self._rooms[name]["sep"] and self._free(session_key, name) > 0:
                    return self._take(session_key, name)
            return "⚠ OVERFLOW-SHXT"

        for name in ("SH", "SHXT"):
            if name in self._rooms and self._free(session_key, name) > 0:
                return self._take(session_key, name)
        for name in sorted(self._rooms):
            if not self._rooms[name]["sep"] and self._free(session_key, name) > 0:
                return self._take(session_key, name)
        return "OVERFLOW"


def allocate_rooms(sessions: pd.DataFrame, candidates: pd.DataFrame,
                   rooms_df: pd.DataFrame) -> dict:
    """Returns {(exam_code, entry_number): room_name}."""
    allocator  = RoomAllocator(rooms_df)
    allocation = {}
    for _, session in sessions.iterrows():
        code = str(session.get("exam_code", ""))
        for _, cand in candidates.iterrows():
            if candidate_sits(cand, session):
                allocation[(code, cand["Entry_Number"])] = allocator.assign(
                    code, cand["AA"])
    return allocation


# ═══════════════════════════════════════════════════════════════════════════════
# PDF STYLES
# ═══════════════════════════════════════════════════════════════════════════════

def make_styles() -> dict:
    def ps(name, **kw):
        return ParagraphStyle(name, **kw)
    return {
        "title":    ps("title",    fontName="Helvetica-Bold", fontSize=18,
                        textColor=NAVY, spaceAfter=4, leading=22),
        "subtitle": ps("subtitle", fontName="Helvetica", fontSize=9,
                        textColor=colors.HexColor("#444"), spaceAfter=6),
        "h2":       ps("h2",       fontName="Helvetica-Bold", fontSize=12,
                        textColor=NAVY, spaceAfter=3, spaceBefore=8),
        "body":     ps("body",     fontName="Helvetica", fontSize=9,
                        leading=13, spaceAfter=2),
        "small":    ps("small",    fontName="Helvetica", fontSize=8,
                        textColor=colors.grey, leading=11),
        "warn":     ps("warn",     fontName="Helvetica-Bold", fontSize=8,
                        textColor=RED, leading=11, spaceBefore=2, spaceAfter=2),
        "centre":   ps("centre",   fontName="Helvetica", fontSize=8,
                        textColor=MGREY, alignment=1),
        "cc_name":  ps("cc_name",  fontName="Helvetica-Bold", fontSize=11,
                        textColor=WHITE, leading=14),
        "cc_entry": ps("cc_entry", fontName="Helvetica", fontSize=8.5,
                        textColor=colors.HexColor("#222"), leading=12),
        "cc_body":  ps("cc_body",  fontName="Helvetica", fontSize=8,
                        textColor=colors.HexColor("#333"), leading=11),
        "cc_aa":    ps("cc_aa",    fontName="Helvetica-Bold", fontSize=8,
                        textColor=RED, leading=11),
    }


def hdr_style(compact=False) -> TableStyle:
    pad = 3 if compact else 5
    return TableStyle([
        ("FONTNAME",       (0, 0), (-1,  0),  "Helvetica-Bold"),
        ("FONTSIZE",       (0, 0), (-1, -1),  8 if compact else 9),
        ("BACKGROUND",     (0, 0), (-1,  0),  NAVY),
        ("TEXTCOLOR",      (0, 0), (-1,  0),  WHITE),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),  [LGREY, WHITE]),
        ("GRID",           (0, 0), (-1, -1),  0.3, MGREY),
        ("VALIGN",         (0, 0), (-1, -1),  "MIDDLE"),
        ("LEFTPADDING",    (0, 0), (-1, -1),  pad),
        ("RIGHTPADDING",   (0, 0), (-1, -1),  pad),
        ("TOPPADDING",     (0, 0), (-1, -1),  pad),
        ("BOTTOMPADDING",  (0, 0), (-1, -1),  pad),
    ])


def page_header(st: dict, title: str, subtitle: str = "") -> list:
    items = [Paragraph(title, st["title"])]
    if subtitle:
        items.append(Paragraph(subtitle, st["subtitle"]))
    items.append(Spacer(1, 4))
    return items


# ═══════════════════════════════════════════════════════════════════════════════
# DOCUMENT GENERATORS
# ═══════════════════════════════════════════════════════════════════════════════

def gen_candidate_cards(candidates: pd.DataFrame, out_dir: str, st: dict) -> str:
    """01_Candidate_Cards.pdf — 4-up landscape, photo box, AA highlighted."""
    path   = os.path.join(out_dir, "01_Candidate_Cards.pdf")
    PW, PH = landscape(A4)
    MARG   = 6 * mm
    GAP    = 3 * mm
    CARD_W = (PW - 2 * MARG - GAP) / 2
    CARD_H = (PH - 2 * MARG - GAP) / 2
    NAME_H = 14 * mm
    BODY_H = CARD_H - NAME_H
    PHOTO  = 26 * mm
    TEXT_W = CARD_W - PHOTO - 10 * mm

    positions = [
        (MARG,            MARG + CARD_H + GAP),
        (MARG + CARD_W + GAP, MARG + CARD_H + GAP),
        (MARG,            MARG),
        (MARG + CARD_W + GAP, MARG),
    ]

    df = candidates.sort_values(["Last_Name", "First_Name"]).reset_index(drop=True)

    def build_card(cand: pd.Series) -> Table:
        aa_sum = cand["AA_Summary"]
        has_aa = aa_sum != "None"

        name_tbl = Table(
            [[Paragraph(f"{cand['First_Name']} {cand['Last_Name']}", st["cc_name"])]],
            colWidths=[CARD_W], rowHeights=[NAME_H])
        name_tbl.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), NAVY),
            ("LEFTPADDING",   (0, 0), (-1, -1), 8),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 6),
            ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING",    (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))

        info_rows = [
            [Paragraph(f"<b>Entry:</b> {cand['Display_Entry']}&nbsp;&nbsp;"
                       f"<b>Level:</b> {cand['Level']}", st["cc_entry"])],
            [Paragraph(f"<b>Subjects:</b> {cand['Subjects_Display']}", st["cc_body"])],
            [Spacer(1, 4)],
            [Paragraph("<b>Access Arrangements:</b>", st["cc_body"])],
            [Paragraph(aa_sum, st["cc_aa"] if has_aa else st["cc_body"])],
        ]
        info_tbl = Table(info_rows, colWidths=[TEXT_W])
        aa_bg = AMBER if has_aa else LGREY
        info_tbl.setStyle(TableStyle([
            ("VALIGN",        (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 0),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 2),
            ("TOPPADDING",    (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ("BACKGROUND",    (0, 3), (-1, -1), aa_bg),
            ("TOPPADDING",    (0, 3), (-1, 3),  3),
            ("LINEABOVE",     (0, 3), (-1, 3),  0.5, GOLD if has_aa else MGREY),
        ]))

        photo_tbl = Table(
            [[Paragraph("PHOTO", st["centre"])]],
            colWidths=[PHOTO], rowHeights=[PHOTO])
        photo_tbl.setStyle(TableStyle([
            ("BOX",    (0, 0), (-1, -1), 1.0, MGREY),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN",  (0, 0), (-1, -1), "CENTER"),
        ]))

        body_tbl = Table(
            [[info_tbl, photo_tbl]],
            colWidths=[TEXT_W, PHOTO + 8 * mm], rowHeights=[BODY_H])
        body_tbl.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), LGREY),
            ("VALIGN",        (0, 0), (-1, -1), "TOP"),
            ("VALIGN",        (1, 0), (1,  0),  "MIDDLE"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 7),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
            ("TOPPADDING",    (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))

        card = Table([[name_tbl], [body_tbl]],
                     colWidths=[CARD_W], rowHeights=[NAME_H, BODY_H])
        card.setStyle(TableStyle([
            ("BOX",           (0, 0), (-1, -1), 2.0, NAVY),
            ("LEFTPADDING",   (0, 0), (-1, -1), 0),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 0),
            ("TOPPADDING",    (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))
        return card

    c = rl_canvas.Canvas(path, pagesize=landscape(A4))
    for i, (_, cand) in enumerate(df.iterrows()):
        if i % 4 == 0 and i > 0:
            c.showPage()
        card = build_card(cand)
        card.wrapOn(c, CARD_W, CARD_H)
        card.drawOn(c, *positions[i % 4])
    c.save()
    return path


def gen_general_timetable(exams_df: pd.DataFrame, out_dir: str, st: dict,
                           school: str = "") -> str:
    """02_General_Timetable.pdf — all active exams grouped by date."""
    path = os.path.join(out_dir, "02_General_Timetable.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4,
                             leftMargin=18*mm, rightMargin=18*mm,
                             topMargin=18*mm,  bottomMargin=18*mm)
    st2   = make_styles()
    story = page_header(st2, "General Examination Timetable",
                        f"{school} — Active Exams Only — "
                        f"Generated {datetime.now().strftime('%d %B %Y')}")

    if exams_df.empty:
        story.append(Paragraph(
            "No active exams found. Load board timetable PDFs to populate.", st2["body"]))
        doc.build(story)
        return path

    df = exams_df.copy()
    df["_sk"] = df["date"].apply(sort_key)
    df = df.sort_values(["_sk", "level", "start_time"]).reset_index(drop=True)
    df["_ds"]  = df["date"].apply(
        lambda d: d.strftime("%Y-%m-%d") if pd.notna(d) and d is not None else "TBC")
    df["_dlb"] = df["date"].apply(
        lambda d: d.strftime("%A %d %B %Y") if pd.notna(d) and d is not None else "Date TBC")

    for date_str, group in df.groupby("_ds", sort=True):
        date_label = group.iloc[0]["_dlb"]
        story.append(Paragraph(date_label, st2["h2"]))

        for level in ("GCSE", "ALEVEL"):
            lvl_group = group[group["level"] == level]
            if lvl_group.empty:
                continue
            story.append(Paragraph(
                "GCSE Examinations" if level == "GCSE" else "A-Level Examinations",
                ParagraphStyle("lh", fontName="Helvetica-Bold", fontSize=9,
                               textColor=BLUE, spaceBefore=4, spaceAfter=2)))
            for brd in sorted(lvl_group["board"].dropna().unique()):
                brd_group = lvl_group[lvl_group["board"] == brd]
                story.append(Paragraph(
                    f"Awarding Organisation: {brd}",
                    ParagraphStyle("lh2", fontName="Helvetica", fontSize=8,
                                   textColor=MGREY, spaceAfter=2)))
                rows = [["Date", "Day", "Start", "Dur.", "Code",
                          "Subject / Component", "N"]]
                for _, ex in brd_group.iterrows():
                    d = safe_date(ex["date"])
                    rows.append([
                        fmt_date_short(d),
                        d.strftime("%a") if d else "—",
                        clean(ex.get("start_time", "—")),
                        fmt_dur(ex.get("duration_mins")),
                        clean(ex.get("exam_code", "")),
                        clean(ex.get("subject_raw", "") or ex.get("subject_norm", "")),
                        str(int(ex.get("candidate_count", 0))),
                    ])
                tbl = Table(rows,
                            colWidths=[22*mm, 10*mm, 14*mm, 16*mm, 26*mm, 58*mm, 10*mm],
                            repeatRows=1)
                tbl.setStyle(hdr_style(compact=True))
                story.append(tbl)
                story.append(Spacer(1, 4))

    doc.build(story)
    return path


def gen_individual_timetables(candidates: pd.DataFrame, sessions: pd.DataFrame,
                               allocation: dict, out_dir: str, st: dict) -> str:
    """03_Individual_Timetables.pdf — one page per candidate."""
    path  = os.path.join(out_dir, "03_Individual_Timetables.pdf")
    doc   = SimpleDocTemplate(path, pagesize=A4,
                              leftMargin=18*mm, rightMargin=18*mm,
                              topMargin=18*mm,  bottomMargin=18*mm)
    story = []
    df    = candidates.sort_values(["Last_Name", "First_Name"]).reset_index(drop=True)

    for idx, (_, cand) in enumerate(df.iterrows()):
        if idx > 0:
            story.append(PageBreak())
        story += page_header(
            st,
            f"Individual Timetable — {cand['First_Name']} {cand['Last_Name']}",
            f"Entry: {cand['Display_Entry']}   |   Level: {cand['Level']}   |   "
            f"Subjects: {cand['Subjects_Display']}")

        if cand["AA_Summary"] != "None":
            story.append(Paragraph(
                f"⚠  Access Arrangements: {cand['AA_Summary']}", st["warn"]))
            story.append(Spacer(1, 4))

        my_sessions = []
        for _, sess in sessions.iterrows():
            if not candidate_sits(cand, sess):
                continue
            d   = safe_date(sess["date"])
            dur = int(sess.get("duration_mins") or 0)
            key = (str(sess.get("exam_code", "")), cand["Entry_Number"])
            room = allocation.get(key, "TBC")
            aa   = cand["AA"]
            pct  = 50 if aa["extra_50"] else (25 if aa["extra_25"] else 0)
            end_time = ""
            st_str   = clean(sess.get("start_time", ""))
            if st_str and dur:
                try:
                    t_start  = datetime.strptime(st_str, "%H:%M")
                    t_end    = t_start + timedelta(minutes=dur + int(dur * pct / 100))
                    end_time = t_end.strftime("%H:%M") + (f" (+{pct}%)" if pct else "")
                except ValueError:
                    pass
            my_sessions.append({
                "date_str": fmt_date_short(d),
                "day":      d.strftime("%A") if d else "—",
                "start":    st_str,
                "end":      end_time,
                "dur":      fmt_dur(dur),
                "codes":    clean(sess.get("all_codes", "") or sess.get("exam_code", "")),
                "subject":  clean(sess.get("session_label", "") or sess.get("subject_raw", "")),
                "room":     room,
                "_sk":      sort_key(d),
                "_st":      st_str,
            })

        if not my_sessions:
            story.append(Paragraph(
                "No examinations found. Ensure board PDFs are loaded.", st["body"]))
            continue

        my_sessions.sort(key=lambda x: (x["_sk"], x["_st"]))
        col_lbl = "Your End" if any("%" in s["end"] for s in my_sessions if s["end"]) else "End"
        rows = [["Date", "Day", "Start", col_lbl, "Duration", "Paper(s)", "Subject", "Room"]]
        for s in my_sessions:
            overflow = "OVERFLOW" in s["room"]
            rows.append([
                s["date_str"], s["day"], s["start"], s["end"] or "—",
                s["dur"], s["codes"], s["subject"],
                Paragraph(f'<font color="red"><b>{s["room"]}</b></font>', st["body"])
                if overflow else s["room"],
            ])

        tbl = Table(rows, colWidths=[22*mm, 18*mm, 13*mm, 18*mm, 16*mm, 30*mm, 38*mm, 15*mm],
                    repeatRows=1)
        tbl.setStyle(hdr_style())
        story.append(tbl)
        if any("%" in s["end"] for s in my_sessions if s["end"]):
            story.append(Spacer(1, 4))
            story.append(Paragraph(
                "Your finish times include your extra time allowance. "
                "Standard finish times may differ on official documents.", st["small"]))

    doc.build(story)
    return path


def gen_rooming_list(candidates: pd.DataFrame, sessions: pd.DataFrame,
                     allocation: dict, out_dir: str, st: dict) -> str:
    """04_Rooming_List.pdf — per session, candidates grouped by room."""
    path  = os.path.join(out_dir, "04_Rooming_List.pdf")
    doc   = SimpleDocTemplate(path, pagesize=A4,
                              leftMargin=18*mm, rightMargin=18*mm,
                              topMargin=18*mm,  bottomMargin=18*mm)
    story = page_header(st, "Room Allocation List",
                        f"Generated {datetime.now().strftime('%d %B %Y  %H:%M')}")
    first = True

    for _, sess in sessions.iterrows():
        code      = str(sess.get("exam_code", ""))
        subj      = clean(sess.get("session_label", "") or sess.get("subject_raw", ""))
        all_codes = clean(sess.get("all_codes", "") or code)
        d         = safe_date(sess["date"])
        dur       = int(sess.get("duration_mins") or 0)

        sess_cands = [
            (cand, allocation.get((code, cand["Entry_Number"]), "TBC"))
            for _, cand in candidates.iterrows()
            if candidate_sits(cand, sess)
        ]
        if not sess_cands:
            continue

        if not first:
            story.append(PageBreak())
        first = False

        story += page_header(
            st, subj,
            f"Papers: {all_codes}   |   Date: {fmt_date(d)}   |   "
            f"Start: {clean(sess.get('start_time','—'))}   |   "
            f"Duration: {fmt_dur(dur)}   |   "
            f"Board: {clean(sess.get('board','—'))}   |   "
            f"Level: {clean(sess.get('level','—')).replace('ALEVEL','A-Level')}")

        overflows = [(c["Display_Entry"], r) for c, r in sess_cands if "OVERFLOW" in r]
        if overflows:
            story.append(Paragraph(
                f"⚠ {len(overflows)} candidate(s) need manual room arrangement: "
                f"{', '.join(e for e, _ in overflows[:15])}", st["warn"]))
            story.append(Spacer(1, 4))

        by_room: dict[str, list] = defaultdict(list)
        for cand, room in sess_cands:
            by_room[room].append(cand)

        for room_name in sorted(by_room):
            cands_in = sorted(by_room[room_name], key=lambda c: c["Display_Entry"])
            story.append(Paragraph(
                f"Room: {room_name}  ({len(cands_in)} candidate{'s' if len(cands_in)!=1 else ''})",
                ParagraphStyle("rh", fontName="Helvetica-Bold", fontSize=10,
                               textColor=RED if "OVERFLOW" in room_name else NAVY,
                               spaceBefore=6, spaceAfter=2)))
            rows = [["Entry No.", "Candidate Name", "Level", "Access Arrangements"]]
            for cand in cands_in:
                rows.append([cand["Display_Entry"],
                              f"{cand['First_Name']} {cand['Last_Name']}",
                              cand["Level"], cand["AA_Summary"]])
            tbl = Table(rows, colWidths=[20*mm, 60*mm, 20*mm, 72*mm], repeatRows=1)
            tbl.setStyle(hdr_style(compact=True))
            story.append(tbl)
            story.append(Spacer(1, 3))

        # Room summary
        summary = [["Room", "Candidates"]]
        for rn in sorted(by_room):
            summary.append([rn, str(len(by_room[rn]))])
        summary.append(["TOTAL", str(len(sess_cands))])
        summ_tbl = Table(summary, colWidths=[40*mm, 30*mm])
        summ_tbl.setStyle(TableStyle([
            ("FONTNAME",      (0, 0), (-1,  0),  "Helvetica-Bold"),
            ("FONTNAME",      (0, -1),(-1, -1),  "Helvetica-Bold"),
            ("FONTSIZE",      (0, 0), (-1, -1),  8),
            ("BACKGROUND",    (0, 0), (-1,  0),  NAVY),
            ("TEXTCOLOR",     (0, 0), (-1,  0),  WHITE),
            ("BACKGROUND",    (0, -1),(-1, -1),  LGREY),
            ("GRID",          (0, 0), (-1, -1),  0.3, MGREY),
            ("LEFTPADDING",   (0, 0), (-1, -1),  5),
            ("RIGHTPADDING",  (0, 0), (-1, -1),  5),
            ("TOPPADDING",    (0, 0), (-1, -1),  3),
            ("BOTTOMPADDING", (0, 0), (-1, -1),  3),
        ]))
        story.append(Spacer(1, 6))
        story.append(Paragraph("Room Summary", st["small"]))
        story.append(summ_tbl)

    if first:
        story.append(Paragraph(
            "No active exams found. Load board timetable PDFs to populate.", st["body"]))
    doc.build(story)
    return path


def gen_signing_sheets(candidates: pd.DataFrame, sessions: pd.DataFrame,
                       allocation: dict, out_dir: str, st: dict) -> str:
    """05_Signing_Sheets.pdf — one page per room per session."""
    path  = os.path.join(out_dir, "05_Signing_Sheets.pdf")
    doc   = SimpleDocTemplate(path, pagesize=A4,
                              leftMargin=18*mm, rightMargin=18*mm,
                              topMargin=18*mm,  bottomMargin=18*mm)
    story = []
    first = True

    for _, sess in sessions.iterrows():
        code      = str(sess.get("exam_code", ""))
        subj      = clean(sess.get("session_label", "") or sess.get("subject_raw", ""))
        all_codes = clean(sess.get("all_codes", "") or code)
        d         = safe_date(sess["date"])
        dur       = int(sess.get("duration_mins") or 0)

        by_room: dict[str, list] = defaultdict(list)
        for _, cand in candidates.iterrows():
            if candidate_sits(cand, sess):
                room = allocation.get((code, cand["Entry_Number"]), "TBC")
                by_room[room].append(cand)
        if not by_room:
            continue

        for room_name in sorted(by_room):
            if not first:
                story.append(PageBreak())
            first = False

            cands_in = sorted(by_room[room_name], key=lambda c: c["Display_Entry"])
            story += page_header(
                st, f"Signing Sheet — {subj}",
                f"Papers: {all_codes}   |   Room: {room_name}   |   "
                f"Date: {fmt_date(d)}   |   "
                f"Start: {clean(sess.get('start_time','—'))}   |   "
                f"Duration: {fmt_dur(dur)}   |   "
                f"Level: {clean(sess.get('level','—')).replace('ALEVEL','A-Level')}")

            if "OVERFLOW" in room_name:
                story.append(Paragraph(
                    f"⚠ '{room_name}' — this room assignment needs manual arrangement.",
                    st["warn"]))
                story.append(Spacer(1, 4))

            rows = [["Entry No.", "Candidate Name", "Level", "AA",
                     "Invigilator ✓", "Signature"]]
            for cand in cands_in:
                rows.append([cand["Display_Entry"],
                              f"{cand['First_Name']} {cand['Last_Name']}",
                              cand["Level"], cand["AA_Summary"], "", ""])

            tbl   = Table(rows, colWidths=[20*mm, 55*mm, 16*mm, 45*mm, 22*mm, 22*mm],
                          repeatRows=1)
            style = hdr_style()
            for ri in range(1, len(rows)):
                style.add("LINEBELOW", (4, ri), (5, ri), 0.5, MGREY)
            tbl.setStyle(style)
            story.append(tbl)
            story.append(Spacer(1, 8))
            story.append(Paragraph(
                f"Total candidates: <b>{len(cands_in)}</b>   |   "
                "Invigilator name: ________________________________   |   "
                "Actual start: _______   Actual end: _______", st["small"]))

    if first:
        story.append(Paragraph(
            "No active exams found. Load board timetable PDFs to populate.", st["body"]))
    doc.build(story)
    return path


# ═══════════════════════════════════════════════════════════════════════════════
# GUI
# ═══════════════════════════════════════════════════════════════════════════════

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Exam Automator — Birkdale School")
        self.geometry("980x820")
        self.resizable(True, True)

        self._excel_path  = ctk.StringVar()
        self._pdf_entries: list[dict] = []

        # Title
        ctk.CTkLabel(self, text="Exam Automator",
                     font=ctk.CTkFont(size=26, weight="bold")).pack(pady=(18, 2))
        ctk.CTkLabel(self, text="AQA · OCR · Edexcel · WJEC",
                     font=ctk.CTkFont(size=12), text_color="grey").pack(pady=(0, 14))

        # Step 1 — Excel
        f1 = ctk.CTkFrame(self)
        f1.pack(fill="x", padx=20, pady=6)
        ctk.CTkLabel(f1, text="Step 1 — Candidate Excel file",
                     font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=12, pady=(8, 2))
        ctk.CTkButton(f1, text="Browse…", command=self._pick_excel,
                      width=130).pack(anchor="w", padx=12, pady=4)
        ctk.CTkLabel(f1, textvariable=self._excel_path, text_color="grey",
                     font=ctk.CTkFont(size=10), wraplength=900).pack(
            anchor="w", padx=12, pady=(0, 8))

        # Step 2 — PDFs
        f2 = ctk.CTkFrame(self)
        f2.pack(fill="x", padx=20, pady=6)
        ctk.CTkLabel(f2, text="Step 2 — Board timetable PDFs  (tag each as GCSE or A-Level)",
                     font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=12, pady=(8, 2))
        ctk.CTkLabel(f2,
                     text="⚠ You MUST set the level for each PDF — "
                          "it is used to match candidates to their exams.",
                     text_color="#ffcc44",
                     font=ctk.CTkFont(size=9), wraplength=900).pack(
            anchor="w", padx=12, pady=(0, 6))

        btn_row = ctk.CTkFrame(f2, fg_color="transparent")
        btn_row.pack(anchor="w", padx=12)
        ctk.CTkButton(btn_row, text="Add PDF(s)…", command=self._add_pdfs,
                      width=130).pack(side="left", padx=(0, 10))
        ctk.CTkButton(btn_row, text="Clear all", command=self._clear_pdfs,
                      width=100, fg_color="grey").pack(side="left")

        self._pdf_scroll = ctk.CTkScrollableFrame(f2, height=110)
        self._pdf_scroll.pack(fill="x", padx=12, pady=(6, 10))

        # Step 3 — Options
        f3 = ctk.CTkFrame(self)
        f3.pack(fill="x", padx=20, pady=6)
        ctk.CTkLabel(f3, text="Step 3 — Options",
                     font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=12, pady=(8, 4))
        opt_row = ctk.CTkFrame(f3, fg_color="transparent")
        opt_row.pack(anchor="w", padx=12, pady=(0, 8))
        self._opt_cards   = ctk.CTkCheckBox(opt_row, text="Candidate Cards")
        self._opt_general = ctk.CTkCheckBox(opt_row, text="General Timetable")
        self._opt_indiv   = ctk.CTkCheckBox(opt_row, text="Individual Timetables")
        self._opt_rooming = ctk.CTkCheckBox(opt_row, text="Rooming List")
        self._opt_signing = ctk.CTkCheckBox(opt_row, text="Signing Sheets")
        for w in (self._opt_cards, self._opt_general, self._opt_indiv,
                  self._opt_rooming, self._opt_signing):
            w.pack(side="left", padx=10)
            w.select()

        school_row = ctk.CTkFrame(f3, fg_color="transparent")
        school_row.pack(anchor="w", padx=12, pady=(0, 8))
        ctk.CTkLabel(school_row, text="School name (optional):").pack(side="left", padx=(0, 8))
        self._school_var = ctk.StringVar(value="")
        ctk.CTkEntry(school_row, textvariable=self._school_var,
                     width=260).pack(side="left")

        # Generate button
        ctk.CTkButton(self, text="GENERATE ALL FILES",
                      command=self._generate,
                      height=54, font=ctk.CTkFont(size=18, weight="bold")).pack(pady=16)

        # Log
        self._log = ctk.CTkTextbox(self, height=280,
                                   font=ctk.CTkFont(family="Courier", size=10))
        self._log.pack(fill="both", expand=True, padx=20, pady=(0, 16))

    # ── helpers ────────────────────────────────────────────────────────────

    def _log_msg(self, msg: str):
        self._log.insert("end", f"{msg}\n")
        self._log.see("end")
        self.update()

    def _pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if p:
            self._excel_path.set(p)

    def _add_pdfs(self):
        paths = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        for p in paths:
            if any(e["path"] == p for e in self._pdf_entries):
                continue
            lv_var = ctk.StringVar(value="GCSE")
            self._pdf_entries.append({"path": p, "level_var": lv_var})
            self._render_pdf_row(p, lv_var)

    def _render_pdf_row(self, path: str, lv_var: ctk.StringVar):
        row = ctk.CTkFrame(self._pdf_scroll, fg_color="transparent")
        row.pack(fill="x", pady=2)
        ctk.CTkLabel(row, text=os.path.basename(path),
                     font=ctk.CTkFont(size=10)).pack(side="left", padx=(0, 8))
        ctk.CTkSegmentedButton(row, values=["GCSE", "A-Level"],
                               variable=lv_var, width=180).pack(side="left")
        ctk.CTkButton(row, text="✕", width=28, height=24,
                      command=lambda p=path: self._remove_pdf(p)).pack(
            side="left", padx=6)

    def _remove_pdf(self, path: str):
        self._pdf_entries = [e for e in self._pdf_entries if e["path"] != path]
        for w in self._pdf_scroll.winfo_children():
            w.destroy()
        for e in self._pdf_entries:
            self._render_pdf_row(e["path"], e["level_var"])

    def _clear_pdfs(self):
        self._pdf_entries.clear()
        for w in self._pdf_scroll.winfo_children():
            w.destroy()

    # ── main generate ──────────────────────────────────────────────────────

    def _generate(self):
        if not self._excel_path.get():
            messagebox.showerror("Error", "Please select the candidate Excel file.")
            return
        self._log.delete("1.0", "end")
        self._log_msg("─" * 64)
        self._log_msg("Starting …")
        try:
            self._run()
        except Exception as e:
            self._log_msg(f"\n❌ FATAL ERROR: {e}\n{traceback.format_exc()}")
            messagebox.showerror("Error", str(e))

    def _run(self):
        out_dir = os.path.join(
            os.path.dirname(self._excel_path.get()),
            "Exam_Outputs_" + datetime.now().strftime("%Y%m%d_%H%M"))
        os.makedirs(out_dir, exist_ok=True)
        self._log_msg(f"Output folder: {out_dir}\n")

        # Load Excel
        self._log_msg("Loading Excel …")
        sheets     = load_excel(self._excel_path.get())
        candidates = build_candidates(sheets)
        board_map  = build_board_map(sheets)
        rooms_df   = load_rooms(sheets)
        school     = self._school_var.get().strip() or "School"
        self._log_msg(f"  {len(candidates)} candidates loaded")
        self._log_msg(f"  Board map: {board_map}")

        # Parse PDFs
        all_exams: list[dict] = []
        for entry in self._pdf_entries:
            p  = entry["path"]
            lv = norm_level(entry["level_var"].get())
            self._log_msg(f"Parsing ({lv}): {os.path.basename(p)} …")
            try:
                exams = parse_board_pdf(p, lv)
                self._log_msg(f"  → {len(exams)} component(s) found")
                all_exams.extend(exams)
            except Exception as e:
                self._log_msg(f"  ⚠ Parse error: {e}")

        if not all_exams:
            self._log_msg("  (No PDFs loaded — timetable documents will be empty)")

        # Filter to active exams
        self._log_msg("\nFiltering active exams …")
        active = filter_active_exams(all_exams, candidates, board_map)
        if not active.empty:
            def count_cands(row):
                return sum(1 for _, c in candidates.iterrows()
                           if candidate_sits(c, row))
            active["candidate_count"] = active.apply(count_cands, axis=1)
            self._log_msg(f"  {len(active)} active component(s) across "
                          f"{active['subject_norm'].nunique()} subject(s)")
        else:
            self._log_msg("  0 active exams (check PDFs are loaded and tagged correctly)")

        # Collapse to sessions
        self._log_msg("\nCollapsing components into sessions …")
        sessions = make_sessions(active) if not active.empty else pd.DataFrame()
        if not sessions.empty:
            self._log_msg(f"  {len(active)} components → {len(sessions)} session(s)")
            for _, s in sessions.iterrows():
                self._log_msg(f"    {s['session_label']:38} {s['all_codes']}")

        # Room allocation
        self._log_msg("\nAllocating rooms …")
        allocation = allocate_rooms(
            sessions if not sessions.empty else pd.DataFrame(),
            candidates, rooms_df)
        self._log_msg(f"  {len(allocation)} allocation(s)")
        overflows = [v for v in allocation.values() if "OVERFLOW" in str(v)]
        if overflows:
            self._log_msg(f"  ⚠ {len(overflows)} overflow(s) — check special room capacity")

        # Generate documents
        self._log_msg("\nGenerating documents …")
        st    = make_styles()
        empty = pd.DataFrame()
        sess  = sessions if not sessions.empty else empty
        actv  = active   if not active.empty   else empty

        tasks = []
        if self._opt_cards.get():
            tasks.append(("Candidate Cards",       gen_candidate_cards,
                          (candidates, out_dir, st)))
        if self._opt_general.get():
            tasks.append(("General Timetable",     gen_general_timetable,
                          (actv, out_dir, st, school)))
        if self._opt_indiv.get():
            tasks.append(("Individual Timetables", gen_individual_timetables,
                          (candidates, sess, allocation, out_dir, st)))
        if self._opt_rooming.get():
            tasks.append(("Rooming List",          gen_rooming_list,
                          (candidates, sess, allocation, out_dir, st)))
        if self._opt_signing.get():
            tasks.append(("Signing Sheets",        gen_signing_sheets,
                          (candidates, sess, allocation, out_dir, st)))

        for label, func, args in tasks:
            try:
                out = func(*args)
                self._log_msg(f"  ✅ {label} → {os.path.basename(out)}")
            except Exception as e:
                self._log_msg(f"  ❌ {label} FAILED: {e}")
                self._log_msg(traceback.format_exc())

        self._log_msg("\n" + "─" * 64)
        self._log_msg("✅ DONE")
        messagebox.showinfo("Done", f"Files saved to:\n{out_dir}")


# ═══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    app = App()
    app.mainloop()
