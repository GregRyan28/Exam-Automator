"""
Exam Automator v4
=================
Generates from an Excel data file + exam-board PDF timetables:

  01_Candidate_Cards.pdf        – 4-up landscape, name header, photo box, AA highlighted
  02_General_Timetable.pdf      – All exams sat in school, date-ordered, grouped by board
  03_Individual_Timetables.pdf  – One page per candidate, date-ordered, room shown
  04_Rooming_List.pdf           – Per-exam, grouped by room, AA shown, summary box
  05_Signing_Sheets.pdf         – Per-exam per room, seat/entry/name/AA/signature columns

KEY FIXES vs v3:
  - Candidate subjects are in Subjects + Unnamed: 5/6/7 columns → read ALL
  - Board sheet uses MATH/PSYC/ALEVEL; candidates use MATHS/PSYCH/A-Level → normalise both ways
  - Subjects NOT in board sheet (HIST, ECON, LATIN, PE, PSYCH …) → accept from any board
  - "Reader"/"Scribe" that leaked into subject columns → filtered out
  - Cards now fill the page properly (full landscape, 2×2 grid, big name header)
  - Rooming/signing sheets now correctly key on (str(exam_code), entry_number)
  - Individual timetable room lookup fixed
"""

import customtkinter as ctk
import pandas as pd
import pdfplumber
import re
import os
from datetime import datetime
from tkinter import filedialog, messagebox
from collections import defaultdict

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                Paragraph, Spacer, PageBreak, HRFlowable)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# ─────────────────────────────────────────────────────────────────────────────
# COLOURS
# ─────────────────────────────────────────────────────────────────────────────
NAVY  = colors.HexColor("#0d2b55")
GOLD  = colors.HexColor("#c8a951")
LGREY = colors.HexColor("#f2f4f7")
MGREY = colors.HexColor("#c0c5ce")
WHITE = colors.white
RED   = colors.HexColor("#b03030")
AMBER = colors.HexColor("#fff3cd")

# ─────────────────────────────────────────────────────────────────────────────
# SUBJECT NORMALISATION
# Maps whatever appears in PDFs / board sheet → the tokens used in Candidate_List
# ─────────────────────────────────────────────────────────────────────────────
_SUB_MAP = {
    # long-form → short
    "MATHEMATICS":            "MATHS",
    "MATH":                   "MATHS",
    "ENGLISH LANGUAGE":       "ENG",
    "ENGLISH LITERATURE":     "ENG",
    "ENGLISH":                "ENG",
    "PHYSICS":                "PHYS",
    "CHEMISTRY":              "CHEM",
    "BIOLOGY":                "BIOL",
    "GEOGRAPHY":              "GEOG",
    "HISTORY":                "HIST",
    "COMPUTER SCIENCE":       "COMP",
    "COMPUTING":              "COMP",
    "PSYCHOLOGY":             "PSYCH",
    "PSYC":                   "PSYCH",   # board sheet abbreviation
    "ECONOMICS":              "ECON",
    "ECON":                   "ECON",
    "LATIN":                  "LATIN",
    "CHINESE":                "CHIN",
    "FRENCH":                 "FREN",
    "GERMAN":                 "GERM",
    "SPANISH":                "SPAN",
    "DESIGN AND TECHNOLOGY":  "DT",
    "DESIGN & TECHNOLOGY":    "DT",
    "CLASSICAL CIVILISATION": "CLASSCIV",
    "COMBINED SCIENCE":       "COMBSCI",
    "PHYSICAL EDUCATION":     "PE",
    "FURTHER MATHEMATICS":    "FURM",
    "FURTHER MATH":           "FURM",
    "FURM":                   "FURM",
    # things that sometimes bleed into subject columns from spreadsheet notes
    "READER":                 "",
    "SCRIBE":                 "",
    "EXTRA TIME":             "",
    "EXTRA":                  "",
}

# Anything whose normalised value starts with one of these is NOT a subject
_NOT_SUBJECT = {"READER", "SCRIBE", "EXTRA", "TIME", "LAPTOP", "SEPARATE"}

_BOARD_MAP = {
    "AQA": "AQA",
    "EDEXCEL": "EDEXCEL",
    "PEARSON EDEXCEL": "EDEXCEL",
    "PEARSON": "EDEXCEL",
    "OCR": "OCR",
    "WJEC": "WJEC",
    "EDUQAS": "WJEC",
    "CCEA": "CCEA",
    "CAMBRIDGE": "CAIE",
    "CAIE": "CAIE",
}


def _norm_sub(raw):
    """Normalise a subject string to the candidate-list token (MATHS, ENG, …)."""
    if not raw:
        return ""
    s = str(raw).strip().upper()
    # Strip paper/component suffixes
    s = re.sub(r"\s*(PAPER|UNIT|COMPONENT|FOUNDATION|HIGHER|TIER|GCSE|A.LEVEL)\s*\d*.*$",
               "", s, flags=re.IGNORECASE).strip()
    result = _SUB_MAP.get(s, s)
    if not result:
        return ""
    # Reject if it looks like an AA note
    for bad in _NOT_SUBJECT:
        if result.upper().startswith(bad):
            return ""
    return result


def _norm_level(raw):
    """Return 'GCSE' or 'ALEVEL' from whatever the spreadsheet says."""
    s = str(raw).strip().upper().replace("-", "").replace(" ", "")
    if "GCSE" in s:
        return "GCSE"
    if "ALEVEL" in s or "LEVEL" in s:
        return "ALEVEL"
    return s


def _norm_board(raw):
    s = str(raw).strip().upper()
    return _BOARD_MAP.get(s, s)


def _clean(val):
    if val is None:
        return ""
    if isinstance(val, float) and pd.isna(val):
        return ""
    return str(val).strip()


def _parse_date(raw):
    s = _clean(raw)
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %B %Y",
                "%d %b %Y", "%A %d %B %Y", "%A %d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    m = re.search(r"(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{4})", s)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))).date()
        except ValueError:
            pass
    return None


def _is_x(val):
    return _clean(val).upper() == "X"


# ─────────────────────────────────────────────────────────────────────────────
# ACCESS ARRANGEMENTS
# ─────────────────────────────────────────────────────────────────────────────

def _aa_summary(con):
    """con is a dict of one concessions row.  Returns human string or 'None'."""
    parts = []
    if _is_x(con.get("Extra_50")):
        parts.append("50% Extra Time")
    elif _is_x(con.get("Extra_25")):
        parts.append("25% Extra Time")
    if _is_x(con.get("Reader")):
        parts.append("Reader")
    if _is_x(con.get("Scribe")):
        parts.append("Scribe")
    if _is_x(con.get("Laptop")):
        parts.append("Laptop")
    if _is_x(con.get("Separate_Room")):
        parts.append("Separate Room")
    if _is_x(con.get("Extra_Time_Other")):
        note = _clean(con.get("Other_Notes"))
        parts.append(f"Extra Time (other{': ' + note if note else ''})")
    elif _clean(con.get("Other_Notes")):
        parts.append(_clean(con.get("Other_Notes")))
    return ", ".join(parts) if parts else "None"


# ─────────────────────────────────────────────────────────────────────────────
# ROOM ALLOCATOR
# ─────────────────────────────────────────────────────────────────────────────

class RoomAllocator:
    def __init__(self, rooms_df):
        self.rooms = {}
        for _, r in rooms_df.iterrows():
            name = _clean(r["Room_Name"])
            self.rooms[name] = {
                "cap":        int(r["Capacity"]) if pd.notna(r.get("Capacity")) else 999,
                "sep":        _is_x(r.get("Separate_Room")),
                "has_laptop": _is_x(r.get("Laptop")),
            }
        self._used = defaultdict(lambda: defaultdict(int))  # code → room → count

    def _free(self, code, room):
        info = self.rooms.get(room, {"cap": 0})
        return info["cap"] - self._used[code][room]

    def _take(self, code, room):
        self._used[code][room] += 1
        return room

    def assign(self, code, con):
        needs_sep    = _is_x(con.get("Reader")) or _is_x(con.get("Scribe")) or _is_x(con.get("Separate_Room"))
        needs_laptop = _is_x(con.get("Laptop"))
        extra_time   = _is_x(con.get("Extra_25")) or _is_x(con.get("Extra_50"))

        if needs_sep:
            # Preferred: small separate rooms
            for name in ("G21", "G23", "G22"):
                if name in self.rooms and self._free(code, name) > 0:
                    return self._take(code, name)
            # Fallback: anywhere separate
            for name, info in self.rooms.items():
                if info["sep"] and self._free(code, name) > 0:
                    return self._take(code, name)

        if needs_laptop:
            for name in ("T11",):
                if name in self.rooms and self._free(code, name) > 0:
                    return self._take(code, name)

        if extra_time:
            if "SHXT" in self.rooms and self._free(code, "SHXT") > 0:
                return self._take(code, "SHXT")

        # Default main hall
        for name in ("SH", "SHXT"):
            if name in self.rooms and self._free(code, name) > 0:
                return self._take(code, name)

        # Overflow: anything left
        for name in self.rooms:
            if self._free(code, name) > 0:
                return self._take(code, name)

        return "OVERFLOW"


# ─────────────────────────────────────────────────────────────────────────────
# PDF PARSER
# ─────────────────────────────────────────────────────────────────────────────

def parse_board_pdf(pdf_path):
    """
    Parse an exam-board timetable PDF.
    Returns list of dicts: exam_code, subject_raw, subject_norm,
    date, date_raw, start_time, duration_mins, board_norm, source_pdf.
    """
    exams = []
    # Guess board from filename
    fn = os.path.basename(pdf_path).upper()
    board_from_file = next((v for k, v in _BOARD_MAP.items() if k in fn), "")

    date_re = re.compile(
        r"\b(\d{1,2}[/\-.]\d{1,2}[/\-.]\d{4}|\d{1,2}\s+\w+\s+\d{4})\b",
        re.IGNORECASE)
    time_re = re.compile(r"\b(\d{1,2}:\d{2})\b")
    dur_re  = re.compile(r"\b(\d+)\s*(hr|hour|min|minute)", re.IGNORECASE)
    code_re = re.compile(r"\b([A-Z][A-Z0-9]{3,11})\b")

    with pdfplumber.open(pdf_path) as pdf:
        current_board = board_from_file
        current_date  = None

        for page in pdf.pages:
            tables = page.extract_tables()
            parsed_any_table = False

            for table in tables:
                if not table or len(table) < 2:
                    continue

                # Identify header row
                hdr = [_clean(c).upper() for c in (table[0] or [])]
                ci = lambda *keys: next(
                    (i for i, h in enumerate(hdr) if any(k in h for k in keys)), None)
                col_code  = ci("CODE", "SYLLABUS", "UNIT")
                col_subj  = ci("SUBJECT", "TITLE", "COMPONENT", "NAME")
                col_date  = ci("DATE")
                col_time  = ci("TIME", "START")
                col_dur   = ci("DUR", "LENGTH", "HOURS", "MINS")
                col_board = ci("BOARD", "AWARDING", "ORG")

                for row in table[1:]:
                    if not row or all(not _clean(c) for c in row):
                        continue
                    cells = [_clean(c) for c in row]
                    text  = " ".join(cells)

                    code = cells[col_code] if col_code is not None and col_code < len(cells) else ""
                    if not code:
                        cm = code_re.search(text)
                        code = cm.group(1) if cm else ""

                    subj_raw = cells[col_subj] if col_subj is not None and col_subj < len(cells) else text

                    dr = date_re.search(
                        cells[col_date] if col_date is not None and col_date < len(cells) else text)
                    date_raw = dr.group(0) if dr else ""
                    date_obj = _parse_date(date_raw) or current_date

                    tr = time_re.search(
                        cells[col_time] if col_time is not None and col_time < len(cells) else text)
                    start_time = tr.group(0) if tr else "09:00"

                    dur_src = cells[col_dur] if col_dur is not None and col_dur < len(cells) else text
                    dm = dur_re.search(dur_src)
                    if dm:
                        n, unit = int(dm.group(1)), dm.group(2).lower()
                        duration = n * 60 if "hr" in unit or "hour" in unit else n
                    else:
                        duration = 90

                    board_raw = cells[col_board] if col_board is not None and col_board < len(cells) else current_board
                    board_norm = _norm_board(board_raw) if board_raw else current_board

                    sn = _norm_sub(subj_raw)
                    if not sn and not code:
                        continue

                    parsed_any_table = True
                    exams.append({
                        "exam_code":    code,
                        "subject_raw":  subj_raw,
                        "subject_norm": sn,
                        "date":         date_obj,
                        "date_raw":     date_raw,
                        "start_time":   start_time,
                        "duration_mins":duration,
                        "board_norm":   board_norm,
                        "source_pdf":   os.path.basename(pdf_path),
                    })

            # Fallback: raw text
            if not parsed_any_table:
                text = page.extract_text() or ""
                for line in text.splitlines():
                    line = line.strip()
                    if not line:
                        continue
                    for b, bn in _BOARD_MAP.items():
                        if b in line.upper():
                            current_board = bn
                    dm = date_re.search(line)
                    if dm and len(line) < 70:
                        current_date = _parse_date(dm.group(0))
                        continue
                    cm = code_re.search(line)
                    if not cm:
                        continue
                    code = cm.group(1)
                    dr = date_re.search(line)
                    date_raw = dr.group(0) if dr else ""
                    tr = time_re.search(line)
                    start_time = tr.group(0) if tr else "09:00"
                    dur_m = dur_re.search(line)
                    if dur_m:
                        n, unit = int(dur_m.group(1)), dur_m.group(2).lower()
                        duration = n * 60 if "hr" in unit or "hour" in unit else n
                    else:
                        duration = 90
                    sn = _norm_sub(line)
                    exams.append({
                        "exam_code":    code,
                        "subject_raw":  line,
                        "subject_norm": sn,
                        "date":         _parse_date(date_raw) or current_date,
                        "date_raw":     date_raw,
                        "start_time":   start_time,
                        "duration_mins":duration,
                        "board_norm":   current_board,
                        "source_pdf":   os.path.basename(pdf_path),
                    })

    return exams


# ─────────────────────────────────────────────────────────────────────────────
# REPORTLAB STYLE HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _make_styles():
    def ps(name, **kw):
        return ParagraphStyle(name, **kw)
    return {
        "doc_title":  ps("DocTitle",  fontName="Helvetica-Bold", fontSize=20, textColor=NAVY,
                         spaceAfter=3),
        "doc_sub":    ps("DocSub",    fontName="Helvetica", fontSize=9,
                         textColor=colors.HexColor("#555555"), spaceAfter=6),
        "section":    ps("Section",   fontName="Helvetica-Bold", fontSize=11,
                         textColor=NAVY, spaceBefore=8, spaceAfter=3),
        "normal":     ps("Normal9",   fontName="Helvetica", fontSize=9, leading=12),
        "small":      ps("Small7",    fontName="Helvetica", fontSize=7, leading=9,
                         textColor=colors.HexColor("#444444")),
        "red_bold":   ps("RedBold",   fontName="Helvetica-Bold", fontSize=9, textColor=RED),
        "centre":     ps("Centre9",   fontName="Helvetica", fontSize=8,
                         alignment=TA_CENTER, leading=10),
        # Card-specific
        "card_name":  ps("CardName",  fontName="Helvetica-Bold", fontSize=16,
                         textColor=WHITE, leading=20),
        "card_entry": ps("CardEntry", fontName="Helvetica-Bold", fontSize=10,
                         textColor=NAVY, leading=14),
        "card_body":  ps("CardBody",  fontName="Helvetica", fontSize=9, leading=13),
        "card_aa":    ps("CardAA",    fontName="Helvetica-Bold", fontSize=10,
                         textColor=RED, leading=14),
    }


def _hdr_style(n_data_rows=1):
    """TableStyle: navy header, alternating grey rows, grid."""
    return TableStyle([
        ("BACKGROUND",    (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR",     (0, 0), (-1, 0), WHITE),
        ("FONTNAME",      (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0), (-1, 0), 8),
        ("FONTNAME",      (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE",      (0, 1), (-1, -1), 8),
        ("ROWBACKGROUNDS",(0, 1), (-1, -1), [WHITE, LGREY]),
        ("GRID",          (0, 0), (-1, -1), 0.35, MGREY),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING",    (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING",   (0, 0), (-1, -1), 5),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 5),
    ])


def _page_hdr(st, title, subtitle=""):
    items = [Paragraph(title, st["doc_title"])]
    if subtitle:
        items.append(Paragraph(subtitle, st["doc_sub"]))
    items.append(HRFlowable(width="100%", thickness=2, color=GOLD, spaceAfter=6))
    return items


def _sort_date(d):
    """Return a sortable value from a date object or None."""
    if d and not (isinstance(d, float) and pd.isna(d)):
        return d
    return datetime(2099, 12, 31).date()


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT 01 – CANDIDATE CARDS  (4-up landscape A4)
# ─────────────────────────────────────────────────────────────────────────────

def gen_candidate_cards(df, out_dir, st):
    path = os.path.join(out_dir, "01_Candidate_Cards.pdf")

    # Landscape A4: 297 × 210 mm  →  usable with 8mm margins = 281 × 194 mm
    # 2 cols × 2 rows:  each card ~138 × 95 mm (leaving 5mm gutters)
    PAGE_W = 297 * mm
    PAGE_H = 210 * mm
    MARG   = 8  * mm
    GUTTER = 5  * mm
    CARD_W = (PAGE_W - 2 * MARG - GUTTER) / 2        # ≈ 138 mm
    CARD_H = (PAGE_H - 2 * MARG - GUTTER) / 2        # ≈ 94.5 mm
    PHOTO  = 36 * mm                                  # square photo placeholder
    TEXT_W = CARD_W - PHOTO - 4 * mm

    doc = SimpleDocTemplate(
        path, pagesize=landscape(A4),
        leftMargin=MARG, rightMargin=MARG,
        topMargin=MARG, bottomMargin=MARG)

    sorted_df = df.sort_values(["Last_Name", "First_Name"]).reset_index(drop=True)
    story = []

    def build_card(cand):
        aa   = cand.get("AA_Summary", "None")
        has_aa = (aa != "None")

        # ── Name banner (full-width navy strip) ──────────────────────────
        name_tbl = Table(
            [[Paragraph(f"{cand['First_Name']} {cand['Last_Name']}", st["card_name"])]],
            colWidths=[CARD_W - 2])
        name_tbl.setStyle(TableStyle([
            ("BACKGROUND",    (0,0), (-1,-1), NAVY),
            ("LEFTPADDING",   (0,0), (-1,-1), 7),
            ("RIGHTPADDING",  (0,0), (-1,-1), 5),
            ("TOPPADDING",    (0,0), (-1,-1), 6),
            ("BOTTOMPADDING", (0,0), (-1,-1), 6),
        ]))

        # ── Left: info ────────────────────────────────────────────────────
        info = [
            [Paragraph(
                f"<b>Entry:</b> {cand['Display_Entry']}&nbsp;&nbsp;&nbsp;"
                f"<b>Level:</b> {cand.get('Level','')}",
                st["card_entry"])],
            [Paragraph(
                f"<b>Subjects:</b> {cand.get('All_Subjects_Display','')}",
                st["card_body"])],
            [Paragraph("<b>Access Arrangements:</b>", st["card_body"])],
            [Paragraph(aa, st["card_aa"] if has_aa else st["card_body"])],
        ]
        info_tbl = Table(info, colWidths=[TEXT_W])
        aa_bg = AMBER if has_aa else LGREY
        info_tbl.setStyle(TableStyle([
            ("VALIGN",        (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING",   (0,0), (-1,-1), 0),
            ("RIGHTPADDING",  (0,0), (-1,-1), 2),
            ("TOPPADDING",    (0,0), (-1,-1), 2),
            ("BOTTOMPADDING", (0,0), (-1,-1), 2),
            ("BACKGROUND",    (0,2), (-1,-1), aa_bg),
        ]))

        # ── Right: photo box ──────────────────────────────────────────────
        photo_tbl = Table(
            [[Paragraph("PHOTO", st["centre"])]],
            colWidths=[PHOTO - 4], rowHeights=[PHOTO - 4])
        photo_tbl.setStyle(TableStyle([
            ("BOX",    (0,0), (-1,-1), 0.7, MGREY),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("ALIGN",  (0,0), (-1,-1), "CENTER"),
            ("TEXTCOLOR", (0,0), (-1,-1), MGREY),
        ]))

        body_tbl = Table([[info_tbl, photo_tbl]], colWidths=[TEXT_W, PHOTO])
        body_tbl.setStyle(TableStyle([
            ("VALIGN",        (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING",   (0,0), (-1,-1), 0),
            ("RIGHTPADDING",  (0,0), (-1,-1), 0),
            ("TOPPADDING",    (0,0), (-1,-1), 0),
            ("BOTTOMPADDING", (0,0), (-1,-1), 0),
        ]))

        # ── Outer card ────────────────────────────────────────────────────
        card_inner = Table([[name_tbl], [body_tbl]], colWidths=[CARD_W - 2])
        card_inner.setStyle(TableStyle([
            ("BOX",           (0,0), (-1,-1), 1.8, NAVY),
            ("BACKGROUND",    (0,1), (-1,-1), LGREY),
            ("LEFTPADDING",   (0,1), (-1,-1), 6),
            ("RIGHTPADDING",  (0,1), (-1,-1), 4),
            ("TOPPADDING",    (0,1), (-1,-1), 5),
            ("BOTTOMPADDING", (0,1), (-1,-1), 4),
            ("LEFTPADDING",   (0,0), (-1,0), 0),
            ("RIGHTPADDING",  (0,0), (-1,0), 0),
            ("TOPPADDING",    (0,0), (-1,0), 0),
            ("BOTTOMPADDING", (0,0), (-1,0), 0),
        ]))

        wrapper = Table([[card_inner]], colWidths=[CARD_W], rowHeights=[CARD_H])
        wrapper.setStyle(TableStyle([
            ("VALIGN",        (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING",   (0,0), (-1,-1), 1),
            ("RIGHTPADDING",  (0,0), (-1,-1), 1),
            ("TOPPADDING",    (0,0), (-1,-1), 1),
            ("BOTTOMPADDING", (0,0), (-1,-1), 1),
        ]))
        return wrapper

    for page_start in range(0, len(sorted_df), 4):
        if page_start > 0:
            story.append(PageBreak())
        page_c = sorted_df.iloc[page_start: page_start + 4]
        rows = []
        for ri in range(0, 4, 2):
            pair = []
            for ci in range(2):
                idx = ri + ci
                if idx < len(page_c):
                    pair.append(build_card(page_c.iloc[idx]))
                else:
                    pair.append("")
            rows.append(pair)

        grid = Table(rows, colWidths=[CARD_W, CARD_W], rowHeights=[CARD_H, CARD_H])
        grid.setStyle(TableStyle([
            ("VALIGN",        (0,0), (-1,-1), "TOP"),
            ("LEFTPADDING",   (0,0), (-1,-1), GUTTER / 2),
            ("RIGHTPADDING",  (0,0), (-1,-1), GUTTER / 2),
            ("TOPPADDING",    (0,0), (-1,-1), GUTTER / 2),
            ("BOTTOMPADDING", (0,0), (-1,-1), GUTTER / 2),
        ]))
        story.append(grid)

    doc.build(story)
    return path


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT 02 – GENERAL TIMETABLE
# ─────────────────────────────────────────────────────────────────────────────

def gen_general_timetable(exams_df, out_dir, st, school=""):
    path = os.path.join(out_dir, "02_General_Timetable.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4,
                             leftMargin=20*mm, rightMargin=20*mm,
                             topMargin=20*mm, bottomMargin=20*mm)
    story = _page_hdr(
        st, "General Examination Timetable",
        f"{school + '   —   ' if school else ''}Active Exams Only   —   "
        f"Generated {datetime.now().strftime('%d %B %Y')}")

    if exams_df.empty:
        story.append(Paragraph("No active exams found. Please select exam-board PDF timetables.", st["normal"]))
        doc.build(story)
        return path

    df = exams_df.copy()
    df["_sd"] = df["date"].apply(_sort_date)
    df = df.sort_values(["board_norm", "_sd", "start_time"]).reset_index(drop=True)

    for board, grp in df.groupby("board_norm", sort=True):
        story.append(Paragraph(f"Awarding Organisation: {board}", st["section"]))
        rows = [["Date", "Day", "Start", "Duration", "Code", "Subject / Component", "Candidates"]]
        for _, ex in grp.iterrows():
            d   = ex["date"]
            dur = int(ex.get("duration_mins") or 0)
            rows.append([
                d.strftime("%d/%m/%Y") if d else _clean(ex.get("date_raw", "TBC")),
                d.strftime("%A")        if d else "",
                _clean(ex.get("start_time", "—")),
                f"{dur//60}h {dur%60:02d}m" if dur else "—",
                _clean(ex.get("exam_code", "")),
                _clean(ex.get("subject_raw") or ex.get("subject_norm", "")),
                str(ex.get("candidate_count", "")),
            ])

        tbl = Table(rows, colWidths=[22*mm, 20*mm, 13*mm, 17*mm, 22*mm, 58*mm, 18*mm],
                    repeatRows=1)
        tbl.setStyle(_hdr_style())
        story.append(tbl)
        story.append(Spacer(1, 5))

    doc.build(story)
    return path


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT 03 – INDIVIDUAL TIMETABLES
# ─────────────────────────────────────────────────────────────────────────────

def gen_individual_timetables(df, exams_df, allocation, out_dir, st):
    path = os.path.join(out_dir, "03_Individual_Timetables.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4,
                             leftMargin=20*mm, rightMargin=20*mm,
                             topMargin=20*mm, bottomMargin=20*mm)
    story = []
    first = True

    sorted_df = df.sort_values(["Last_Name", "First_Name"]).reset_index(drop=True)

    for _, cand in sorted_df.iterrows():
        if not first:
            story.append(PageBreak())
        first = False

        story += _page_hdr(
            st,
            f"{cand['First_Name']} {cand['Last_Name']}",
            f"Entry: {cand['Display_Entry']}   |   Level: {cand.get('Level','')}   |   "
            f"Subjects: {cand.get('All_Subjects_Display','')}")

        aa = cand.get("AA_Summary", "None")
        if aa != "None":
            story.append(Paragraph(f"Access Arrangements: {aa}", st["red_bold"]))
            story.append(Spacer(1, 4))

        cand_subs = set(s.strip() for s in str(cand.get("All_Subjects","")).split(",") if s.strip())
        cand_bsm  = cand.get("Board_Subject_Map", {})  # {subj: board}

        def cand_sits(ex_row):
            sn = _clean(ex_row.get("subject_norm",""))
            if sn not in cand_subs:
                return False
            # Board filter only if we know the board for that subject
            expected = cand_bsm.get(sn,"")
            actual   = _clean(ex_row.get("board_norm",""))
            if expected and actual and expected != actual:
                return False
            return True

        my_exams = exams_df[exams_df.apply(cand_sits, axis=1)].copy()
        if my_exams.empty:
            story.append(Paragraph("No matched exams found.", st["normal"]))
            continue

        my_exams["_sd"] = my_exams["date"].apply(_sort_date)
        my_exams = my_exams.sort_values(["_sd", "start_time"]).reset_index(drop=True)

        rows = [["Date", "Day", "Start", "Duration", "Code", "Subject / Component", "Room"]]
        for _, ex in my_exams.iterrows():
            d   = ex["date"]
            dur = int(ex.get("duration_mins") or 0)
            key = (str(_clean(ex.get("exam_code",""))), cand["Entry_Number"])
            room = allocation.get(key, "TBC")
            rows.append([
                d.strftime("%d/%m/%Y") if d else _clean(ex.get("date_raw","TBC")),
                d.strftime("%A")        if d else "",
                _clean(ex.get("start_time","—")),
                f"{dur//60}h {dur%60:02d}m" if dur else "—",
                _clean(ex.get("exam_code","")),
                _clean(ex.get("subject_raw") or ex.get("subject_norm","")),
                room,
            ])

        tbl = Table(rows, colWidths=[22*mm, 20*mm, 13*mm, 17*mm, 22*mm, 60*mm, 16*mm],
                    repeatRows=1)
        tbl.setStyle(_hdr_style())
        story.append(tbl)

    doc.build(story)
    return path


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT 04 – ROOMING LIST
# ─────────────────────────────────────────────────────────────────────────────

def gen_rooming_list(df, allocation, exams_df, out_dir, st):
    path = os.path.join(out_dir, "04_Rooming_List.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4,
                             leftMargin=20*mm, rightMargin=20*mm,
                             topMargin=20*mm, bottomMargin=20*mm)
    story = []
    first = True

    # Build a lookup  entry_number → cand row (dict)
    cand_lookup = {row["Entry_Number"]: row for _, row in df.iterrows()}

    # Sort exams by date
    exams = exams_df.copy()
    exams["_sd"] = exams["date"].apply(_sort_date)
    exams = exams.sort_values(["_sd", "start_time"]).reset_index(drop=True)

    for _, ex in exams.iterrows():
        code = str(_clean(ex.get("exam_code","")))
        d    = ex["date"]
        dur  = int(ex.get("duration_mins") or 0)

        # Collect all (entry_number, room) for this exam
        exam_allocs = [(entry, room)
                       for (ec, entry), room in allocation.items()
                       if ec == code]
        if not exam_allocs:
            continue

        if not first:
            story.append(PageBreak())
        first = False

        story += _page_hdr(
            st,
            _clean(ex.get("subject_raw") or ex.get("subject_norm", code)),
            f"Code: {code}   |   "
            f"Date: {d.strftime('%A %d %B %Y') if d else _clean(ex.get('date_raw','TBC'))}   |   "
            f"Start: {_clean(ex.get('start_time','—'))}   |   "
            f"Duration: {f'{dur//60}h {dur%60:02d}m' if dur else '—'}   |   "
            f"Board: {_clean(ex.get('board_norm','—'))}")

        # Group by room
        by_room = defaultdict(list)
        for entry, room in exam_allocs:
            by_room[room].append(entry)

        room_totals = {}
        for room_name in sorted(by_room):
            entries   = sorted(by_room[room_name])
            candidates = [cand_lookup[e] for e in entries if e in cand_lookup]
            room_totals[room_name] = len(candidates)

            story.append(Paragraph(
                f"Room: {room_name}   ({len(candidates)} candidate{'s' if len(candidates)!=1 else ''})",
                st["section"]))

            rows = [["Entry No.", "Candidate Name", "Level", "Access Arrangements"]]
            for c in candidates:
                aa = c.get("AA_Summary","None")
                rows.append([
                    _clean(c.get("Display_Entry","")),
                    f"{_clean(c.get('First_Name',''))} {_clean(c.get('Last_Name',''))}",
                    _clean(c.get("Level","")),
                    aa if aa != "None" else "",
                ])

            sty = _hdr_style()
            for ri, row in enumerate(rows[1:], 1):
                if row[3]:
                    sty.add("TEXTCOLOR", (3,ri),(3,ri), RED)
                    sty.add("FONTNAME",  (3,ri),(3,ri), "Helvetica-Bold")

            tbl = Table(rows, colWidths=[22*mm, 52*mm, 18*mm, 78*mm], repeatRows=1)
            tbl.setStyle(sty)
            story.append(tbl)
            story.append(Spacer(1, 4))

        # Summary
        story.append(Paragraph("Room Summary", st["section"]))
        sum_rows = [["Room", "Candidates"]]
        total = 0
        for r in sorted(room_totals):
            sum_rows.append([r, str(room_totals[r])])
            total += room_totals[r]
        sum_rows.append(["TOTAL", str(total)])
        sum_tbl = Table(sum_rows, colWidths=[30*mm, 30*mm])
        ss = _hdr_style()
        ss.add("BACKGROUND", (0, len(sum_rows)-1), (-1,-1), GOLD)
        ss.add("FONTNAME",   (0, len(sum_rows)-1), (-1,-1), "Helvetica-Bold")
        ss.add("TEXTCOLOR",  (0, len(sum_rows)-1), (-1,-1), NAVY)
        sum_tbl.setStyle(ss)
        story.append(sum_tbl)

    doc.build(story)
    return path


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT 05 – SIGNING SHEETS
# ─────────────────────────────────────────────────────────────────────────────

def gen_signing_sheets(df, allocation, exams_df, out_dir, st):
    path = os.path.join(out_dir, "05_Signing_Sheets.pdf")
    doc  = SimpleDocTemplate(path, pagesize=A4,
                             leftMargin=15*mm, rightMargin=15*mm,
                             topMargin=15*mm, bottomMargin=15*mm)
    story = []
    first = True

    cand_lookup = {row["Entry_Number"]: row for _, row in df.iterrows()}

    exams = exams_df.copy()
    exams["_sd"] = exams["date"].apply(_sort_date)
    exams = exams.sort_values(["_sd", "start_time"]).reset_index(drop=True)

    for _, ex in exams.iterrows():
        code = str(_clean(ex.get("exam_code","")))
        d    = ex["date"]
        dur  = int(ex.get("duration_mins") or 0)

        exam_allocs = [(entry, room)
                       for (ec, entry), room in allocation.items()
                       if ec == code]
        if not exam_allocs:
            continue

        # Group by room
        by_room = defaultdict(list)
        for entry, room in exam_allocs:
            by_room[room].append(entry)

        for room_name in sorted(by_room):
            entries    = sorted(by_room[room_name])
            candidates = [cand_lookup[e] for e in entries if e in cand_lookup]
            if not candidates:
                continue

            if not first:
                story.append(PageBreak())
            first = False

            story += _page_hdr(
                st,
                f"Signing Sheet — {_clean(ex.get('subject_raw') or ex.get('subject_norm', code))}",
                f"Code: {code}   |   Room: {room_name}   |   "
                f"Date: {d.strftime('%A %d %B %Y') if d else _clean(ex.get('date_raw','TBC'))}   |   "
                f"Start: {_clean(ex.get('start_time','—'))}   |   "
                f"Duration: {f'{dur//60}h {dur%60:02d}m' if dur else '—'}")

            rows = [["Seat", "Entry No.", "Candidate Name", "Access Arrangements",
                     "Inv. Check ✓", "Signature"]]
            for seat, c in enumerate(candidates, 1):
                aa = c.get("AA_Summary","None")
                rows.append([
                    str(seat),
                    _clean(c.get("Display_Entry","")),
                    f"{_clean(c.get('First_Name',''))} {_clean(c.get('Last_Name',''))}",
                    aa if aa != "None" else "",
                    "",
                    "",
                ])

            row_h = [7*mm] + [11*mm] * (len(rows) - 1)
            sty = _hdr_style()
            for ri, row in enumerate(rows[1:], 1):
                if row[3]:
                    sty.add("TEXTCOLOR", (3,ri),(3,ri), RED)
                    sty.add("FONTNAME",  (3,ri),(3,ri), "Helvetica-Bold")
            sty.add("LINEAFTER", (4,0),(4,-1), 1.5, NAVY)

            tbl = Table(rows,
                        colWidths=[11*mm, 20*mm, 52*mm, 50*mm, 21*mm, 26*mm],
                        rowHeights=row_h, repeatRows=1)
            tbl.setStyle(sty)
            story.append(tbl)
            story.append(Spacer(1, 6))
            story.append(Paragraph(
                f"Total: <b>{len(candidates)}</b>   |   "
                f"Invigilator: ___________________________   |   "
                f"Start: _______   End: _______",
                st["small"]))

    doc.build(story)
    return path


# ─────────────────────────────────────────────────────────────────────────────
# CANDIDATE ENRICHMENT  (reads Excel, merges concessions, builds board map)
# ─────────────────────────────────────────────────────────────────────────────

def build_candidates(candidates_df, concessions_df, board_map):
    """
    Returns a DataFrame with columns:
    Entry_Number, First_Name, Last_Name, Level, Display_Entry,
    All_Subjects (comma-sep normalised codes),
    All_Subjects_Display (comma-sep for printing),
    Board_Subject_Map {subj_code: board},
    AA_Summary
    """
    # All columns that might contain a subject
    META = {"Entry_Number", "First_Name", "Last_Name", "Level"}
    sub_cols = [c for c in candidates_df.columns if c not in META]

    con_idx = concessions_df.set_index("Entry_Number").to_dict("index") \
              if not concessions_df.empty else {}

    rows = []
    for _, raw in candidates_df.iterrows():
        entry = raw["Entry_Number"]
        level_raw  = _clean(raw.get("Level",""))
        level_norm = _norm_level(level_raw)   # GCSE or ALEVEL

        # Collect subject codes, filtering out AA notes that leaked in
        subs = []
        seen = set()
        for col in sub_cols:
            s = _norm_sub(_clean(raw.get(col,"")))
            if s and s not in seen:
                subs.append(s)
                seen.add(s)

        # Board map: subj → board (only where we have a mapping)
        bsm = {}
        for s in subs:
            b = board_map.get(level_norm, {}).get(s, "")
            if b:
                bsm[s] = b

        # Display entry number (GCSE prefixed with 0)
        if level_raw.upper() == "GCSE":
            disp = f"0{entry}" if not str(entry).startswith("0") else str(entry)
        else:
            disp = str(entry)

        con = con_idx.get(entry, {})
        aa  = _aa_summary(con) if con else "None"

        rows.append({
            "Entry_Number":        entry,
            "First_Name":          _clean(raw.get("First_Name","")),
            "Last_Name":           _clean(raw.get("Last_Name","")),
            "Level":               level_raw,
            "All_Subjects":        ",".join(subs),
            "All_Subjects_Display":  ", ".join(subs),
            "Board_Subject_Map":   bsm,
            "Display_Entry":       disp,
            "AA_Summary":          aa,
        })

    return pd.DataFrame(rows)


def build_board_map(boards_df):
    """
    Returns dict:  level_norm → { subject_norm: board_norm }
    e.g. "GCSE" → {"MATHS": "AQA", "ENG": "EDEXCEL", …}

    Handles the fact that the board sheet uses MATH/PSYC
    while candidates use MATHS/PSYCH — _norm_sub covers that.
    """
    bm = defaultdict(dict)
    if boards_df.empty:
        return bm
    for _, row in boards_df.iterrows():
        level = _norm_level(_clean(row.get("Level","")))
        subj  = _norm_sub(_clean(row.get("Subject","")))
        board = _norm_board(_clean(row.get("Exam_Board","")))
        if level and subj and board:
            bm[level][subj] = board
    return bm


def filter_active_exams(timetable_df, candidates_df, board_map):
    """
    Keep only exam rows from the PDF timetable that:
      (a) match a subject sat by at least one candidate in this school, AND
      (b) match the correct board for that subject/level (if known)

    For subjects NOT in the board_map (HIST, ECON, LATIN, PE, PSYCH …),
    accept any board — we just need that subject_norm to appear.
    """
    if timetable_df.empty:
        return timetable_df.copy()

    # Build set of (subject_norm, required_board_or_empty) the school needs
    # subject_norm → set of expected boards (empty set = accept any)
    school_subjects = defaultdict(set)   # subj → {boards}
    for _, cand in candidates_df.iterrows():
        bsm   = cand.get("Board_Subject_Map", {})
        subs  = [s.strip() for s in str(cand.get("All_Subjects","")).split(",") if s.strip()]
        for s in subs:
            b = bsm.get(s,"")
            school_subjects[s].add(b)  # "" means "any board accepted"

    def keep(ex_row):
        sn = _clean(ex_row.get("subject_norm",""))
        if sn not in school_subjects:
            return False
        bn     = _clean(ex_row.get("board_norm",""))
        boards = school_subjects[sn]
        # If any candidate has an empty board requirement → accept any board
        if "" in boards:
            return True
        # Otherwise must match one of the expected boards
        return bn in boards

    active = timetable_df[timetable_df.apply(keep, axis=1)].copy()
    if active.empty:
        return active

    # Count candidates per exam row
    cand_subs_list = [
        (set(s.strip() for s in str(c.get("All_Subjects","")).split(",") if s.strip()),
         c.get("Board_Subject_Map",{}))
        for _, c in candidates_df.iterrows()
    ]

    def count_cands(ex_row):
        sn = _clean(ex_row.get("subject_norm",""))
        bn = _clean(ex_row.get("board_norm",""))
        n  = 0
        for subs, bsm in cand_subs_list:
            if sn in subs:
                expected = bsm.get(sn,"")
                if not expected or not bn or expected == bn:
                    n += 1
        return n

    active["candidate_count"] = active.apply(count_cands, axis=1)
    active = active[active["candidate_count"] > 0].reset_index(drop=True)
    return active


# ─────────────────────────────────────────────────────────────────────────────
# GUI APPLICATION
# ─────────────────────────────────────────────────────────────────────────────

class ExamApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Exam Automator v4")
        self.geometry("1100x860")
        self.resizable(True, True)

        self.excel_path = ctk.StringVar()
        self.pdf_paths  = []

        ctk.CTkLabel(self, text="Exam Automation Tool",
                     font=ctk.CTkFont(size=28, weight="bold")).pack(pady=(20,4))
        ctk.CTkLabel(
            self,
            text="Select your Excel data file and one PDF per exam board, then click Generate.",
            font=ctk.CTkFont(size=12), wraplength=900).pack(pady=(0,14))

        for btn_text, cmd, attr in [
            ("Step 1 — Select Excel File",      self.pick_excel, None),
            ("Step 2 — Select PDF Timetable(s)",self.pick_pdfs,  "pdf_label"),
        ]:
            f = ctk.CTkFrame(self)
            f.pack(fill="x", padx=30, pady=4)
            ctk.CTkButton(f, text=btn_text, command=cmd, width=310).pack(side="left", padx=10, pady=8)
            lbl = ctk.CTkLabel(f, text="" if attr is None else "No PDFs selected", anchor="w")
            lbl.pack(side="left", fill="x", expand=True, padx=6)
            if attr:
                setattr(self, attr, lbl)
            else:
                # bind excel path
                ctk.CTkLabel(f, textvariable=self.excel_path, wraplength=700, anchor="w"
                             ).pack(side="left", fill="x", expand=True, padx=6)
                lbl.pack_forget()

        f3 = ctk.CTkFrame(self)
        f3.pack(fill="x", padx=30, pady=4)
        ctk.CTkLabel(f3, text="School name (optional):", width=220).pack(side="left", padx=10, pady=8)
        self.school_var = ctk.StringVar()
        ctk.CTkEntry(f3, textvariable=self.school_var, width=420).pack(side="left", padx=6)

        ctk.CTkButton(self, text="GENERATE ALL DOCUMENTS",
                      command=self.generate_all, height=58,
                      font=ctk.CTkFont(size=18, weight="bold")).pack(pady=18)

        self.log_box = ctk.CTkTextbox(self, height=380,
                                      font=ctk.CTkFont(family="Courier", size=11))
        self.log_box.pack(fill="both", expand=True, padx=30, pady=(0,20))

    def pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.excel_path.set(p)

    def pick_pdfs(self):
        ps = filedialog.askopenfilenames(filetypes=[("PDF", "*.pdf")])
        if ps:
            self.pdf_paths = list(ps)
            self.pdf_label.configure(
                text=f"{len(ps)} PDF(s): " + ", ".join(os.path.basename(x) for x in ps))

    def log(self, msg):
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.update()

    def generate_all(self):
        if not self.excel_path.get():
            messagebox.showerror("Missing", "Please select the Excel data file first.")
            return
        self.log_box.delete("1.0","end")
        self.log("=" * 62)
        self.log("  EXAM AUTOMATOR v4 — starting")
        self.log("=" * 62)

        try:
            out_dir = os.path.join(
                os.path.dirname(self.excel_path.get()),
                f"Exam_Outputs_{datetime.now():%Y%m%d_%H%M}")
            os.makedirs(out_dir, exist_ok=True)
            self.log(f"Output folder: {out_dir}\n")

            st     = _make_styles()
            school = self.school_var.get().strip()

            # ── Load Excel ────────────────────────────────────────────────
            self.log("Loading Excel …")
            xl          = pd.ExcelFile(self.excel_path.get())
            cands_raw   = pd.read_excel(xl, "Candidate_List")
            concs_raw   = pd.read_excel(xl, "Concessions")
            rooms_df    = pd.read_excel(xl, "Rooms")
            boards_raw  = pd.read_excel(xl, "Exam_Boards") \
                          if "Exam_Boards" in xl.sheet_names else pd.DataFrame()
            self.log(f"  Candidates: {len(cands_raw)}, Concessions: {len(concs_raw)}, "
                     f"Rooms: {len(rooms_df)}, Board rows: {len(boards_raw)}")

            # ── Build board map ───────────────────────────────────────────
            board_map = build_board_map(boards_raw)
            self.log(f"  Board map levels: {list(board_map.keys())}")
            for lv, sm in board_map.items():
                self.log(f"    {lv}: {sm}")

            # ── Enrich candidates ─────────────────────────────────────────
            self.log("\nProcessing candidates …")
            df = build_candidates(cands_raw, concs_raw, board_map)
            self.log(f"  Processed {len(df)} candidates")
            # Quick sanity check
            sample = df.iloc[0]
            self.log(f"  Sample: {sample['First_Name']} {sample['Last_Name']} "
                     f"subs={sample['All_Subjects']} bsm={sample['Board_Subject_Map']}")

            # ── Parse PDFs ────────────────────────────────────────────────
            all_exams = []
            for pdf in self.pdf_paths:
                self.log(f"\nParsing: {os.path.basename(pdf)} …")
                parsed = parse_board_pdf(pdf)
                self.log(f"  → {len(parsed)} exam rows extracted")
                if parsed:
                    self.log(f"  First row: {parsed[0]}")
                all_exams.extend(parsed)

            if not self.pdf_paths:
                self.log("\n⚠  No PDFs selected — timetable/signing/rooming docs will be empty.")

            tt_df = pd.DataFrame(all_exams) if all_exams else pd.DataFrame(
                columns=["exam_code","subject_norm","subject_raw","board_norm",
                         "date","date_raw","start_time","duration_mins","source_pdf"])

            # ── Filter active exams ───────────────────────────────────────
            self.log("\nFiltering active exams …")
            active = filter_active_exams(tt_df, df, board_map)
            self.log(f"  Active exam rows: {len(active)}")
            if not active.empty:
                self.log(f"  Subjects: {sorted(active['subject_norm'].unique())}")
                self.log(f"  Boards:   {sorted(active['board_norm'].unique())}")

            # ── Room allocation ───────────────────────────────────────────
            self.log("\nAllocating rooms …")
            allocator  = RoomAllocator(rooms_df)
            allocation = {}   # (str(exam_code), entry_number) → room

            con_lookup = concs_raw.set_index("Entry_Number").to_dict("index") \
                         if not concs_raw.empty else {}

            for _, ex in active.iterrows():
                code = str(_clean(ex.get("exam_code","")))
                sn   = _clean(ex.get("subject_norm",""))
                bn   = _clean(ex.get("board_norm",""))

                for _, cand in df.iterrows():
                    cand_subs = set(s.strip() for s in
                                    str(cand.get("All_Subjects","")).split(",") if s.strip())
                    if sn not in cand_subs:
                        continue
                    # Board filter
                    expected = cand.get("Board_Subject_Map",{}).get(sn,"")
                    if expected and bn and expected != bn:
                        continue
                    con    = con_lookup.get(cand["Entry_Number"], {})
                    room   = allocator.assign(code, con)
                    allocation[(code, cand["Entry_Number"])] = room

            self.log(f"  {len(allocation)} seat allocations made")

            # ── Generate documents ────────────────────────────────────────
            self.log("\nGenerating documents …")

            p = gen_candidate_cards(df, out_dir, st)
            self.log(f"  ✅  {os.path.basename(p)}")

            p = gen_general_timetable(active, out_dir, st, school)
            self.log(f"  ✅  {os.path.basename(p)}")

            p = gen_individual_timetables(df, active, allocation, out_dir, st)
            self.log(f"  ✅  {os.path.basename(p)}")

            p = gen_rooming_list(df, allocation, active, out_dir, st)
            self.log(f"  ✅  {os.path.basename(p)}")

            p = gen_signing_sheets(df, allocation, active, out_dir, st)
            self.log(f"  ✅  {os.path.basename(p)}")

            self.log("\n" + "=" * 62)
            self.log("  ALL DONE")
            self.log("=" * 62)
            messagebox.showinfo("Done", f"All files saved to:\n{out_dir}")

        except Exception as exc:
            import traceback
            tb = traceback.format_exc()
            self.log(f"\n❌  ERROR: {exc}\n{tb}")
            messagebox.showerror("Error", f"{exc}\n\nSee log for details.")


if __name__ == "__main__":
    app = ExamApp()
    app.mainloop()
