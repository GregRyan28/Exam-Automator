"""
Exam Automator  (version 2)
===========================
One spreadsheet (candidates, concessions, rooms, exam boards) + the exam boards'
timetable PDFs  →  a complete, checked set of exam documents:

  00_Issues_Report.pdf        read first: PDFs read, and anything needing a decision
  01_Candidate_Cards.pdf      desk cards (photo, candidate/centre number, access arrangements)
  02_General_Timetable.pdf    every paper your candidates sit, by date and session
  03_Individual_Timetables    one page per candidate: start/finish incl. extra time, room, seat
  04_Rooming_List.pdf         per session: who is in which room
  05_Seating_Plans.pdf        per session per shared room: desk grid with seat numbers
  06_Signing_Sheets.pdf       attendance registers per room per session
  07_Exam_Master.xlsx         all of the above as filterable spreadsheet tabs

Double-click "Run Exam Automator.bat" (Windows), or run with no arguments for the
window.  From a terminal:
    python exam_automator.py --excel exam_info.xlsx --pdfs Timetables
    python exam_automator.py --check Timetables      (just test-read the PDFs)

Requirements:  pip install customtkinter pdfplumber reportlab openpyxl
"""
from __future__ import annotations

import argparse
import glob
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from engine.run import OUTPUTS, run  # noqa: E402
from engine.parsers import parse_pdf  # noqa: E402



def _expand_pdfs(items):
    out = []
    for it in items:
        if os.path.isdir(it):
            out += sorted({os.path.normcase(p): p for p in
                           glob.glob(os.path.join(it, "*.pdf")) +
                           glob.glob(os.path.join(it, "*.PDF"))}.values())
        else:
            out += sorted(glob.glob(it)) or [it]
    seen, res = set(), []
    for p in out:
        k = os.path.normcase(os.path.abspath(p))
        if k not in seen:
            seen.add(k)
            res.append(p)
    return res


def _describe(info) -> str:
    cov = info.coverage
    bits = [info.board]
    if info.series:
        bits.append(info.series)
    if info.status:
        bits.append(info.status.lower())
    bits.append(f"{len(info.exams)} papers")
    if cov is not None:
        bits.append(f"{cov * 100:.0f}% read")
    if info.note:
        bits.append(info.note)
    return " · ".join(bits)


def check(paths):
    """Test-read PDFs and print what was found (no workbook needed)."""
    for p in _expand_pdfs(paths):
        try:
            info = parse_pdf(p)
            print(f"{os.path.basename(p)}: {_describe(info)}")
            if info.coverage is not None and info.coverage < 0.97:
                print("   not read:", ", ".join(info.missed[:20]))
        except Exception as e:
            print(f"{os.path.basename(p)}: could not be read ({e})")
    return 0


def cli(argv=None):
    ap = argparse.ArgumentParser(description="Exam Automator (command line)")
    ap.add_argument("--excel", help="exam_info.xlsx")
    ap.add_argument("--pdfs", nargs="*", default=None,
                    help="board timetable PDFs or folders (default: Timetables folder "
                         "next to the workbook)")
    ap.add_argument("--out", default=None, help="output folder")
    ap.add_argument("--photos", default=None, help="folder of candidate photos "
                                                   "(named by entry number)")
    ap.add_argument("--only", nargs="*", default=None,
                    choices=[k for k, _, _ in OUTPUTS], help="only these outputs")
    ap.add_argument("--check", nargs="*", default=None,
                    help="just test-read these PDFs/folders and report")
    a = ap.parse_args(argv)
    if a.check is not None:
        return check(a.check or [os.path.join(HERE, "Timetables")])
    if not a.excel:
        ap.error("--excel is required (or use --check)")
    pdfs = a.pdfs
    if pdfs is None:
        pdfs = [os.path.join(os.path.dirname(os.path.abspath(a.excel)), "Timetables")]
    run(a.excel, _expand_pdfs(pdfs), a.out, set(a.only) if a.only else None,
        photo_dir=a.photos)
    return 0


def gui():
    try:
        from engine.gui import launch
    except ImportError as e:
        print(f"The window needs customtkinter ({e}).  Install it with:")
        print("    pip install customtkinter")
        print("Or use the command line:  python exam_automator.py --excel exam_info.xlsx")
        input("Press Enter to close.")
        return
    launch(HERE, _expand_pdfs)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        sys.exit(cli())
    gui()
