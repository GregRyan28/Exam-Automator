# Exam Automator (version 2)

One spreadsheet + the exam boards' timetable PDFs → a complete, checked set of exam documents.

## Run it (Windows)
Double-click **Run Exam Automator.bat**. The first time, it installs what it needs (needs Python 3 from python.org and an internet connection).

The window has three pages:
* **Set up** – the workbook (checked as soon as you pick it: candidates, rooms, access arrangements, any problems), the timetable PDFs (each shows its board, series and "% read"), which documents to create, the photos folder and where to save. Press **Generate**.
* **Results** – headline numbers (candidates fully timetabled, papers, sessions, errors, warnings) and an **Open** button for every document.
* **Issues** – everything that needs a decision, filterable by Errors / Warnings / Info.

It remembers your workbook, PDFs, folders, chosen documents and light/dark mode.

Command line:
```
python exam_automator.py --excel exam_info.xlsx --pdfs Timetables
python exam_automator.py --check Timetables        # just test-read PDFs, no workbook needed
```

## Adding timetable PDFs
Download the boards' **final** timetable PDFs (AQA, OCR, Pearson Edexcel, WJEC/Eduqas — GCSE and AS/A-level) and drop them in `Timetables/`. File names don't matter.
* The board, series (e.g. June 2026), status (final/provisional) and level are read from the PDF itself.
* Each PDF shows how much of it was read ("100% read"). Anything below 97% is listed in the Issues report with the codes that weren't read.
* PDFs from another series are ignored (set **Series** on the Settings sheet; blank = the series most PDFs are for).
* If you load two versions of the same timetable, the final / newest one is used and the other is skipped.
* Anything not in a PDF can be typed on the **Extra_Exams** sheet; a row there overrides a PDF row with the same code.

## What you get
| File | What it is |
|---|---|
| `00_Issues_Report.pdf` | **Read first.** Which PDFs were read and how well, then anything that needs a decision |
| `01_Candidate_Cards.pdf` | Desk cards, 4 per page: name, candidate no., centre no., subjects, access arrangements, photo |
| `02_General_Timetable.pdf` | Every paper your candidates sit, by date & session, with candidate counts and rooms |
| `03_Individual_Timetables.pdf` | One page per candidate: start, finish **including extra time (and rest breaks if set)**, room, seat, clashes |
| `04_Rooming_List.pdf` | Per session: room summary, then every candidate by room and seat |
| `05_Seating_Plans.pdf` | Per session per shared room: desk grid with seat labels |
| `06_Signing_Sheets.pdf` | Attendance register per room per session |
| `07_Exam_Master.xlsx` | Everything as filterable tabs, incl. Timetable_PDFs (what was read) |

## The workbook
| Sheet | Columns |
|---|---|
| **Settings** | School_Name, Centre_Number, Series, AM_Start, PM_Start, Break_Between_Papers, Rest_Break_Mins_Per_Hour, Seating_Plans_Min_Seats, WJEC_Variant, Default_Tier |
| **Candidate_List** | Entry_Number, First_Name, Last_Name, Level (GCSE / AS / A-Level), then any number of subject columns (MATHS, ENG, PHYS…). Add `-F`/`-H` for tier, e.g. `MATHS-F`, or use a Tier column |
| **Concessions** | Entry_Number, Extra_25, Extra_50, Extra_Time_Other (e.g. `37%`), Reader, Scribe, Laptop, Separate_Room, Rest_Breaks, Other_Notes (mark with X) |
| **Rooms** | Room_Name, Capacity, Is_Special, Reader, Scribe, Separate_Room, Laptop, Extra_Time, Seats_Per_Row |
| **Exam_Boards** | Level, Subject, Exam_Board, optional **Spec_Code** (e.g. `7042`, or `J351, J352`), optional **Options** for everyone in that subject (e.g. `8145/1A/B, 8145/1B/C`) |
| **Candidate_Options** | Entry_Number, Subject, Options – each candidate's own option papers (e.g. `7042/1H, 7042/2N` or `9FM0 3A, 9FM0 4B`); overrides Exam_Boards Options |
| **Extra_Exams** | Level, Subject, Board, Spec_Code, Code, Title, Date, Session (AM/PM), Duration_Mins |

## How matching works
* **ENG** at GCSE = English Language + English Literature; at A-level = English Literature unless Spec_Code says otherwise.
* If a board has several specs for a subject (Geography A/B, an old and a "(new)" spec) the main/current one is picked and noted in the Issues report — set Spec_Code to override.
* Tiers: unknown tier → Foundation and Higher shown together (they sit at the same time).
* **Options**: alternatives sat at the same time (AQA History 1A–1L, OCR Latin prose A/B) show as one paper until you choose. Options on *different* dates (Edexcel Further Maths 3A–3D) are flagged — without a choice a candidate would be timetabled for all of them. List just the options (`9FM0 3A, 9FM0 4B`), or the complete set of papers if some optional papers have no option code (`J282/01, J282/02, J282/04`).
* Clashes run back to back in the same room and seat; clashes over 3 hours are flagged.
* Rooms are filled per session (date + AM/PM): scribe → reader → separate room → laptop → extra time → everyone else, only into rooms with the right facilities.

## Photos
Put photos in a `Photos` folder next to the workbook, named by entry number (`601.jpg` or `0601.png`).

## Test data
`exam_info.xlsx` currently holds a **fictional** school (130 GCSE + 85 A-level candidates, realistic subjects, tiers, options, access arrangements, rooms, and photos in `Photos/`). Make a fresh one any time with
```
python tools/make_test_data.py --seed 7
```
(replaces exam_info.xlsx and Photos/ — keep a copy of your real workbook elsewhere).
