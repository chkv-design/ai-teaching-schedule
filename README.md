# Teaching Schedule Generator (2026–2027)

A full-stack Next.js (App Router) + TypeScript + ExcelJS web application that automatically generates complete **S.1 / S.2 / S.3** year-long teaching schedules from:

1. **Class Lesson Timetable** (`S1-S3_CL_Lessons_Timetable_2026-2027.xlsx`) — Week A & Week B, Lessons 1–9, including split classes and 0-period classes.
2. **Official School Calendar** (`data/calendar-2026-2027.json` or uploaded `.json` / `.pdf`) — holidays, discretionary holidays, Staff Development Day, Sports Day / Swimming Gala / Learning Tour, exam periods, No Homework periods, and all 6 teaching day adjustments (including Week A ↔ Week B swaps).
3. **Subject Lesson Sequence** (`data/sequences.json` or edited directly in the web UI) — multi-period topics, compact coding (`DB1,2`, `PY1-3`, `REV1`), fixed dates, homework deadline suggestions, lesson swaps, and Return Lessons.

---

## Quick Start

### Prerequisites
- **Node.js** 20+ (tested on Node 24) and **npm** 10+

### 1. Install dependencies
```bash
npm install
```

### 2. Run the web app locally
```bash
npm run dev
```
Open **http://localhost:3000** in your browser. The app loads the 2026–2027 school calendar, timetable, and default S.1–S.3 sequences automatically and renders an interactive preview right away.

### 3. Run unit tests
```bash
npm test
```

### 4. Generate sample Excel workbooks for S.1, S.2, and S.3
```bash
npm run generate:samples
```
Generated files are saved to:
- `output/samples/S1_Teaching_Schedule_2026-2027.xlsx`
- `output/samples/S2_Teaching_Schedule_2026-2027.xlsx`
- `output/samples/S3_Teaching_Schedule_2026-2027.xlsx`

---

## Key Features

- **Exact Calendar Engine (`src/lib/calendar-engine.ts`)**: Resolves every date of the academic year, computes Week A/B alternation, handles all 6 teaching day adjustments (including Week A ↔ B swaps on `8/4`, `13/4`, `15/4`), excludes exam & special event days from regular teaching, and validates per-weekday teaching day totals.
- **Timetable Parser (`src/lib/timetable-parser.ts`)**: Reads all 18 class sheets (`1A`–`3F`), handles split-class cells (`CL / YAMK / M1` + `CL / CHBS / M1`), detects consecutive multi-period days, and safely reports 0-period classes (`3D`–`3F`).
- **Schedule Engine (`src/lib/schedule-engine.ts`)**:
  - Chronological placement with multi-period day support and compact S3-style labels (`DB1,2`, `PY3-4`, `REV1`).
  - Locked `fixedDate` and `notBefore` / `notAfter` constraints.
  - Inline cell overrides: force custom content, cancel periods (lesson swaps), or add extra periods (Return / Makeup Lessons).
  - Automatic `No HW` banners, pre-exam revision blocks, homework release/deadline suggestions, and teacher conflict detection.
- **Formatted Excel Export (`src/lib/excel-exporter.ts`)**:
  - **Summary** sheet (total periods per class per term + calendar breakdown + lesson sequence reference).
  - **T1 Calendar** & **T2 Calendar** sheets (weekly Mon–Fri grid with Week A/B badges, colour-coded holidays/exams/tests/revision/swaps/return lessons, and frozen headers).
  - **Per-class detail sheets** (`3A`, `3B`, ...) with Term 1 / Term 2 separators, frozen headers, and print-ready formatting.
  - Supports **Full-Form export**, **Single-Class export**, and **Sequence Template download**.
- **Save / Load Configuration**: Export your entire setup (form, sequence, notes, cell overrides, options) to `.json` and reload it anytime.

---

## Updating the School Calendar for Future Years

1. Copy `data/calendar-2026-2027.json` to e.g. `data/calendar-2027-2028.json`.
2. Update:
   - `schoolYear`, `firstDay`, `lastDay`, and `terms` (`T1`, `T2`).
   - `weekLetters`: map Monday ISO dates (`YYYY-MM-DD`) to `"A"` or `"B"` (any unmapped teaching week alternates automatically).
   - `holidays`, `extraSchoolDays` (Saturday school days), `noLessonDays` (opening, Sports Day, exams, SDD, etc.), `adjustments`, and `noHomeworkPeriods`.
   - `expectedTeachingDays` (optional validation table from page 1 of the school calendar).
3. Either upload the new `.json` (or `.pdf`) directly in the web UI under **Input Sources → Calendar**, or update the default path in `src/app/api/defaults/route.ts`.

---

## Adding a New Subject Sequence

- **In the Web UI**: Edit items directly in the **Subject Lesson Sequence** table (drag-and-drop to reorder, set periods/codes/fixed dates), or click **Quick Paste** to paste a comma-separated list like `DB1, DB2, DB4 x2, Python Ch.1 x6, Revision x4`. Click **Save Config** to save as JSON.
- **As a Built-in Default**: Add an entry to `data/sequences.json` following the `SubjectSequence` schema in `src/lib/types.ts`.

---

## Deployment

Build and run the production server:
```bash
npm run build
npm start
```
The app is standard Next.js 15 App Router (Node.js runtime for `exceljs` and `unpdf`) and can be deployed directly to **Vercel**, **Docker**, or any Node.js 20+ server.
