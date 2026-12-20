import ExcelJS from 'exceljs';
import type {
  ClassPeriod,
  ClassTimetable,
  Form,
  SchoolWeekday,
  TeachingGroup,
  TimetableSet,
  WeekLetter,
} from './types';

interface DayColumnMeta {
  col: number;
  week: WeekLetter;
  weekday: SchoolWeekday;
}

const WEEKDAY_MAP: Record<string, SchoolWeekday> = {
  mon: 1,
  monday: 1,
  tue: 2,
  tues: 2,
  tuesday: 2,
  wed: 3,
  wednesday: 3,
  thu: 4,
  thur: 4,
  thurs: 4,
  thursday: 4,
  fri: 5,
  friday: 5,
};

/** Parse a cell value into a plain trimmed string. */
function cellToString(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val.trim();
  if (typeof val === 'number') return String(val);
  if (typeof val === 'object') {
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('').trim();
    }
    if ('result' in val && val.result !== undefined) {
      return String(val.result).trim();
    }
  }
  return String(val).trim();
}

/**
 * Parse a cell's text into one or more TeachingGroups.
 * Example split-class cell:
 *   "CL / YAMK / M1\nCL / CHBS / M1"
 */
export function parseTeachingGroups(raw: string): TeachingGroup[] {
  const lines = raw
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  return lines.map((line) => {
    const parts = line.split(/\s*\/\s*/).map((p) => p.trim()).filter(Boolean);
    return {
      subject: parts[0] ?? line,
      teacher: parts[1],
      room: parts[2],
    };
  });
}

/** Parse a time range like "08:15 – 08:55" into { startTime, endTime }. */
function parseTimeRange(raw: string): { startTime?: string; endTime?: string } {
  const m = raw.match(/(\d{1,2}:\d{2})\s*[–-]\s*(\d{1,2}:\d{2})/);
  if (!m) return {};
  return { startTime: m[1], endTime: m[2] };
}

/**
 * Detect one or more header rows on a sheet (supports both side-by-side Week A+B
 * on a single row and stacked Week A + Week B tables on the same sheet).
 */
function findHeaderLayouts(ws: ExcelJS.Worksheet): {
  headerRow: number;
  lessonCol: number;
  timeMWCol?: number;
  timeTFCol?: number;
  dayCols: DayColumnMeta[];
}[] {
  const layouts: {
    headerRow: number;
    lessonCol: number;
    timeMWCol?: number;
    timeTFCol?: number;
    dayCols: DayColumnMeta[];
  }[] = [];

  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const dayCols: DayColumnMeta[] = [];
    let lessonCol = 1;
    let timeMWCol: number | undefined;
    let timeTFCol: number | undefined;

    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const txt = cellToString(cell.value);
      const lower = txt.toLowerCase();
      if (lower === 'lesson' || lower === 'period') {
        lessonCol = colNumber;
      } else if (lower.includes('m-w')) {
        timeMWCol = colNumber;
      } else if (lower.includes('th-f')) {
        timeTFCol = colNumber;
      } else {
        const m = txt.match(/^(mon|tue|tues|wed|thu|thur|thurs|fri)[a-z]*\s*\(\s*([AB])\s*\)$/i);
        if (m) {
          const wd = WEEKDAY_MAP[m[1].toLowerCase()];
          const wk = m[2].toUpperCase() as WeekLetter;
          if (wd) dayCols.push({ col: colNumber, week: wk, weekday: wd });
        }
      }
    });

    if (dayCols.length >= 5) {
      layouts.push({ headerRow: r, lessonCol, timeMWCol, timeTFCol, dayCols });
    }
  }
  return layouts;
}

/**
 * Parse a class timetable workbook (matching S1-S3_CL_Lessons_Timetable_2026-2027.xlsx).
 * Accepts either a file path or a Buffer / ArrayBuffer.
 */
export async function parseTimetableWorkbook(
  input: string | Buffer | ArrayBuffer | Uint8Array,
  subjectFilter?: string
): Promise<TimetableSet> {
  const wb = new ExcelJS.Workbook();
  if (typeof input === 'string') {
    await wb.xlsx.readFile(input);
  } else {
    const buf = Buffer.isBuffer(input)
      ? input
      : input instanceof Uint8Array
        ? Buffer.from(input)
        : Buffer.from(new Uint8Array(input));
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    await wb.xlsx.load(buf as any);
  }

  const classes: Record<string, ClassTimetable> = {};
  let detectedSubject = subjectFilter ?? 'CL';
  let detectedYear: string | undefined;
  let maxLesson = 9;

  wb.eachSheet((ws) => {
    const rawName = ws.name.trim();
    const classMatch = rawName.match(/^([1-6])([A-Z])$/i);
    const blockMatch = rawName.match(/^S([1-6])\s+(.+)$/i);
    if (!classMatch && !blockMatch) return;

    const form = Number(classMatch ? classMatch[1] : blockMatch![1]) as Form;
    const classId = classMatch ? `${form}${classMatch[2].toUpperCase()}` : rawName;

    // Extract school year from row 1 title if present
    const title = cellToString(ws.getCell(1, 1).value);
    const yearMatch = title.match(/(20\d{2}\s*[-–]\s*20\d{2})/);
    if (yearMatch && !detectedYear) {
      detectedYear = yearMatch[1].replace(/\s+/g, '').replace('–', '-');
    }

    const layouts = findHeaderLayouts(ws);
    if (layouts.length === 0) return;

    const periods: ClassPeriod[] = [];

    for (let li = 0; li < layouts.length; li++) {
      const layout = layouts[li];
      const nextHeaderRow = layouts[li + 1]?.headerRow ?? ws.rowCount + 1;

      for (let r = layout.headerRow + 1; r < nextHeaderRow; r++) {
        const lessonVal = cellToString(ws.getCell(r, layout.lessonCol).value);
        if (!/^\d+$/.test(lessonVal)) {
          continue;
        }
        const lesson = Number(lessonVal);
        if (lesson > maxLesson) maxLesson = lesson;

        const timeMW = layout.timeMWCol ? parseTimeRange(cellToString(ws.getCell(r, layout.timeMWCol).value)) : {};
        const timeTF = layout.timeTFCol ? parseTimeRange(cellToString(ws.getCell(r, layout.timeTFCol).value)) : {};

        for (const dc of layout.dayCols) {
          const raw = cellToString(ws.getCell(r, dc.col).value);
          if (!raw) continue;

          const groups = parseTeachingGroups(raw);
          if (subjectFilter) {
            const matches = groups.some((g) => g.subject.toUpperCase() === subjectFilter.toUpperCase());
            if (!matches) continue;
          } else if (groups[0]?.subject && !detectedSubject) {
            detectedSubject = groups[0].subject;
          }

          const time = dc.weekday <= 3 ? timeMW : timeTF;
          periods.push({
            classId,
            week: dc.week,
            weekday: dc.weekday,
            lesson,
            groups,
            raw,
            startTime: time.startTime,
            endTime: time.endTime,
          });
        }
      }
    }

    // Sort chronologically within the 2-week cycle (Week A Mon..Fri, then Week B Mon..Fri, then lesson)
    periods.sort((a, b) => {
      if (a.week !== b.week) return a.week === 'A' ? -1 : 1;
      if (a.weekday !== b.weekday) return a.weekday - b.weekday;
      return a.lesson - b.lesson;
    });

    classes[classId] = { classId, form, periods };
  });

  return {
    schemaVersion: 1,
    schoolYear: detectedYear,
    subject: detectedSubject,
    lessonsPerDay: maxLesson,
    classes,
    meta: {
      sheetCount: Object.keys(classes).length,
    },
  };
}
