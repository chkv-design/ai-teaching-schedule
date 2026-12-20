import ExcelJS from 'exceljs';
import type {
  AcademicCalendar,
  Annotation,
  ClassSchedule,
  Form,
  GeneratedSchedule,
  ISODate,
  ScheduleEntry,
  SchoolDay,
  SchoolWeekday,
  SubjectSequence,
} from './types';
import { summarizeCalendar } from './calendar-engine';
import { formatPeriodSlots } from './schedule-engine';
import { formatShortDate, getMondayOfWeek, WEEKDAY_SHORT, eachDateISO, isWithinRange } from './date-utils';

export interface ExportOptions {
  /** If provided, export only these classes (e.g. ['3A'] for single-class export). */
  classIds?: string[];
}

// Consistent palette inspired by S3_Teaching_Schedule_2026-2027_S.xlsx
const COLORS = {
  headerBg: 'FF1E3A5F',
  headerText: 'FFFFFFFF',
  subHeaderBg: 'FFE8EEF5',
  termBannerBg: 'FF2B547E',
  weekABg: 'FFDBEAFE',
  weekBBg: 'FFFEF3C7',
  holidayBg: 'FFE5E7EB',
  holidayText: 'FF4B5563',
  examBg: 'FFD1D5DB',
  examText: 'FF1F2937',
  eventBg: 'FFE0F2FE',
  eventText: 'FF0369A1',
  testBg: 'FFFEF08A',
  testText: 'FF854D0E',
  revisionBg: 'FFF3E8FF',
  revisionText: 'FF6B21A8',
  adjustmentBg: 'FFCCFBF1',
  adjustmentText: 'FF0F766E',
  returnBg: 'FFDCFCE7',
  returnText: 'FF166534',
  cancelBg: 'FFFFEDD5',
  cancelText: 'FF9A3412',
  noHwBg: 'FFFEE2E2',
  noHwText: 'FF991B1B',
  border: 'FFD1D5DB',
  borderDark: 'FF9CA3AF',
};

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: COLORS.border } },
  left: { style: 'thin', color: { argb: COLORS.border } },
  bottom: { style: 'thin', color: { argb: COLORS.border } },
  right: { style: 'thin', color: { argb: COLORS.border } },
};

function styleCell(
  cell: ExcelJS.Cell,
  opts: {
    bg?: string;
    fg?: string;
    bold?: boolean;
    italic?: boolean;
    size?: number;
    align?: ExcelJS.Alignment['horizontal'];
    wrap?: boolean;
    border?: Partial<ExcelJS.Borders>;
  } = {}
) {
  if (opts.bg) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.bg } };
  }
  cell.font = {
    name: 'Calibri',
    size: opts.size ?? 10,
    bold: opts.bold ?? false,
    italic: opts.italic ?? false,
    color: opts.fg ? { argb: opts.fg } : undefined,
  };
  cell.alignment = {
    horizontal: opts.align ?? 'left',
    vertical: 'middle',
    wrapText: opts.wrap ?? true,
  };
  cell.border = opts.border ?? THIN_BORDER;
}

function getAnnotationsForDate(annotations: Annotation[], date: ISODate, classId?: string): Annotation[] {
  return annotations.filter((a) => {
    if (classId && a.classIds && !a.classIds.includes(classId)) return false;
    return isWithinRange(date, a.start, a.end);
  });
}

function classifyEntryHighlight(
  day: SchoolDay,
  entry: ScheduleEntry | undefined,
  anns: Annotation[]
): { bg?: string; fg?: string } {
  if (day.type === 'holiday') return { bg: COLORS.holidayBg, fg: COLORS.holidayText };
  if (day.type === 'no-lesson') {
    if (day.noLessonKind === 'exam' || day.noLessonKind === 'test') {
      return { bg: COLORS.examBg, fg: COLORS.examText };
    }
    return { bg: COLORS.eventBg, fg: COLORS.eventText };
  }
  if (anns.some((a) => a.kind === 'test' || a.kind === 'exam')) {
    return { bg: COLORS.testBg, fg: COLORS.testText };
  }
  if (entry?.periods.some((p) => p.unit?.kind === 'test')) {
    return { bg: COLORS.testBg, fg: COLORS.testText };
  }
  if (entry?.periods.some((p) => p.source === 'added')) {
    return { bg: COLORS.returnBg, fg: COLORS.returnText };
  }
  if (entry?.cancelled.length && entry.periods.length === 0) {
    return { bg: COLORS.cancelBg, fg: COLORS.cancelText };
  }
  if (entry?.periods.some((p) => p.unit?.kind === 'revision' || (p.content && /^REV\d*/i.test(p.content)))) {
    return { bg: COLORS.revisionBg, fg: COLORS.revisionText };
  }
  if (day.adjustment) {
    return { bg: COLORS.adjustmentBg, fg: COLORS.adjustmentText };
  }
  if (day.noHomework || anns.some((a) => a.kind === 'no-hw')) {
    return { bg: COLORS.noHwBg, fg: COLORS.noHwText };
  }
  return {};
}

/**
 * Build the Summary sheet with class period totals, calendar stats, and lesson sequence table.
 */
function addSummarySheet(
  wb: ExcelJS.Workbook,
  schedule: GeneratedSchedule,
  classes: ClassSchedule[]
) {
  const ws = wb.addWorksheet('Summary', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.columns = [
    { width: 14 },
    { width: 28 },
    { width: 14 },
    { width: 14 },
    { width: 15 },
    { width: 15 },
    { width: 15 },
    { width: 42 },
  ];

  // Title banner
  ws.mergeCells('A1:H1');
  const titleCell = ws.getCell('A1');
  titleCell.value = `S.${schedule.config.form} Teaching Schedule Summary — ${schedule.calendar.source.schoolYear} (${schedule.config.name})`;
  styleCell(titleCell, { bg: COLORS.headerBg, fg: COLORS.headerText, bold: true, size: 14, align: 'left' });
  ws.getRow(1).height = 28;

  ws.mergeCells('A2:H2');
  const metaCell = ws.getCell('A2');
  metaCell.value = `Subject Code: ${schedule.config.subjectCode}  |  Generated: ${schedule.generatedAt.slice(0, 10)}  |  Classes: ${classes.map((c) => c.classId).join(', ')}`;
  styleCell(metaCell, { bg: COLORS.subHeaderBg, fg: 'FF374151', italic: true, size: 10 });
  ws.getRow(2).height = 20;

  // Class delivery table header
  const headers = [
    'Class',
    'Lesson Sequence',
    'Term 1 Periods',
    'Term 2 Periods',
    'Total Periods',
    'Planned Units',
    'Unscheduled',
    'Warnings / Notes',
  ];
  const headerRow = ws.getRow(3);
  headers.forEach((h, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = h;
    styleCell(cell, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true, align: 'center' });
  });
  headerRow.height = 22;

  const seqById = new Map(schedule.config.sequences.map((s) => [s.id, s]));
  let r = 4;

  for (const cs of classes) {
    const seq = seqById.get(cs.sequenceId);
    const row = ws.getRow(r);
    const vals = [
      cs.classId,
      seq?.subject ?? cs.sequenceId,
      cs.perTerm['T1'] ?? 0,
      cs.perTerm['T2'] ?? 0,
      cs.totalPeriods,
      cs.usedPeriods,
      cs.unscheduledUnits.length,
      cs.warnings.join('; ') || 'OK',
    ];
    vals.forEach((v, idx) => {
      const cell = row.getCell(idx + 1);
      cell.value = v;
      const isWarn = idx === 6 && typeof v === 'number' && v > 0;
      styleCell(cell, {
        align: idx >= 2 && idx <= 6 ? 'center' : 'left',
        bold: idx === 0 || idx === 4,
        bg: isWarn ? COLORS.noHwBg : r % 2 === 0 ? 'FFFFFFFF' : 'FFF9FAFB',
        fg: isWarn ? COLORS.noHwText : undefined,
      });
    });
    row.height = 20;
    r++;
  }

  // Calendar teaching day summary
  r += 1;
  const calSummary = summarizeCalendar(schedule.calendar);
  ws.mergeCells(`A${r}:H${r}`);
  const calHdr = ws.getCell(`A${r}`);
  calHdr.value = `Official School Calendar Teaching Days (${calSummary.totalSchoolDays} School Days | ${calSummary.totalTeachingDays} Regular Teaching Days)`;
  styleCell(calHdr, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true });
  ws.getRow(r).height = 22;
  r++;

  const wdHeaders = ['Term', 'Mon (A/B)', 'Tue (A/B)', 'Wed (A/B)', 'Thu (A/B)', 'Fri (A/B)', 'Term Total', 'Validation'];
  const wdRow = ws.getRow(r);
  wdHeaders.forEach((h, idx) => {
    const c = wdRow.getCell(idx + 1);
    c.value = h;
    styleCell(c, { bg: COLORS.subHeaderBg, bold: true, align: 'center' });
  });
  wdRow.height = 20;
  r++;

  for (const term of schedule.calendar.source.terms) {
    const bucket = calSummary.byTerm[term.id];
    if (!bucket) continue;
    const termTotal = ([1, 2, 3, 4, 5] as SchoolWeekday[]).reduce((s, wd) => s + bucket[wd].total, 0);
    const row = ws.getRow(r);
    const vals = [
      term.name,
      `${bucket[1].A} / ${bucket[1].B} (${bucket[1].total})`,
      `${bucket[2].A} / ${bucket[2].B} (${bucket[2].total})`,
      `${bucket[3].A} / ${bucket[3].B} (${bucket[3].total})`,
      `${bucket[4].A} / ${bucket[4].B} (${bucket[4].total})`,
      `${bucket[5].A} / ${bucket[5].B} (${bucket[5].total})`,
      termTotal,
      calSummary.mismatches.length === 0 ? 'Verified' : calSummary.mismatches.join('; '),
    ];
    vals.forEach((v, idx) => {
      const c = row.getCell(idx + 1);
      c.value = v;
      styleCell(c, { align: idx === 0 || idx === 7 ? 'left' : 'center', bold: idx === 6 });
    });
    row.height = 20;
    r++;
  }

  // Sequence reference tables
  const usedSeqIds = Array.from(new Set(classes.map((c) => c.sequenceId)));
  for (const sid of usedSeqIds) {
    const seq = seqById.get(sid);
    if (!seq) continue;
    r += 1;
    ws.mergeCells(`A${r}:H${r}`);
    const seqHdr = ws.getCell(`A${r}`);
    seqHdr.value = `Lesson Sequence Reference: ${seq.subject} (${seq.items.reduce((s, i) => s + i.periods, 0)} periods)`;
    styleCell(seqHdr, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true });
    ws.getRow(r).height = 22;
    r++;

    const shRow = ws.getRow(r);
    ['#', 'Lesson / Topic Title', 'Code', 'Periods', 'Kind', 'Fixed / Range', 'Homework', 'Notes'].forEach((h, idx) => {
      const c = shRow.getCell(idx + 1);
      c.value = h;
      styleCell(c, { bg: COLORS.subHeaderBg, bold: true, align: 'center' });
    });
    shRow.height = 20;
    r++;

    seq.items.forEach((item, idx) => {
      const row = ws.getRow(r);
      const constraint = item.fixedDate
        ? `Fixed: ${item.fixedDate}`
        : [item.notBefore ? `>= ${item.notBefore}` : '', item.notAfter ? `<= ${item.notAfter}` : '']
            .filter(Boolean)
            .join(' ');
      const vals = [
        idx + 1,
        item.title,
        item.code ?? '—',
        item.periods,
        item.kind,
        constraint || '—',
        item.homework ? `${item.homework.title} (+${item.homework.dueAfterPeriods ?? 3}p)` : '—',
        item.note ?? '',
      ];
      vals.forEach((v, cIdx) => {
        const c = row.getCell(cIdx + 1);
        c.value = v;
        styleCell(c, { align: cIdx === 0 || cIdx === 2 || cIdx === 3 || cIdx === 4 ? 'center' : 'left' });
      });
      row.height = 19;
      r++;
    });
  }

  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

/**
 * Build an S3-style weekly calendar sheet for a given Term (Mon–Fri columns + Week A/B + Notes).
 */
function addTermCalendarSheet(
  wb: ExcelJS.Workbook,
  schedule: GeneratedSchedule,
  classes: ClassSchedule[],
  termId: string,
  termName: string,
  termStart: ISODate,
  termEnd: ISODate
) {
  const safeName = `${termId} Calendar`.slice(0, 31);
  const ws = wb.addWorksheet(safeName, {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.columns = [
    { width: 13 }, // Week / Class
    { width: 22 }, // Mon
    { width: 22 }, // Tue
    { width: 22 }, // Wed
    { width: 22 }, // Thu
    { width: 22 }, // Fri
    { width: 32 }, // Notes / Events
  ];

  // Row 1: Title
  ws.mergeCells('A1:G1');
  const tCell = ws.getCell('A1');
  tCell.value = `S.${schedule.config.form} Teaching Schedule — ${termName} (${schedule.calendar.source.schoolYear})`;
  styleCell(tCell, { bg: COLORS.headerBg, fg: COLORS.headerText, bold: true, size: 13 });
  ws.getRow(1).height = 26;

  // Row 2: Legend
  ws.mergeCells('A2:G2');
  const legCell = ws.getCell('A2');
  legCell.value = 'Legend:  Yellow = Test  |  Purple = Revision  |  Green = Return Lesson  |  Teal = Day Adjustment  |  Rose = No HW  |  Grey = Holiday / Exam';
  styleCell(legCell, { bg: COLORS.subHeaderBg, fg: 'FF374151', italic: true, size: 9 });
  ws.getRow(2).height = 18;

  // Row 3: Column headers
  const hdrRow = ws.getRow(3);
  ['Week / Class', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Events / Notes'].forEach((h, i) => {
    const c = hdrRow.getCell(i + 1);
    c.value = h;
    styleCell(c, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true, align: 'center' });
  });
  hdrRow.height = 22;

  // Index entries per class by date
  const entryMap = new Map<string, Map<ISODate, ScheduleEntry>>();
  for (const cs of classes) {
    entryMap.set(cs.classId, new Map(cs.entries.map((e) => [e.date, e])));
  }

  // Group term dates by Monday
  const dates = eachDateISO(termStart, termEnd);
  const mondays = Array.from(new Set(dates.map(getMondayOfWeek))).sort();
  let r = 4;

  for (const mon of mondays) {
    // 5 weekday dates for this week
    const weekDates = eachDateISO(mon, mon); // placeholder
    const monDate = new Date(`${mon}T00:00:00Z`);
    const daysOfWeek: SchoolDay[] = [];
    for (let offset = 0; offset < 5; offset++) {
      const d = new Date(monDate.getTime() + offset * 86400000);
      const iso = d.toISOString().slice(0, 10);
      const sd = schedule.calendar.byDate.get(iso);
      if (sd) daysOfWeek.push(sd);
    }
    if (daysOfWeek.length === 0) continue;
    // Skip weeks completely outside the term or completely summer holiday
    if (daysOfWeek.every((d) => d.holidayKind === 'summer')) continue;
    void weekDates;

    const weekLetter = daysOfWeek.find((d) => d.week)?.week;
    const weekBg = weekLetter === 'A' ? COLORS.weekABg : weekLetter === 'B' ? COLORS.weekBBg : COLORS.subHeaderBg;

    // 1. Date header row
    const dateRow = ws.getRow(r);
    const wkCell = dateRow.getCell(1);
    wkCell.value = weekLetter ? `Week ${weekLetter}` : '—';
    styleCell(wkCell, { bg: weekBg, bold: true, align: 'center' });

    const weekEvents: string[] = [];
    for (let i = 0; i < 5; i++) {
      const sd = daysOfWeek[i];
      const cell = dateRow.getCell(i + 2);
      if (!sd) {
        styleCell(cell, { bg: COLORS.holidayBg });
        continue;
      }
      let txt = formatShortDate(sd.date);
      if (sd.adjustment) {
        txt += ` (→ ${WEEKDAY_SHORT[sd.adjustment.follow.weekday]} ${sd.adjustment.follow.week})`;
      }
      if (sd.noHomework) {
        txt += ' [No HW]';
      }
      cell.value = txt;
      styleCell(cell, {
        bg: sd.adjustment ? COLORS.adjustmentBg : sd.noHomework ? COLORS.noHwBg : weekBg,
        fg: sd.adjustment ? COLORS.adjustmentText : sd.noHomework ? COLORS.noHwText : 'FF111827',
        bold: true,
        align: 'center',
        size: 9,
      });

      if (sd.label && sd.type !== 'teaching') {
        weekEvents.push(`${formatShortDate(sd.date)}: ${sd.label}`);
      } else if (sd.events.length > 0) {
        weekEvents.push(`${formatShortDate(sd.date)}: ${sd.events[0]}`);
      }
    }

    const noteHeaderCell = dateRow.getCell(7);
    noteHeaderCell.value = weekEvents.slice(0, 3).join(' | ');
    styleCell(noteHeaderCell, { bg: weekBg, size: 8, italic: true });
    dateRow.height = 19;
    r++;

    // 2. One row per class
    for (const cs of classes) {
      const classRow = ws.getRow(r);
      const idCell = classRow.getCell(1);
      idCell.value = cs.classId;
      styleCell(idCell, { bg: 'FFF9FAFB', bold: true, align: 'center' });

      const classNotes: string[] = [];
      const classEntries = entryMap.get(cs.classId)!;

      for (let i = 0; i < 5; i++) {
        const sd = daysOfWeek[i];
        const cell = classRow.getCell(i + 2);
        if (!sd) {
          styleCell(cell, { bg: COLORS.holidayBg });
          continue;
        }
        const entry = classEntries.get(sd.date);
        const anns = getAnnotationsForDate(schedule.annotations, sd.date, cs.classId);

        let text = '';
        if (sd.type === 'holiday' || sd.type === 'no-lesson') {
          text = sd.label ?? (sd.type === 'holiday' ? 'Holiday' : 'No Lesson');
        } else if (entry && entry.periods.length > 0) {
          const slotLabel = formatPeriodSlots(entry.periods);
          const pPrefix = entry.periods.length > 1 ? `(${entry.periods.length}) ` : '';
          text = slotLabel ? `${slotLabel}\n${pPrefix}${entry.label}` : `${pPrefix}${entry.label}`;
          if (entry.notes.length > 0) {
            classNotes.push(`${formatShortDate(sd.date)}: ${entry.notes.join(', ')}`);
          }
        } else if (entry && entry.cancelled.length > 0) {
          text = `[Cancelled] ${entry.cancelled[0].reason}`;
        }

        const hl = classifyEntryHighlight(sd, entry, anns);
        cell.value = text;
        styleCell(cell, {
          bg: hl.bg,
          fg: hl.fg,
          align: sd.type !== 'teaching' ? 'center' : 'left',
          bold: Boolean(entry?.periods.length),
          size: 9,
        });
      }

      const nCell = classRow.getCell(7);
      nCell.value = Array.from(new Set(classNotes)).join('; ');
      styleCell(nCell, { size: 8 });
      classRow.height = 30;
      r++;
    }

    // Thin spacer row between weeks
    ws.getRow(r).height = 6;
    r++;
  }

  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

/**
 * Build a chronological detail sheet for a single class.
 */
function addClassDetailSheet(
  wb: ExcelJS.Workbook,
  schedule: GeneratedSchedule,
  cs: ClassSchedule
) {
  const ws = wb.addWorksheet(cs.classId.slice(0, 31), {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.columns = [
    { width: 13 }, // Date
    { width: 8 },  // Day
    { width: 10 }, // Term
    { width: 9 },  // Week
    { width: 13 }, // Cycle Day
    { width: 14 }, // Lesson #
    { width: 22 }, // Compact Content
    { width: 34 }, // Detailed Topic
    { width: 36 }, // Notes / Events
  ];

  ws.mergeCells('A1:I1');
  const titleCell = ws.getCell('A1');
  titleCell.value = `Class ${cs.classId} Teaching Schedule — ${schedule.calendar.source.schoolYear} (${schedule.config.name})`;
  styleCell(titleCell, { bg: COLORS.headerBg, fg: COLORS.headerText, bold: true, size: 13 });
  ws.getRow(1).height = 26;

  ws.mergeCells('A2:I2');
  const subCell = ws.getCell('A2');
  subCell.value = `Total Periods: ${cs.totalPeriods}  |  Planned: ${cs.usedPeriods}  |  Unscheduled: ${cs.unscheduledUnits.length}`;
  styleCell(subCell, { bg: COLORS.subHeaderBg, fg: 'FF374151', italic: true, size: 10 });
  ws.getRow(2).height = 19;

  const hdrRow = ws.getRow(3);
  ['Date', 'Day', 'Term', 'Week', 'Cycle Day', 'Lesson(s)', 'Lesson Content', 'Detailed Topic', 'Notes / Events'].forEach(
    (h, idx) => {
      const c = hdrRow.getCell(idx + 1);
      c.value = h;
      styleCell(c, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true, align: 'center' });
    }
  );
  hdrRow.height = 22;

  const assignment = schedule.config.assignments.find((a) => a.classId === cs.classId);
  const start = assignment?.start ?? schedule.calendar.source.terms[0]?.start ?? schedule.calendar.source.firstDay;
  const end =
    assignment?.end ??
    schedule.calendar.source.terms[schedule.calendar.source.terms.length - 1]?.end ??
    schedule.calendar.source.lastDay;

  const entryByDate = new Map(cs.entries.map((e) => [e.date, e]));
  const termNameById = new Map(schedule.calendar.source.terms.map((t) => [t.id, t.name]));

  let r = 4;
  let lastTermId: string | undefined;

  for (const date of eachDateISO(start, end)) {
    const day = schedule.calendar.byDate.get(date);
    if (!day) continue;
    // Skip regular weekends (keep Saturday school days)
    if (day.type === 'weekend') continue;
    if (day.holidayKind === 'summer') continue;

    // Insert Term visual separator banner
    if (day.termId && day.termId !== lastTermId) {
      lastTermId = day.termId;
      ws.mergeCells(`A${r}:I${r}`);
      const tBanner = ws.getCell(`A${r}`);
      tBanner.value = termNameById.get(day.termId) ?? day.termId;
      styleCell(tBanner, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true, size: 11 });
      ws.getRow(r).height = 22;
      r++;
    }

    const entry = entryByDate.get(date);
    const anns = getAnnotationsForDate(schedule.annotations, date, cs.classId);

    const cycleLabel = day.cycleDay
      ? `${WEEKDAY_SHORT[day.cycleDay.weekday]} ${day.cycleDay.week}${day.adjustment ? ' *' : ''}`
      : '—';

    const lessonNums = entry?.periods.length
      ? formatPeriodSlots(entry.periods)
      : '—';

    let content = entry?.label ?? '';
    let detail = entry?.detail ?? '';
    if (!content && (day.type === 'holiday' || day.type === 'no-lesson' || day.type === 'weekend-school')) {
      content = day.label ?? day.type;
    } else if (!content && entry?.cancelled.length) {
      content = `[Cancelled] ${entry.cancelled[0].reason}`;
    }

    const notesParts: string[] = [];
    if (day.adjustment?.note) notesParts.push(`Adj: ${day.adjustment.note}`);
    if (entry?.notes.length) notesParts.push(...entry.notes);
    if (day.events.length && day.type === 'teaching') notesParts.push(...day.events.slice(0, 2));

    const hl = classifyEntryHighlight(day, entry, anns);
    const row = ws.getRow(r);
    const vals = [
      date,
      WEEKDAY_SHORT[day.weekday],
      day.termId ?? '',
      day.week ? `Week ${day.week}` : '—',
      cycleLabel,
      lessonNums,
      content,
      detail,
      Array.from(new Set(notesParts)).join(' | '),
    ];

    vals.forEach((v, idx) => {
      const c = row.getCell(idx + 1);
      c.value = v;
      styleCell(c, {
        bg: hl.bg ?? (entry?.periods.length ? 'FFFFFFFF' : 'FFFAFAFA'),
        fg: hl.fg,
        align: idx <= 5 ? 'center' : 'left',
        bold: idx === 6 && Boolean(entry?.periods.length),
        size: 9,
      });
    });
    row.height = 19;
    r++;
  }

  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

/**
 * Export a GeneratedSchedule to an Excel (.xlsx) Buffer.
 */
export async function exportScheduleWorkbook(
  schedule: GeneratedSchedule,
  options: ExportOptions = {}
): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'AI Teaching Schedule Generator';
  wb.created = new Date();

  const classes = options.classIds?.length
    ? schedule.classes.filter((c) => options.classIds!.includes(c.classId))
    : schedule.classes;

  // 1. Summary sheet
  addSummarySheet(wb, schedule, classes);

  // 2. Term Calendar sheets (S3-style Mon–Fri weekly grid)
  for (const term of schedule.calendar.source.terms) {
    addTermCalendarSheet(wb, schedule, classes, term.id, term.name, term.start, term.end);
  }

  // 3. One detail sheet per class
  for (const cs of classes) {
    addClassDetailSheet(wb, schedule, cs);
  }

  const out = await wb.xlsx.writeBuffer();
  return Buffer.from(out);
}

/**
 * Export a downloadable blank/sample Lesson Sequence Template (.xlsx).
 */
export async function exportTemplateWorkbook(form: Form, sample?: SubjectSequence): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'AI Teaching Schedule Generator';
  wb.created = new Date();

  const ws = wb.addWorksheet(`S${form} Sequence Template`, {
    views: [{ state: 'frozen', ySplit: 2 }],
  });

  ws.columns = [
    { width: 8 },
    { width: 32 },
    { width: 10 },
    { width: 10 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
    { width: 28 },
  ];

  ws.mergeCells('A1:I1');
  const title = ws.getCell('A1');
  title.value = `S.${form} Subject Lesson Sequence Template — Fill in lessons and import or paste into the Web App`;
  styleCell(title, { bg: COLORS.headerBg, fg: COLORS.headerText, bold: true, size: 12 });
  ws.getRow(1).height = 26;

  const hdr = ws.getRow(2);
  ['Order', 'Lesson Title', 'Code', 'Periods', 'Kind', 'Fixed Date', 'Not Before', 'Not After', 'Notes'].forEach(
    (h, idx) => {
      const c = hdr.getCell(idx + 1);
      c.value = h;
      styleCell(c, { bg: COLORS.termBannerBg, fg: COLORS.headerText, bold: true, align: 'center' });
    }
  );
  hdr.height = 22;

  const items = sample?.items ?? [
    { id: '1', title: 'Unit 1: Introduction', periods: 2, kind: 'lesson' as const, code: 'U1' },
    { id: '2', title: 'Unit 2: Core Concepts', periods: 4, kind: 'lesson' as const, code: 'U2' },
    { id: '3', title: 'Mid-Term Quiz', periods: 1, kind: 'test' as const, code: 'TEST' },
    { id: '4', title: 'Revision', periods: 2, kind: 'revision' as const, code: 'REV' },
  ];

  items.forEach((item, idx) => {
    const row = ws.getRow(idx + 3);
    [
      idx + 1,
      item.title,
      item.code ?? '',
      item.periods,
      item.kind,
      item.fixedDate ?? '',
      item.notBefore ?? '',
      item.notAfter ?? '',
      item.note ?? '',
    ].forEach((v, cIdx) => {
      const c = row.getCell(cIdx + 1);
      c.value = v;
      styleCell(c, { align: cIdx === 0 || cIdx === 2 || cIdx === 3 || cIdx === 4 ? 'center' : 'left' });
    });
    row.height = 20;
  });

  const out = await wb.xlsx.writeBuffer();
  return Buffer.from(out);
}
