import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { describe, it, expect } from 'vitest';
import { buildAcademicCalendar, summarizeCalendar, isTeachingDayForForm } from '@/lib/calendar-engine';
import { parseTimetableWorkbook } from '@/lib/timetable-parser';
import { generateSchedule, detectTeacherConflicts, expandSequence, formatCompactPeriods, formatPeriodSlots } from '@/lib/schedule-engine';
import { exportScheduleWorkbook, exportTemplateWorkbook } from '@/lib/excel-exporter';
import type { CalendarSource, ScheduleConfig, SubjectSequence } from '@/lib/types';

const ROOT = process.cwd();
const CALENDAR_PATH = path.join(ROOT, 'data', 'calendar-2026-2027.json');
const TIMETABLE_PATH = path.join(ROOT, 'data', 'input', 'S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
const SEQUENCES_PATH = path.join(ROOT, 'data', 'sequences.json');

const calendarSource = JSON.parse(fs.readFileSync(CALENDAR_PATH, 'utf-8')) as CalendarSource;
const sequences = JSON.parse(fs.readFileSync(SEQUENCES_PATH, 'utf-8')) as SubjectSequence[];

describe('Academic Calendar Engine (2026-2027)', () => {
  const calendar = buildAcademicCalendar(calendarSource);
  const summary = summarizeCalendar(calendar);

  it('matches Term 1 & Term 2 per-weekday Week A/B teaching day counts with zero mismatches', () => {
    expect(summary.mismatches).toEqual([]);
    const t1Total = Object.values(summary.byTerm['T1']).reduce((s, b) => s + b.total, 0);
    const t2Total = Object.values(summary.byTerm['T2']).reduce((s, b) => s + b.total, 0);
    expect(t1Total).toBe(55);
    expect(t2Total).toBe(75);
  });

  it('computes 197 total school days (including 4 Saturday school days)', () => {
    expect(summary.totalSchoolDays).toBe(197);
    const sdd = calendar.byDate.get('2026-12-01');
    expect(sdd?.type).toBe('no-lesson');
    expect(sdd?.noLessonKind).toBe('staff-development');
    expect(sdd?.isSchoolDay).toBe(true);
  });

  it('applies all 6 official teaching day adjustments correctly', () => {
    // 25/9 Friday A -> Wednesday A
    expect(calendar.byDate.get('2026-09-25')?.cycleDay).toEqual({ week: 'A', weekday: 3 });
    // 16/3 Tuesday B -> Thursday B
    expect(calendar.byDate.get('2027-03-16')?.cycleDay).toEqual({ week: 'B', weekday: 4 });
    // 8/4 Thursday A -> Thursday B (Week A -> Week B swap!)
    expect(calendar.byDate.get('2027-04-08')?.cycleDay).toEqual({ week: 'B', weekday: 4 });
    // 13/4 Tuesday B -> Friday A (Week B -> Week A swap!)
    expect(calendar.byDate.get('2027-04-13')?.cycleDay).toEqual({ week: 'A', weekday: 5 });
    // 15/4 Thursday B -> Thursday A (Week B -> Week A swap!)
    expect(calendar.byDate.get('2027-04-15')?.cycleDay).toEqual({ week: 'A', weekday: 4 });
    // 31/5 Monday A -> Friday A
    expect(calendar.byDate.get('2027-05-31')?.cycleDay).toEqual({ week: 'A', weekday: 5 });
  });

  it('stops regular teaching during exam periods and marks No HW periods', () => {
    const midYearExam = calendar.byDate.get('2026-12-10');
    expect(midYearExam?.type).toBe('no-lesson');
    expect(midYearExam?.noLessonKind).toBe('exam');
    expect(isTeachingDayForForm(midYearExam!, 3)).toBe(false);

    const noHwDay = calendar.byDate.get('2026-11-26');
    expect(noHwDay?.noHomework).toBe(true);
  });
});

describe('Timetable Parser (S1-S3_CL_Lessons_Timetable_2026-2027.xlsx)', () => {
  it('parses all 18 classes with exact period counts and split-class teaching groups', async () => {
    const buf = fs.readFileSync(TIMETABLE_PATH);
    const tt = await parseTimetableWorkbook(buf);

    expect(Object.keys(tt.classes)).toHaveLength(18);

    const expectedCounts: Record<string, number> = {
      '1A': 4, '1B': 4, '1C': 4, '1D': 4, '1E': 4, '1F': 4,
      '2A': 4, '2B': 4, '2C': 4, '2D': 4, '2E': 4, '2F': 4,
      '3A': 6, '3B': 6, '3C': 6, '3D': 0, '3E': 0, '3F': 0,
    };

    for (const [cid, count] of Object.entries(expectedCounts)) {
      expect(tt.classes[cid]?.periods.length, `Class ${cid} period count`).toBe(count);
    }

    // Verify split classes have 2 TeachingGroups parsed from multi-line cell
    const allPeriods = Object.values(tt.classes).flatMap((c) => c.periods);
    const splitPeriods = allPeriods.filter((p) => p.groups.length >= 2);
    expect(splitPeriods.length).toBeGreaterThan(0);
    expect(splitPeriods[0].groups[0].subject).toBe('CL');
    expect(splitPeriods[0].groups[0].teacher).toBeTruthy();
  });

  it('parses the 6-sheet S4-S6 ICT Block 1 & Block 2 stacked timetable workbook', async () => {
    const ictPath = path.join(ROOT, 'data', 'input', 'S4-S6_ICT_Lessons_Timetable_2026-2027.xlsx');
    const tt = await parseTimetableWorkbook(fs.readFileSync(ictPath));

    expect(Object.keys(tt.classes)).toEqual([
      'S4 ICT Block 1',
      'S4 ICT Block 2',
      'S5 ICT Block 1',
      'S5 ICT Block 2',
      'S6 ICT Block 1',
      'S6 ICT Block 2',
    ]);
    expect(tt.classes['S4 ICT Block 1'].periods).toHaveLength(10);
    expect(tt.classes['S4 ICT Block 2'].periods).toHaveLength(10);
    expect(tt.classes['S5 ICT Block 1'].periods).toHaveLength(10);
    expect(tt.classes['S5 ICT Block 2'].periods).toHaveLength(10);
    expect(tt.classes['S6 ICT Block 1'].periods).toHaveLength(10);
    expect(tt.classes['S6 ICT Block 2'].periods).toHaveLength(10);
  });
});

describe('Schedule Engine', () => {
  it('generates S3 schedule across Term 1 with multi-period days, fixedDate, overrides, and 0-period warning', async () => {
    const calendar = buildAcademicCalendar(calendarSource);
    const timetable = await parseTimetableWorkbook(fs.readFileSync(TIMETABLE_PATH));
    const s3Seq = sequences.find((s) => s.id === 's3-cl-db-python')!;
    expect(s3Seq).toBeDefined();

    // Add a fixedDate item to test locking
    const seqWithFixed: SubjectSequence = {
      ...s3Seq,
      items: s3Seq.items.map((it) =>
        it.id === 'db-ws' ? { ...it, fixedDate: '2026-10-12' } : it
      ),
    };

    const config: ScheduleConfig = {
      schemaVersion: 1,
      name: 'S3 Test Run',
      form: 3,
      subjectCode: 'CL',
      calendarId: '2026-2027',
      timetableId: 'default',
      assignments: [
        { classId: '3A', sequenceId: seqWithFixed.id, start: '2026-09-01', end: '2026-12-31' },
        { classId: '3B', sequenceId: seqWithFixed.id, start: '2026-09-01', end: '2026-12-31' },
        { classId: '3D', sequenceId: seqWithFixed.id, start: '2026-09-01', end: '2026-12-31' },
      ],
      sequences: [seqWithFixed],
      annotations: [
        { id: 'ann-1', start: '2026-10-12', text: 'Database Test', kind: 'test', classIds: ['3A'] },
      ],
      overrides: [
        // Add a Return Lesson on a date for 3A
        { id: 'ov-add', date: '2026-09-29', classId: '3A', action: 'add', count: 1, note: 'Return Lesson' },
      ],
      options: {
        fillerLabel: 'Revision / Buffer',
        autoNoHomework: true,
        autoRevisionBeforeExam: 2,
      },
    };

    const generated = generateSchedule(config, calendar, timetable);

    const s3a = generated.classes.find((c) => c.classId === '3A')!;
    const s3b = generated.classes.find((c) => c.classId === '3B')!;
    const s3d = generated.classes.find((c) => c.classId === '3D')!;

    expect(s3a.totalPeriods).toBeGreaterThan(25);
    expect(s3b.totalPeriods).toBeGreaterThan(30);
    // 3D has 0 CL periods -> should emit warning
    expect(s3d.totalPeriods).toBe(0);
    expect(s3d.warnings.some((w) => w.includes('0 scheduled periods'))).toBe(true);

    // Return lesson override added on 2026-09-29
    const retEntry = s3a.entries.find((e) => e.date === '2026-09-29');
    expect(retEntry?.periods.some((p) => p.source === 'added')).toBe(true);
    expect(retEntry?.notes).toContain('Return Lesson');

    // Fixed date item placed on or after 2026-10-12
    const dbWsPeriod = s3a.entries
      .flatMap((e) => e.periods)
      .find((p) => p.unit?.itemId === 'db-ws');
    expect(dbWsPeriod).toBeDefined();
    expect(dbWsPeriod!.date >= '2026-10-12').toBe(true);

    // No periods scheduled during Mid-Year Exam (Dec 7-17)
    const examPeriods = s3a.entries.filter((e) => e.date >= '2026-12-07' && e.date <= '2026-12-17' && e.periods.length > 0);
    expect(examPeriods).toHaveLength(0);

    // Teacher conflict detection runs cleanly
    const conflicts = detectTeacherConflicts(generated, timetable);
    expect(Array.isArray(conflicts)).toBe(true);
  });

  it('formats consecutive coded periods compactly (e.g. DB1,2 and PY1-3)', () => {
    const seq: SubjectSequence = {
      id: 'fmt',
      subject: 'Test',
      form: 3,
      items: [
        { id: '1', title: 'DB', periods: 2, kind: 'lesson', code: 'DB' },
        { id: '2', title: 'PY', periods: 3, kind: 'lesson', code: 'PY' },
      ],
    };
    const units = expandSequence(seq);
    const label2 = formatCompactPeriods([
      { date: '2026-09-07', classId: '3A', lesson: 1, slotIndex: 1, source: 'timetable', status: 'planned', unit: units[0] },
      { date: '2026-09-07', classId: '3A', lesson: 2, slotIndex: 2, source: 'timetable', status: 'planned', unit: units[1] },
    ]);
    expect(label2).toBe('DB1,2');

    const label3 = formatCompactPeriods([
      { date: '2026-09-08', classId: '3A', lesson: 1, slotIndex: 3, source: 'timetable', status: 'planned', unit: units[2] },
      { date: '2026-09-08', classId: '3A', lesson: 2, slotIndex: 4, source: 'timetable', status: 'planned', unit: units[3] },
      { date: '2026-09-08', classId: '3A', lesson: 3, slotIndex: 5, source: 'timetable', status: 'planned', unit: units[4] },
    ]);
    expect(label3).toBe('PY1-3');
  });

  it('formats lesson timeslots cleanly (Period 1, Period 8–9, Period 2, 7, Return)', () => {
    expect(
      formatPeriodSlots([
        { date: '2026-09-07', classId: '3A', lesson: 1, slotIndex: 1, source: 'timetable', status: 'planned' },
      ])
    ).toBe('Period 1');

    expect(
      formatPeriodSlots([
        { date: '2026-09-07', classId: '3A', lesson: 8, slotIndex: 1, source: 'timetable', status: 'planned' },
        { date: '2026-09-07', classId: '3A', lesson: 9, slotIndex: 2, source: 'timetable', status: 'planned' },
      ])
    ).toBe('Period 8–9');

    expect(
      formatPeriodSlots([
        { date: '2026-09-07', classId: '3A', lesson: 2, slotIndex: 1, source: 'timetable', status: 'planned' },
        { date: '2026-09-07', classId: '3A', lesson: 7, slotIndex: 2, source: 'timetable', status: 'planned' },
      ])
    ).toBe('Period 2, 7');

    expect(
      formatPeriodSlots([
        { date: '2026-09-07', classId: '3A', lesson: 10, slotIndex: 1, source: 'added', status: 'planned' },
      ])
    ).toBe('Return');
  });

  it('preserves exact multi-period DB4 (2p) and DB5 (3p) labels across double lessons', async () => {
    const calendar = buildAcademicCalendar(calendarSource);
    const timetable = await parseTimetableWorkbook(fs.readFileSync(TIMETABLE_PATH));
    const s3Seq = sequences.find((s) => s.id === 's3-cl-db-python')!;

    const config: ScheduleConfig = {
      schemaVersion: 1,
      name: 'S3 Term 2 DB Check',
      form: 3,
      subjectCode: 'CL',
      calendarId: '2026-2027',
      timetableId: 'default',
      assignments: [
        { classId: '3A', sequenceId: s3Seq.id, start: '2027-01-18', end: '2027-03-05' },
      ],
      sequences: [s3Seq],
      annotations: [],
      overrides: [],
      options: { fillerLabel: 'Revision / Buffer', autoNoHomework: true, autoRevisionBeforeExam: 2 },
    };

    const generated = generateSchedule(config, calendar, timetable);
    const s3a = generated.classes[0];
    const byDate = new Map(s3a.entries.map((e) => [e.date, e.label]));

    expect(byDate.get('2027-01-21')).toBe('DB1');
    expect(byDate.get('2027-01-26')).toBe('DB2');
    expect(byDate.get('2027-01-29')).toBe('DB3, DB4 (1/2)');
    expect(byDate.get('2027-02-01')).toBe('DB4 (2/2), DB5 (1/3)');
    expect(byDate.get('2027-02-16')).toBe('DB5 (2/3)');
    expect(byDate.get('2027-02-19')).toBe('DB5 (3/3), DB4-5 WS');
    expect(byDate.get('2027-02-22')).toBe('DB4-5 Supp, PY1');
  });

  it('switches automatically between Term 1 and Term 2 timetables based on calendar term dates', async () => {
    const t1ClPath = path.join(ROOT, 'data', 'input', 'Term1_S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
    const t1Tt = await parseTimetableWorkbook(fs.readFileSync(t1ClPath));
    const t2Tt = await parseTimetableWorkbook(fs.readFileSync(TIMETABLE_PATH));
    const calendar = buildAcademicCalendar(calendarSource);
    const s3Seq = sequences.find((s) => s.id === 's3-cl-db-python')!;

    const config: ScheduleConfig = {
      schemaVersion: 1,
      name: 'S3 Dual-Term Rotation',
      form: 3,
      subjectCode: 'CL',
      calendarId: '2026-2027',
      timetableId: 'dual',
      assignments: ['3A', '3D'].map((classId) => ({
        classId,
        sequenceId: s3Seq.id,
        start: '2026-09-01',
        end: '2027-07-18',
      })),
      sequences: [s3Seq],
      annotations: [],
      overrides: [],
      options: { fillerLabel: 'Revision / Buffer', autoNoHomework: true, autoRevisionBeforeExam: 2 },
    };

    const generated = generateSchedule(config, calendar, t1Tt, t2Tt);
    const s3a = generated.classes.find((c) => c.classId === '3A')!;
    const s3d = generated.classes.find((c) => c.classId === '3D')!;

    // 3D has CL in Term 1 only; 3A has CL in Term 2 only
    expect(s3d.perTerm.T1).toBeGreaterThan(20);
    expect(s3d.perTerm.T2 ?? 0).toBe(0);
    expect(s3a.perTerm.T1 ?? 0).toBe(0);
    expect(s3a.perTerm.T2).toBeGreaterThan(20);
    expect(detectTeacherConflicts(generated, t1Tt, t2Tt)).toHaveLength(0);
  });
});

describe('Excel Exporter', () => {
  it('exports full-form, single-class, and template workbooks that load cleanly in ExcelJS', async () => {
    const calendar = buildAcademicCalendar(calendarSource);
    const timetable = await parseTimetableWorkbook(fs.readFileSync(TIMETABLE_PATH));
    const s3Seq = sequences.find((s) => s.id === 's3-cl-db-python')!;

    const config: ScheduleConfig = {
      schemaVersion: 1,
      name: 'S3 Export Test',
      form: 3,
      subjectCode: 'CL',
      calendarId: '2026-2027',
      timetableId: 'default',
      assignments: [
        { classId: '3A', sequenceId: s3Seq.id, start: '2026-09-01', end: '2027-07-18' },
        { classId: '3B', sequenceId: s3Seq.id, start: '2026-09-01', end: '2027-07-18' },
      ],
      sequences: [s3Seq],
      annotations: [],
      overrides: [],
      options: { fillerLabel: 'Revision / Buffer', autoNoHomework: true, autoRevisionBeforeExam: 2 },
    };

    const generated = generateSchedule(config, calendar, timetable);

    // Full-form workbook
    const fullBuf = await exportScheduleWorkbook(generated);
    const wbFull = new ExcelJS.Workbook();
    await wbFull.xlsx.load(fullBuf as unknown as ExcelJS.Buffer);
    const fullNames = wbFull.worksheets.map((w) => w.name);
    expect(fullNames).toEqual(['Summary', 'T1 Calendar', 'T2 Calendar', '3A', '3B']);

    // Single-class workbook
    const singleBuf = await exportScheduleWorkbook(generated, { classIds: ['3A'] });
    const wbSingle = new ExcelJS.Workbook();
    await wbSingle.xlsx.load(singleBuf as unknown as ExcelJS.Buffer);
    const singleNames = wbSingle.worksheets.map((w) => w.name);
    expect(singleNames).toEqual(['Summary', 'T1 Calendar', 'T2 Calendar', '3A']);

    // Template workbook
    const tplBuf = await exportTemplateWorkbook(3, s3Seq);
    const wbTpl = new ExcelJS.Workbook();
    await wbTpl.xlsx.load(tplBuf as unknown as ExcelJS.Buffer);
    expect(wbTpl.worksheets[0].name).toBe('S3 Sequence Template');
  });
});
