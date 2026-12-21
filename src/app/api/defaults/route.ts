import fs from 'node:fs';
import path from 'node:path';
import { NextResponse } from 'next/server';
import { parseTimetableWorkbook } from '@/lib/timetable-parser';
import type { CalendarSource, SubjectSequence, TimetableSet } from '@/lib/types';

export const runtime = 'nodejs';

async function loadMergedTimetable(
  clPath: string,
  ictPath: string
): Promise<TimetableSet> {
  const clTimetable = await parseTimetableWorkbook(fs.readFileSync(clPath));
  if (!fs.existsSync(ictPath)) return clTimetable;
  const ictTimetable = await parseTimetableWorkbook(fs.readFileSync(ictPath));
  return {
    ...clTimetable,
    subject: 'CL / ICT',
    classes: {
      ...clTimetable.classes,
      ...ictTimetable.classes,
    },
  };
}

export async function GET() {
  try {
    const root = process.cwd();
    const calendarPath = path.join(root, 'data', 'calendar-2026-2027.json');
    const sequencesPath = path.join(root, 'data', 'sequences.json');

    const t1ClPath = path.join(root, 'data', 'input', 'Term1_S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
    const t1IctPath = path.join(root, 'data', 'input', 'Term1_S4-S6_ICT_Lessons_Timetable_2026-2027.xlsx');
    const t2ClPath = path.join(root, 'data', 'input', 'S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
    const t2IctPath = path.join(root, 'data', 'input', 'S4-S6_ICT_Lessons_Timetable_2026-2027.xlsx');

    const calendar = JSON.parse(fs.readFileSync(calendarPath, 'utf-8')) as CalendarSource;
    const sequences = JSON.parse(fs.readFileSync(sequencesPath, 'utf-8')) as SubjectSequence[];

    const term2Timetable = await loadMergedTimetable(t2ClPath, t2IctPath);
    const term1Timetable = fs.existsSync(t1ClPath)
      ? await loadMergedTimetable(t1ClPath, t1IctPath)
      : term2Timetable;

    return NextResponse.json({
      calendar,
      timetable: term1Timetable,
      term1Timetable,
      term2Timetable,
      sequences,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to load default datasets';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
