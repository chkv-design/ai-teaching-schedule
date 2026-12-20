import fs from 'node:fs';
import path from 'node:path';
import { NextResponse } from 'next/server';
import { parseTimetableWorkbook } from '@/lib/timetable-parser';
import type { CalendarSource, SubjectSequence } from '@/lib/types';

export const runtime = 'nodejs';

export async function GET() {
  try {
    const root = process.cwd();
    const calendarPath = path.join(root, 'data', 'calendar-2026-2027.json');
    const sequencesPath = path.join(root, 'data', 'sequences.json');
    const clTimetablePath = path.join(root, 'data', 'input', 'S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
    const ictTimetablePath = path.join(root, 'data', 'input', 'S4-S6_ICT_Lessons_Timetable_2026-2027.xlsx');

    const calendar = JSON.parse(fs.readFileSync(calendarPath, 'utf-8')) as CalendarSource;
    const sequences = JSON.parse(fs.readFileSync(sequencesPath, 'utf-8')) as SubjectSequence[];
    const clTimetable = await parseTimetableWorkbook(fs.readFileSync(clTimetablePath));

    let timetable = clTimetable;
    if (fs.existsSync(ictTimetablePath)) {
      const ictTimetable = await parseTimetableWorkbook(fs.readFileSync(ictTimetablePath));
      timetable = {
        ...clTimetable,
        subject: 'CL / ICT',
        classes: {
          ...clTimetable.classes,
          ...ictTimetable.classes,
        },
      };
    }

    return NextResponse.json({ calendar, timetable, sequences });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to load default datasets';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
