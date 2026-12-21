import { NextResponse } from 'next/server';
import { buildAcademicCalendar } from '@/lib/calendar-engine';
import { generateSchedule } from '@/lib/schedule-engine';
import { exportScheduleWorkbook, exportTemplateWorkbook } from '@/lib/excel-exporter';
import type { CalendarSource, Form, ScheduleConfig, SubjectSequence, TimetableSet } from '@/lib/types';

export const runtime = 'nodejs';

interface ExportBody {
  mode: 'full' | 'single' | 'template';
  classId?: string;
  form?: Form;
  sampleSequence?: SubjectSequence;
  config?: ScheduleConfig;
  calendar?: CalendarSource;
  timetable?: TimetableSet;
  term2Timetable?: TimetableSet;
}

export async function POST(request: Request) {
  try {
    const body = (await request.json()) as ExportBody;

    if (body.mode === 'template') {
      const form = body.form ?? body.config?.form ?? 3;
      const buf = await exportTemplateWorkbook(form, body.sampleSequence);
      return new NextResponse(new Uint8Array(buf), {
        status: 200,
        headers: {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Content-Disposition': `attachment; filename="S${form}_Lesson_Sequence_Template.xlsx"`,
        },
      });
    }

    if (!body.config || !body.calendar || !body.timetable) {
      return NextResponse.json(
        { error: 'Missing required fields: config, calendar, timetable' },
        { status: 400 }
      );
    }

    const academicCalendar = buildAcademicCalendar(body.calendar);
    const schedule = generateSchedule(
      body.config,
      academicCalendar,
      body.timetable,
      body.term2Timetable
    );

    const classIds = body.mode === 'single' && body.classId ? [body.classId] : undefined;
    const buf = await exportScheduleWorkbook(schedule, { classIds });

    const safeYear = body.calendar.schoolYear.replace(/[^0-9-]/g, '') || '2026-2027';
    const fileName =
      body.mode === 'single' && body.classId
        ? `${body.classId}_Teaching_Schedule_${safeYear}.xlsx`
        : `S${body.config.form}_Teaching_Schedule_${safeYear}.xlsx`;

    return new NextResponse(new Uint8Array(buf), {
      status: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${fileName}"`,
      },
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to export Excel workbook';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
