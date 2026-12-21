import { NextResponse } from 'next/server';
import { buildAcademicCalendar, summarizeCalendar } from '@/lib/calendar-engine';
import { detectTeacherConflicts, generateSchedule } from '@/lib/schedule-engine';
import type { CalendarSource, ScheduleConfig, TimetableSet } from '@/lib/types';

export const runtime = 'nodejs';

interface GenerateBody {
  config: ScheduleConfig;
  calendar: CalendarSource;
  timetable: TimetableSet;
  term2Timetable?: TimetableSet;
}

export async function POST(request: Request) {
  try {
    const body = (await request.json()) as GenerateBody;
    if (!body?.config || !body?.calendar || !body?.timetable) {
      return NextResponse.json(
        { error: 'Missing required fields: config, calendar, timetable' },
        { status: 400 }
      );
    }

    const academicCalendar = buildAcademicCalendar(body.calendar);
    const calendarSummary = summarizeCalendar(academicCalendar);
    const schedule = generateSchedule(
      body.config,
      academicCalendar,
      body.timetable,
      body.term2Timetable
    );
    const conflicts = detectTeacherConflicts(
      schedule,
      body.timetable,
      body.term2Timetable
    );

    // Strip non-JSON Map (`byDate`) while keeping `source` and `days`
    return NextResponse.json({
      schedule: {
        ...schedule,
        calendar: {
          source: schedule.calendar.source,
          days: schedule.calendar.days,
        },
      },
      calendarSummary,
      conflicts,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to generate schedule';
    return NextResponse.json({ error: msg }, { status: 500 });
  }
}
