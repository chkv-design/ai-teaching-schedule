import fs from 'node:fs';
import path from 'node:path';
import { NextResponse } from 'next/server';
import { parseCalendarJSON, parseCalendarPDF } from '@/lib/calendar-parser';
import { buildAcademicCalendar, summarizeCalendar } from '@/lib/calendar-engine';
import type { CalendarSource } from '@/lib/types';

export const runtime = 'nodejs';

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get('file');
    if (!file || !(file instanceof File)) {
      return NextResponse.json({ error: 'No calendar file (.json or .pdf) uploaded.' }, { status: 400 });
    }

    const name = file.name.toLowerCase();
    let calendarSource: CalendarSource;
    if (name.endsWith('.json')) {
      const text = await file.text();
      calendarSource = parseCalendarJSON(text);
    } else if (name.endsWith('.pdf')) {
      const buf = new Uint8Array(await file.arrayBuffer());
      const fallbackPath = path.join(process.cwd(), 'data', 'calendar-2026-2027.json');
      const fallbackBase = JSON.parse(fs.readFileSync(fallbackPath, 'utf-8')) as CalendarSource;
      const parsed = await parseCalendarPDF(buf, fallbackBase);
      calendarSource = parsed.calendar;
    } else {
      return NextResponse.json(
        { error: 'Unsupported file format. Please upload a .json or .pdf school calendar.' },
        { status: 400 }
      );
    }

    const built = buildAcademicCalendar(calendarSource);
    const summary = summarizeCalendar(built);
    return NextResponse.json({ calendar: calendarSource, summary, fileName: file.name });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to parse school calendar';
    return NextResponse.json({ error: msg }, { status: 400 });
  }
}
