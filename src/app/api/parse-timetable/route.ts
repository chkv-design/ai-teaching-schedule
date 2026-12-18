import { NextResponse } from 'next/server';
import { parseTimetableWorkbook } from '@/lib/timetable-parser';

export const runtime = 'nodejs';

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get('file');
    if (!file || !(file instanceof File)) {
      return NextResponse.json({ error: 'No .xlsx timetable file uploaded.' }, { status: 400 });
    }
    const arrayBuffer = await file.arrayBuffer();
    const buffer = Buffer.from(arrayBuffer);
    const timetable = await parseTimetableWorkbook(buffer);
    return NextResponse.json({ timetable, fileName: file.name });
  } catch (err) {
    const msg = err instanceof Error ? err.message : 'Failed to parse timetable workbook';
    return NextResponse.json({ error: msg }, { status: 400 });
  }
}
