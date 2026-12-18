import fs from 'node:fs';
import path from 'node:path';
import { buildAcademicCalendar } from '../src/lib/calendar-engine';
import { parseTimetableWorkbook } from '../src/lib/timetable-parser';
import { generateSchedule } from '../src/lib/schedule-engine';
import { exportScheduleWorkbook } from '../src/lib/excel-exporter';
import type { CalendarSource, Form, ScheduleConfig, SubjectSequence } from '../src/lib/types';

async function main() {
  const root = process.cwd();
  const calPath = path.join(root, 'data', 'calendar-2026-2027.json');
  const seqPath = path.join(root, 'data', 'sequences.json');
  const ttPath = path.join(root, 'data', 'input', 'S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
  const outDir = path.join(root, 'output', 'samples');

  fs.mkdirSync(outDir, { recursive: true });

  const calendarSource = JSON.parse(fs.readFileSync(calPath, 'utf-8')) as CalendarSource;
  const sequences = JSON.parse(fs.readFileSync(seqPath, 'utf-8')) as SubjectSequence[];
  const timetable = await parseTimetableWorkbook(fs.readFileSync(ttPath));
  const calendar = buildAcademicCalendar(calendarSource);

  const start = calendarSource.terms[0].start;
  const end = calendarSource.terms[calendarSource.terms.length - 1].end;

  for (const form of [1, 2, 3] as Form[]) {
    const seq = sequences.find((s) => s.form === form);
    if (!seq) continue;

    const classIds = ['A', 'B', 'C', 'D', 'E', 'F'].map((l) => `${form}${l}`);
    const config: ScheduleConfig = {
      schemaVersion: 1,
      name: `S.${form} ${seq.subject}`,
      form,
      subjectCode: timetable.subject,
      calendarId: calendarSource.schoolYear,
      timetableId: 'default',
      assignments: classIds.map((classId) => ({
        classId,
        sequenceId: seq.id,
        start,
        end,
      })),
      sequences: [seq],
      annotations:
        form === 3
          ? [
              {
                id: 's3-db-test',
                start: '2026-10-12',
                text: 'Database Test',
                kind: 'test',
                classIds: ['3A', '3B', '3C'],
              },
            ]
          : [],
      overrides: [],
      options: {
        fillerLabel: 'Revision / Buffer',
        autoNoHomework: true,
        autoRevisionBeforeExam: 2,
      },
    };

    const generated = generateSchedule(config, calendar, timetable);
    const buffer = await exportScheduleWorkbook(generated);
    const outFile = path.join(outDir, `S${form}_Teaching_Schedule_${calendarSource.schoolYear}.xlsx`);
    fs.writeFileSync(outFile, buffer);

    const totalPeriods = generated.classes.reduce((s, c) => s + c.totalPeriods, 0);
    console.log(
      `Generated ${path.relative(root, outFile)} (${(buffer.length / 1024).toFixed(1)} KB, ${totalPeriods} total periods across ${generated.classes.length} classes)`
    );
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
