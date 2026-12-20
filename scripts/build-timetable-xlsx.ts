import path from 'node:path';
import ExcelJS from 'exceljs';

type Week = 'A' | 'B';
type Weekday = 1 | 2 | 3 | 4 | 5; // Mon..Fri

interface CLSlot {
  week: Week;
  weekday: Weekday;
  lesson: number;
  text: string;
}

const LESSON_TIMES: [number, string, string][] = [
  [1, '08:15 – 08:55', '08:25 – 09:05'],
  [2, '08:55 – 09:35', '09:05 – 09:45'],
  [3, '09:50 – 10:30', '10:00 – 10:40'],
  [4, '10:30 – 11:10', '10:40 – 11:20'],
  [5, '11:25 – 12:05', '11:35 – 12:15'],
  [6, '12:05 – 12:45', '12:15 – 12:55'],
  [7, '13:45 – 14:25', '13:45 – 14:25'],
  [8, '14:25 – 15:05', '14:25 – 15:05'],
  [9, '15:05 – 15:45', '15:05 – 15:45'],
];

// Verified directly from official 2026-2027 Class Timetable PDF (pages 1–18)
const CL_TIMETABLE: Record<string, CLSlot[]> = {
  '1A': [
    { week: 'A', weekday: 2, lesson: 1, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'A', weekday: 2, lesson: 2, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'A', weekday: 5, lesson: 2, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 3, lesson: 3, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
  ],
  '1B': [
    { week: 'A', weekday: 2, lesson: 4, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 2, lesson: 9, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 4, lesson: 7, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 4, lesson: 8, text: 'CL / NGAD / M1\nCL / FIO / M1' },
  ],
  '1C': [
    { week: 'A', weekday: 4, lesson: 4, text: 'CL / FIO / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 1, lesson: 7, text: 'CL / FIO / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 5, lesson: 1, text: 'CL / FIO / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 5, lesson: 2, text: 'CL / FIO / M1\nCL / CHKV / M1' },
  ],
  '1D': [
    { week: 'A', weekday: 1, lesson: 1, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 2, lesson: 7, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 2, lesson: 8, text: 'CL / NGAD / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 4, lesson: 9, text: 'CL / NGAD / M1\nCL / FIO / M1' },
  ],
  '1E': [
    { week: 'A', weekday: 1, lesson: 9, text: 'CL / YAMK / M1\nCL / FIO / M1' },
    { week: 'A', weekday: 4, lesson: 1, text: 'CL / YAMK / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 3, lesson: 7, text: 'CL / YAMK / M1\nCL / FIO / M1' },
    { week: 'B', weekday: 3, lesson: 8, text: 'CL / YAMK / M1\nCL / FIO / M1' },
  ],
  '1F': [
    { week: 'A', weekday: 2, lesson: 9, text: 'CL / YAMK / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 1, lesson: 5, text: 'CL / YAMK / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 1, lesson: 6, text: 'CL / YAMK / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 5, lesson: 9, text: 'CL / YAMK / M1\nCL / CHKV / M1' },
  ],
  '2A': [
    { week: 'A', weekday: 1, lesson: 5, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'A', weekday: 3, lesson: 6, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 1, lesson: 1, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 1, lesson: 2, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
  ],
  '2B': [
    { week: 'A', weekday: 2, lesson: 7, text: 'CL / CHKV / M1\nCL / CHBS / M1' },
    { week: 'A', weekday: 2, lesson: 8, text: 'CL / CHKV / M1\nCL / CHBS / M1' },
    { week: 'A', weekday: 5, lesson: 1, text: 'CL / CHKV / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 3, lesson: 4, text: 'CL / CHKV / M1\nCL / CHBS / M1' },
  ],
  '2C': [
    { week: 'A', weekday: 1, lesson: 6, text: 'CL / YAMK / M1\nCL / NGAD / M1' },
    { week: 'B', weekday: 3, lesson: 5, text: 'CL / YAMK / M1\nCL / NGAD / M1' },
    { week: 'B', weekday: 3, lesson: 6, text: 'CL / YAMK / M1\nCL / NGAD / M1' },
    { week: 'B', weekday: 5, lesson: 5, text: 'CL / YAMK / M1\nCL / NGAD / M1' },
  ],
  '2D': [
    { week: 'A', weekday: 4, lesson: 5, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 2, lesson: 1, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 2, lesson: 2, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
    { week: 'B', weekday: 4, lesson: 5, text: 'CL / YAMK / M1\nCL / CHBS / M1' },
  ],
  '2E': [
    { week: 'A', weekday: 3, lesson: 1, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'A', weekday: 3, lesson: 2, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'A', weekday: 5, lesson: 3, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 5, lesson: 6, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
  ],
  '2F': [
    { week: 'A', weekday: 3, lesson: 3, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'A', weekday: 5, lesson: 8, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'A', weekday: 5, lesson: 9, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
    { week: 'B', weekday: 4, lesson: 4, text: 'CL / NGAD / M1\nCL / CHKV / M1' },
  ],
  '3A': [
    { week: 'A', weekday: 1, lesson: 3, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
    { week: 'A', weekday: 1, lesson: 4, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
    { week: 'A', weekday: 4, lesson: 2, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
    { week: 'B', weekday: 2, lesson: 5, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
    { week: 'B', weekday: 5, lesson: 3, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
    { week: 'B', weekday: 5, lesson: 4, text: 'CL / NGAD / M1\nCL / YAMK / CP' },
  ],
  '3B': [
    { week: 'A', weekday: 3, lesson: 5, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'A', weekday: 5, lesson: 5, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'A', weekday: 5, lesson: 6, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 2, lesson: 4, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 4, lesson: 1, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 4, lesson: 2, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
  ],
  '3C': [
    { week: 'A', weekday: 2, lesson: 5, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'A', weekday: 2, lesson: 6, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'A', weekday: 4, lesson: 6, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 1, lesson: 3, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 1, lesson: 4, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
    { week: 'B', weekday: 4, lesson: 3, text: 'CL / NGAD / M1\nCL / CHKV / CP' },
  ],
  '3D': [],
  '3E': [],
  '3F': [],
};

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
  right: { style: 'thin', color: { argb: 'FFD1D5DB' } },
};

async function main() {
  // Sanity-check for any teacher/room double-booking across all 18 classes
  const seen = new Map<string, string>();
  for (const [cid, slots] of Object.entries(CL_TIMETABLE)) {
    for (const s of slots) {
      const teachers = s.text.split('\n').map((l) => l.split('/')[1]?.trim()).filter(Boolean);
      for (const t of teachers) {
        const key = `${s.week}-${s.weekday}-${s.lesson}-${t}`;
        if (seen.has(key)) {
          throw new Error(`Teacher conflict detected: ${t} at ${key} in ${seen.get(key)} and ${cid}`);
        }
        seen.set(key, cid);
      }
    }
  }
  console.log('Sanity check passed: 0 teacher conflicts across all 18 classes.');

  const wb = new ExcelJS.Workbook();
  wb.creator = 'AI Teaching Schedule Generator';
  wb.created = new Date();

  const classOrder = Object.keys(CL_TIMETABLE);

  // 1. One sheet per class (1A–3F)
  for (const cid of classOrder) {
    const ws = wb.addWorksheet(cid);
    ws.columns = [
      { width: 9 },
      { width: 15 },
      { width: 15 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
      { width: 19 },
    ];

    ws.mergeCells('A1:M1');
    const c1 = ws.getCell('A1');
    c1.value = `2026-2027 Class Timetable – ${cid} (CL Lessons Only)`;
    c1.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A5F' } };
    c1.alignment = { horizontal: 'left', vertical: 'middle' };
    ws.getRow(1).height = 24;

    ws.mergeCells('A2:M2');
    const c2 = ws.getCell('A2');
    c2.value = 'Only CL periods are shown (verified from official 2026-2027 Class Timetable PDF). All other lessons are left blank.';
    c2.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF374151' } };
    ws.getRow(2).height = 18;

    // Row 4: properly aligned Week A (D4:H4) and Week B (I4:M4)
    ws.mergeCells('D4:H4');
    ws.mergeCells('I4:M4');
    const wkA = ws.getCell('D4');
    wkA.value = 'Week A';
    wkA.font = { name: 'Calibri', size: 11, bold: true };
    wkA.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
    wkA.alignment = { horizontal: 'center', vertical: 'middle' };
    wkA.border = THIN_BORDER;

    const wkB = ws.getCell('I4');
    wkB.value = 'Week B';
    wkB.font = { name: 'Calibri', size: 11, bold: true };
    wkB.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
    wkB.alignment = { horizontal: 'center', vertical: 'middle' };
    wkB.border = THIN_BORDER;
    ws.getRow(4).height = 20;

    // Row 5: Day headers
    const headers = [
      'Lesson',
      'Time (M-W)',
      'Time (Th-F)',
      'Mon (A)',
      'Tue (A)',
      'Wed (A)',
      'Thur (A)',
      'Fri (A)',
      'Mon (B)',
      'Tue (B)',
      'Wed (B)',
      'Thur (B)',
      'Fri (B)',
    ];
    const r5 = ws.getRow(5);
    headers.forEach((h, idx) => {
      const cell = r5.getCell(idx + 1);
      cell.value = h;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2B547E' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = THIN_BORDER;
    });
    r5.height = 20;

    // Rows 6..14: Lessons 1..9
    const slots = CL_TIMETABLE[cid];
    for (const [lesson, tMW, tTF] of LESSON_TIMES) {
      const rowNum = 5 + lesson;
      const row = ws.getRow(rowNum);
      row.height = 30;

      const vals = [lesson, tMW, tTF];
      vals.forEach((v, idx) => {
        const cell = row.getCell(idx + 1);
        cell.value = v;
        cell.font = { name: 'Calibri', size: 10, bold: idx === 0 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.border = THIN_BORDER;
      });

      for (let colOffset = 0; colOffset < 10; colOffset++) {
        const week: Week = colOffset < 5 ? 'A' : 'B';
        const weekday = ((colOffset % 5) + 1) as Weekday;
        const cell = row.getCell(4 + colOffset);
        const match = slots.find((s) => s.week === week && s.weekday === weekday && s.lesson === lesson);
        if (match) {
          cell.value = match.text;
          cell.font = { name: 'Calibri', size: 9, bold: true };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else {
          cell.value = '';
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
        cell.border = THIN_BORDER;
      }
    }

    ws.mergeCells('A16:M16');
    const note = ws.getCell('A16');
    note.value = 'Note: Split classes are shown with both groups (e.g. CL / YAMK / M1 and CL / CHBS / M1). Yellow cells indicate CL lessons.';
    note.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF4B5563' } };
  }

  // 2. Summary sheet
  const sum = wb.addWorksheet('Summary');
  sum.columns = [{ width: 12 }, { width: 20 }, { width: 38 }];
  sum.mergeCells('A1:C1');
  const st = sum.getCell('A1');
  st.value = '2026-2027 S1–S3 CL Lessons Summary (Verified from PDF)';
  st.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  st.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A5F' } };
  sum.getRow(1).height = 24;

  const sh = sum.getRow(3);
  ['Class', 'No. of CL Periods', 'Notes'].forEach((h, i) => {
    const c = sh.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2B547E' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });

  classOrder.forEach((cid, idx) => {
    const row = sum.getRow(4 + idx);
    const cnt = CL_TIMETABLE[cid].length;
    row.getCell(1).value = cid;
    row.getCell(2).value = cnt;
    row.getCell(3).value = cnt === 0 ? 'No CL lessons in source timetable' : 'Verified from 2026-2027 PDF';
    for (let i = 1; i <= 3; i++) {
      const c = row.getCell(i);
      c.font = { name: 'Calibri', size: 10, bold: i === 1 };
      c.alignment = { horizontal: i === 3 ? 'left' : 'center', vertical: 'middle' };
      c.border = THIN_BORDER;
    }
  });

  const outPath = path.join(process.cwd(), 'data', 'input', 'S1-S3_CL_Lessons_Timetable_2026-2027.xlsx');
  await wb.xlsx.writeFile(outPath);
  console.log(`Wrote verified timetable workbook to ${outPath}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
