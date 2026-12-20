import fs from 'node:fs';
import path from 'node:path';
import ExcelJS from 'exceljs';

type Week = 'A' | 'B';
type Weekday = 1 | 2 | 3 | 4 | 5;

interface CLSlot {
  week: Week;
  weekday: Weekday;
  lesson: number;
  text: string;
}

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

type GridRow =
  | { kind: 'homeroom'; tMW: string; tTF: string }
  | { kind: 'break'; tMW: string; tTF: string; label: string }
  | { kind: 'lesson'; lesson: number; tMW: string; tTF: string };

const ORIGINAL_GRID_ROWS: GridRow[] = [
  { kind: 'homeroom', tMW: '08:00 – 08:15', tTF: '08:00 – 08:25' },
  { kind: 'lesson', lesson: 1, tMW: '08:15 – 08:55', tTF: '08:25 – 09:05' },
  { kind: 'lesson', lesson: 2, tMW: '08:55 – 09:35', tTF: '09:05 – 09:45' },
  { kind: 'break', tMW: '09:35 – 09:50', tTF: '09:45 – 10:00', label: 'Recess' },
  { kind: 'lesson', lesson: 3, tMW: '09:50 – 10:30', tTF: '10:00 – 10:40' },
  { kind: 'lesson', lesson: 4, tMW: '10:30 – 11:10', tTF: '10:40 – 11:20' },
  { kind: 'break', tMW: '11:10 – 11:25', tTF: '11:20 – 11:35', label: 'Recess' },
  { kind: 'lesson', lesson: 5, tMW: '11:25 – 12:05', tTF: '11:35 – 12:15' },
  { kind: 'lesson', lesson: 6, tMW: '12:05 – 12:45', tTF: '12:15 – 12:55' },
  { kind: 'break', tMW: '12:45 – 13:45', tTF: '12:55 – 13:45', label: 'Lunch Time' },
  { kind: 'lesson', lesson: 7, tMW: '13:45 – 14:25', tTF: '13:45 – 14:25' },
  { kind: 'lesson', lesson: 8, tMW: '14:25 – 15:05', tTF: '14:25 – 15:05' },
  { kind: 'lesson', lesson: 9, tMW: '15:05 – 15:45', tTF: '15:05 – 15:45' },
];

const BORDER_THIN: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF374151' } },
  left: { style: 'thin', color: { argb: 'FF374151' } },
  bottom: { style: 'thin', color: { argb: 'FF374151' } },
  right: { style: 'thin', color: { argb: 'FF374151' } },
};

function renderWeekTable(
  ws: ExcelJS.Worksheet,
  startRow: number,
  week: Week,
  slots: CLSlot[]
): number {
  const headerBg = week === 'A' ? 'FFD9EAD3' : 'FFCFE2F3';
  const breakBg = week === 'A' ? 'FFEAF4E6' : 'FFE6F0FA';

  const hdr = ws.getRow(startRow);
  const cols = [
    'M-W',
    'Th-F',
    'Lesson',
    `Mon (${week})`,
    `Tue (${week})`,
    `Wed (${week})`,
    `Thur (${week})`,
    `Fri (${week})`,
  ];
  cols.forEach((h, i) => {
    const c = hdr.getCell(i + 1);
    c.value = h;
    c.font = { name: 'Calibri', size: 10, bold: true };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: headerBg } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = BORDER_THIN;
  });
  hdr.height = 21;

  let r = startRow + 1;
  for (const item of ORIGINAL_GRID_ROWS) {
    const row = ws.getRow(r);
    const cMW = row.getCell(1);
    const cTF = row.getCell(2);
    const cL = row.getCell(3);

    cMW.value = item.tMW;
    cTF.value = item.tTF;
    cMW.font = { name: 'Calibri', size: 9 };
    cTF.font = { name: 'Calibri', size: 9 };
    cMW.alignment = { horizontal: 'center', vertical: 'middle' };
    cTF.alignment = { horizontal: 'center', vertical: 'middle' };
    cMW.border = BORDER_THIN;
    cTF.border = BORDER_THIN;

    if (item.kind === 'homeroom') {
      cL.value = '';
      cL.border = BORDER_THIN;
      ws.mergeCells(r, 4, r, 6);
      const hr = row.getCell(4);
      hr.value = 'Home Room';
      hr.font = { name: 'Calibri', size: 9, italic: true };
      hr.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: breakBg } };
      hr.alignment = { horizontal: 'center', vertical: 'middle' };
      for (let col = 4; col <= 6; col++) row.getCell(col).border = BORDER_THIN;

      const wa = row.getCell(7);
      wa.value = 'Weekly Assembly';
      wa.font = { name: 'Calibri', size: 9, italic: true };
      wa.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: breakBg } };
      wa.alignment = { horizontal: 'center', vertical: 'middle' };
      wa.border = BORDER_THIN;

      const cl = row.getCell(8);
      cl.value = 'Cath Lesson / Home Room';
      cl.font = { name: 'Calibri', size: 9, italic: true };
      cl.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: breakBg } };
      cl.alignment = { horizontal: 'center', vertical: 'middle' };
      cl.border = BORDER_THIN;
      row.height = 18;
    } else if (item.kind === 'break') {
      cL.value = '';
      cL.border = BORDER_THIN;
      ws.mergeCells(r, 4, r, 8);
      const b = row.getCell(4);
      b.value = item.label;
      b.font = { name: 'Calibri', size: 9, bold: true };
      b.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: breakBg } };
      b.alignment = { horizontal: 'center', vertical: 'middle' };
      for (let col = 4; col <= 8; col++) row.getCell(col).border = BORDER_THIN;
      row.height = 17;
    } else {
      cL.value = item.lesson;
      cL.font = { name: 'Calibri', size: 10, bold: true };
      cL.alignment = { horizontal: 'center', vertical: 'middle' };
      cL.border = BORDER_THIN;

      for (let wd = 1; wd <= 5; wd++) {
        const cell = row.getCell(3 + wd);
        const match = slots.find(
          (s) => s.week === week && s.weekday === (wd as Weekday) && s.lesson === item.lesson
        );
        if (match) {
          cell.value = match.text;
          cell.font = { name: 'Calibri', size: 9, bold: true };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else {
          cell.value = '';
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
        cell.border = BORDER_THIN;
      }
      row.height = 30;
    }
    r++;
  }
  return r;
}

async function main() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'AI Teaching Schedule Generator';
  wb.created = new Date();

  const classes = Object.keys(CL_TIMETABLE); // Exact 18 sheets: 1A-1F, 2A-2F, 3A-3F

  for (const cid of classes) {
    const ws = wb.addWorksheet(cid);
    ws.columns = [
      { width: 14 },
      { width: 14 },
      { width: 8 },
      { width: 20 },
      { width: 20 },
      { width: 20 },
      { width: 20 },
      { width: 20 },
    ];

    ws.mergeCells('A1:H1');
    const title = ws.getCell('A1');
    title.value = `2026-2027 Class Timetable – Class ${cid} (CL Lessons Only)`;
    title.font = { name: 'Calibri', size: 13, bold: true };
    title.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(1).height = 24;

    ws.mergeCells('A2:H2');
    const sub = ws.getCell('A2');
    const count = CL_TIMETABLE[cid].length;
    sub.value = `CL Periods per 2-week cycle: ${count}  (Non-CL periods left blank)`;
    sub.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF4B5563' } };
    sub.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getRow(2).height = 18;

    const afterA = renderWeekTable(ws, 4, 'A', CL_TIMETABLE[cid]);
    renderWeekTable(ws, afterA + 1, 'B', CL_TIMETABLE[cid]);

    ws.pageSetup = {
      paperSize: 9, // A4
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
    };
  }

  const outDir = path.join(process.cwd(), 'output');
  fs.mkdirSync(outDir, { recursive: true });
  const outPath = path.join(outDir, 'S1-S3_CL_Lessons_Timetable_2026-2027_18sheets.xlsx');
  await wb.xlsx.writeFile(outPath);
  console.log(`Generated ${outPath} with ${wb.worksheets.length} sheets: ${wb.worksheets.map((w) => w.name).join(', ')}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
