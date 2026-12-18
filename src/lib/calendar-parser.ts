import type { AdjustmentDef, CalendarSource, ISODate, SchoolWeekday, WeekLetter } from './types';

const DAY_NAME_TO_NUM: Record<string, SchoolWeekday> = {
  monday: 1,
  mon: 1,
  tuesday: 2,
  tue: 2,
  wednesday: 3,
  wed: 3,
  thursday: 4,
  thu: 4,
  thur: 4,
  friday: 5,
  fri: 5,
};

/**
 * Validate and parse a JSON CalendarSource.
 */
export function parseCalendarJSON(text: string): CalendarSource {
  const parsed = JSON.parse(text) as CalendarSource;
  if (!parsed || typeof parsed !== 'object' || !parsed.schoolYear || !Array.isArray(parsed.terms)) {
    throw new Error('Invalid calendar JSON: missing required fields (schoolYear, terms, holidays).');
  }
  return {
    schemaVersion: 1,
    schoolYear: parsed.schoolYear,
    firstDay: parsed.firstDay,
    lastDay: parsed.lastDay,
    terms: parsed.terms ?? [],
    weekLetters: parsed.weekLetters ?? {},
    holidays: parsed.holidays ?? [],
    extraSchoolDays: parsed.extraSchoolDays ?? [],
    noLessonDays: parsed.noLessonDays ?? [],
    adjustments: parsed.adjustments ?? [],
    noHomeworkPeriods: parsed.noHomeworkPeriods ?? [],
    events: parsed.events ?? [],
    expectedTeachingDays: parsed.expectedTeachingDays,
    meta: parsed.meta,
  };
}

/**
 * Best-effort parser for uploaded School Calendar PDF files using `unpdf`.
 * Extracts school year, teaching-day adjustments (e.g. "25/9 Friday A → Wednesday A"),
 * and merges them on top of a fallback base calendar if needed so the user immediately
 * gets a working, editable calendar structure.
 */
export async function parseCalendarPDF(
  buffer: Uint8Array,
  fallbackBase: CalendarSource
): Promise<{ calendar: CalendarSource; extractedAdjustments: number; rawTextPreview: string }> {
  const { extractText } = await import('unpdf');
  const { text } = await extractText(buffer, { mergePages: true });
  const fullText = Array.isArray(text) ? text.join('\n') : String(text ?? '');

  // Detect school year like 2026-2027
  const yearMatch = fullText.match(/(20\d{2})\s*[-–]\s*(20\d{2})/);
  const startYear = yearMatch ? Number(yearMatch[1]) : Number(fallbackBase.schoolYear.slice(0, 4));
  const endYear = yearMatch ? Number(yearMatch[2]) : startYear + 1;
  const schoolYear = `${startYear}-${endYear}`;

  // Extract teaching day adjustments like "25/9 Friday A → Wednesday A"
  const adjustments: AdjustmentDef[] = [];
  const adjRe =
    /(\d{1,2})\s*\/\s*(\d{1,2})\s+(Monday|Tuesday|Wednesday|Thursday|Friday)\s+([AB])\s*(?:→|->|to)\s*(Monday|Tuesday|Wednesday|Thursday|Friday)\s+([AB])/gi;
  let m: RegExpExecArray | null;
  while ((m = adjRe.exec(fullText)) !== null) {
    const day = Number(m[1]);
    const month = Number(m[2]);
    const year = month >= 9 ? startYear : endYear;
    const iso: ISODate = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    const targetWd = DAY_NAME_TO_NUM[m[5].toLowerCase()];
    const targetWk = m[6].toUpperCase() as WeekLetter;
    if (targetWd) {
      adjustments.push({
        date: iso,
        follow: { week: targetWk, weekday: targetWd },
        note: `${m[3]} ${m[4].toUpperCase()} → ${m[5]} ${targetWk}`,
      });
    }
  }

  const calendar: CalendarSource = {
    ...fallbackBase,
    schoolYear,
    adjustments: adjustments.length > 0 ? adjustments : fallbackBase.adjustments,
    meta: {
      ...fallbackBase.meta,
      importedFromPdf: true,
      extractedAdjustments: adjustments.length,
    },
  };

  return {
    calendar,
    extractedAdjustments: adjustments.length,
    rawTextPreview: fullText.slice(0, 1200),
  };
}
