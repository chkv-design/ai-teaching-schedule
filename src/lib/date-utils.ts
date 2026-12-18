import type { ISODate, SchoolWeekday, Weekday } from './types';

export const WEEKDAY_NAMES: Record<Weekday, string> = {
  1: 'Monday',
  2: 'Tuesday',
  3: 'Wednesday',
  4: 'Thursday',
  5: 'Friday',
  6: 'Saturday',
  7: 'Sunday',
};

export const WEEKDAY_SHORT: Record<Weekday, string> = {
  1: 'Mon',
  2: 'Tue',
  3: 'Wed',
  4: 'Thu',
  5: 'Fri',
  6: 'Sat',
  7: 'Sun',
};

const MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** Parse "YYYY-MM-DD" into a UTC Date at midnight (avoids local TZ/DST drift). */
export function parseISODate(iso: ISODate): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

/** Format a UTC Date back to "YYYY-MM-DD". */
export function toISODate(date: Date): ISODate {
  const y = date.getUTCFullYear();
  const m = String(date.getUTCMonth() + 1).padStart(2, '0');
  const d = String(date.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/** Add `days` to an ISO date string. */
export function addDaysISO(iso: ISODate, days: number): ISODate {
  const dt = parseISODate(iso);
  dt.setUTCDate(dt.getUTCDate() + days);
  return toISODate(dt);
}

/** ISO weekday: 1 = Monday ... 7 = Sunday. */
export function getWeekdayISO(iso: ISODate): Weekday {
  const day = parseISODate(iso).getUTCDay(); // 0 = Sun ... 6 = Sat
  return (day === 0 ? 7 : day) as Weekday;
}

/** Return the Monday ("YYYY-MM-DD") of the ISO week containing `iso`. */
export function getMondayOfWeek(iso: ISODate): ISODate {
  const wd = getWeekdayISO(iso);
  return addDaysISO(iso, -(wd - 1));
}

/** Iterate every ISO date from start to end inclusive. */
export function eachDateISO(start: ISODate, end: ISODate): ISODate[] {
  const out: ISODate[] = [];
  let cur = start;
  while (cur <= end) {
    out.push(cur);
    cur = addDaysISO(cur, 1);
  }
  return out;
}

/** Check if `date` is within [start, end ?? start] inclusive. */
export function isWithinRange(date: ISODate, start: ISODate, end?: ISODate): boolean {
  const hi = end ?? start;
  return date >= start && date <= hi;
}

/** Format "2026-09-07" as "7-Sep". */
export function formatShortDate(iso: ISODate): string {
  const dt = parseISODate(iso);
  return `${dt.getUTCDate()}-${MONTH_SHORT[dt.getUTCMonth()]}`;
}

/** Format "2026-09-07" as "7 Sep 2026". */
export function formatMediumDate(iso: ISODate): string {
  const dt = parseISODate(iso);
  return `${dt.getUTCDate()} ${MONTH_SHORT[dt.getUTCMonth()]} ${dt.getUTCFullYear()}`;
}

/** Format a cycle day like { week: 'A', weekday: 3 } as "Wednesday A". */
export function formatCycleDay(week: 'A' | 'B', weekday: SchoolWeekday): string {
  return `${WEEKDAY_NAMES[weekday]} ${week}`;
}

export function isSchoolWeekday(wd: Weekday): wd is SchoolWeekday {
  return wd >= 1 && wd <= 5;
}
