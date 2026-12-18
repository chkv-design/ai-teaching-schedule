import type {
  AcademicCalendar,
  AdjustmentDef,
  CalendarSource,
  CycleDay,
  Form,
  HolidayDef,
  ISODate,
  NoLessonDef,
  SchoolDay,
  SchoolWeekday,
  WeekLetter,
} from './types';
import {
  eachDateISO,
  getMondayOfWeek,
  getWeekdayISO,
  isSchoolWeekday,
  isWithinRange,
} from './date-utils';

export interface TeachingDaySummary {
  byTerm: Record<string, Record<SchoolWeekday, { A: number; B: number; total: number }>>;
  totalSchoolDays: number;
  totalTeachingDays: number;
  mismatches: string[];
}

/**
 * Resolve a declarative CalendarSource into a day-by-day AcademicCalendar.
 *
 * Resolution rules:
 * 1. Weekends (Sat/Sun) are 'weekend' unless listed in `extraSchoolDays` ('weekend-school').
 * 2. Weekdays matching `holidays` are 'holiday' (not a school day).
 * 3. Remaining weekdays are school days. If they match `noLessonDays` (for all forms), they are
 *    'no-lesson'. Otherwise they are 'teaching'.
 * 4. Week A / Week B is determined from `weekLetters[monday]` when present; otherwise alternates
 *    from the previous week that had at least one school day.
 * 5. Teaching day adjustments override `cycleDay` (which can change both weekday and Week A <-> B).
 */
export function buildAcademicCalendar(source: CalendarSource): AcademicCalendar {
  const allDates = eachDateISO(source.firstDay, source.lastDay);

  const extraByDate = new Map<ISODate, string[]>();
  for (const e of source.extraSchoolDays) {
    const arr = extraByDate.get(e.date) ?? [];
    arr.push(e.text);
    extraByDate.set(e.date, arr);
  }

  const eventsByDate = new Map<ISODate, string[]>();
  for (const e of source.events) {
    const arr = eventsByDate.get(e.date) ?? [];
    arr.push(e.text);
    eventsByDate.set(e.date, arr);
  }

  const adjByDate = new Map<ISODate, AdjustmentDef>();
  for (const a of source.adjustments) {
    adjByDate.set(a.date, a);
  }

  const findHoliday = (d: ISODate): HolidayDef | undefined =>
    source.holidays.find((h) => isWithinRange(d, h.start, h.end));

  const findNoLesson = (d: ISODate): NoLessonDef | undefined =>
    source.noLessonDays.find((n) => isWithinRange(d, n.start, n.end));

  const findTerm = (d: ISODate): string | undefined =>
    source.terms.find((t) => isWithinRange(d, t.start, t.end))?.id;

  const isNoHW = (d: ISODate): boolean =>
    source.noHomeworkPeriods.some((p) => isWithinRange(d, p.start, p.end));

  // First pass: determine which weeks have at least one teaching/school day so week-letter alternation works
  const resolvedWeekLetter = new Map<ISODate, WeekLetter>();
  let lastWeekLetter: WeekLetter | undefined;

  const mondays = Array.from(new Set(allDates.map(getMondayOfWeek))).sort();
  for (const mon of mondays) {
    if (source.weekLetters[mon]) {
      resolvedWeekLetter.set(mon, source.weekLetters[mon]);
      lastWeekLetter = source.weekLetters[mon];
      continue;
    }
    // Check if this week has any teaching day; if so and we already started cycling, alternate
    const weekDates = [0, 1, 2, 3, 4].map((offset) => {
      const idx = allDates.indexOf(mon);
      return idx >= 0 ? allDates[idx + offset] : undefined;
    });
    const hasTeaching = weekDates.some(
      (d) => d && !findHoliday(d) && !findNoLesson(d) && findTerm(d)
    );
    if (hasTeaching && lastWeekLetter) {
      const next: WeekLetter = lastWeekLetter === 'A' ? 'B' : 'A';
      resolvedWeekLetter.set(mon, next);
      lastWeekLetter = next;
    }
  }

  const days: SchoolDay[] = [];
  const byDate = new Map<ISODate, SchoolDay>();

  for (const date of allDates) {
    const weekday = getWeekdayISO(date);
    const termId = findTerm(date);
    const events = [...(eventsByDate.get(date) ?? [])];
    const extra = extraByDate.get(date);
    const mon = getMondayOfWeek(date);
    const week = resolvedWeekLetter.get(mon);
    const noHomework = isNoHW(date) || undefined;

    if (!isSchoolWeekday(weekday)) {
      const day: SchoolDay = extra
        ? {
            date,
            weekday,
            type: 'weekend-school',
            isSchoolDay: true,
            termId,
            week,
            label: extra.join(' / '),
            events: [...extra, ...events],
          }
        : {
            date,
            weekday,
            type: 'weekend',
            isSchoolDay: false,
            termId,
            events,
          };
      days.push(day);
      byDate.set(date, day);
      continue;
    }

    const holiday = findHoliday(date);
    if (holiday) {
      const day: SchoolDay = {
        date,
        weekday,
        type: 'holiday',
        isSchoolDay: false,
        termId,
        week,
        label: holiday.name,
        holidayKind: holiday.kind,
        events,
      };
      days.push(day);
      byDate.set(date, day);
      continue;
    }

    const noLesson = findNoLesson(date);
    if (noLesson) {
      const allForms: Form[] = [1, 2, 3, 4, 5, 6];
      const teachingForForms = noLesson.forms
        ? allForms.filter((f) => !noLesson.forms!.includes(f))
        : undefined;
      const adj = adjByDate.get(date);
      const naturalCycle: CycleDay | undefined = week ? { week, weekday } : undefined;

      const day: SchoolDay = {
        date,
        weekday,
        type: 'no-lesson',
        // Official monthly totals (summing to 197) count all non-holiday weekdays including Dec 1 SDD
        isSchoolDay: true,
        termId,
        week,
        cycleDay: teachingForForms ? (adj?.follow ?? naturalCycle) : undefined,
        adjustment: teachingForForms ? adj : undefined,
        label: noLesson.name,
        noLessonKind: noLesson.kind,
        teachingForForms,
        noHomework,
        events,
      };
      days.push(day);
      byDate.set(date, day);
      continue;
    }

    const adj = adjByDate.get(date);
    const cycleDay: CycleDay | undefined = adj?.follow ?? (week ? { week, weekday } : undefined);

    const day: SchoolDay = {
      date,
      weekday,
      type: 'teaching',
      isSchoolDay: true,
      termId,
      week,
      cycleDay,
      adjustment: adj,
      noHomework,
      events,
    };
    days.push(day);
    byDate.set(date, day);
  }

  return { source, days, byDate };
}

/** Check whether a given form has regular timetabled lessons on `day`. */
export function isTeachingDayForForm(day: SchoolDay, form: Form): boolean {
  if (day.type === 'teaching') return Boolean(day.cycleDay);
  if (day.type === 'no-lesson' && day.teachingForForms?.includes(form)) {
    return Boolean(day.cycleDay);
  }
  return false;
}

/** Count teaching days per term & cycle day, and compare against official expected counts if supplied. */
export function summarizeCalendar(calendar: AcademicCalendar): TeachingDaySummary {
  const byTerm: TeachingDaySummary['byTerm'] = {};
  for (const term of calendar.source.terms) {
    byTerm[term.id] = {
      1: { A: 0, B: 0, total: 0 },
      2: { A: 0, B: 0, total: 0 },
      3: { A: 0, B: 0, total: 0 },
      4: { A: 0, B: 0, total: 0 },
      5: { A: 0, B: 0, total: 0 },
    };
  }

  let totalSchoolDays = 0;
  let totalTeachingDays = 0;

  for (const day of calendar.days) {
    if (day.isSchoolDay) totalSchoolDays++;
    if (day.type === 'teaching' && day.cycleDay && day.termId && byTerm[day.termId]) {
      totalTeachingDays++;
      const bucket = byTerm[day.termId][day.cycleDay.weekday];
      bucket[day.cycleDay.week]++;
      bucket.total++;
    }
  }

  const mismatches: string[] = [];
  if (calendar.source.expectedTeachingDays) {
    for (const [termId, expected] of Object.entries(calendar.source.expectedTeachingDays)) {
      const actual = byTerm[termId];
      if (!actual) {
        mismatches.push(`Missing term ${termId}`);
        continue;
      }
      for (const wd of [1, 2, 3, 4, 5] as SchoolWeekday[]) {
        const exp = expected[wd];
        const act = actual[wd];
        if (act.A !== exp.A || act.B !== exp.B) {
          mismatches.push(
            `${termId} weekday ${wd}: expected A=${exp.A}, B=${exp.B}; got A=${act.A}, B=${act.B}`
          );
        }
      }
    }
  }

  return { byTerm, totalSchoolDays, totalTeachingDays, mismatches };
}
