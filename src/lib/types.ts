/**
 * Core data models for the Teaching Schedule Generator.
 *
 * Conventions
 * - All dates are ISO strings "YYYY-MM-DD" (no time, no timezone) to avoid DST/TZ bugs.
 * - Weekday numbers follow ISO: 1 = Monday … 5 = Friday (6 = Sat, 7 = Sun).
 * - A "cycle day" is a (week letter, weekday) pair, e.g. { week: 'A', weekday: 3 } = "Wednesday A".
 *   The class timetable is defined per cycle day; the calendar decides which cycle day each date follows.
 */

export type ISODate = string;
export type Weekday = 1 | 2 | 3 | 4 | 5 | 6 | 7;
export type SchoolWeekday = 1 | 2 | 3 | 4 | 5;
export type WeekLetter = 'A' | 'B';
export type Form = 1 | 2 | 3 | 4 | 5 | 6;

export interface CycleDay {
  week: WeekLetter;
  weekday: SchoolWeekday;
}

/* ------------------------------------------------------------------ */
/* 1. School calendar – SOURCE format (authored / imported JSON)       */
/* ------------------------------------------------------------------ */

export interface DateRange {
  start: ISODate;
  /** inclusive; defaults to start */
  end?: ISODate;
}

export type HolidayKind = 'public' | 'school' | 'discretionary' | 'summer' | 'other';
export type NoLessonKind =
  | 'opening' // first days of school, special timetable
  | 'staff-development'
  | 'exam'
  | 'test' // standardised test etc.
  | 'event' // sports day, swimming gala, learning tour, graduation …
  | 'revision'
  | 'post-exam'
  | 'other';

export interface TermDef extends Required<DateRange> {
  id: string; // 'T1' | 'T2' | 'SUMMER' …
  name: string;
}

export interface HolidayDef extends DateRange {
  name: string;
  kind: HolidayKind;
}

export interface NoLessonDef extends DateRange {
  name: string;
  kind: NoLessonKind;
  /** Limit to specific forms (e.g. an S.1-only event). Omit = all forms. */
  forms?: Form[];
}

export interface AdjustmentDef {
  date: ISODate;
  /** The cycle day whose timetable is followed on this date. */
  follow: CycleDay;
  note?: string;
}

export interface EventDef {
  date: ISODate;
  text: string;
}

export interface CalendarSource {
  schemaVersion: 1;
  schoolYear: string; // "2026-2027"
  firstDay: ISODate; // first calendar day covered (normally 1 Sep)
  lastDay: ISODate; // last calendar day covered (normally 31 Aug)
  terms: TermDef[];
  /**
   * Explicit week letters as printed in the calendar ("[Week A]" on the first school day of a week).
   * Keys are the Monday of the week. Weeks without an explicit letter alternate from the previous
   * school week (a week counts if it contains at least one school day).
   */
  weekLetters: Record<ISODate, WeekLetter>;
  holidays: HolidayDef[];
  /** School days on a Saturday/Sunday (e.g. Parents' Day). They never have regular lessons. */
  extraSchoolDays: EventDef[];
  /** School days without regular lessons (the "dates in square" + staff development days). */
  noLessonDays: NoLessonDef[];
  adjustments: AdjustmentDef[];
  /** "No homework" periods (usually just before exams). */
  noHomeworkPeriods: (DateRange & { name?: string })[];
  /** Free-text events, shown as notes in previews / exports. */
  events: EventDef[];
  /** Official per-weekday teaching-day counts, used only for validation. */
  expectedTeachingDays?: Record<string /* termId */, Record<SchoolWeekday, { A: number; B: number }>>;
  /** Free-form provenance info. */
  meta?: Record<string, unknown>;
}

/* ------------------------------------------------------------------ */
/* 2. School calendar – RESOLVED day-by-day model                      */
/* ------------------------------------------------------------------ */

export type DayType =
  | 'teaching' // regular timetable runs
  | 'no-lesson' // school day, but no regular lessons (exam, sports day, SDD …)
  | 'weekend-school' // Saturday school day (Parents' Day …)
  | 'holiday'
  | 'weekend';

export interface SchoolDay {
  date: ISODate;
  weekday: Weekday;
  type: DayType;
  isSchoolDay: boolean;
  termId?: string;
  /** Week letter of the calendar week (only for weeks that contain school days). */
  week?: WeekLetter;
  /** Timetable column followed on this date (only for teaching days). Includes adjustments. */
  cycleDay?: CycleDay;
  /** Set when the calendar overrides the natural cycle day. */
  adjustment?: AdjustmentDef;
  /** Holiday / no-lesson reason. */
  label?: string;
  noLessonKind?: NoLessonKind;
  holidayKind?: HolidayKind;
  /** Forms for which this is still a teaching day even though `type` is 'no-lesson' (form-specific events). */
  teachingForForms?: Form[];
  noHomework?: boolean;
  events: string[];
}

export interface AcademicCalendar {
  source: CalendarSource;
  days: SchoolDay[];
  byDate: Map<ISODate, SchoolDay>;
}

/* ------------------------------------------------------------------ */
/* 3. Class timetable                                                  */
/* ------------------------------------------------------------------ */

export interface TeachingGroup {
  subject: string; // "CL"
  teacher?: string; // "YAMK"
  room?: string; // "M1"
}

export interface ClassPeriod extends CycleDay {
  classId: string; // "1A"
  lesson: number; // 1–9
  /** Split classes produce several groups in the same cell. */
  groups: TeachingGroup[];
  raw: string;
  startTime?: string; // "08:15"
  endTime?: string;
}

export interface ClassTimetable {
  classId: string;
  form: Form;
  periods: ClassPeriod[];
}

export interface TimetableSet {
  schemaVersion: 1;
  schoolYear?: string;
  subject: string; // subject code the periods belong to, e.g. "CL"
  lessonsPerDay: number;
  classes: Record<string, ClassTimetable>;
  meta?: Record<string, unknown>;
}

/* ------------------------------------------------------------------ */
/* 4. Subject lesson sequence                                          */
/* ------------------------------------------------------------------ */

export type LessonKind = 'lesson' | 'worksheet' | 'revision' | 'test' | 'assignment' | 'buffer' | 'other';

export interface LessonItem {
  id: string;
  /** Topic/title, e.g. "Python Ch.1" */
  title: string;
  /** Number of periods this item needs (expanded into that many units). */
  periods: number;
  kind: LessonKind;
  /** Short code used for compact labels, e.g. "DB" → "DB1,2"; "PY" → "PY3-4". Counter runs per code. */
  code?: string;
  /** Placement constraints. */
  notBefore?: ISODate;
  notAfter?: ISODate;
  /** Lock the first unit of this item onto this date (or the first period on/after it). */
  fixedDate?: ISODate;
  /** Extra note shown in the Notes column (e.g. "as home practice"). */
  note?: string;
  /** Homework set when this item starts (used for HW deadline suggestions). */
  homework?: { title: string; dueAfterPeriods?: number };
}

export interface SubjectSequence {
  id: string;
  subject: string; // "ICT – Database & Python"
  form: Form;
  items: LessonItem[];
  notes?: string;
}

/** One period's worth of an item after expansion. */
export interface LessonUnit {
  itemId: string;
  title: string;
  kind: LessonKind;
  code?: string;
  /** 1-based position inside the item (Python Ch.1 → 1..6). */
  partIndex: number;
  partCount: number;
  /** 1-based running counter per code (PY1..PY18). */
  codeIndex?: number;
  /** 1-based running counter over the whole sequence ("Lesson 11"). */
  seqIndex: number;
  item: LessonItem;
}

/* ------------------------------------------------------------------ */
/* 5. Schedule generation                                              */
/* ------------------------------------------------------------------ */

export type AnnotationKind =
  | 'no-hw'
  | 'test'
  | 'exam'
  | 'revision'
  | 'assignment'
  | 'deadline'
  | 'swap'
  | 'return'
  | 'note';

/** User-defined notes / markers (e.g. "Database HW", "Lesson swap with CHAE"). */
export interface Annotation extends DateRange {
  id: string;
  text: string;
  kind: AnnotationKind;
  /** Omit = all classes in the plan. */
  classIds?: string[];
}

/** Manual change to a class's available periods on a specific date. */
export interface SlotOverride {
  id: string;
  date: ISODate;
  classId: string;
  /**
   * cancel:   the period(s) on this date are lost (event, swap away …)
   * add:      extra period(s) on this date (return / make-up lesson)
   * content:  keep the period but force the displayed content (does not consume the sequence)
   */
  action: 'cancel' | 'add' | 'content';
  /** Lesson numbers affected. Omit for cancel = all periods that day. Required for add (or use count). */
  lessons?: number[];
  count?: number;
  content?: string;
  note?: string;
}

export interface ClassAssignment {
  classId: string;
  sequenceId: string;
  /** Inclusive date window in which the sequence is taught (e.g. S3 rotates per term). */
  start: ISODate;
  end: ISODate;
}

export interface ScheduleConfig {
  schemaVersion: 1;
  name: string;
  form: Form;
  subjectCode: string; // "CL" in the timetable
  calendarId: string; // "2026-2027"
  timetableId: string;
  assignments: ClassAssignment[];
  sequences: SubjectSequence[];
  annotations: Annotation[];
  overrides: SlotOverride[];
  /** Replace the imported periods of a class (e.g. 3D-3F have none in the timetable file). */
  timetableOverrides?: Record<string, Pick<ClassPeriod, 'week' | 'weekday' | 'lesson'>[]>;
  options: ScheduleOptions;
}

export interface ScheduleOptions {
  /** Label for periods after the sequence runs out. */
  fillerLabel: string;
  /** Automatically add calendar "No homework" periods as annotations. */
  autoNoHomework: boolean;
  /** Mark the last N teaching periods before an exam block as revision when the sequence has ended. */
  autoRevisionBeforeExam: number;
}

/** A single timetabled period for a class on a date. */
export interface ScheduledPeriod {
  date: ISODate;
  classId: string;
  lesson: number;
  /** Running index of the class's periods in the plan window (1-based). */
  slotIndex: number;
  source: 'timetable' | 'added';
  unit?: LessonUnit;
  /** Forced content (override 'content') or filler text. */
  content?: string;
  status: 'planned' | 'filler' | 'forced' | 'buffer';
  note?: string;
}

/** All periods a class has on one date + display content (what goes in one Excel cell). */
export interface ScheduleEntry {
  date: ISODate;
  classId: string;
  periods: ScheduledPeriod[];
  /** Compact label, e.g. "DB1,2" / "PY3-4" / "REV1". */
  label: string;
  /** Long label, e.g. "Python Ch.1 (1/6), Python Ch.1 (2/6)". */
  detail: string;
  notes: string[];
  cancelled: { lesson: number; reason: string }[];
}

export interface ClassSchedule {
  classId: string;
  sequenceId: string;
  entries: ScheduleEntry[];
  totalPeriods: number;
  usedPeriods: number;
  unscheduledUnits: LessonUnit[];
  perTerm: Record<string, number>;
  warnings: string[];
}

export interface GeneratedSchedule {
  config: ScheduleConfig;
  calendar: AcademicCalendar;
  classes: ClassSchedule[];
  annotations: Annotation[]; // user + auto-generated
  warnings: string[];
  generatedAt: string;
}
