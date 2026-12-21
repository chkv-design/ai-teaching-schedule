import type {
  AcademicCalendar,
  Annotation,
  ClassPeriod,
  ClassSchedule,
  GeneratedSchedule,
  ISODate,
  LessonUnit,
  ScheduleConfig,
  ScheduleEntry,
  ScheduledPeriod,
  SubjectSequence,
  TimetableSet,
} from './types';
import { isTeachingDayForForm } from './calendar-engine';
import { eachDateISO, isWithinRange } from './date-utils';

export interface TeacherConflict {
  date: ISODate;
  lesson: number;
  teacher: string;
  classes: string[];
}

/**
 * Expand a SubjectSequence into individual period-sized LessonUnits.
 * Tracks both per-item part numbers (1..N) and per-code running counters (e.g. DB1..DB10, PY1..PY18).
 */
export function expandSequence(sequence: SubjectSequence): LessonUnit[] {
  const units: LessonUnit[] = [];
  const codeCounters = new Map<string, number>();
  let seqIndex = 0;

  for (const item of sequence.items) {
    const count = Math.max(1, Math.round(item.periods));
    for (let p = 1; p <= count; p++) {
      seqIndex++;
      let codeIndex: number | undefined;
      if (item.code) {
        const next = (codeCounters.get(item.code) ?? 0) + 1;
        codeCounters.set(item.code, next);
        codeIndex = next;
      }
      units.push({
        itemId: item.id,
        title: item.title,
        kind: item.kind,
        code: item.code,
        partIndex: p,
        partCount: count,
        codeIndex,
        seqIndex,
        item,
      });
    }
  }
  return units;
}

/**
 * Format multiple ScheduledPeriods on the same day into a compact S3-style label.
 * Examples:
 *  - [DB1, DB2]         -> "DB1,2"
 *  - [DB10, PY1]        -> "DB10, PY1"
 *  - [PY3, PY4]         -> "PY3-4"
 *  - [Python Ch.1 1/6]  -> "Python Ch.1 (1/6)"
 */
export function formatCompactPeriods(periods: ScheduledPeriod[]): string {
  if (periods.length === 0) return '';

  const parts: string[] = [];
  let i = 0;
  while (i < periods.length) {
    const cur = periods[i];
    if (cur.status === 'forced' || cur.status === 'filler' || !cur.unit) {
      parts.push(cur.content ?? '');
      i++;
      continue;
    }

    const code = cur.unit.code;
    if (code && cur.unit.codeIndex !== undefined) {
      const nums: number[] = [cur.unit.codeIndex];
      let j = i + 1;
      while (
        j < periods.length &&
        periods[j].status === 'planned' &&
        periods[j].unit?.code === code &&
        periods[j].unit?.codeIndex !== undefined
      ) {
        nums.push(periods[j].unit!.codeIndex!);
        j++;
      }
      if (nums.length === 1) {
        parts.push(`${code}${nums[0]}`);
      } else if (nums.length === 2 && nums[1] === nums[0] + 1) {
        parts.push(`${code}${nums[0]},${nums[1]}`);
      } else if (nums[nums.length - 1] - nums[0] === nums.length - 1) {
        parts.push(`${code}${nums[0]}-${nums[nums.length - 1]}`);
      } else {
        parts.push(`${code}${nums.join(',')}`);
      }
      i = j;
    } else {
      const u = cur.unit;
      // Group consecutive parts of the same uncoded multi-period item on the same day
      const partNums: number[] = [u.partIndex];
      let j = i + 1;
      while (
        j < periods.length &&
        periods[j].status === 'planned' &&
        !periods[j].unit?.code &&
        periods[j].unit?.itemId === u.itemId
      ) {
        partNums.push(periods[j].unit!.partIndex);
        j++;
      }
      if (u.partCount === 1) {
        parts.push(u.title);
      } else if (partNums.length === 1) {
        parts.push(`${u.title} (${partNums[0]}/${u.partCount})`);
      } else if (partNums[partNums.length - 1] - partNums[0] === partNums.length - 1) {
        parts.push(`${u.title} (${partNums[0]}–${partNums[partNums.length - 1]}/${u.partCount})`);
      } else {
        parts.push(`${u.title} (${partNums.join(',')}/${u.partCount})`);
      }
      i = j;
    }
  }

  return parts.filter(Boolean).join(', ');
}

export function formatDetailPeriods(periods: ScheduledPeriod[]): string {
  return periods
    .map((p) => {
      if (p.status === 'forced' || p.status === 'filler' || !p.unit) {
        return p.content ?? '';
      }
      const u = p.unit;
      return u.partCount > 1 ? `${u.title} (${u.partIndex}/${u.partCount})` : u.title;
    })
    .filter(Boolean)
    .join(' + ');
}

/**
 * Format the lesson timeslot(s) on a day, e.g.:
 *  - [lesson 1]       -> "Period 1"
 *  - [lesson 8, 9]    -> "Period 8–9"
 *  - [lesson 2, 7]    -> "Period 2, 7"
 *  - [added]          -> "Return Lesson"
 */
export function formatPeriodSlots(periods: ScheduledPeriod[]): string {
  if (periods.length === 0) return '';
  const ttLessons = Array.from(
    new Set(periods.filter((p) => p.source === 'timetable').map((p) => p.lesson))
  ).sort((a, b) => a - b);
  const addedCount = periods.filter((p) => p.source === 'added').length;

  const ranges: string[] = [];
  let i = 0;
  while (i < ttLessons.length) {
    const start = ttLessons[i];
    let end = start;
    while (i + 1 < ttLessons.length && ttLessons[i + 1] === end + 1) {
      end = ttLessons[i + 1];
      i++;
    }
    ranges.push(start === end ? `${start}` : `${start}–${end}`);
    i++;
  }

  const parts: string[] = [];
  if (ranges.length > 0) {
    parts.push(`Period ${ranges.join(', ')}`);
  }
  if (addedCount > 0) {
    parts.push(addedCount > 1 ? `Return ×${addedCount}` : 'Return');
  }
  return parts.join(' + ');
}

/**
 * Core schedule generator.
 * Walks every calendar date in each class's assignment window, extracts timetabled periods
 * (applying adjustments & slot overrides), places fixed-date items first, then fills
 * sequential lessons chronologically while respecting notBefore / notAfter constraints.
 */
export function generateSchedule(
  config: ScheduleConfig,
  calendar: AcademicCalendar,
  timetable: TimetableSet,
  term2Timetable?: TimetableSet
): GeneratedSchedule {
  const globalWarnings: string[] = [];
  const allAnnotations: Annotation[] = [...config.annotations];

  // Auto-add "No HW" annotations from calendar when enabled
  if (config.options.autoNoHomework) {
    for (const p of calendar.source.noHomeworkPeriods) {
      allAnnotations.push({
        id: `auto-nohw-${p.start}`,
        start: p.start,
        end: p.end,
        text: p.name ?? 'NO HW',
        kind: 'no-hw',
      });
    }
  }

  const seqById = new Map<string, SubjectSequence>(config.sequences.map((s) => [s.id, s]));
  const classSchedules: ClassSchedule[] = [];

  for (const assignment of config.assignments) {
    const { classId, sequenceId, start, end } = assignment;
    const sequence = seqById.get(sequenceId);
    const warnings: string[] = [];

    if (!sequence) {
      warnings.push(`Sequence "${sequenceId}" not found for class ${classId}.`);
      classSchedules.push({
        classId,
        sequenceId,
        entries: [],
        totalPeriods: 0,
        usedPeriods: 0,
        unscheduledUnits: [],
        perTerm: {},
        warnings,
      });
      continue;
    }

    // Resolve class timetable periods per term (allow config.timetableOverrides for manual overrides)
    const overrideSlots = config.timetableOverrides?.[classId];
    const t1Periods: Pick<ClassPeriod, 'week' | 'weekday' | 'lesson'>[] = overrideSlots
      ? overrideSlots
      : (timetable.classes[classId]?.periods ?? []);
    const t2Periods: Pick<ClassPeriod, 'week' | 'weekday' | 'lesson'>[] = overrideSlots
      ? overrideSlots
      : term2Timetable
        ? (term2Timetable.classes[classId]?.periods ?? [])
        : t1Periods;

    if (t1Periods.length === 0 && t2Periods.length === 0) {
      warnings.push(`Class ${classId} has 0 scheduled periods in the timetable.`);
    }

    // Index overrides for this class by date
    const overridesByDate = new Map<ISODate, typeof config.overrides>();
    for (const ov of config.overrides) {
      if (ov.classId !== classId) continue;
      const arr = overridesByDate.get(ov.date) ?? [];
      arr.push(ov);
      overridesByDate.set(ov.date, arr);
    }

    // 1. Collect all chronological period slots in [start, end]
    const allSlots: ScheduledPeriod[] = [];
    const entriesByDate = new Map<ISODate, ScheduleEntry>();
    const perTerm: Record<string, number> = {};
    const dates = eachDateISO(start, end);

    let slotCounter = 0;

    for (const date of dates) {
      const day = calendar.byDate.get(date);
      if (!day) continue;

      const dayOverrides = overridesByDate.get(date) ?? [];
      const cancelled: { lesson: number; reason: string }[] = [];
      const dayNotes: string[] = [];

      // Collect annotations targeting this class & date
      for (const ann of allAnnotations) {
        if (ann.classIds && !ann.classIds.includes(classId)) continue;
        if (isWithinRange(date, ann.start, ann.end)) {
          dayNotes.push(ann.text);
        }
      }

      const dayPeriods: ScheduledPeriod[] = [];

      if (isTeachingDayForForm(day, config.form) && day.cycleDay) {
        const activePeriods = day.termId === 'T2' ? t2Periods : t1Periods;
        const matched = activePeriods
          .filter(
            (p) => p.week === day.cycleDay!.week && p.weekday === day.cycleDay!.weekday
          )
          .sort((a, b) => a.lesson - b.lesson);

        for (const p of matched) {
          // Check cancel overrides
          const cancelOv = dayOverrides.find(
            (ov) => ov.action === 'cancel' && (!ov.lessons || ov.lessons.includes(p.lesson))
          );
          if (cancelOv) {
            cancelled.push({ lesson: p.lesson, reason: cancelOv.note ?? 'Cancelled' });
            if (cancelOv.note) dayNotes.push(cancelOv.note);
            continue;
          }

          // Check forced content overrides
          const contentOv = dayOverrides.find(
            (ov) => ov.action === 'content' && (!ov.lessons || ov.lessons.includes(p.lesson))
          );
          slotCounter++;
          const sp: ScheduledPeriod = {
            date,
            classId,
            lesson: p.lesson,
            slotIndex: slotCounter,
            source: 'timetable',
            status: contentOv ? 'forced' : 'planned',
            content: contentOv?.content,
            note: contentOv?.note,
          };
          if (contentOv?.note) dayNotes.push(contentOv.note);
          dayPeriods.push(sp);
          allSlots.push(sp);
        }
      }

      // Apply 'add' overrides (e.g. Return Lesson / Makeup Lesson) even on non-standard days
      for (const addOv of dayOverrides.filter((o) => o.action === 'add')) {
        const lessonsToAdd = addOv.lessons?.length
          ? addOv.lessons
          : Array.from({ length: addOv.count ?? 1 }, (_, idx) => 10 + idx);
        for (const l of lessonsToAdd) {
          slotCounter++;
          const sp: ScheduledPeriod = {
            date,
            classId,
            lesson: l,
            slotIndex: slotCounter,
            source: 'added',
            status: addOv.content ? 'forced' : 'planned',
            content: addOv.content,
            note: addOv.note ?? 'Return Lesson',
          };
          dayPeriods.push(sp);
          allSlots.push(sp);
        }
        if (addOv.note) dayNotes.push(addOv.note);
      }

      if (dayPeriods.length > 0 && day.termId) {
        perTerm[day.termId] = (perTerm[day.termId] ?? 0) + dayPeriods.length;
      }

      if (dayPeriods.length > 0 || cancelled.length > 0 || dayNotes.length > 0) {
        entriesByDate.set(date, {
          date,
          classId,
          periods: dayPeriods,
          label: '',
          detail: '',
          notes: Array.from(new Set(dayNotes)),
          cancelled,
        });
      }
    }

    // 2. Expand sequence and assign units to available 'planned' slots
    const units = expandSequence(sequence);
    const availableSlots = allSlots.filter((s) => s.status === 'planned');
    const assignedUnitIndices = new Set<number>();

    // Pass A: place items with explicit `fixedDate`
    for (let uIdx = 0; uIdx < units.length; uIdx++) {
      const unit = units[uIdx];
      if (!unit.item.fixedDate || unit.partIndex !== 1) continue;

      // Find all units belonging to this fixed item
      const itemUnitIndices: number[] = [];
      for (let k = uIdx; k < units.length && units[k].itemId === unit.itemId; k++) {
        itemUnitIndices.push(k);
      }

      // Find first free slot on or after fixedDate
      const firstSlotIdx = availableSlots.findIndex(
        (s) => !s.unit && s.date >= unit.item.fixedDate!
      );
      if (firstSlotIdx < 0) {
        warnings.push(
          `Class ${classId}: fixed item "${unit.title}" (${unit.item.fixedDate}) could not be placed.`
        );
        continue;
      }

      let cursor = firstSlotIdx;
      for (const k of itemUnitIndices) {
        while (cursor < availableSlots.length && availableSlots[cursor].unit) cursor++;
        if (cursor >= availableSlots.length) break;
        availableSlots[cursor].unit = units[k];
        assignedUnitIndices.add(k);
        cursor++;
      }
    }

    // Pass B: walk chronologically and assign remaining units in order
    let slotCursor = 0;
    const unscheduledUnits: LessonUnit[] = [];

    for (let uIdx = 0; uIdx < units.length; uIdx++) {
      if (assignedUnitIndices.has(uIdx)) continue;
      const unit = units[uIdx];

      // Advance slotCursor to next unassigned slot respecting notBefore
      while (
        slotCursor < availableSlots.length &&
        (availableSlots[slotCursor].unit ||
          (unit.item.notBefore && availableSlots[slotCursor].date < unit.item.notBefore))
      ) {
        slotCursor++;
      }

      if (slotCursor >= availableSlots.length) {
        unscheduledUnits.push(unit);
        continue;
      }

      const targetSlot = availableSlots[slotCursor];
      if (unit.item.notAfter && targetSlot.date > unit.item.notAfter) {
        warnings.push(
          `Class ${classId}: "${unit.title}" landed on ${targetSlot.date}, after constraint ${unit.item.notAfter}.`
        );
      }

      targetSlot.unit = unit;
      assignedUnitIndices.add(uIdx);

      // Auto-suggest homework release / deadline annotations if configured on the item
      if (unit.partIndex === 1 && unit.item.homework) {
        const hw = unit.item.homework;
        const releaseEntry = entriesByDate.get(targetSlot.date);
        if (releaseEntry) releaseEntry.notes.push(`HW: ${hw.title}`);

        const dueIdx = Math.min(
          availableSlots.length - 1,
          slotCursor + (hw.dueAfterPeriods ?? 3)
        );
        const dueSlot = availableSlots[dueIdx];
        if (dueSlot && dueSlot.date !== targetSlot.date) {
          const dueEntry = entriesByDate.get(dueSlot.date);
          if (dueEntry) dueEntry.notes.push(`Deadline: ${hw.title}`);
        }
      }

      slotCursor++;
    }

    if (unscheduledUnits.length > 0) {
      warnings.push(
        `Class ${classId}: ${unscheduledUnits.length} lesson period(s) did not fit in ${start}..${end} (${availableSlots.length} available).`
      );
    }

    // Pass C: fill remaining empty slots (auto revision before exam or fillerLabel)
    const examStartDates = calendar.source.noLessonDays
      .filter((n) => n.kind === 'exam')
      .map((n) => n.start)
      .sort();

    let revCounter = 0;
    for (let i = 0; i < availableSlots.length; i++) {
      const slot = availableSlots[i];
      if (slot.unit) continue;

      // Check if within the last N slots before an upcoming exam
      const nextExam = examStartDates.find((ex) => ex > slot.date);
      let isPreExamRev = false;
      if (nextExam && config.options.autoRevisionBeforeExam > 0) {
        const remainingBeforeExam = availableSlots.filter(
          (s, idx) => idx >= i && s.date < nextExam
        ).length;
        if (remainingBeforeExam <= config.options.autoRevisionBeforeExam) {
          isPreExamRev = true;
        }
      }

      if (isPreExamRev) {
        revCounter++;
        slot.status = 'filler';
        slot.content = `REV${revCounter}`;
      } else {
        slot.status = 'filler';
        slot.content = config.options.fillerLabel || 'Revision / Buffer';
      }
    }

    // 3. Finalise display labels for each entry
    const entries: ScheduleEntry[] = [];
    for (const date of dates) {
      const entry = entriesByDate.get(date);
      if (!entry) continue;
      entry.label = formatCompactPeriods(entry.periods);
      entry.detail = formatDetailPeriods(entry.periods);
      for (const p of entry.periods) {
        if (p.unit?.item.note && !entry.notes.includes(p.unit.item.note)) {
          entry.notes.push(p.unit.item.note);
        }
      }
      entries.push(entry);
    }

    const usedPeriods = allSlots.filter((s) => Boolean(s.unit) || s.status === 'forced').length;
    globalWarnings.push(...warnings);

    classSchedules.push({
      classId,
      sequenceId,
      entries,
      totalPeriods: allSlots.length,
      usedPeriods,
      unscheduledUnits,
      perTerm,
      warnings,
    });
  }

  return {
    config,
    calendar,
    classes: classSchedules,
    annotations: allAnnotations,
    warnings: globalWarnings,
    generatedAt: new Date().toISOString(),
  };
}

/**
 * Detect teacher conflicts: two or more classes scheduled at the exact same (date, lesson)
 * with the same teacher code.
 */
export function detectTeacherConflicts(
  schedule: GeneratedSchedule,
  timetable: TimetableSet,
  term2Timetable?: TimetableSet
): TeacherConflict[] {
  const map = new Map<string, { date: ISODate; lesson: number; teacher: string; classes: Set<string> }>();

  for (const cs of schedule.classes) {
    for (const entry of cs.entries) {
      const day = schedule.calendar.byDate.get(entry.date);
      if (!day?.cycleDay) continue;

      const activeSet = term2Timetable && day.termId === 'T2' ? term2Timetable : timetable;
      const tt = activeSet.classes[cs.classId];
      if (!tt) continue;

      for (const sp of entry.periods) {
        if (sp.source !== 'timetable') continue;
        const periodDef = tt.periods.find(
          (p) =>
            p.week === day.cycleDay!.week &&
            p.weekday === day.cycleDay!.weekday &&
            p.lesson === sp.lesson
        );
        if (!periodDef) continue;

        for (const g of periodDef.groups) {
          if (!g.teacher) continue;
          const key = `${entry.date}|${sp.lesson}|${g.teacher}`;
          const rec = map.get(key) ?? {
            date: entry.date,
            lesson: sp.lesson,
            teacher: g.teacher,
            classes: new Set<string>(),
          };
          rec.classes.add(cs.classId);
          map.set(key, rec);
        }
      }
    }
  }

  const conflicts: TeacherConflict[] = [];
  for (const rec of map.values()) {
    if (rec.classes.size > 1) {
      conflicts.push({
        date: rec.date,
        lesson: rec.lesson,
        teacher: rec.teacher,
        classes: Array.from(rec.classes).sort(),
      });
    }
  }

  return conflicts.sort((a, b) => a.date.localeCompare(b.date) || a.lesson - b.lesson);
}
