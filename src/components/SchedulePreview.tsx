'use client';

import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Calendar as CalendarIcon,
  CheckCircle2,
  Edit3,
  Table as TableIcon,
  X,
} from 'lucide-react';
import type {
  Annotation,
  ClassSchedule,
  ISODate,
  ScheduleEntry,
  SchoolDay,
  SlotOverride,
} from '@/lib/types';
import { formatPeriodSlots, type TeacherConflict } from '@/lib/schedule-engine';
import { formatShortDate, getMondayOfWeek, isWithinRange, WEEKDAY_SHORT } from '@/lib/date-utils';

export interface PreviewScheduleData {
  calendar: {
    source: {
      schoolYear: string;
      terms: { id: string; name: string; start: ISODate; end: ISODate }[];
    };
    days: SchoolDay[];
  };
  classes: ClassSchedule[];
  annotations: Annotation[];
  warnings: string[];
  generatedAt: string;
}

interface SchedulePreviewProps {
  schedule: PreviewScheduleData;
  conflicts: TeacherConflict[];
  overrides: SlotOverride[];
  onSaveOverride: (ov: SlotOverride) => void;
  onRemoveOverrides: (classId: string, date: ISODate) => void;
}

interface CellModalState {
  classId: string;
  date: ISODate;
  currentLabel: string;
}

function getCellStyle(day: SchoolDay, entry?: ScheduleEntry, anns: Annotation[] = []): string {
  if (day.type === 'holiday') return 'bg-slate-200/80 text-slate-600';
  if (day.type === 'no-lesson') {
    if (day.noLessonKind === 'exam' || day.noLessonKind === 'test') {
      return 'bg-slate-300/80 text-slate-800 font-medium';
    }
    return 'bg-sky-50 text-sky-800';
  }
  if (anns.some((a) => a.kind === 'test' || a.kind === 'exam') || entry?.periods.some((p) => p.unit?.kind === 'test')) {
    return 'bg-yellow-100 text-yellow-900 border-yellow-300';
  }
  if (entry?.periods.some((p) => p.source === 'added')) {
    return 'bg-emerald-100 text-emerald-900 border-emerald-300';
  }
  if (entry?.cancelled.length && entry.periods.length === 0) {
    return 'bg-orange-100 text-orange-900 border-orange-300';
  }
  if (
    entry?.periods.some(
      (p) => p.unit?.kind === 'revision' || (p.content && /^REV\d*/i.test(p.content))
    )
  ) {
    return 'bg-purple-100 text-purple-900 border-purple-300';
  }
  if (day.adjustment) return 'bg-teal-50 text-teal-900 border-teal-200';
  if (day.noHomework) return 'bg-rose-50 text-rose-900 border-rose-200';
  if (entry?.periods.length) return 'bg-white text-slate-900 hover:bg-blue-50/70';
  return 'bg-slate-50/40 text-slate-400 hover:bg-slate-100/70';
}

export default function SchedulePreview({
  schedule,
  conflicts,
  overrides,
  onSaveOverride,
  onRemoveOverrides,
}: SchedulePreviewProps) {
  const [viewMode, setViewMode] = useState<'calendar' | 'table'>('calendar');
  const [termFilter, setTermFilter] = useState<string>('ALL');
  const [tableClass, setTableClass] = useState<string>(schedule.classes[0]?.classId ?? '');

  // Cell override modal state
  const [modal, setModal] = useState<CellModalState | null>(null);
  const [ovAction, setOvAction] = useState<'content' | 'cancel' | 'add'>('content');
  const [ovContent, setOvContent] = useState('');
  const [ovNote, setOvNote] = useState('');

  const byDate = useMemo(() => {
    const m = new Map<ISODate, SchoolDay>();
    for (const d of schedule.calendar.days) m.set(d.date, d);
    return m;
  }, [schedule.calendar.days]);

  const entryByClassAndDate = useMemo(() => {
    const outer = new Map<string, Map<ISODate, ScheduleEntry>>();
    for (const cs of schedule.classes) {
      outer.set(cs.classId, new Map(cs.entries.map((e) => [e.date, e])));
    }
    return outer;
  }, [schedule.classes]);

  // Group weeks for Calendar View
  const weeks = useMemo(() => {
    const filteredDays = schedule.calendar.days.filter((d) => {
      if (d.holidayKind === 'summer') return false;
      if (termFilter !== 'ALL' && d.termId !== termFilter) return false;
      return d.weekday >= 1 && d.weekday <= 5;
    });
    const map = new Map<ISODate, SchoolDay[]>();
    for (const d of filteredDays) {
      const mon = getMondayOfWeek(d.date);
      const arr = map.get(mon) ?? [];
      arr.push(d);
      map.set(mon, arr);
    }
    return Array.from(map.entries()).sort(([a], [b]) => a.localeCompare(b));
  }, [schedule.calendar.days, termFilter]);

  const activeTableClass = schedule.classes.find((c) => c.classId === tableClass) ?? schedule.classes[0];

  const openCellModal = (classId: string, date: ISODate, currentLabel: string) => {
    setModal({ classId, date, currentLabel });
    const existing = overrides.find((o) => o.classId === classId && o.date === date);
    setOvAction(existing?.action ?? 'content');
    setOvContent(existing?.content ?? currentLabel);
    setOvNote(existing?.note ?? '');
  };

  const handleSaveModal = () => {
    if (!modal) return;
    onSaveOverride({
      id: `ov-${modal.classId}-${modal.date}-${Date.now()}`,
      classId: modal.classId,
      date: modal.date,
      action: ovAction,
      count: ovAction === 'add' ? 1 : undefined,
      content: ovAction === 'content' || (ovAction === 'add' && ovContent.trim()) ? ovContent.trim() : undefined,
      note: ovNote.trim() || (ovAction === 'cancel' ? 'Lesson swap / Cancelled' : ovAction === 'add' ? 'Return Lesson' : undefined),
    });
    setModal(null);
  };

  return (
    <div className="space-y-4">
      {/* KPI Cards */}
      <div className="grid grid-cols-2 gap-3 sm:grid-cols-4">
        <div className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-sm">
          <div className="text-xs font-medium text-slate-500">Classes Generated</div>
          <div className="mt-1 text-2xl font-bold text-slate-900">{schedule.classes.length}</div>
          <div className="mt-0.5 text-[11px] text-slate-500">
            {schedule.classes.map((c) => `${c.classId}: ${c.totalPeriods}p`).join(' · ')}
          </div>
        </div>
        <div className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-sm">
          <div className="text-xs font-medium text-slate-500">Total Periods Delivered</div>
          <div className="mt-1 text-2xl font-bold text-blue-700">
            {schedule.classes.reduce((s, c) => s + c.totalPeriods, 0)}
          </div>
          <div className="mt-0.5 text-[11px] text-slate-500">
            Planned units: {schedule.classes.reduce((s, c) => s + c.usedPeriods, 0)}
          </div>
        </div>
        <div className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-sm">
          <div className="text-xs font-medium text-slate-500">Warnings</div>
          <div className={`mt-1 text-2xl font-bold ${schedule.warnings.length ? 'text-amber-600' : 'text-emerald-600'}`}>
            {schedule.warnings.length}
          </div>
          <div className="mt-0.5 text-[11px] text-slate-500">
            {schedule.warnings.length === 0 ? 'All constraints satisfied' : 'Check details below'}
          </div>
        </div>
        <div className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-sm">
          <div className="text-xs font-medium text-slate-500">Teacher Conflicts</div>
          <div className={`mt-1 text-2xl font-bold ${conflicts.length ? 'text-red-600' : 'text-emerald-600'}`}>
            {conflicts.length}
          </div>
          <div className="mt-0.5 text-[11px] text-slate-500">
            {conflicts.length === 0 ? 'Zero teacher clashes' : 'Same teacher double-booked'}
          </div>
        </div>
      </div>

      {/* Warnings & Conflicts banner */}
      {(schedule.warnings.length > 0 || conflicts.length > 0) && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-3 text-xs text-amber-900">
          <div className="mb-1 flex items-center gap-1.5 font-semibold">
            <AlertTriangle className="h-4 w-4 text-amber-600" />
            Schedule Notices
          </div>
          <ul className="list-inside list-disc space-y-0.5">
            {schedule.warnings.map((w, i) => (
              <li key={i}>{w}</li>
            ))}
            {conflicts.slice(0, 5).map((c, i) => (
              <li key={`c-${i}`} className="text-red-700">
                Conflict on {c.date} Lesson {c.lesson}: Teacher {c.teacher} assigned to {c.classes.join(' & ')}
              </li>
            ))}
          </ul>
        </div>
      )}

      {/* View Switcher & Term Filter */}
      <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-white p-3 shadow-sm">
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setViewMode('calendar')}
            className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
              viewMode === 'calendar'
                ? 'bg-blue-600 text-white'
                : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
            }`}
          >
            <CalendarIcon className="h-3.5 w-3.5" />
            Weekly Calendar View
          </button>
          <button
            type="button"
            onClick={() => setViewMode('table')}
            className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-medium ${
              viewMode === 'table'
                ? 'bg-blue-600 text-white'
                : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
            }`}
          >
            <TableIcon className="h-3.5 w-3.5" />
            Class Table View
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {viewMode === 'table' && (
            <select
              value={activeTableClass?.classId ?? ''}
              onChange={(e) => setTableClass(e.target.value)}
              className="rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium"
            >
              {schedule.classes.map((c) => (
                <option key={c.classId} value={c.classId}>
                  Class {c.classId} ({c.totalPeriods} periods)
                </option>
              ))}
            </select>
          )}
          <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5 text-xs">
            <button
              type="button"
              onClick={() => setTermFilter('ALL')}
              className={`rounded-md px-2.5 py-1 font-medium ${termFilter === 'ALL' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'}`}
            >
              All Terms
            </button>
            {schedule.calendar.source.terms.map((t) => (
              <button
                key={t.id}
                type="button"
                onClick={() => setTermFilter(t.id)}
                className={`rounded-md px-2.5 py-1 font-medium ${termFilter === t.id ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'}`}
              >
                {t.id}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Legend */}
      <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-yellow-200 border border-yellow-400"></span> Test</span>
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-purple-200 border border-purple-400"></span> Revision</span>
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-emerald-200 border border-emerald-400"></span> Return Lesson</span>
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-teal-200 border border-teal-400"></span> Day Adjustment</span>
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-rose-200 border border-rose-400"></span> No HW</span>
        <span className="inline-flex items-center gap-1"><span className="h-2.5 w-2.5 rounded-sm bg-slate-300 border border-slate-400"></span> Holiday / Exam</span>
        <span className="ml-auto italic text-slate-500">Click any class cell to override content, swap, or add a Return Lesson.</span>
      </div>

      {/* CALENDAR VIEW */}
      {viewMode === 'calendar' && (
        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="w-full min-w-[780px] border-collapse text-xs">
            <thead className="sticky top-0 z-10 bg-slate-800 text-white">
              <tr>
                <th className="w-20 border-r border-slate-700 px-2 py-2.5 text-center">Week</th>
                <th className="w-1/6 border-r border-slate-700 px-2 py-2.5 text-center">Mon</th>
                <th className="w-1/6 border-r border-slate-700 px-2 py-2.5 text-center">Tue</th>
                <th className="w-1/6 border-r border-slate-700 px-2 py-2.5 text-center">Wed</th>
                <th className="w-1/6 border-r border-slate-700 px-2 py-2.5 text-center">Thu</th>
                <th className="w-1/6 border-r border-slate-700 px-2 py-2.5 text-center">Fri</th>
                <th className="px-2 py-2.5 text-left">Events / Notes</th>
              </tr>
            </thead>
            <tbody>
              {weeks.map(([mon, daysOfWeek]) => {
                const dayByWd = new Map(daysOfWeek.map((d) => [d.weekday, d]));
                const weekLetter = daysOfWeek.find((d) => d.week)?.week;
                const weekBadgeClass =
                  weekLetter === 'A'
                    ? 'bg-blue-100 text-blue-900'
                    : weekLetter === 'B'
                      ? 'bg-amber-100 text-amber-900'
                      : 'bg-slate-100 text-slate-600';
                const weekEvents = daysOfWeek
                  .flatMap((d) =>
                    d.label && d.type !== 'teaching'
                      ? [`${formatShortDate(d.date)}: ${d.label}`]
                      : d.events.slice(0, 1).map((ev) => `${formatShortDate(d.date)}: ${ev}`)
                  )
                  .slice(0, 3);

                return (
                  <React.Fragment key={mon}>
                    {/* Date header row */}
                    <tr className={`border-t-2 border-slate-300 ${weekBadgeClass}`}>
                      <td className="border-r border-slate-200 px-2 py-1 text-center font-bold">
                        {weekLetter ? `Week ${weekLetter}` : '—'}
                      </td>
                      {[1, 2, 3, 4, 5].map((wd) => {
                        const d = dayByWd.get(wd as 1 | 2 | 3 | 4 | 5);
                        if (!d) {
                          return <td key={wd} className="border-r border-slate-200 bg-slate-100 px-2 py-1" />;
                        }
                        return (
                          <td
                            key={wd}
                            className={`border-r border-slate-200 px-2 py-1 text-center font-semibold ${
                              d.adjustment ? 'bg-teal-100 text-teal-900' : d.noHomework ? 'bg-rose-100 text-rose-900' : ''
                            }`}
                          >
                            {formatShortDate(d.date)}
                            {d.adjustment && (
                              <span className="ml-1 rounded bg-teal-700 px-1 py-0.5 text-[10px] text-white">
                                → {WEEKDAY_SHORT[d.adjustment.follow.weekday]} {d.adjustment.follow.week}
                              </span>
                            )}
                            {d.noHomework && (
                              <span className="ml-1 rounded bg-rose-600 px-1 py-0.5 text-[10px] text-white">
                                No HW
                              </span>
                            )}
                          </td>
                        );
                      })}
                      <td className="px-2 py-1 text-[11px] italic text-slate-700">
                        {weekEvents.join(' · ')}
                      </td>
                    </tr>

                    {/* Class rows */}
                    {schedule.classes.map((cs) => {
                      const classMap = entryByClassAndDate.get(cs.classId)!;
                      const rowNotes: string[] = [];
                      return (
                        <tr key={`${mon}-${cs.classId}`} className="border-t border-slate-100">
                          <td className="border-r border-slate-200 bg-slate-50 px-2 py-1.5 text-center font-semibold text-slate-700">
                            {cs.classId}
                          </td>
                          {[1, 2, 3, 4, 5].map((wd) => {
                            const d = dayByWd.get(wd as 1 | 2 | 3 | 4 | 5);
                            if (!d) return <td key={wd} className="border-r border-slate-200 bg-slate-100" />;
                            const entry = classMap.get(d.date);
                            const anns = schedule.annotations.filter(
                              (a) =>
                                (!a.classIds || a.classIds.includes(cs.classId)) &&
                                isWithinRange(d.date, a.start, a.end)
                            );
                            if (entry?.notes.length) {
                              rowNotes.push(`${formatShortDate(d.date)}: ${entry.notes.join(', ')}`);
                            }
                            const isHolidayOrNoLesson = d.type === 'holiday' || d.type === 'no-lesson';
                            const slotLabel = !isHolidayOrNoLesson && entry?.periods.length
                              ? formatPeriodSlots(entry.periods)
                              : '';
                            const cellText = isHolidayOrNoLesson
                              ? d.label ?? d.type
                              : entry?.periods.length
                                ? `${entry.periods.length > 1 ? `(${entry.periods.length}) ` : ''}${entry.label}`
                                : entry?.cancelled.length
                                  ? `[Cancelled] ${entry.cancelled[0].reason}`
                                  : '';

                            return (
                              <td
                                key={wd}
                                onClick={() => !isHolidayOrNoLesson && openCellModal(cs.classId, d.date, entry?.label ?? '')}
                                className={`group relative border-r border-slate-200 px-2 py-1.5 transition-colors ${
                                  !isHolidayOrNoLesson ? 'cursor-pointer' : ''
                                } ${getCellStyle(d, entry, anns)}`}
                                title={entry?.detail || d.label || 'Click to override'}
                              >
                                <div className="flex items-start justify-between gap-1">
                                  <div className="min-w-0">
                                    {slotLabel && (
                                      <div className="text-[10px] font-semibold text-blue-700 leading-tight">
                                        {slotLabel}
                                      </div>
                                    )}
                                    <div className="truncate font-medium">{cellText}</div>
                                  </div>
                                  {!isHolidayOrNoLesson && (
                                    <Edit3 className="mt-0.5 h-3 w-3 shrink-0 opacity-0 transition-opacity group-hover:opacity-60" />
                                  )}
                                </div>
                              </td>
                            );
                          })}
                          <td className="px-2 py-1.5 text-[11px] text-slate-600">
                            {Array.from(new Set(rowNotes)).join('; ')}
                          </td>
                        </tr>
                      );
                    })}
                  </React.Fragment>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* TABLE VIEW */}
      {viewMode === 'table' && activeTableClass && (
        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="sticky top-0 bg-slate-800 text-white">
              <tr>
                <th className="px-3 py-2.5">Date</th>
                <th className="px-2 py-2.5">Day</th>
                <th className="px-2 py-2.5">Week</th>
                <th className="px-2 py-2.5">Cycle</th>
                <th className="px-2 py-2.5">Lessons</th>
                <th className="px-3 py-2.5">Content</th>
                <th className="px-3 py-2.5">Detailed Topic</th>
                <th className="px-3 py-2.5">Notes</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {schedule.calendar.days
                .filter((d) => {
                  if (d.type === 'weekend' || d.holidayKind === 'summer') return false;
                  if (termFilter !== 'ALL' && d.termId !== termFilter) return false;
                  return true;
                })
                .map((d) => {
                  const entry = entryByClassAndDate.get(activeTableClass.classId)?.get(d.date);
                  const anns = schedule.annotations.filter(
                    (a) =>
                      (!a.classIds || a.classIds.includes(activeTableClass.classId)) &&
                      isWithinRange(d.date, a.start, a.end)
                  );
                  const isSpecial = d.type === 'holiday' || d.type === 'no-lesson' || d.type === 'weekend-school';
                  return (
                    <tr
                      key={d.date}
                      onClick={() =>
                        !isSpecial && openCellModal(activeTableClass.classId, d.date, entry?.label ?? '')
                      }
                      className={`${!isSpecial ? 'cursor-pointer' : ''} ${getCellStyle(d, entry, anns)}`}
                    >
                      <td className="whitespace-nowrap px-3 py-1.5 font-mono">{d.date}</td>
                      <td className="px-2 py-1.5">{WEEKDAY_SHORT[d.weekday]}</td>
                      <td className="px-2 py-1.5">{d.week ? `Wk ${d.week}` : '—'}</td>
                      <td className="whitespace-nowrap px-2 py-1.5">
                        {d.cycleDay ? `${WEEKDAY_SHORT[d.cycleDay.weekday]} ${d.cycleDay.week}` : '—'}
                      </td>
                      <td className="whitespace-nowrap px-2 py-1.5">
                        {entry?.periods.length ? formatPeriodSlots(entry.periods) : '—'}
                      </td>
                      <td className="px-3 py-1.5 font-semibold">
                        {entry?.label || (isSpecial ? d.label : '')}
                      </td>
                      <td className="px-3 py-1.5">{entry?.detail || ''}</td>
                      <td className="px-3 py-1.5 text-[11px]">
                        {[
                          d.adjustment?.note ? `Adj: ${d.adjustment.note}` : '',
                          ...(entry?.notes ?? []),
                          ...(d.type === 'teaching' ? d.events.slice(0, 1) : []),
                        ]
                          .filter(Boolean)
                          .join(' · ')}
                      </td>
                    </tr>
                  );
                })}
            </tbody>
          </table>
        </div>
      )}

      {/* INLINE CELL OVERRIDE MODAL */}
      {modal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl">
            <div className="mb-3 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  Override {modal.classId} on {modal.date}
                </h3>
                <p className="text-xs text-slate-500">
                  {byDate.get(modal.date)?.cycleDay
                    ? `Cycle: ${WEEKDAY_SHORT[byDate.get(modal.date)!.cycleDay!.weekday]} ${byDate.get(modal.date)!.cycleDay!.week}`
                    : 'Teaching day'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setModal(null)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="space-y-3 text-xs">
              <div>
                <label className="mb-1 block font-medium text-slate-700">Override Action</label>
                <select
                  value={ovAction}
                  onChange={(e) => setOvAction(e.target.value as 'content' | 'cancel' | 'add')}
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs"
                >
                  <option value="content">Force specific cell content (does not consume sequence)</option>
                  <option value="cancel">Cancel period(s) on this date (e.g. Lesson swap away)</option>
                  <option value="add">Add extra period (e.g. Return / Makeup Lesson)</option>
                </select>
              </div>

              {ovAction !== 'cancel' && (
                <div>
                  <label className="mb-1 block font-medium text-slate-700">
                    {ovAction === 'content' ? 'Custom Lesson Content' : 'Optional Fixed Content (leave blank to pull next lesson)'}
                  </label>
                  <input
                    type="text"
                    value={ovContent}
                    onChange={(e) => setOvContent(e.target.value)}
                    placeholder="e.g. Database Test / Quiz"
                    className="w-full rounded-lg border border-slate-300 px-2.5 py-2 text-xs"
                  />
                </div>
              )}

              <div>
                <label className="mb-1 block font-medium text-slate-700">Note</label>
                <input
                  type="text"
                  value={ovNote}
                  onChange={(e) => setOvNote(e.target.value)}
                  placeholder="e.g. Lesson swap with CHAE / Return Lesson"
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-2 text-xs"
                />
              </div>
            </div>

            <div className="mt-5 flex items-center justify-between">
              <button
                type="button"
                onClick={() => {
                  onRemoveOverrides(modal.classId, modal.date);
                  setModal(null);
                }}
                className="rounded-lg px-3 py-1.5 text-xs font-medium text-red-600 hover:bg-red-50"
              >
                Clear Overrides
              </button>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => setModal(null)}
                  className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleSaveModal}
                  className="inline-flex items-center gap-1 rounded-lg bg-blue-600 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-700"
                >
                  <CheckCircle2 className="h-3.5 w-3.5" />
                  Apply & Re-Preview
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
