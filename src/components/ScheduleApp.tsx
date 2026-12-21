'use client';

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  CalendarDays,
  CalendarRange,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FolderOpen,
  Loader2,
  Play,
  Save,
  Upload,
  X,
} from 'lucide-react';
import type {
  Annotation,
  CalendarSource,
  Form,
  ScheduleConfig,
  ScheduleOptions,
  SlotOverride,
  SubjectSequence,
  TimetableSet,
} from '@/lib/types';
import type { TeacherConflict } from '@/lib/schedule-engine';
import SequenceEditor from './SequenceEditor';
import AnnotationsPanel from './AnnotationsPanel';
import SchedulePreview, { type PreviewScheduleData } from './SchedulePreview';

const CLASS_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F'] as const;

function getClassesForForm(form: Form, timetable: TimetableSet | null): string[] {
  if (form >= 4) {
    const matched = timetable
      ? Object.values(timetable.classes)
          .filter((c) => c.form === form)
          .map((c) => c.classId)
          .sort()
      : [];
    return matched.length > 0 ? matched : [`S${form} ICT Block 1`, `S${form} ICT Block 2`];
  }
  return CLASS_LETTERS.map((l) => `${form}${l}`);
}

export default function ScheduleApp() {
  const [loadingDefaults, setLoadingDefaults] = useState(true);
  const [generating, setGenerating] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);

  // Core data sources
  const [calendar, setCalendar] = useState<CalendarSource | null>(null);
  const [timetable, setTimetable] = useState<TimetableSet | null>(null); // Term 1 timetable
  const [term2Timetable, setTerm2Timetable] = useState<TimetableSet | null>(null); // Term 2 timetable
  const [sequencesByForm, setSequencesByForm] = useState<Record<number, SubjectSequence>>({});

  // User selections
  const [form, setForm] = useState<Form>(3);
  const [selectedClass, setSelectedClass] = useState<string>('ALL'); // 'ALL' or '3A'
  const [startDate, setStartDate] = useState('2026-09-01');
  const [endDate, setEndDate] = useState('2027-07-18');
  const [showTermModal, setShowTermModal] = useState(false);
  const [t1Start, setT1Start] = useState('2026-09-01');
  const [t1End, setT1End] = useState('2026-12-31');
  const [t2Start, setT2Start] = useState('2027-01-01');
  const [t2End, setT2End] = useState('2027-07-18');
  const [annotations, setAnnotations] = useState<Annotation[]>([]);
  const [overrides, setOverrides] = useState<SlotOverride[]>([]);
  const [options, setOptions] = useState<ScheduleOptions>({
    fillerLabel: 'Revision / Buffer',
    autoNoHomework: true,
    autoRevisionBeforeExam: 2,
  });

  // Preview output
  const [preview, setPreview] = useState<PreviewScheduleData | null>(null);
  const [conflicts, setConflicts] = useState<TeacherConflict[]>([]);

  // File input refs
  const calendarInputRef = useRef<HTMLInputElement>(null);
  const timetableInputRef = useRef<HTMLInputElement>(null);
  const term2TimetableInputRef = useRef<HTMLInputElement>(null);
  const configInputRef = useRef<HTMLInputElement>(null);

  const formClasses = useMemo(
    () => getClassesForForm(form, timetable),
    [form, timetable]
  );

  const activeSequence: SubjectSequence | undefined = sequencesByForm[form];

  // Build current ScheduleConfig
  const buildConfig = useCallback(
    (
      overrideList: SlotOverride[] = overrides,
      formOverride?: Form,
      classOverride?: string
    ): ScheduleConfig | null => {
      const targetForm = formOverride ?? form;
      const targetSeq = sequencesByForm[targetForm];
      if (!targetSeq || !calendar) return null;
      const allFormClasses = getClassesForForm(targetForm, timetable);
      const selClass = classOverride ?? selectedClass;
      const targetClasses = selClass === 'ALL' ? allFormClasses : [selClass];
      return {
        schemaVersion: 1,
        name: `S.${targetForm} ${targetSeq.subject}`,
        form: targetForm,
        subjectCode: targetForm >= 4 ? 'ICT' : 'CL',
        calendarId: calendar.schoolYear,
        timetableId: 'active',
        assignments: targetClasses.map((classId) => ({
          classId,
          sequenceId: targetSeq.id,
          start: startDate,
          end: endDate,
        })),
        sequences: [targetSeq],
        annotations,
        overrides: overrideList,
        options,
      };
    },
    [sequencesByForm, calendar, form, selectedClass, startDate, endDate, timetable, annotations, overrides, options]
  );

  // Run preview via API
  const runPreview = useCallback(
    async (
      calOverride?: CalendarSource,
      ttOverride?: TimetableSet,
      cfgOverride?: ScheduleConfig,
      tt2Override?: TimetableSet | null
    ) => {
      const cal = calOverride ?? calendar;
      const tt = ttOverride ?? timetable;
      const tt2 = tt2Override !== undefined ? tt2Override : term2Timetable;
      const cfg = cfgOverride ?? buildConfig();
      if (!cal || !tt || !cfg) return;

      setGenerating(true);
      setErrorMsg(null);
      try {
        const res = await fetch('/api/generate', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            config: cfg,
            calendar: cal,
            timetable: tt,
            term2Timetable: tt2 ?? undefined,
          }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || 'Failed to generate schedule');
        setPreview(data.schedule);
        setConflicts(data.conflicts ?? []);
      } catch (err) {
        setErrorMsg(err instanceof Error ? err.message : 'Preview generation failed');
      } finally {
        setGenerating(false);
      }
    },
    [calendar, timetable, term2Timetable, buildConfig]
  );

  // Load defaults on mount
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const res = await fetch('/api/defaults');
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || 'Failed to load defaults');
        if (cancelled) return;

        const cal = data.calendar as CalendarSource;
        const tt1 = (data.term1Timetable ?? data.timetable) as TimetableSet;
        const tt2 = (data.term2Timetable ?? data.timetable) as TimetableSet;
        const seqs = data.sequences as SubjectSequence[];
        const byForm: Record<number, SubjectSequence> = {};
        for (const s of seqs) byForm[s.form] = s;

        setCalendar(cal);
        setTimetable(tt1);
        setTerm2Timetable(tt2);
        setSequencesByForm(byForm);
        const firstStart = cal.terms[0]?.start ?? cal.firstDay;
        const lastEnd = cal.terms[cal.terms.length - 1]?.end ?? cal.lastDay;
        setStartDate(firstStart);
        setEndDate(lastEnd);

        // Immediately generate initial S.3 preview
        const initSeq = byForm[3] ?? seqs[0];
        if (initSeq) {
          const initCfg: ScheduleConfig = {
            schemaVersion: 1,
            name: `S.3 ${initSeq.subject}`,
            form: 3,
            subjectCode: tt1.subject ?? 'CL',
            calendarId: cal.schoolYear,
            timetableId: 'active',
            assignments: ['3A', '3B', '3C', '3D', '3E', '3F'].map((classId) => ({
              classId,
              sequenceId: initSeq.id,
              start: firstStart,
              end: lastEnd,
            })),
            sequences: [initSeq],
            annotations: [],
            overrides: [],
            options: {
              fillerLabel: 'Revision / Buffer',
              autoNoHomework: true,
              autoRevisionBeforeExam: 2,
            },
          };
          await runPreview(cal, tt1, initCfg, tt2);
        }
      } catch (err) {
        if (!cancelled) {
          setErrorMsg(err instanceof Error ? err.message : 'Failed to initialize app');
        }
      } finally {
        if (!cancelled) setLoadingDefaults(false);
      }
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Open Term 1 / Term 2 date editor
  const openTermDatesModal = () => {
    const t1 = calendar?.terms.find((t) => t.id === 'T1') ?? calendar?.terms[0];
    const t2 = calendar?.terms.find((t) => t.id === 'T2') ?? calendar?.terms[1];
    if (t1) {
      setT1Start(t1.start);
      setT1End(t1.end);
    }
    if (t2) {
      setT2Start(t2.start);
      setT2End(t2.end);
    }
    setShowTermModal(true);
  };

  const handleApplyTermDates = async () => {
    if (!calendar) return;
    const updatedTerms = [
      { id: 'T1', name: 'First Term', start: t1Start, end: t1End },
      { id: 'T2', name: 'Second Term', start: t2Start, end: t2End },
    ];
    const updatedCalendar: CalendarSource = {
      ...calendar,
      terms: updatedTerms,
    };
    setCalendar(updatedCalendar);
    setShowTermModal(false);
    setStatusMsg(`Updated Term dates: T1 (${t1Start} → ${t1End}) · T2 (${t2Start} → ${t2End})`);
    await runPreview(updatedCalendar);
  };

  // Switch form handler (auto-updates preview for the chosen form)
  const handleFormChange = async (nextForm: Form) => {
    setForm(nextForm);
    setSelectedClass('ALL');
    const nextCfg = buildConfig(overrides, nextForm, 'ALL');
    if (nextCfg) {
      await runPreview(undefined, undefined, nextCfg);
    }
  };

  // Upload handlers
  const handleUploadCalendar = async (file: File) => {
    setErrorMsg(null);
    setStatusMsg('Parsing school calendar...');
    try {
      const fd = new FormData();
      fd.append('file', file);
      const res = await fetch('/api/parse-calendar', { method: 'POST', body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Calendar upload failed');
      setCalendar(data.calendar);
      setStatusMsg(`Loaded calendar: ${data.fileName} (${data.calendar.schoolYear})`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Calendar upload failed');
      setStatusMsg(null);
    }
  };

  const handleUploadTimetable = async (file: File, term: 'T1' | 'T2') => {
    setErrorMsg(null);
    setStatusMsg(`Parsing Term ${term === 'T1' ? '1' : '2'} timetable...`);
    try {
      const fd = new FormData();
      fd.append('file', file);
      const res = await fetch('/api/parse-timetable', { method: 'POST', body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Timetable upload failed');
      if (term === 'T1') {
        setTimetable(data.timetable);
        setStatusMsg(
          `Loaded Term 1 timetable: ${data.fileName} (${Object.keys(data.timetable.classes).length} classes)`
        );
        await runPreview(undefined, data.timetable, undefined, undefined);
      } else {
        setTerm2Timetable(data.timetable);
        setStatusMsg(
          `Loaded Term 2 timetable: ${data.fileName} (${Object.keys(data.timetable.classes).length} classes)`
        );
        await runPreview(undefined, undefined, undefined, data.timetable);
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Timetable upload failed');
      setStatusMsg(null);
    }
  };

  // Excel download helper
  const handleExportExcel = async (mode: 'full' | 'single' | 'template') => {
    if (!calendar || !timetable) return;
    const cfg = buildConfig();
    if (mode !== 'template' && !cfg) return;

    setExporting(true);
    setErrorMsg(null);
    try {
      const singleClassId =
        mode === 'single'
          ? selectedClass !== 'ALL'
            ? selectedClass
            : formClasses[0]
          : undefined;

      const res = await fetch('/api/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          mode,
          classId: singleClassId,
          form,
          sampleSequence: activeSequence,
          config: cfg,
          calendar,
          timetable,
          term2Timetable: term2Timetable ?? undefined,
        }),
      });
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.error || 'Export failed');
      }
      const blob = await res.blob();
      const cd = res.headers.get('Content-Disposition') ?? '';
      const fnMatch = cd.match(/filename="([^"]+)"/);
      const fileName = fnMatch ? fnMatch[1] : `S${form}_Teaching_Schedule.xlsx`;

      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setStatusMsg(`Downloaded ${fileName}`);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Excel export failed');
    } finally {
      setExporting(false);
    }
  };

  // Save / Load JSON configuration
  const handleSaveConfig = () => {
    const cfg = buildConfig();
    if (!cfg) return;
    const blob = new Blob([JSON.stringify(cfg, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `S${form}_schedule_config_${calendar?.schoolYear ?? '2026-2027'}.json`;
    a.click();
    URL.revokeObjectURL(url);
    setStatusMsg('Saved configuration JSON.');
  };

  const handleLoadConfig = async (file: File) => {
    try {
      const text = await file.text();
      const cfg = JSON.parse(text) as ScheduleConfig;
      if (!cfg.form || !Array.isArray(cfg.sequences)) {
        throw new Error('Invalid configuration JSON');
      }
      setForm(cfg.form);
      if (cfg.sequences[0]) {
        setSequencesByForm((prev) => ({ ...prev, [cfg.form]: cfg.sequences[0] }));
      }
      if (cfg.assignments.length === 1) {
        setSelectedClass(cfg.assignments[0].classId);
      } else {
        setSelectedClass('ALL');
      }
      if (cfg.assignments[0]) {
        setStartDate(cfg.assignments[0].start);
        setEndDate(cfg.assignments[0].end);
      }
      setAnnotations(cfg.annotations ?? []);
      setOverrides(cfg.overrides ?? []);
      if (cfg.options) setOptions(cfg.options);
      setStatusMsg(`Loaded configuration: ${file.name}`);
      await runPreview(calendar ?? undefined, timetable ?? undefined, cfg);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Failed to load configuration');
    }
  };

  // Inline override handlers from SchedulePreview
  const handleSaveOverride = async (ov: SlotOverride) => {
    const next = [
      ...overrides.filter((o) => !(o.classId === ov.classId && o.date === ov.date)),
      ov,
    ];
    setOverrides(next);
    const cfg = buildConfig(next);
    if (cfg) await runPreview(undefined, undefined, cfg);
  };

  const handleRemoveOverrides = async (classId: string, date: string) => {
    const next = overrides.filter((o) => !(o.classId === classId && o.date === date));
    setOverrides(next);
    const cfg = buildConfig(next);
    if (cfg) await runPreview(undefined, undefined, cfg);
  };

  if (loadingDefaults) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50">
        <div className="flex items-center gap-2.5 rounded-xl border border-slate-200 bg-white px-5 py-4 text-sm font-medium text-slate-700 shadow-sm">
          <Loader2 className="h-5 w-5 animate-spin text-blue-600" />
          Loading 2026–2027 School Calendar &amp; Class Timetable...
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 pb-16">
      {/* Top Navbar */}
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white/95 backdrop-blur">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-3 px-4 py-3">
          <div className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-blue-600 text-white shadow-xs">
              <CalendarDays className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-base font-bold text-slate-900">
                Teaching Schedule Generator
              </h1>
              <p className="text-xs text-slate-500">
                {calendar?.schoolYear ?? '2026–2027'} Academic Year · S.1 – S.6 Timetable &amp; Excel Exporter
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleSaveConfig}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <Save className="h-3.5 w-3.5" />
              Save Config
            </button>
            <button
              type="button"
              onClick={() => configInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <FolderOpen className="h-3.5 w-3.5" />
              Load Config
            </button>
            <input
              ref={configInputRef}
              type="file"
              accept=".json"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) handleLoadConfig(f);
                e.target.value = '';
              }}
            />

            <button
              type="button"
              onClick={() => handleExportExcel('template')}
              disabled={exporting}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              <Download className="h-3.5 w-3.5" />
              Download Template
            </button>

            <button
              type="button"
              onClick={() => runPreview()}
              disabled={generating}
              className="inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-60"
            >
              {generating ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <Play className="h-3.5 w-3.5" />}
              Preview Schedule
            </button>

            <button
              type="button"
              onClick={() => handleExportExcel('full')}
              disabled={exporting}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-emerald-700 disabled:opacity-60"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              Generate Excel
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto max-w-7xl space-y-5 px-4 pt-5">
        {/* Status / Error Alerts */}
        {errorMsg && (
          <div className="rounded-xl border border-red-200 bg-red-50 px-4 py-2.5 text-xs font-medium text-red-800">
            {errorMsg}
          </div>
        )}
        {statusMsg && !errorMsg && (
          <div className="flex items-center gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2 text-xs font-medium text-emerald-800">
            <CheckCircle2 className="h-4 w-4 text-emerald-600" />
            {statusMsg}
          </div>
        )}

        {/* Top Configuration Bar */}
        <section className="grid grid-cols-1 gap-4 rounded-xl border border-slate-200 bg-white p-4 shadow-sm lg:grid-cols-12">
          {/* Form & Class */}
          <div className="space-y-2 lg:col-span-4">
            <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">
              1. Form &amp; Class Selection
            </div>
            <div className="grid grid-cols-6 gap-1.5">
              {([1, 2, 3, 4, 5, 6] as Form[]).map((f) => (
                <button
                  key={f}
                  type="button"
                  onClick={() => handleFormChange(f)}
                  className={`rounded-lg py-1.5 text-xs font-semibold transition ${
                    form === f
                      ? 'bg-blue-600 text-white shadow-xs'
                      : 'border border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  S.{f}
                </button>
              ))}
            </div>
            <div className="flex items-center gap-2">
              <select
                value={selectedClass}
                onChange={(e) => setSelectedClass(e.target.value)}
                className="flex-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium"
              >
                <option value="ALL">
                  All S.{form} {form >= 4 ? 'ICT Blocks' : 'Classes'} ({formClasses.join(', ')})
                </option>
                {formClasses.map((cid) => {
                  const cnt1 = timetable?.classes[cid]?.periods.length ?? 0;
                  const cnt2 = term2Timetable?.classes[cid]?.periods.length ?? cnt1;
                  const label =
                    cnt1 === cnt2
                      ? `${cnt1} periods / 2-week cycle`
                      : `T1: ${cnt1}p / T2: ${cnt2}p`;
                  return (
                    <option key={cid} value={cid}>
                      {form >= 4 ? cid : `Class ${cid}`} ({label})
                    </option>
                  );
                })}
              </select>
              {selectedClass !== 'ALL' && (
                <button
                  type="button"
                  onClick={() => handleExportExcel('single')}
                  disabled={exporting}
                  className="rounded-lg border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 text-xs font-medium text-emerald-800 hover:bg-emerald-100"
                >
                  Export {selectedClass}
                </button>
              )}
            </div>
          </div>

          {/* Date Range */}
          <div className="space-y-2 lg:col-span-4">
            <div className="flex items-center justify-between">
              <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">
                2. Schedule Window
              </div>
              <button
                type="button"
                onClick={openTermDatesModal}
                className="inline-flex items-center gap-1 rounded-md border border-blue-200 bg-blue-50 px-2 py-0.5 text-[11px] font-medium text-blue-700 hover:bg-blue-100"
              >
                <CalendarRange className="h-3 w-3" />
                Set Term 1 / Term 2 Dates
              </button>
            </div>
            <div className="grid grid-cols-2 gap-2">
              <div>
                <label className="mb-0.5 block text-[11px] text-slate-500">Start Date</label>
                <input
                  type="date"
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-2 py-1 text-xs"
                />
              </div>
              <div>
                <label className="mb-0.5 block text-[11px] text-slate-500">End Date</label>
                <input
                  type="date"
                  value={endDate}
                  onChange={(e) => setEndDate(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-2 py-1 text-xs"
                />
              </div>
            </div>
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setStartDate(calendar?.terms[0]?.start ?? '2026-09-01');
                  setEndDate(calendar?.terms[calendar.terms.length - 1]?.end ?? '2027-07-18');
                }}
                className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-200"
              >
                Full Year
              </button>
              {calendar?.terms.map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => {
                    setStartDate(t.start);
                    setEndDate(t.end);
                  }}
                  className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-200"
                >
                  {t.name}
                </button>
              ))}
            </div>
          </div>

          {/* Input Files */}
          <div className="space-y-2 lg:col-span-4">
            <div className="text-xs font-semibold uppercase tracking-wide text-slate-500">
              3. Input Sources (Calendar &amp; Timetable)
            </div>
            <div className="flex items-center justify-between rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs">
              <div className="truncate">
                <span className="font-semibold text-slate-800">Calendar:</span>{' '}
                <span className="text-emerald-700">{calendar?.schoolYear} ({calendar?.adjustments.length} adj)</span>
              </div>
              <button
                type="button"
                onClick={() => calendarInputRef.current?.click()}
                className="ml-2 inline-flex shrink-0 items-center gap-1 rounded bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 shadow-xs ring-1 ring-slate-300 hover:bg-slate-100"
              >
                <Upload className="h-3 w-3" />
                .json / .pdf
              </button>
              <input
                ref={calendarInputRef}
                type="file"
                accept=".json,.pdf"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) handleUploadCalendar(f);
                  e.target.value = '';
                }}
              />
            </div>

            <div className="flex items-center justify-between rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs">
              <div className="truncate">
                <span className="font-semibold text-slate-800">Term 1 Timetable:</span>{' '}
                <span className="text-emerald-700">
                  {timetable ? `${Object.keys(timetable.classes).length} classes (${timetable.subject})` : 'None'}
                </span>
              </div>
              <button
                type="button"
                onClick={() => timetableInputRef.current?.click()}
                className="ml-2 inline-flex shrink-0 items-center gap-1 rounded bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 shadow-xs ring-1 ring-slate-300 hover:bg-slate-100"
              >
                <Upload className="h-3 w-3" />
                T1 .xlsx
              </button>
              <input
                ref={timetableInputRef}
                type="file"
                accept=".xlsx"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) handleUploadTimetable(f, 'T1');
                  e.target.value = '';
                }}
              />
            </div>

            <div className="flex items-center justify-between rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs">
              <div className="truncate">
                <span className="font-semibold text-slate-800">Term 2 Timetable:</span>{' '}
                <span className="text-emerald-700">
                  {term2Timetable
                    ? `${Object.keys(term2Timetable.classes).length} classes (${term2Timetable.subject})`
                    : 'Same as Term 1'}
                </span>
              </div>
              <button
                type="button"
                onClick={() => term2TimetableInputRef.current?.click()}
                className="ml-2 inline-flex shrink-0 items-center gap-1 rounded bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 shadow-xs ring-1 ring-slate-300 hover:bg-slate-100"
              >
                <Upload className="h-3 w-3" />
                T2 .xlsx
              </button>
              <input
                ref={term2TimetableInputRef}
                type="file"
                accept=".xlsx"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) handleUploadTimetable(f, 'T2');
                  e.target.value = '';
                }}
              />
            </div>
          </div>
        </section>

        {/* Lesson Sequence Editor & Annotations */}
        <section className="grid grid-cols-1 gap-4 lg:grid-cols-12">
          <div className="lg:col-span-7">
            {activeSequence && (
              <SequenceEditor
                sequence={activeSequence}
                onChange={(updated) =>
                  setSequencesByForm((prev) => ({ ...prev, [form]: updated }))
                }
              />
            )}
          </div>
          <div className="lg:col-span-5">
            <AnnotationsPanel
              annotations={annotations}
              options={options}
              availableClasses={formClasses}
              onChangeAnnotations={setAnnotations}
              onChangeOptions={setOptions}
            />
          </div>
        </section>

        {/* Interactive Schedule Preview */}
        {preview && (
          <section>
            <SchedulePreview
              schedule={preview}
              conflicts={conflicts}
              overrides={overrides}
              onSaveOverride={handleSaveOverride}
              onRemoveOverrides={handleRemoveOverrides}
            />
          </section>
        )}
      </main>

      {/* Term 1 / Term 2 Date Configuration Modal */}
      {showTermModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <div className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl">
            <div className="mb-3 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  Set Term 1 &amp; Term 2 Dates
                </h3>
                <p className="text-xs text-slate-500">
                  Controls which dates belong to Term 1 vs Term 2 in both the preview and Excel sheets.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowTermModal(false)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {/* Quick Presets */}
            <div className="mb-4 flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => {
                  setT1Start('2026-09-01');
                  setT1End('2026-12-31');
                  setT2Start('2027-01-01');
                  setT2End('2027-07-18');
                }}
                className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100"
              >
                Standard (T2 from 1 Jan)
              </button>
              <button
                type="button"
                onClick={() => {
                  setT1Start('2026-09-01');
                  setT1End('2027-01-18');
                  setT2Start('2027-01-19');
                  setT2End('2027-07-18');
                }}
                className="rounded-lg border border-blue-200 bg-blue-50 px-2.5 py-1 text-[11px] font-medium text-blue-800 hover:bg-blue-100"
              >
                S.3 Handover (T2 from 19 Jan)
              </button>
            </div>

            <div className="space-y-3 text-xs">
              <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
                <div className="mb-2 font-semibold text-slate-800">Term 1 (T1)</div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-0.5 block text-[11px] text-slate-500">Start Date</label>
                    <input
                      type="date"
                      value={t1Start}
                      onChange={(e) => setT1Start(e.target.value)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block text-[11px] text-slate-500">End Date</label>
                    <input
                      type="date"
                      value={t1End}
                      onChange={(e) => setT1End(e.target.value)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs"
                    />
                  </div>
                </div>
              </div>

              <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
                <div className="mb-2 font-semibold text-slate-800">Term 2 (T2)</div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-0.5 block text-[11px] text-slate-500">Start Date</label>
                    <input
                      type="date"
                      value={t2Start}
                      onChange={(e) => setT2Start(e.target.value)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block text-[11px] text-slate-500">End Date</label>
                    <input
                      type="date"
                      value={t2End}
                      onChange={(e) => setT2End(e.target.value)}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs"
                    />
                  </div>
                </div>
              </div>
            </div>

            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowTermModal(false)}
                className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleApplyTermDates}
                className="inline-flex items-center gap-1 rounded-lg bg-blue-600 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-700"
              >
                <CheckCircle2 className="h-3.5 w-3.5" />
                Apply Term Dates
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
