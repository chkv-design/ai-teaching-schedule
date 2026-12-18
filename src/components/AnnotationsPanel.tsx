'use client';

import React, { useState } from 'react';
import { Plus, Trash2 } from 'lucide-react';
import type { Annotation, AnnotationKind, ScheduleOptions } from '@/lib/types';

interface AnnotationsPanelProps {
  annotations: Annotation[];
  options: ScheduleOptions;
  availableClasses: string[];
  onChangeAnnotations: (next: Annotation[]) => void;
  onChangeOptions: (next: ScheduleOptions) => void;
}

const ANN_KINDS: { value: AnnotationKind; label: string }[] = [
  { value: 'test', label: 'Test' },
  { value: 'exam', label: 'Exam' },
  { value: 'revision', label: 'Revision' },
  { value: 'swap', label: 'Lesson Swap' },
  { value: 'return', label: 'Return Lesson' },
  { value: 'no-hw', label: 'No HW' },
  { value: 'assignment', label: 'Assignment' },
  { value: 'note', label: 'Special Note' },
];

export default function AnnotationsPanel({
  annotations,
  options,
  availableClasses,
  onChangeAnnotations,
  onChangeOptions,
}: AnnotationsPanelProps) {
  const [date, setDate] = useState('2026-10-12');
  const [text, setText] = useState('');
  const [kind, setKind] = useState<AnnotationKind>('test');
  const [targetClass, setTargetClass] = useState<string>('ALL');

  const addAnnotation = () => {
    if (!date || !text.trim()) return;
    const ann: Annotation = {
      id: `ann-${Date.now()}`,
      start: date,
      text: text.trim(),
      kind,
      classIds: targetClass === 'ALL' ? undefined : [targetClass],
    };
    onChangeAnnotations([...annotations, ann]);
    setText('');
  };

  return (
    <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <h2 className="mb-3 text-base font-semibold text-slate-900">Scheduling Options & Special Notes</h2>

      {/* Auto options */}
      <div className="mb-4 grid grid-cols-1 gap-3 rounded-lg bg-slate-50 p-3 sm:grid-cols-3">
        <label className="flex items-center gap-2 text-xs font-medium text-slate-700">
          <input
            type="checkbox"
            checked={options.autoNoHomework}
            onChange={(e) => onChangeOptions({ ...options, autoNoHomework: e.target.checked })}
            className="h-4 w-4 rounded border-slate-300 text-blue-600"
          />
          Auto-insert “No HW” periods
        </label>

        <div className="flex items-center gap-2 text-xs">
          <span className="font-medium text-slate-700">Pre-exam revision:</span>
          <input
            type="number"
            min={0}
            max={10}
            value={options.autoRevisionBeforeExam}
            onChange={(e) =>
              onChangeOptions({
                ...options,
                autoRevisionBeforeExam: Math.max(0, parseInt(e.target.value, 10) || 0),
              })
            }
            className="w-14 rounded border border-slate-300 bg-white px-2 py-1 text-center text-xs"
          />
          <span className="text-slate-500">periods</span>
        </div>

        <div className="flex items-center gap-2 text-xs">
          <span className="font-medium text-slate-700">Filler label:</span>
          <input
            type="text"
            value={options.fillerLabel}
            onChange={(e) => onChangeOptions({ ...options, fillerLabel: e.target.value })}
            className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-2 py-1 text-xs"
          />
        </div>
      </div>

      {/* Add annotation form */}
      <div className="mb-3 grid grid-cols-1 gap-2 sm:grid-cols-12">
        <input
          type="date"
          value={date}
          onChange={(e) => setDate(e.target.value)}
          className="rounded-lg border border-slate-300 px-2 py-1.5 text-xs sm:col-span-3"
        />
        <select
          value={kind}
          onChange={(e) => setKind(e.target.value as AnnotationKind)}
          className="rounded-lg border border-slate-300 bg-white px-2 py-1.5 text-xs sm:col-span-2"
        >
          {ANN_KINDS.map((k) => (
            <option key={k.value} value={k.value}>
              {k.label}
            </option>
          ))}
        </select>
        <select
          value={targetClass}
          onChange={(e) => setTargetClass(e.target.value)}
          className="rounded-lg border border-slate-300 bg-white px-2 py-1.5 text-xs sm:col-span-2"
        >
          <option value="ALL">All classes</option>
          {availableClasses.map((c) => (
            <option key={c} value={c}>
              {c}
            </option>
          ))}
        </select>
        <input
          type="text"
          value={text}
          onChange={(e) => setText(e.target.value)}
          placeholder="e.g. Database Test / Lesson swap with CHAE"
          className="rounded-lg border border-slate-300 px-2.5 py-1.5 text-xs sm:col-span-4"
        />
        <button
          type="button"
          onClick={addAnnotation}
          className="inline-flex items-center justify-center gap-1 rounded-lg bg-slate-800 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-slate-900 sm:col-span-1"
        >
          <Plus className="h-3.5 w-3.5" />
          Add
        </button>
      </div>

      {/* Existing annotations */}
      {annotations.length > 0 ? (
        <div className="flex flex-wrap gap-1.5">
          {annotations.map((ann) => (
            <span
              key={ann.id}
              className="inline-flex items-center gap-1.5 rounded-full border border-slate-200 bg-slate-100 px-2.5 py-1 text-xs text-slate-700"
            >
              <span className="font-semibold text-slate-900">{ann.start}</span>
              <span className="rounded bg-white px-1.5 py-0.5 text-[10px] font-medium uppercase text-slate-500">
                {ann.kind}
              </span>
              {ann.classIds && (
                <span className="font-medium text-blue-700">[{ann.classIds.join(',')}]</span>
              )}
              <span>{ann.text}</span>
              <button
                type="button"
                onClick={() => onChangeAnnotations(annotations.filter((a) => a.id !== ann.id))}
                className="ml-0.5 text-slate-400 hover:text-red-600"
              >
                <Trash2 className="h-3 w-3" />
              </button>
            </span>
          ))}
        </div>
      ) : (
        <p className="text-xs text-slate-400">No custom notes added yet. You can also click any cell in the preview to override it directly.</p>
      )}
    </div>
  );
}
