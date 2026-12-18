'use client';

import React, { useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ClipboardPaste,
  GripVertical,
  Plus,
  Trash2,
} from 'lucide-react';
import type { LessonItem, LessonKind, SubjectSequence } from '@/lib/types';

interface SequenceEditorProps {
  sequence: SubjectSequence;
  onChange: (updated: SubjectSequence) => void;
}

const LESSON_KINDS: { value: LessonKind; label: string }[] = [
  { value: 'lesson', label: 'Lesson' },
  { value: 'worksheet', label: 'Worksheet' },
  { value: 'revision', label: 'Revision' },
  { value: 'test', label: 'Test' },
  { value: 'assignment', label: 'Assignment' },
  { value: 'buffer', label: 'Buffer' },
  { value: 'other', label: 'Other' },
];

/**
 * Parse a quick comma/newline-separated string such as:
 *   "DB1, DB2, DB4 x2, Python Ch.1 ×6, Revision x4"
 */
function parseQuickPaste(raw: string): LessonItem[] {
  const tokens = raw
    .split(/[,\n]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  return tokens.map((tok, idx) => {
    const match = tok.match(/^(.+?)\s*[x×*]\s*(\d+)$/i);
    const title = match ? match[1].trim() : tok;
    const periods = match ? Math.max(1, parseInt(match[2], 10)) : 1;
    const lower = title.toLowerCase();
    let kind: LessonKind = 'lesson';
    if (lower.includes('test') || lower.includes('quiz') || lower.includes('exam')) kind = 'test';
    else if (lower.includes('rev')) kind = 'revision';
    else if (lower.includes('ws') || lower.includes('worksheet') || lower.includes('supp')) kind = 'worksheet';
    else if (lower.includes('assign') || lower.includes('hw')) kind = 'assignment';

    // Guess short code (e.g. "DB" for DB1, "PY" for Python)
    let code: string | undefined;
    if (/^db/i.test(title)) code = 'DB';
    else if (/^py/i.test(title)) code = 'PY';
    else if (/^rev/i.test(title)) code = 'REV';

    return {
      id: `item-${Date.now()}-${idx}`,
      title,
      periods,
      kind,
      code,
    };
  });
}

export default function SequenceEditor({ sequence, onChange }: SequenceEditorProps) {
  const [showPaste, setShowPaste] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [dragIdx, setDragIdx] = useState<number | null>(null);

  const totalPeriods = sequence.items.reduce((sum, it) => sum + Math.max(1, it.periods), 0);

  const updateItem = (idx: number, patch: Partial<LessonItem>) => {
    const next = sequence.items.map((it, i) => (i === idx ? { ...it, ...patch } : it));
    onChange({ ...sequence, items: next });
  };

  const addItem = () => {
    const next: LessonItem = {
      id: `item-${Date.now()}`,
      title: `Lesson ${sequence.items.length + 1}`,
      periods: 1,
      kind: 'lesson',
    };
    onChange({ ...sequence, items: [...sequence.items, next] });
  };

  const removeItem = (idx: number) => {
    onChange({ ...sequence, items: sequence.items.filter((_, i) => i !== idx) });
  };

  const moveItem = (from: number, to: number) => {
    if (to < 0 || to >= sequence.items.length || from === to) return;
    const arr = [...sequence.items];
    const [moved] = arr.splice(from, 1);
    arr.splice(to, 0, moved);
    onChange({ ...sequence, items: arr });
  };

  const handleApplyPaste = () => {
    const parsed = parseQuickPaste(pasteText);
    if (parsed.length > 0) {
      onChange({ ...sequence, items: parsed });
      setPasteText('');
      setShowPaste(false);
    }
  };

  return (
    <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 className="text-base font-semibold text-slate-900">Subject Lesson Sequence</h2>
          <p className="text-xs text-slate-500">
            {sequence.items.length} items · <span className="font-medium text-slate-700">{totalPeriods} periods</span> total. Drag rows to reorder or set fixed dates.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setShowPaste((v) => !v)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <ClipboardPaste className="h-3.5 w-3.5" />
            Quick Paste
          </button>
          <button
            type="button"
            onClick={addItem}
            className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-blue-700"
          >
            <Plus className="h-3.5 w-3.5" />
            Add Lesson
          </button>
        </div>
      </div>

      {/* Subject name */}
      <div className="mb-3">
        <label className="mb-1 block text-xs font-medium text-slate-600">Subject / Sequence Name</label>
        <input
          type="text"
          value={sequence.subject}
          onChange={(e) => onChange({ ...sequence, subject: e.target.value })}
          className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm focus:border-blue-500 focus:outline-none"
        />
      </div>

      {/* Quick Paste Box */}
      {showPaste && (
        <div className="mb-3 rounded-lg border border-blue-200 bg-blue-50/60 p-3">
          <p className="mb-1.5 text-xs text-slate-700">
            Paste comma- or line-separated lessons (use <code className="rounded bg-white px-1">x6</code> for multi-period topics):
          </p>
          <textarea
            rows={3}
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            placeholder="DB1, DB2, DB3, DB4 x2, DB5 x3, DB4-5 WS, Python Ch.1 x6, Python Ch.2 x6, Revision x4"
            className="w-full rounded-md border border-slate-300 bg-white p-2 text-xs focus:border-blue-500 focus:outline-none"
          />
          <div className="mt-2 flex justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowPaste(false)}
              className="rounded-md px-2.5 py-1 text-xs text-slate-600 hover:bg-slate-200"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleApplyPaste}
              className="rounded-md bg-blue-600 px-3 py-1 text-xs font-medium text-white hover:bg-blue-700"
            >
              Replace Sequence
            </button>
          </div>
        </div>
      )}

      {/* Structured Lesson List */}
      <div className="max-h-[420px] overflow-y-auto rounded-lg border border-slate-200">
        <table className="w-full border-collapse text-left text-xs">
          <thead className="sticky top-0 bg-slate-50 text-[11px] font-semibold uppercase text-slate-500">
            <tr>
              <th className="w-7 px-1.5 py-2"></th>
              <th className="px-2 py-2">Topic / Title</th>
              <th className="w-16 px-1.5 py-2">Code</th>
              <th className="w-16 px-1.5 py-2">Periods</th>
              <th className="w-24 px-1.5 py-2">Kind</th>
              <th className="w-32 px-1.5 py-2">Fixed Date</th>
              <th className="w-20 px-1.5 py-2 text-right">Actions</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {sequence.items.map((item, idx) => (
              <tr
                key={item.id}
                draggable
                onDragStart={() => setDragIdx(idx)}
                onDragOver={(e) => e.preventDefault()}
                onDrop={() => {
                  if (dragIdx !== null) moveItem(dragIdx, idx);
                  setDragIdx(null);
                }}
                className="hover:bg-slate-50"
              >
                <td className="cursor-grab px-1.5 py-1.5 text-slate-400">
                  <GripVertical className="h-3.5 w-3.5" />
                </td>
                <td className="px-2 py-1.5">
                  <input
                    type="text"
                    value={item.title}
                    onChange={(e) => updateItem(idx, { title: e.target.value })}
                    className="w-full rounded border border-transparent bg-transparent px-1.5 py-0.5 text-xs font-medium text-slate-800 hover:border-slate-300 focus:border-blue-500 focus:bg-white focus:outline-none"
                  />
                </td>
                <td className="px-1.5 py-1.5">
                  <input
                    type="text"
                    value={item.code ?? ''}
                    placeholder="—"
                    onChange={(e) => updateItem(idx, { code: e.target.value || undefined })}
                    className="w-full rounded border border-slate-200 px-1.5 py-0.5 text-center text-xs uppercase focus:border-blue-500 focus:outline-none"
                  />
                </td>
                <td className="px-1.5 py-1.5">
                  <input
                    type="number"
                    min={1}
                    max={30}
                    value={item.periods}
                    onChange={(e) =>
                      updateItem(idx, { periods: Math.max(1, parseInt(e.target.value, 10) || 1) })
                    }
                    className="w-full rounded border border-slate-200 px-1.5 py-0.5 text-center text-xs focus:border-blue-500 focus:outline-none"
                  />
                </td>
                <td className="px-1.5 py-1.5">
                  <select
                    value={item.kind}
                    onChange={(e) => updateItem(idx, { kind: e.target.value as LessonKind })}
                    className="w-full rounded border border-slate-200 bg-white px-1 py-0.5 text-xs focus:border-blue-500 focus:outline-none"
                  >
                    {LESSON_KINDS.map((k) => (
                      <option key={k.value} value={k.value}>
                        {k.label}
                      </option>
                    ))}
                  </select>
                </td>
                <td className="px-1.5 py-1.5">
                  <input
                    type="date"
                    value={item.fixedDate ?? ''}
                    onChange={(e) => updateItem(idx, { fixedDate: e.target.value || undefined })}
                    className="w-full rounded border border-slate-200 px-1 py-0.5 text-[11px] focus:border-blue-500 focus:outline-none"
                  />
                </td>
                <td className="px-1.5 py-1.5 text-right">
                  <div className="inline-flex items-center gap-0.5">
                    <button
                      type="button"
                      onClick={() => moveItem(idx, idx - 1)}
                      disabled={idx === 0}
                      className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700 disabled:opacity-30"
                      title="Move up"
                    >
                      <ArrowUp className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => moveItem(idx, idx + 1)}
                      disabled={idx === sequence.items.length - 1}
                      className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700 disabled:opacity-30"
                      title="Move down"
                    >
                      <ArrowDown className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => removeItem(idx)}
                      className="rounded p-1 text-slate-400 hover:bg-red-100 hover:text-red-600"
                      title="Delete"
                    >
                      <Trash2 className="h-3 w-3" />
                    </button>
                  </div>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
