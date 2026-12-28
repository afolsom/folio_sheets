import { Calculator, Pencil, Plus, Trash2, X } from 'lucide-react';
import React, { useMemo, useRef, useState } from 'react';
import {
  PIVOT_FORMULA_SNIPPETS,
  formatPivotFieldToken,
} from '../spreadsheet/pivotFormula';
import {
  PIVOT_FORMAT_OPTIONS,
  countTableMetricUsages,
  createTableMetricId,
  previewCalculatedPivotFormula,
  resolvePivotSource,
} from '../spreadsheet/pivotTableUtils';
import type {
  EvalValue,
  NumberFormatType,
  SheetData,
  SheetTable,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';

interface TableMetricsPanelProps {
  table: SheetTable;
  sheet: SheetData;
  workbook: WorkbookData;
  evaluated?: Record<string, EvalValue>;
  onUpdateMetrics: (sheetId: string, tableId: string, metrics: TableMetric[]) => void;
}

export const TableMetricsPanel: React.FC<TableMetricsPanelProps> = ({
  table,
  sheet,
  workbook,
  evaluated,
  onUpdateMetrics,
}) => {
  const [editorOpen, setEditorOpen] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [name, setName] = useState('');
  const [formula, setFormula] = useState('');
  const [numFormat, setNumFormat] = useState<NumberFormatType>('auto');
  const [errorFallback, setErrorFallback] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const formulaRef = useRef<HTMLTextAreaElement>(null);

  const metrics = table.metrics ?? [];

  const resolvedSource = useMemo(() => {
    if (!editorOpen) return null;
    const evalCache = evaluated
      ? new Map<string, Record<string, EvalValue>>([[sheet.id, evaluated]])
      : undefined;
    return resolvePivotSource(
      { kind: 'table', sheetId: sheet.id, tableId: table.id, tableName: table.name },
      workbook,
      evalCache,
    );
  }, [editorOpen, sheet.id, evaluated, table.id, table.name, workbook]);

  const preview = useMemo(() => {
    if (!editorOpen || !resolvedSource || !formula.trim()) return null;
    return previewCalculatedPivotFormula(formula, resolvedSource, [], numFormat, errorFallback);
  }, [editorOpen, resolvedSource, formula, numFormat, errorFallback]);

  const usageByMetricId = useMemo(() => {
    const map = new Map<string, { pivots: number; charts: number; kpis: number }>();
    for (const m of metrics) {
      map.set(m.id, countTableMetricUsages(workbook, m.id));
    }
    return map;
  }, [metrics, workbook]);

  const openNew = () => {
    setEditingId(null);
    setName('');
    setFormula('');
    setNumFormat('auto');
    setErrorFallback('');
    setError(null);
    setConfirmDeleteId(null);
    setEditorOpen(true);
    window.setTimeout(() => formulaRef.current?.focus(), 0);
  };

  const openEdit = (m: TableMetric) => {
    setEditingId(m.id);
    setName(m.name);
    setFormula(m.formula);
    setNumFormat(m.numFormat ?? 'auto');
    setErrorFallback(m.errorFallback ?? '');
    setError(null);
    setConfirmDeleteId(null);
    setEditorOpen(true);
    window.setTimeout(() => formulaRef.current?.focus(), 0);
  };

  const insertIntoFormula = (text: string, cursorOffset = 0) => {
    const el = formulaRef.current;
    const start = el ? (el.selectionStart ?? formula.length) : formula.length;
    const end = el ? (el.selectionEnd ?? formula.length) : formula.length;
    const next = `${formula.slice(0, start)}${text}${formula.slice(end)}`;
    setFormula(next);
    setError(null);
    const caret = Math.max(0, Math.min(next.length, start + text.length + cursorOffset));
    requestAnimationFrame(() => {
      if (formulaRef.current) {
        formulaRef.current.focus();
        formulaRef.current.setSelectionRange(caret, caret);
      }
    });
  };

  const handleSave = () => {
    const trimmedName = name.trim();
    const trimmedFormula = formula.trim();
    if (!trimmedName) {
      setError('Enter a name for this saved metric.');
      return;
    }
    if (!trimmedFormula) {
      setError('Enter a formula for this saved metric.');
      return;
    }
    const dup = metrics.find(
      (m) => m.id !== editingId && m.name.trim().toLowerCase() === trimmedName.toLowerCase(),
    );
    if (dup) {
      setError(`Metric "${dup.name}" already exists on ${table.name}.`);
      return;
    }
    if (preview && !preview.valid) {
      setError(preview.error || 'Fix the formula before saving.');
      return;
    }

    const nextMetric: TableMetric = {
      id: editingId ?? createTableMetricId(),
      name: trimmedName,
      formula: trimmedFormula,
      numFormat,
      ...(errorFallback.trim() ? { errorFallback: errorFallback.trim() } : {}),
    };

    const nextMetrics = editingId
      ? metrics.map((m) => (m.id === editingId ? nextMetric : m))
      : [...metrics, nextMetric];

    onUpdateMetrics(sheet.id, table.id, nextMetrics);
    setEditorOpen(false);
    setEditingId(null);
    setError(null);
  };

  const handleDelete = (id: string) => {
    const nextMetrics = metrics.filter((m) => m.id !== id);
    onUpdateMetrics(sheet.id, table.id, nextMetrics);
    setConfirmDeleteId(null);
    if (editingId === id) {
      setEditorOpen(false);
      setEditingId(null);
    }
  };

  const formatLabel = (fmt?: NumberFormatType) => {
    if (!fmt || fmt === 'auto') return null;
    return PIVOT_FORMAT_OPTIONS.find((o) => o.value === fmt)?.label ?? fmt;
  };

  return (
    <div className="space-y-3">
      <div className="flex items-start justify-between gap-3">
        <div>
          <p className="text-xs font-semibold text-slate-800">
            Saved metrics for <span className="font-mono text-[#065F46]">{table.name}</span>
          </p>
          <p className="text-[11px] text-slate-500 mt-0.5">
            Define reusable aggregate formulas once, then insert them in Pivot Tables and Table Charts.
          </p>
        </div>
        {!editorOpen && (
          <button
            type="button"
            onClick={openNew}
            className="inline-flex h-8 shrink-0 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-medium text-white hover:bg-[#065F46] cursor-pointer whitespace-nowrap"
          >
            <Plus className="h-3.5 w-3.5" />
            New metric
          </button>
        )}
      </div>

      {editorOpen && (
        <div
          className="rounded-lg border border-[#0D6E52]/35 bg-slate-50/60 p-3 space-y-2.5"
          onKeyDown={(e) => {
            if (e.key === 'Escape') {
              e.stopPropagation();
              setEditorOpen(false);
              setEditingId(null);
            } else if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) {
              e.preventDefault();
              handleSave();
            }
          }}
        >
          <div className="flex items-center justify-between gap-2">
            <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-800">
              <Calculator className="h-3.5 w-3.5 text-[#0D6E52]" />
              {editingId ? 'Edit saved metric' : 'New saved metric'}
            </span>
            <button
              type="button"
              onClick={() => {
                setEditorOpen(false);
                setEditingId(null);
              }}
              className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700 cursor-pointer"
              aria-label="Cancel metric editor"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-[1fr_150px] gap-2.5">
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Metric name
              </label>
              <input
                type="text"
                value={name}
                onChange={(e) => {
                  setName(e.target.value);
                  if (error) setError(null);
                }}
                placeholder="e.g. Gross Margin %"
                className="h-8 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
              />
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Format
              </label>
              <select
                value={numFormat}
                onChange={(e) => setNumFormat(e.target.value as NumberFormatType)}
                className="h-8 w-full rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-800 focus:border-[#0D6E52] focus:outline-none"
              >
                {PIVOT_FORMAT_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div>
            <span className="block text-[11px] font-medium text-slate-600 mb-1">
              Insert table field
            </span>
            <div className="flex max-h-24 flex-wrap gap-1 overflow-y-auto pr-0.5">
              {(resolvedSource?.fields ?? []).map((field) => (
                <button
                  key={field}
                  type="button"
                  onClick={() => insertIntoFormula(formatPivotFieldToken(field))}
                  className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10px] font-medium text-slate-700 hover:border-[#0D6E52]/60 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                  title={`Insert ${formatPivotFieldToken(field)}`}
                >
                  {field}
                </button>
              ))}
            </div>
          </div>

          <div className="space-y-1">
            <label className="block text-[11px] font-medium text-slate-600">Formula</label>
            <textarea
              ref={formulaRef}
              rows={2}
              value={formula}
              onChange={(e) => {
                setFormula(e.target.value);
                if (error) setError(null);
              }}
              placeholder="([Revenue] - [Cost]) / [Revenue]"
              spellCheck={false}
              className="w-full resize-y rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
            />
            <div className="flex flex-wrap items-center gap-1">
              {['+', '-', '*', '/', '(', ')'].map((op) => (
                <button
                  key={op}
                  type="button"
                  onClick={() =>
                    insertIntoFormula(op === '(' || op === ')' ? op : ` ${op} `)
                  }
                  className="h-5 min-w-[22px] rounded border border-slate-200 bg-white px-1 font-mono text-[10px] font-semibold text-slate-600 hover:border-[#0D6E52]/50 hover:text-[#065F46] cursor-pointer"
                >
                  {op}
                </button>
              ))}
              {PIVOT_FORMULA_SNIPPETS.map((sn) => (
                <button
                  key={sn.label}
                  type="button"
                  onClick={() => insertIntoFormula(sn.insert, sn.cursorOffset)}
                  title={sn.title}
                  className="h-5 rounded border border-slate-200 bg-white px-1.5 font-mono text-[10px] font-semibold text-slate-600 hover:border-[#0D6E52]/50 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                >
                  {sn.label}
                </button>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-[1fr_160px] items-center gap-2 border-t border-slate-200/80 pt-2">
            <div className="min-h-[18px] text-[11px]">
              {!formula.trim() ? (
                <span className="text-slate-400">
                  Use <span className="font-mono">[Field]</span> (defaults to{' '}
                  <span className="font-mono">SUM</span>) or row filters like{' '}
                  <span className="font-mono">SUMIFS([Sales], [Status], "Paid")</span>
                </span>
              ) : preview && !preview.valid ? (
                <span className="font-medium text-rose-600">{preview.error}</span>
              ) : preview ? (
                <span className="inline-flex items-center gap-2 text-slate-600">
                  <span>Overall preview:</span>
                  <strong className="font-mono tabular-nums text-[#065F46]">
                    {preview.previewText}
                  </strong>
                  {preview.isFallback && preview.error && (
                    <span className="text-amber-700">({preview.error})</span>
                  )}
                </span>
              ) : null}
            </div>
            <div className="flex items-center justify-end gap-1.5">
              <label className="text-[10px] text-slate-500 whitespace-nowrap">If error</label>
              <input
                type="text"
                value={errorFallback}
                onChange={(e) => setErrorFallback(e.target.value)}
                placeholder="Blank"
                className="h-7 w-24 rounded border border-slate-300 bg-white px-2 text-[11px] text-slate-800 focus:border-[#0D6E52] focus:outline-none"
              />
            </div>
          </div>

          {error && (
            <div className="rounded-md border border-red-200 bg-red-50 px-2.5 py-1.5 text-[11px] text-red-700">
              {error}
            </div>
          )}

          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => {
                setEditorOpen(false);
                setEditingId(null);
                setError(null);
              }}
              className="h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleSave}
              disabled={!name.trim() || !formula.trim() || Boolean(preview && !preview.valid)}
              className="h-8 rounded-md bg-[#0D6E52] px-3.5 text-xs font-semibold text-white hover:bg-[#065F46] disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
            >
              {editingId ? 'Save metric' : 'Create metric'}
            </button>
          </div>
        </div>
      )}

      {metrics.length === 0 ? (
        !editorOpen && (
          <div className="rounded-lg border border-dashed border-slate-200 bg-slate-50/70 px-4 py-8 text-center">
            <Calculator className="mx-auto mb-2 h-5 w-5 text-slate-400" />
            <p className="text-xs font-medium text-slate-700">
              No saved metrics on {table.name} yet
            </p>
            <p className="mt-0.5 text-[11px] text-slate-500">
              Create formulas like <span className="font-mono">([Revenue] - [Cost]) / [Revenue]</span>{' '}
              to reuse across pivot tables and charts.
            </p>
          </div>
        )
      ) : (
        <div className="space-y-2">
          {metrics.map((m) => {
            const usage = usageByMetricId.get(m.id) ?? { pivots: 0, charts: 0, kpis: 0 };
            const totalUses = usage.pivots + usage.charts + usage.kpis;
            const fmt = formatLabel(m.numFormat);
            const confirming = confirmDeleteId === m.id;
            return (
              <div
                key={m.id}
                className="flex flex-col gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2.5"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <Calculator className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                      <span className="text-xs font-semibold text-slate-900 truncate">
                        {m.name}
                      </span>
                      {fmt && (
                        <span className="text-[10px] font-medium text-slate-500">
                          · {fmt}
                        </span>
                      )}
                      {totalUses > 0 && (
                        <span className="text-[10px] font-medium text-[#065F46]">
                          · Used in{' '}
                          {[
                            usage.pivots > 0
                              ? `${usage.pivots} pivot${usage.pivots === 1 ? '' : 's'}`
                              : null,
                            usage.charts > 0
                              ? `${usage.charts} chart${usage.charts === 1 ? '' : 's'}`
                              : null,
                            usage.kpis > 0
                              ? `${usage.kpis} KPI${usage.kpis === 1 ? '' : 's'}`
                              : null,
                          ]
                            .filter(Boolean)
                            .join(', ')}
                        </span>
                      )}
                    </div>
                    <p className="mt-1 truncate font-mono text-[11px] text-slate-600" title={m.formula}>
                      {m.formula}
                    </p>
                  </div>

                  <div className="flex items-center gap-1 shrink-0">
                    {confirming ? (
                      <>
                        <button
                          type="button"
                          onClick={() => handleDelete(m.id)}
                          className="rounded bg-red-600 px-2 py-1 text-[10px] font-semibold text-white hover:bg-red-700 cursor-pointer"
                        >
                          Delete
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(null)}
                          className="rounded px-2 py-1 text-[10px] text-slate-600 hover:bg-slate-100 cursor-pointer"
                        >
                          Cancel
                        </button>
                      </>
                    ) : (
                      <>
                        <button
                          type="button"
                          onClick={() => openEdit(m)}
                          className="rounded p-1.5 text-slate-400 hover:bg-slate-100 hover:text-[#0D6E52] cursor-pointer"
                          title={`Edit ${m.name}`}
                          aria-label={`Edit ${m.name}`}
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDeleteId(m.id)}
                          className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          title={`Delete ${m.name}`}
                          aria-label={`Delete ${m.name}`}
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </>
                    )}
                  </div>
                </div>
                {confirming && totalUses > 0 && (
                  <p className="text-[10px] text-amber-700">
                    Existing pivots and charts will keep their last saved formula snapshot.
                  </p>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
