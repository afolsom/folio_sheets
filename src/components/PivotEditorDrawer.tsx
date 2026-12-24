import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BarChart3,
  Database,
  Download,
  ExternalLink,
  Filter,
  MapPin,
  Search,
  SlidersHorizontal,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  PIVOT_AGG_OPTIONS,
  PIVOT_FORMAT_OPTIONS,
  PIVOT_SHOW_AS_OPTIONS,
  computePivotTable,
  createPivotValueId,
  formatPivotLabel,
  getDefaultValueLabel,
  getPivotBounds,
  type PivotComputationResult,
} from '../spreadsheet/pivotTableUtils';
import { formatRangeA1 } from '../spreadsheet/tableUtils';
import type {
  NumberFormatType,
  PivotAggFn,
  PivotColSort,
  PivotRowSort,
  PivotShowAs,
  PivotValueField,
  SheetData,
  SheetPivotTable,
  WorkbookData,
} from '../spreadsheet/types';

interface PivotEditorDrawerProps {
  pivot: SheetPivotTable;
  ownerSheet: SheetData;
  workbook: WorkbookData;
  /** True when editing a pivot table that lives directly on a Dashboard tab */
  isDashboardInline?: boolean;
  onUpdatePivot: (pivotId: string, updater: (prev: SheetPivotTable) => SheetPivotTable) => void;
  onOpenChangeSource: (pivot: SheetPivotTable) => void;
  onOpenMove?: (pivot: SheetPivotTable, ownerSheetId: string) => void;
  onGoToSource: (pivot: SheetPivotTable) => void;
  onSelectBounds?: (pivot: SheetPivotTable) => void;
  onChartPivot?: (pivot: SheetPivotTable) => void;
  onExportCsv: (result: PivotComputationResult, name: string) => void;
  onDeletePivot: (pivotId: string) => void;
  onClose: () => void;
}

const FilterCheckboxDropdown: React.FC<{
  field: string;
  options: string[];
  allowedValues: string[] | null;
  onChange: (next: string[] | null) => void;
  onRemove: () => void;
}> = ({ field, options, allowedValues, onChange, onRemove }) => {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onDocDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener('mousedown', onDocDown);
    return () => document.removeEventListener('mousedown', onDocDown);
  }, [open]);

  const activeSet = useMemo(
    () => (allowedValues === null ? new Set(options) : new Set(allowedValues)),
    [allowedValues, options],
  );

  const filteredOpts = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return options;
    return options.filter((o) => formatPivotLabel(o).toLowerCase().includes(q));
  }, [options, query]);

  const isFiltered = allowedValues !== null && allowedValues.length < options.length;
  const summary = !isFiltered
    ? `All (${options.length})`
    : `${allowedValues!.length} / ${options.length}`;

  const toggleVal = (val: string) => {
    const next = new Set(activeSet);
    if (next.has(val)) next.delete(val);
    else next.add(val);
    if (next.size === options.length && options.every((o) => next.has(o))) onChange(null);
    else onChange(Array.from(next));
  };

  return (
    <div ref={ref} className="relative">
      <div
        className={`flex items-center justify-between gap-1 rounded-md border px-2 py-1.5 text-xs ${
          isFiltered
            ? 'border-[#0D6E52]/50 bg-[#ECFDF5] text-[#065F46]'
            : 'border-slate-200 bg-slate-50 text-slate-800'
        }`}
      >
        <button
          type="button"
          onClick={() => setOpen((o) => !o)}
          className="flex flex-1 min-w-0 items-center gap-1.5 text-left cursor-pointer"
        >
          <Filter className="h-3 w-3 shrink-0 opacity-75" />
          <div className="min-w-0">
            <div className="font-medium truncate">{field}</div>
            <div className="text-[10px] opacity-75">{summary} shown</div>
          </div>
        </button>
        <button
          type="button"
          onClick={onRemove}
          className="rounded p-0.5 text-slate-400 hover:text-red-600 cursor-pointer shrink-0"
          aria-label={`Remove filter ${field}`}
        >
          <X className="h-3 w-3" />
        </button>
      </div>

      {open && (
        <div className="mt-1 rounded-lg border border-slate-200 bg-white shadow-lg overflow-hidden">
          <div className="flex items-center gap-1.5 border-b border-slate-200 px-2 py-1.5">
            <Search className="h-3 w-3 text-slate-400 shrink-0" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder={`Search ${field}...`}
              className="w-full bg-transparent text-[11px] text-slate-900 focus:outline-none"
              autoFocus
            />
          </div>
          <div className="flex items-center justify-between border-b border-slate-100 bg-slate-50 px-2 py-1 text-[10px]">
            <button
              type="button"
              onClick={() => onChange(null)}
              className="font-semibold text-[#0D6E52] hover:underline cursor-pointer"
            >
              Select all
            </button>
            <button
              type="button"
              onClick={() => onChange([])}
              className="font-medium text-slate-500 hover:text-slate-800 hover:underline cursor-pointer"
            >
              Clear
            </button>
          </div>
          <div className="max-h-44 overflow-y-auto p-1 space-y-0.5">
            {filteredOpts.length === 0 ? (
              <div className="px-2 py-2 text-center text-[11px] text-slate-400">
                No matching values
              </div>
            ) : (
              filteredOpts.map((opt) => (
                <label
                  key={opt === '' ? '__blank__' : opt}
                  className="flex items-center gap-2 rounded px-1.5 py-1 text-[11px] text-slate-700 hover:bg-slate-100 cursor-pointer select-none"
                >
                  <input
                    type="checkbox"
                    checked={activeSet.has(opt)}
                    onChange={() => toggleVal(opt)}
                    className="h-3 w-3 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                  />
                  <span className={`truncate ${opt === '' ? 'italic text-slate-400' : ''}`}>
                    {formatPivotLabel(opt)}
                  </span>
                </label>
              ))
            )}
          </div>
        </div>
      )}
    </div>
  );
};

export const PivotEditorDrawer: React.FC<PivotEditorDrawerProps> = ({
  pivot,
  ownerSheet,
  workbook,
  isDashboardInline = false,
  onUpdatePivot,
  onOpenChangeSource,
  onOpenMove,
  onGoToSource,
  onSelectBounds,
  onChartPivot,
  onExportCsv,
  onDeletePivot,
  onClose,
}) => {
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(pivot.name);
  const [fieldSearch, setFieldSearch] = useState('');
  const [expandedValueId, setExpandedValueId] = useState<string | null>(null);
  const [confirmDelete, setConfirmDelete] = useState(false);

  useEffect(() => {
    setTitleDraft(pivot.name);
    setConfirmDelete(false);
  }, [pivot.id, pivot.name]);

  const result = useMemo(() => computePivotTable(pivot, workbook), [pivot, workbook]);
  const hasMissingSet = useMemo(() => new Set(result.missingFields), [result.missingFields]);
  const bounds = getPivotBounds(pivot);
  const boundsLabel = `${ownerSheet.name}!${formatRangeA1(bounds)}`;

  const availableFields = useMemo(() => {
    const q = fieldSearch.trim().toLowerCase();
    if (!q) return result.source.fields;
    return result.source.fields.filter((f) => f.toLowerCase().includes(q));
  }, [result.source.fields, fieldSearch]);

  const moveItem = <T,>(arr: T[], idx: number, dir: -1 | 1): T[] => {
    const nextIdx = idx + dir;
    if (nextIdx < 0 || nextIdx >= arr.length) return arr;
    const copy = [...arr];
    const [item] = copy.splice(idx, 1);
    copy.splice(nextIdx, 0, item);
    return copy;
  };

  const commitTitle = () => {
    setEditingTitle(false);
    const trimmed = titleDraft.trim();
    if (trimmed && trimmed !== pivot.name) {
      onUpdatePivot(pivot.id, (prev) => ({ ...prev, name: trimmed }));
    } else {
      setTitleDraft(pivot.name);
    }
  };

  const guessDefaultAgg = (field: string): PivotAggFn => {
    const idx = result.source.fieldIndexByName.get(field);
    if (idx === undefined) return 'counta';
    let numericCount = 0;
    let nonEmptyCount = 0;
    const sampleMax = Math.min(result.source.rows.length, 40);
    for (let i = 0; i < sampleMax; i++) {
      const cell = result.source.rows[i][idx];
      if (!cell.isEmpty) {
        nonEmptyCount++;
        if (cell.num !== null) numericCount++;
      }
    }
    if (nonEmptyCount > 0 && numericCount / nonEmptyCount >= 0.6) return 'sum';
    return 'counta';
  };

  const addRowField = (field: string) => {
    onUpdatePivot(pivot.id, (prev) => {
      if (prev.rows.some((r) => r.toLowerCase() === field.toLowerCase())) return prev;
      return {
        ...prev,
        rows: [...prev.rows, field],
        columns: prev.columns.filter((c) => c.toLowerCase() !== field.toLowerCase()),
      };
    });
  };

  const addColField = (field: string) => {
    onUpdatePivot(pivot.id, (prev) => {
      if (prev.columns.some((c) => c.toLowerCase() === field.toLowerCase())) return prev;
      return {
        ...prev,
        columns: [...prev.columns, field],
        rows: prev.rows.filter((r) => r.toLowerCase() !== field.toLowerCase()),
      };
    });
  };

  const addFilterField = (field: string) => {
    onUpdatePivot(pivot.id, (prev) => {
      if (prev.filters.some((f) => f.field.toLowerCase() === field.toLowerCase())) return prev;
      return {
        ...prev,
        filters: [...prev.filters, { field, allowedValues: null }],
      };
    });
  };

  const addValueField = (field: string) => {
    const vf: PivotValueField = {
      id: createPivotValueId(),
      field,
      agg: guessDefaultAgg(field),
      showAs: 'value',
      numFormat: 'auto',
    };
    onUpdatePivot(pivot.id, (prev) => ({
      ...prev,
      values: [...prev.values, vf],
    }));
  };

  const updateValueField = (id: string, patch: Partial<PivotValueField>) => {
    onUpdatePivot(pivot.id, (prev) => ({
      ...prev,
      values: prev.values.map((v) => (v.id === id ? { ...v, ...patch } : v)),
    }));
  };

  const removeMissingField = (field: string) => {
    onUpdatePivot(pivot.id, (prev) => ({
      ...prev,
      rows: prev.rows.filter((r) => r !== field),
      columns: prev.columns.filter((c) => c !== field),
      filters: prev.filters.filter((f) => f.field !== field),
      values: prev.values.filter((v) => v.field !== field),
    }));
  };

  return (
    <aside className="w-80 max-w-[92vw] shrink-0 border-l border-slate-200 bg-white flex flex-col min-h-0 overflow-hidden z-30 shadow-xl md:shadow-none absolute inset-y-0 right-0 md:static">
      {/* Header */}
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-3.5 py-2.5 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <SlidersHorizontal className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          {editingTitle ? (
            <input
              type="text"
              value={titleDraft}
              onChange={(e) => setTitleDraft(e.target.value)}
              onBlur={commitTitle}
              onKeyDown={(e) => {
                if (e.key === 'Enter') commitTitle();
                if (e.key === 'Escape') {
                  setTitleDraft(pivot.name);
                  setEditingTitle(false);
                }
              }}
              className="rounded border border-[#0D6E52] bg-white px-1.5 py-0.5 text-xs font-semibold text-slate-900 focus:outline-none w-44"
              autoFocus
            />
          ) : (
            <button
              type="button"
              onClick={() => setEditingTitle(true)}
              className="truncate text-xs font-semibold text-slate-900 hover:text-[#0D6E52] cursor-pointer"
              title="Click to rename pivot table"
            >
              {pivot.name}
            </button>
          )}
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer shrink-0"
          title="Close Pivot Editor"
          aria-label="Close Pivot Editor"
        >
          <X className="h-4 w-4" />
        </button>
      </div>

      {/* Quick Actions */}
      <div className="flex items-center gap-1.5 border-b border-slate-200 bg-slate-50 px-3 py-2 shrink-0">
        {!isDashboardInline && onChartPivot ? (
          <button
            type="button"
            onClick={() => onChartPivot(pivot)}
            disabled={!result.hasAnyConfig || result.source.isMissing}
            className="inline-flex flex-1 items-center justify-center gap-1 rounded-md bg-[#0D6E52] px-2 py-1.5 text-[11px] font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
            title="Create a chart directly from this pivot table's cells"
          >
            <BarChart3 className="h-3 w-3" />
            Chart pivot
          </button>
        ) : (
          <button
            type="button"
            onClick={() => onExportCsv(result, pivot.name)}
            disabled={!result.hasAnyConfig || result.source.isMissing}
            className="inline-flex flex-1 items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 cursor-pointer"
            title="Export CSV"
          >
            <Download className="h-3.5 w-3.5" />
            Export CSV
          </button>
        )}
        {!isDashboardInline && (
          <button
            type="button"
            onClick={() => onExportCsv(result, pivot.name)}
            disabled={!result.hasAnyConfig || result.source.isMissing}
            className="inline-flex items-center justify-center rounded-md border border-slate-200 bg-white px-2 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 cursor-pointer"
            title="Export CSV"
            aria-label="Export CSV"
          >
            <Download className="h-3.5 w-3.5" />
          </button>
        )}
        {confirmDelete ? (
          <div className="inline-flex items-center gap-1 rounded-md border border-red-200 bg-red-50 px-2 py-1 text-[10px]">
            <button
              type="button"
              onClick={() => onDeletePivot(pivot.id)}
              className="font-semibold text-red-700 hover:underline cursor-pointer"
            >
              {isDashboardInline ? 'Remove' : 'Delete'}
            </button>
            <button
              type="button"
              onClick={() => setConfirmDelete(false)}
              className="text-slate-500 hover:text-slate-800 cursor-pointer"
            >
              Cancel
            </button>
          </div>
        ) : (
          <button
            type="button"
            onClick={() => setConfirmDelete(true)}
            className="inline-flex items-center justify-center rounded-md border border-slate-200 bg-white px-2 py-1.5 text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-600 cursor-pointer"
            title={
              isDashboardInline
                ? 'Remove pivot table from dashboard'
                : 'Delete pivot table and clear its cells'
            }
            aria-label={isDashboardInline ? 'Remove pivot table' : 'Delete pivot table'}
          >
            <Trash2 className="h-3.5 w-3.5" />
          </button>
        )}
      </div>

      {/* Scrollable Builder Content */}
      <div className="flex-1 min-h-0 overflow-y-auto p-3 space-y-4">
        {/* Source & Destination cards */}
        <div className="space-y-2">
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-2.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
                Data source
              </span>
              <div className="flex items-center gap-2">
                {!result.source.isMissing && (
                  <button
                    type="button"
                    onClick={() => onGoToSource(pivot)}
                    className="inline-flex items-center gap-0.5 text-[10px] font-medium text-slate-500 hover:text-[#0D6E52] cursor-pointer"
                    title="Jump to source"
                  >
                    <ExternalLink className="h-2.5 w-2.5" />
                    View
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => onOpenChangeSource(pivot)}
                  className="text-[11px] font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                >
                  Change
                </button>
              </div>
            </div>
            <div className="mt-1 flex items-center gap-1.5 text-xs font-medium text-slate-800 truncate">
              {result.source.isTable ? (
                <Table2 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
              ) : (
                <Database className="h-3.5 w-3.5 text-slate-500 shrink-0" />
              )}
              <span className="truncate">{result.source.label}</span>
            </div>
            {result.source.isMissing ? (
              <div className="mt-1 text-[10px] text-red-600 font-medium">
                {result.source.missingReason}
              </div>
            ) : (
              <div className="mt-0.5 text-[10px] text-slate-500">
                {result.filteredRowCount}
                {result.filteredRowCount !== result.source.totalRowCount
                  ? ` / ${result.source.totalRowCount}`
                  : ''}{' '}
                rows · {result.source.fields.length} cols
                {result.source.isTable && ' · auto-tracks new rows & cols'}
              </div>
            )}
          </div>

          {!isDashboardInline && onSelectBounds && onOpenMove && (
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-2 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => onSelectBounds(pivot)}
                className="flex items-center gap-1.5 min-w-0 text-left cursor-pointer group"
                title="Click to select pivot range on sheet"
              >
                <MapPin className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                <span className="text-[11px] font-mono text-slate-700 truncate group-hover:text-[#0D6E52]">
                  {boundsLabel}
                </span>
              </button>
              <button
                type="button"
                onClick={() => onOpenMove(pivot, ownerSheet.id)}
                className="text-[11px] font-semibold text-[#0D6E52] hover:underline shrink-0 cursor-pointer"
              >
                Move
              </button>
            </div>
          )}
        </div>

        {/* Missing fields warning */}
        {!result.source.isMissing && result.missingFields.length > 0 && (
          <div className="rounded-lg border border-amber-200 bg-amber-50 p-2.5 space-y-1.5 text-[11px] text-amber-800">
            <div className="flex items-center gap-1.5 font-semibold">
              <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
              Fields missing in source
            </div>
            <div className="flex flex-wrap gap-1">
              {result.missingFields.map((mf) => (
                <span
                  key={mf}
                  className="inline-flex items-center gap-1 rounded bg-white border border-amber-300 px-1.5 py-0.5 text-[10px]"
                >
                  {mf}
                  <button
                    type="button"
                    onClick={() => removeMissingField(mf)}
                    className="hover:text-red-600 cursor-pointer"
                  >
                    <X className="h-2.5 w-2.5" />
                  </button>
                </span>
              ))}
            </div>
          </div>
        )}

        {/* Available Fields */}
        <div>
          <div className="flex items-center justify-between mb-1.5">
            <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
              Fields ({result.source.fields.length})
            </span>
          </div>
          {result.source.fields.length > 6 && (
            <div className="relative mb-1.5">
              <Search className="h-3 w-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={fieldSearch}
                onChange={(e) => setFieldSearch(e.target.value)}
                placeholder="Filter fields..."
                className="w-full rounded-md border border-slate-200 bg-white pl-7 pr-2 py-1 text-[11px] text-slate-800 focus:border-[#0D6E52] focus:outline-none"
              />
            </div>
          )}
          <div className="space-y-1 max-h-44 overflow-y-auto pr-0.5">
            {availableFields.length === 0 ? (
              <div className="rounded-md border border-dashed border-slate-200 px-2.5 py-2.5 text-center text-[11px] text-slate-400">
                {result.source.isMissing ? 'Pick a valid source' : 'No matching fields'}
              </div>
            ) : (
              availableFields.map((field) => {
                const inR = pivot.rows.some((r) => r.toLowerCase() === field.toLowerCase());
                const inC = pivot.columns.some((c) => c.toLowerCase() === field.toLowerCase());
                const inF = pivot.filters.some((f) => f.field.toLowerCase() === field.toLowerCase());
                const inV = pivot.values.some((v) => v.field.toLowerCase() === field.toLowerCase());
                return (
                  <div
                    key={field}
                    className="flex items-center justify-between gap-1 rounded-md border border-slate-200 bg-white px-2 py-1"
                  >
                    <span className="truncate text-xs font-medium text-slate-800" title={field}>
                      {field}
                    </span>
                    <div className="flex items-center gap-0.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => addRowField(field)}
                        className={`rounded px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                          inR
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'bg-slate-100 text-slate-600 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                        }`}
                        title="Add to Rows"
                      >
                        R
                      </button>
                      <button
                        type="button"
                        onClick={() => addColField(field)}
                        className={`rounded px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                          inC
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'bg-slate-100 text-slate-600 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                        }`}
                        title="Add to Columns"
                      >
                        C
                      </button>
                      <button
                        type="button"
                        onClick={() => addFilterField(field)}
                        className={`rounded px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                          inF
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'bg-slate-100 text-slate-600 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                        }`}
                        title="Add to Filters"
                      >
                        F
                      </button>
                      <button
                        type="button"
                        onClick={() => addValueField(field)}
                        className={`rounded px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                          inV
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'bg-slate-100 text-slate-600 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                        }`}
                        title="Add to Values"
                      >
                        V
                      </button>
                    </div>
                  </div>
                );
              })
            )}
          </div>
          <p className="mt-1 text-[10px] text-slate-400">
            <span className="font-semibold">R</span> Row ·{' '}
            <span className="font-semibold">C</span> Col ·{' '}
            <span className="font-semibold">F</span> Filter ·{' '}
            <span className="font-semibold">V</span> Value
          </p>
        </div>

        {/* Rows */}
        <div className="space-y-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
              Rows ({pivot.rows.length})
            </span>
            {pivot.rows.length > 0 && (
              <select
                value={pivot.sortRows ?? 'asc'}
                onChange={(e) =>
                  onUpdatePivot(pivot.id, (prev) => ({
                    ...prev,
                    sortRows: e.target.value as PivotRowSort,
                  }))
                }
                className="rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[10px] text-slate-600 focus:outline-none"
              >
                <option value="asc">Sort A–Z</option>
                <option value="desc">Sort Z–A</option>
                <option value="value_desc">Value high–low</option>
                <option value="value_asc">Value low–high</option>
              </select>
            )}
          </div>
          {pivot.rows.length === 0 ? (
            <div className="rounded-md border border-dashed border-slate-200 px-2.5 py-1.5 text-[11px] text-slate-400">
              Click <span className="font-semibold">R</span> to add row groups
            </div>
          ) : (
            <div className="space-y-1">
              {pivot.rows.map((rf, idx) => (
                <div
                  key={rf}
                  className={`flex items-center justify-between gap-1 rounded-md border px-2 py-1 text-xs ${
                    hasMissingSet.has(rf)
                      ? 'border-amber-300 bg-amber-50 text-amber-800'
                      : 'border-slate-200 bg-slate-50 text-slate-800'
                  }`}
                >
                  <span className="truncate font-medium">{rf}</span>
                  <div className="flex items-center gap-0.5 shrink-0">
                    <button
                      type="button"
                      disabled={idx === 0}
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          rows: moveItem(prev.rows, idx, -1),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                    >
                      <ArrowUp className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      disabled={idx === pivot.rows.length - 1}
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          rows: moveItem(prev.rows, idx, 1),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                    >
                      <ArrowDown className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          rows: prev.rows.filter((_, i) => i !== idx),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-red-600 cursor-pointer"
                    >
                      <X className="h-3 w-3" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Columns */}
        <div className="space-y-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500">
              Columns ({pivot.columns.length})
            </span>
            {pivot.columns.length > 0 && (
              <select
                value={pivot.sortCols ?? 'asc'}
                onChange={(e) =>
                  onUpdatePivot(pivot.id, (prev) => ({
                    ...prev,
                    sortCols: e.target.value as PivotColSort,
                  }))
                }
                className="rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[10px] text-slate-600 focus:outline-none"
              >
                <option value="asc">Sort A–Z</option>
                <option value="desc">Sort Z–A</option>
              </select>
            )}
          </div>
          {pivot.columns.length === 0 ? (
            <div className="rounded-md border border-dashed border-slate-200 px-2.5 py-1.5 text-[11px] text-slate-400">
              Click <span className="font-semibold">C</span> to add column groups
            </div>
          ) : (
            <div className="space-y-1">
              {pivot.columns.map((cf, idx) => (
                <div
                  key={cf}
                  className={`flex items-center justify-between gap-1 rounded-md border px-2 py-1 text-xs ${
                    hasMissingSet.has(cf)
                      ? 'border-amber-300 bg-amber-50 text-amber-800'
                      : 'border-slate-200 bg-slate-50 text-slate-800'
                  }`}
                >
                  <span className="truncate font-medium">{cf}</span>
                  <div className="flex items-center gap-0.5 shrink-0">
                    <button
                      type="button"
                      disabled={idx === 0}
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          columns: moveItem(prev.columns, idx, -1),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                    >
                      <ArrowUp className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      disabled={idx === pivot.columns.length - 1}
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          columns: moveItem(prev.columns, idx, 1),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                    >
                      <ArrowDown className="h-3 w-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onUpdatePivot(pivot.id, (prev) => ({
                          ...prev,
                          columns: prev.columns.filter((_, i) => i !== idx),
                        }))
                      }
                      className="rounded p-0.5 text-slate-400 hover:text-red-600 cursor-pointer"
                    >
                      <X className="h-3 w-3" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Values */}
        <div className="space-y-1.5">
          <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500 block">
            Values ({pivot.values.length})
          </span>
          {pivot.values.length === 0 ? (
            <div className="rounded-md border border-dashed border-slate-200 px-2.5 py-1.5 text-[11px] text-slate-400">
              Click <span className="font-semibold">V</span> to aggregate a field
            </div>
          ) : (
            <div className="space-y-1.5">
              {pivot.values.map((vf, idx) => {
                const isExpanded = expandedValueId === vf.id;
                return (
                  <div
                    key={vf.id}
                    className={`rounded-md border p-2 space-y-1.5 ${
                      hasMissingSet.has(vf.field)
                        ? 'border-amber-300 bg-amber-50'
                        : 'border-slate-200 bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span
                        className="truncate text-xs font-semibold text-slate-800"
                        title={getDefaultValueLabel(vf)}
                      >
                        {vf.field}
                      </span>
                      <div className="flex items-center gap-0.5 shrink-0">
                        <button
                          type="button"
                          disabled={idx === 0}
                          onClick={() =>
                            onUpdatePivot(pivot.id, (prev) => ({
                              ...prev,
                              values: moveItem(prev.values, idx, -1),
                            }))
                          }
                          className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                        >
                          <ArrowUp className="h-3 w-3" />
                        </button>
                        <button
                          type="button"
                          disabled={idx === pivot.values.length - 1}
                          onClick={() =>
                            onUpdatePivot(pivot.id, (prev) => ({
                              ...prev,
                              values: moveItem(prev.values, idx, 1),
                            }))
                          }
                          className="rounded p-0.5 text-slate-400 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                        >
                          <ArrowDown className="h-3 w-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            onUpdatePivot(pivot.id, (prev) => ({
                              ...prev,
                              values: prev.values.filter((v) => v.id !== vf.id),
                            }))
                          }
                          className="rounded p-0.5 text-slate-400 hover:text-red-600 cursor-pointer"
                        >
                          <X className="h-3 w-3" />
                        </button>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <select
                        value={vf.agg}
                        onChange={(e) =>
                          updateValueField(vf.id, { agg: e.target.value as PivotAggFn })
                        }
                        className="flex-1 rounded border border-slate-200 bg-white px-1.5 py-1 text-[11px] font-medium text-slate-700 focus:border-[#0D6E52] focus:outline-none"
                      >
                        {PIVOT_AGG_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </select>
                      <button
                        type="button"
                        onClick={() => setExpandedValueId(isExpanded ? null : vf.id)}
                        className="rounded border border-slate-200 bg-white px-1.5 py-1 text-[10px] font-medium text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                      >
                        {isExpanded ? 'Less' : 'More'}
                      </button>
                    </div>
                    {isExpanded && (
                      <div className="space-y-1.5 pt-1 border-t border-slate-200/80">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[10px] text-slate-500">Show as</span>
                          <select
                            value={vf.showAs ?? 'value'}
                            onChange={(e) =>
                              updateValueField(vf.id, { showAs: e.target.value as PivotShowAs })
                            }
                            className="rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[11px] text-slate-700 focus:outline-none"
                          >
                            {PIVOT_SHOW_AS_OPTIONS.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[10px] text-slate-500">Format</span>
                          <select
                            value={vf.numFormat ?? 'auto'}
                            onChange={(e) =>
                              updateValueField(vf.id, {
                                numFormat: e.target.value as NumberFormatType,
                              })
                            }
                            className="rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[11px] text-slate-700 focus:outline-none"
                          >
                            {PIVOT_FORMAT_OPTIONS.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        </div>
                        <input
                          type="text"
                          value={vf.label ?? ''}
                          onChange={(e) => updateValueField(vf.id, { label: e.target.value })}
                          placeholder="Custom label (optional)"
                          className="w-full rounded border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                        />
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Filters */}
        <div className="space-y-1.5">
          <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500 block">
            Filters ({pivot.filters.length})
          </span>
          {pivot.filters.length === 0 ? (
            <div className="rounded-md border border-dashed border-slate-200 px-2.5 py-1.5 text-[11px] text-slate-400">
              Click <span className="font-semibold">F</span> to filter source values
            </div>
          ) : (
            <div className="space-y-1.5">
              {pivot.filters.map((flt) => (
                <FilterCheckboxDropdown
                  key={flt.field}
                  field={flt.field}
                  options={result.filterOptions[flt.field] ?? []}
                  allowedValues={flt.allowedValues}
                  onChange={(next) =>
                    onUpdatePivot(pivot.id, (prev) => ({
                      ...prev,
                      filters: prev.filters.map((f) =>
                        f.field === flt.field ? { ...f, allowedValues: next } : f,
                      ),
                    }))
                  }
                  onRemove={() =>
                    onUpdatePivot(pivot.id, (prev) => ({
                      ...prev,
                      filters: prev.filters.filter((f) => f.field !== flt.field),
                    }))
                  }
                />
              ))}
            </div>
          )}
        </div>

        {/* Totals */}
        <div className="space-y-2 border-t border-slate-200 pt-3">
          <span className="text-[10px] font-bold uppercase tracking-wider text-slate-500 block">
            Totals
          </span>
          <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={pivot.showRowTotals}
              onChange={(e) =>
                onUpdatePivot(pivot.id, (prev) => ({
                  ...prev,
                  showRowTotals: e.target.checked,
                }))
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
            />
            Grand total column
          </label>
          <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={pivot.showColTotals}
              onChange={(e) =>
                onUpdatePivot(pivot.id, (prev) => ({
                  ...prev,
                  showColTotals: e.target.checked,
                }))
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
            />
            Grand total row
          </label>
        </div>
      </div>
    </aside>
  );
};
