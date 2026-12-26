import {
  Check,
  Crosshair,
  ExternalLink,
  Pencil,
  Plus,
  Search,
  Tag,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { cellKey, formatDisplayValue, parseCellRef } from '../spreadsheet/formulaEngine';
import {
  formatNamedRangeTarget,
  normalizeRangeBounds,
  renameNamedRangeInFormula,
  validateNamedRangeName,
} from '../spreadsheet/namedRangeUtils';
import type { NamedRangeDraftSnapshot } from '../spreadsheet/rangePicker';
import { formatRangeA1, parseA1RangeInput } from '../spreadsheet/tableUtils';
import type { EvalValue, NamedRange, NormalizedRange, WorkbookData } from '../spreadsheet/types';

interface NameManagerModalProps {
  open: boolean;
  workbook: WorkbookData;
  activeSheetId: string;
  selectionRange: NormalizedRange;
  evalCache?: Map<string, Record<string, EvalValue>>;
  /** Optional initial create form seed (e.g. from right-click "Define named range…") */
  initialCreateSeed?: {
    sheetId: string;
    range: NormalizedRange;
    suggestedName?: string;
  } | null;
  /** Draft restored when returning from cross-sheet visual range picker */
  restoredDraft?: NamedRangeDraftSnapshot | null;
  onStartRangePick: (snapshot: NamedRangeDraftSnapshot, initialRange: NormalizedRange) => void;
  onCreate: (payload: {
    name: string;
    sheetId: string;
    range: NormalizedRange;
    comment?: string;
  }) => void;
  onUpdate: (payload: {
    id: string;
    name: string;
    sheetId: string;
    range: NormalizedRange;
    comment?: string;
  }) => void;
  onDelete: (id: string) => void;
  onJumpToRange: (nr: NamedRange) => void;
  onClose: () => void;
}

interface FormState {
  mode: 'create' | 'edit';
  editingId: string | null;
  name: string;
  sheetId: string;
  rangeText: string;
  comment: string;
}

function getAllTableNames(workbook: WorkbookData): string[] {
  const out: string[] = [];
  for (const s of workbook.sheets) {
    for (const t of s.tables ?? []) {
      out.push(t.name);
    }
  }
  return out;
}

function formatCellCount(range: NormalizedRange): string {
  const n = normalizeRangeBounds(range);
  const rows = n.maxRow - n.minRow + 1;
  const cols = n.maxCol - n.minCol + 1;
  const total = rows * cols;
  if (total === 1) return '1 cell';
  return `${rows}×${cols} (${total.toLocaleString()} cells)`;
}

function getPreviewSnippet(
  workbook: WorkbookData,
  sheetId: string,
  range: NormalizedRange,
  evalCache?: Map<string, Record<string, EvalValue>>,
): string {
  const sheet = workbook.sheets.find((s) => s.id === sheetId);
  if (!sheet) return 'Missing sheet';
  const n = normalizeRangeBounds(range);
  const rows = n.maxRow - n.minRow + 1;
  const cols = n.maxCol - n.minCol + 1;
  const total = rows * cols;
  const values = evalCache?.get(sheetId);
  const parts: string[] = [];
  let count = 0;

  if (total > 400) {
    // Large range: scan sparse populated cell keys instead of iterating every empty coordinate
    const candidates: Array<{ row: number; col: number; key: string }> = [];
    for (const k of Object.keys(sheet.cells)) {
      const ref = parseCellRef(k);
      if (
        ref &&
        ref.row >= n.minRow &&
        ref.row <= n.maxRow &&
        ref.col >= n.minCol &&
        ref.col <= n.maxCol
      ) {
        candidates.push({ row: ref.row, col: ref.col, key: k });
      }
    }
    candidates.sort((a, b) => a.row - b.row || a.col - b.col);
    for (const item of candidates) {
      if (count >= 3) break;
      const val = values ? values[item.key] : sheet.cells[item.key]?.raw;
      if (val !== undefined && val !== null && val !== '') {
        const formatted =
          typeof val === 'string' && !values ? val : formatDisplayValue(val as EvalValue);
        if (formatted) {
          parts.push(formatted.length > 18 ? `${formatted.slice(0, 17)}…` : formatted);
          count++;
        }
      }
    }
  } else {
    for (let r = n.minRow; r <= n.maxRow && count < 3; r++) {
      for (let c = n.minCol; c <= n.maxCol && count < 3; c++) {
        const k = cellKey(r, c);
        const val = values ? values[k] : sheet.cells[k]?.raw;
        if (val !== undefined && val !== null && val !== '') {
          const formatted =
            typeof val === 'string' && !values ? val : formatDisplayValue(val as EvalValue);
          if (formatted) {
            parts.push(formatted.length > 18 ? `${formatted.slice(0, 17)}…` : formatted);
            count++;
          }
        }
      }
    }
  }
  if (parts.length === 0) return 'Empty';
  return total > count ? `${parts.join(', ')}…` : parts.join(', ');
}

function countFormulaUsages(workbook: WorkbookData, name: string): number {
  const probe = `${name}__nr_probe__`;
  let hits = 0;
  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.raw || !cell.raw.startsWith('=')) continue;
      if (renameNamedRangeInFormula(cell.raw, name, probe) !== cell.raw) {
        hits++;
      }
    }
    for (const t of sheet.tables ?? []) {
      if (!t.calculatedFields) continue;
      for (const cf of Object.values(t.calculatedFields)) {
        if (cf?.formula && renameNamedRangeInFormula(cf.formula, name, probe) !== cf.formula) {
          hits++;
        }
      }
    }
  }
  return hits;
}

export const NameManagerModal: React.FC<NameManagerModalProps> = ({
  open,
  workbook,
  activeSheetId,
  selectionRange,
  evalCache,
  initialCreateSeed = null,
  restoredDraft = null,
  onStartRangePick,
  onCreate,
  onUpdate,
  onDelete,
  onJumpToRange,
  onClose,
}) => {
  const [search, setSearch] = useState('');
  const [form, setForm] = useState<FormState | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);

  const dataSheets = useMemo(
    () => workbook.sheets.filter((s) => !s.dashboard),
    [workbook.sheets],
  );
  const fallbackSheetId = useMemo(
    () =>
      dataSheets.find((s) => s.id === activeSheetId)?.id ??
      dataSheets[0]?.id ??
      workbook.sheets[0]?.id ??
      '',
    [dataSheets, activeSheetId, workbook.sheets],
  );
  const namedRanges = workbook.namedRanges ?? [];
  const allTableNames = useMemo(() => getAllTableNames(workbook), [workbook]);

  // Reset/seed form on open or restored range pick
  useEffect(() => {
    if (!open) return;
    setConfirmDeleteId(null);
    if (restoredDraft) {
      setForm({
        mode: restoredDraft.mode,
        editingId: restoredDraft.editingId,
        name: restoredDraft.name,
        sheetId: restoredDraft.sheetId || fallbackSheetId,
        rangeText: restoredDraft.rangeText,
        comment: restoredDraft.comment,
      });
      return;
    }
    if (initialCreateSeed) {
      setForm({
        mode: 'create',
        editingId: null,
        name: initialCreateSeed.suggestedName ?? '',
        sheetId: initialCreateSeed.sheetId || fallbackSheetId,
        rangeText: formatRangeA1(normalizeRangeBounds(initialCreateSeed.range)),
        comment: '',
      });
      return;
    }
    setForm(null);
  }, [open, restoredDraft, initialCreateSeed, fallbackSheetId]);

  useEffect(() => {
    if (open && form) {
      const t = window.setTimeout(() => nameInputRef.current?.focus(), 20);
      return () => window.clearTimeout(t);
    }
    return undefined;
  }, [open, form?.mode, form?.editingId]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        if (confirmDeleteId) {
          setConfirmDeleteId(null);
        } else if (form && !initialCreateSeed) {
          setForm(null);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, confirmDeleteId, form, initialCreateSeed, onClose]);

  const filteredRanges = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return namedRanges;
    return namedRanges.filter((nr) => {
      const target = formatNamedRangeTarget(nr, workbook).toLowerCase();
      return (
        nr.name.toLowerCase().includes(q) ||
        target.includes(q) ||
        (nr.comment?.toLowerCase().includes(q) ?? false)
      );
    });
  }, [namedRanges, search, workbook]);

  const formValidation = useMemo(() => {
    if (!form) return { nameError: null, rangeError: null, parsedRange: null as NormalizedRange | null };
    const nameError = validateNamedRangeName(
      form.name,
      namedRanges,
      form.mode === 'edit' ? form.editingId : null,
      allTableNames,
    );
    const trimmedRange = form.rangeText.trim();
    const parsedRange = trimmedRange ? parseA1RangeInput(trimmedRange) : null;
    const targetSheet = workbook.sheets.find((s) => s.id === form.sheetId);
    let rangeError: string | null = null;
    if (!targetSheet) {
      rangeError = 'Select a valid worksheet.';
    } else if (!parsedRange) {
      rangeError = 'Enter a valid range like A1:B10 or C5.';
    }
    return {
      nameError,
      rangeError,
      parsedRange: parsedRange ? normalizeRangeBounds(parsedRange) : null,
    };
  }, [form, namedRanges, allTableNames, workbook.sheets]);

  const previewById = useMemo(() => {
    const map = new Map<string, string>();
    if (!open) return map;
    for (const nr of namedRanges) {
      map.set(nr.id, getPreviewSnippet(workbook, nr.sheetId, nr.range, evalCache));
    }
    return map;
  }, [open, namedRanges, workbook, evalCache]);

  const formPreviewSnippet = useMemo(() => {
    if (!open || !form || !formValidation.parsedRange) return '';
    return getPreviewSnippet(workbook, form.sheetId, formValidation.parsedRange, evalCache);
  }, [open, form?.sheetId, formValidation.parsedRange, workbook, evalCache]);

  const editingOriginal = useMemo(
    () =>
      form?.mode === 'edit' && form.editingId
        ? namedRanges.find((nr) => nr.id === form.editingId) ?? null
        : null,
    [form?.mode, form?.editingId, namedRanges],
  );
  const isRenaming = Boolean(
    editingOriginal &&
      form &&
      form.name.trim() &&
      form.name.trim() !== editingOriginal.name,
  );
  const renameUsageCount = useMemo(
    () =>
      open && editingOriginal && isRenaming
        ? countFormulaUsages(workbook, editingOriginal.name)
        : 0,
    [open, workbook, editingOriginal, isRenaming],
  );

  if (!open) return null;

  const openCreateForm = () => {
    setConfirmDeleteId(null);
    setForm({
      mode: 'create',
      editingId: null,
      name: '',
      sheetId: fallbackSheetId,
      rangeText: formatRangeA1(normalizeRangeBounds(selectionRange)),
      comment: '',
    });
  };

  const openEditForm = (nr: NamedRange) => {
    setConfirmDeleteId(null);
    setForm({
      mode: 'edit',
      editingId: nr.id,
      name: nr.name,
      sheetId: nr.sheetId,
      rangeText: formatRangeA1(normalizeRangeBounds(nr.range)),
      comment: nr.comment ?? '',
    });
  };

  const handleSubmitForm = (e: React.FormEvent) => {
    e.preventDefault();
    if (!form || formValidation.nameError || formValidation.rangeError || !formValidation.parsedRange) {
      return;
    }
    const cleanName = form.name.trim();
    const cleanComment = form.comment.trim() || undefined;
    if (form.mode === 'create') {
      onCreate({
        name: cleanName,
        sheetId: form.sheetId,
        range: formValidation.parsedRange,
        comment: cleanComment,
      });
    } else if (form.editingId) {
      onUpdate({
        id: form.editingId,
        name: cleanName,
        sheetId: form.sheetId,
        range: formValidation.parsedRange,
        comment: cleanComment,
      });
    }
    setForm(null);
  };

  const handlePickOnSheet = () => {
    if (!form) return;
    const seedRange =
      parseA1RangeInput(form.rangeText.trim()) ?? normalizeRangeBounds(selectionRange);
    onStartRangePick(
      {
        mode: form.mode,
        editingId: form.editingId,
        name: form.name,
        sheetId: form.sheetId || fallbackSheetId,
        rangeText: form.rangeText,
        comment: form.comment,
      },
      normalizeRangeBounds(seedRange),
    );
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-labelledby="name-manager-title"
    >
      <div className="flex max-h-[85vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5">
          <div className="flex min-w-0 items-center gap-2.5">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <Tag className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2">
                <h2
                  id="name-manager-title"
                  className="text-sm font-semibold text-slate-900 truncate"
                >
                  Name Manager
                </h2>
                <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] font-medium text-slate-600 tabular-nums">
                  {namedRanges.length}
                </span>
              </div>
              <p className="text-xs text-slate-500 truncate">
                Create, rename, and manage workbook-wide cell references for formulas
              </p>
            </div>
          </div>
          <div className="flex shrink-0 items-center gap-1.5">
            {!form && (
              <button
                type="button"
                onClick={openCreateForm}
                className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3 text-xs font-medium text-white shadow-xs transition-colors hover:bg-[#0A5A42] whitespace-nowrap cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>New name</span>
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="inline-flex h-8 w-8 items-center justify-center rounded-lg text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
              aria-label="Close Name Manager"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Inline Create / Edit Panel */}
        {form && (
          <form
            onSubmit={handleSubmitForm}
            className="border-b border-slate-200 bg-slate-50/80 px-5 py-4"
          >
            <div className="mb-3 flex items-center justify-between">
              <span className="text-xs font-semibold text-slate-800">
                {form.mode === 'create' ? 'New named range' : `Edit “${editingOriginal?.name ?? ''}”`}
              </span>
              {formValidation.parsedRange && (
                <span className="text-[11px] text-slate-500 font-mono tabular-nums">
                  {formatCellCount(formValidation.parsedRange)} · {formPreviewSnippet}
                </span>
              )}
            </div>

            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label
                  htmlFor="nr-name-input"
                  className="mb-1 block text-[11px] font-medium text-slate-600"
                >
                  Name
                </label>
                <input
                  ref={nameInputRef}
                  id="nr-name-input"
                  type="text"
                  value={form.name}
                  onChange={(e) => setForm({ ...form, name: e.target.value })}
                  placeholder="e.g. TaxRate or Q1_Revenue"
                  className={`h-9 w-full rounded-lg border bg-white px-3 font-mono text-xs text-slate-900 outline-none transition-colors ${
                    form.name && formValidation.nameError
                      ? 'border-rose-300 focus:border-rose-500 focus:ring-2 focus:ring-rose-100'
                      : 'border-slate-200 focus:border-[#0D6E52] focus:ring-2 focus:ring-emerald-100'
                  }`}
                />
                {form.name && formValidation.nameError ? (
                  <p className="mt-1 text-[11px] text-rose-600">{formValidation.nameError}</p>
                ) : isRenaming && renameUsageCount > 0 ? (
                  <p className="mt-1 text-[11px] text-[#0D6E52]">
                    Will update {renameUsageCount}{' '}
                    {renameUsageCount === 1 ? 'formula' : 'formulas'} across the workbook
                  </p>
                ) : null}
              </div>

              <div>
                <label
                  htmlFor="nr-sheet-select"
                  className="mb-1 block text-[11px] font-medium text-slate-600"
                >
                  Worksheet
                </label>
                <select
                  id="nr-sheet-select"
                  value={form.sheetId}
                  onChange={(e) => setForm({ ...form, sheetId: e.target.value })}
                  className="h-9 w-full rounded-lg border border-slate-200 bg-white px-2.5 text-xs text-slate-900 outline-none transition-colors focus:border-[#0D6E52] focus:ring-2 focus:ring-emerald-100"
                >
                  {!dataSheets.some((s) => s.id === form.sheetId) && (
                    <option value={form.sheetId} disabled>
                      Missing sheet (select another)
                    </option>
                  )}
                  {dataSheets.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.name}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label
                  htmlFor="nr-range-input"
                  className="mb-1 block text-[11px] font-medium text-slate-600"
                >
                  Refers to (range or cell)
                </label>
                <div className="flex items-center gap-1.5">
                  <input
                    id="nr-range-input"
                    type="text"
                    value={form.rangeText}
                    onChange={(e) => setForm({ ...form, rangeText: e.target.value })}
                    placeholder="e.g. B2:B20"
                    className={`h-9 min-w-0 flex-1 rounded-lg border bg-white px-3 font-mono text-xs text-slate-900 outline-none transition-colors ${
                      form.rangeText && formValidation.rangeError
                        ? 'border-rose-300 focus:border-rose-500 focus:ring-2 focus:ring-rose-100'
                        : 'border-slate-200 focus:border-[#0D6E52] focus:ring-2 focus:ring-emerald-100'
                    }`}
                  />
                  <button
                    type="button"
                    onClick={handlePickOnSheet}
                    className="inline-flex h-9 shrink-0 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 transition-colors hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#065F46] whitespace-nowrap cursor-pointer"
                    title="Select cells directly on any worksheet"
                  >
                    <Crosshair className="h-3.5 w-3.5" />
                    <span>Pick</span>
                  </button>
                </div>
                {form.rangeText && formValidation.rangeError && (
                  <p className="mt-1 text-[11px] text-rose-600">{formValidation.rangeError}</p>
                )}
              </div>

              <div>
                <label
                  htmlFor="nr-comment-input"
                  className="mb-1 block text-[11px] font-medium text-slate-600"
                >
                  Note <span className="font-normal text-slate-400">(optional)</span>
                </label>
                <input
                  id="nr-comment-input"
                  type="text"
                  value={form.comment}
                  onChange={(e) => setForm({ ...form, comment: e.target.value })}
                  placeholder="Describe what this range holds"
                  maxLength={200}
                  className="h-9 w-full rounded-lg border border-slate-200 bg-white px-3 text-xs text-slate-900 outline-none transition-colors focus:border-[#0D6E52] focus:ring-2 focus:ring-emerald-100"
                />
              </div>
            </div>

            <div className="mt-3.5 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setForm(null)}
                className="inline-flex h-8 items-center rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={Boolean(formValidation.nameError || formValidation.rangeError)}
                className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 text-xs font-medium text-white shadow-xs transition-colors hover:bg-[#0A5A42] disabled:cursor-not-allowed disabled:opacity-45 cursor-pointer"
              >
                <Check className="h-3.5 w-3.5" />
                <span>{form.mode === 'create' ? 'Save name' : 'Save changes'}</span>
              </button>
            </div>
          </form>
        )}

        {/* Search bar when list grows */}
        {namedRanges.length > 4 && (
          <div className="border-b border-slate-100 px-5 py-2.5">
            <div className="relative">
              <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Filter named ranges…"
                className="h-8 w-full rounded-lg border border-slate-200 bg-slate-50/70 pl-8 pr-3 text-xs text-slate-800 outline-none transition-colors focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-emerald-100"
              />
            </div>
          </div>
        )}

        {/* List */}
        <div className="min-h-0 flex-1 overflow-y-auto px-5 py-3">
          {namedRanges.length === 0 ? (
            <div className="flex flex-col items-center justify-center py-10 text-center">
              <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-xl bg-slate-100 text-slate-400">
                <Tag className="h-5 w-5" />
              </div>
              <p className="text-sm font-medium text-slate-800">No named ranges yet</p>
              <p className="mt-1 max-w-xs text-xs text-slate-500">
                Name a cell or range (like <span className="font-mono text-slate-700">TaxRate</span>{' '}
                or <span className="font-mono text-slate-700">MonthlySales</span>) to reuse it in
                formulas across every sheet.
              </p>
              {!form && (
                <button
                  type="button"
                  onClick={openCreateForm}
                  className="mt-4 inline-flex h-8 items-center gap-1.5 rounded-lg border border-[#0D6E52]/30 bg-[#ECFDF5] px-3 text-xs font-medium text-[#065F46] transition-colors hover:bg-[#D1FAE5] cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Create from current selection</span>
                </button>
              )}
            </div>
          ) : filteredRanges.length === 0 ? (
            <div className="py-8 text-center text-xs text-slate-500">
              No named ranges match “{search}”.
            </div>
          ) : (
            <div className="divide-y divide-slate-100 rounded-lg border border-slate-200">
              {filteredRanges.map((nr) => {
                const target = formatNamedRangeTarget(nr, workbook);
                const sheetExists = workbook.sheets.some((s) => s.id === nr.sheetId);
                const isEditingThis = form?.mode === 'edit' && form.editingId === nr.id;
                const isConfirmingDelete = confirmDeleteId === nr.id;
                const preview = previewById.get(nr.id) ?? 'Empty';
                return (
                  <div
                    key={nr.id}
                    className={`flex items-center justify-between gap-3 px-3.5 py-2.5 transition-colors ${
                      isEditingThis ? 'bg-[#ECFDF5]/60' : 'hover:bg-slate-50/70'
                    }`}
                  >
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-2">
                        <span className="font-mono text-xs font-semibold text-slate-900 truncate">
                          {nr.name}
                        </span>
                        <span
                          className={`rounded px-1.5 py-0.5 font-mono text-[11px] tabular-nums shrink-0 ${
                            sheetExists
                              ? 'bg-slate-100 text-slate-600'
                              : 'bg-rose-50 text-rose-600'
                          }`}
                        >
                          {target}
                        </span>
                      </div>
                      <div className="mt-0.5 flex items-center gap-2 text-[11px] text-slate-500 min-w-0">
                        <span className="shrink-0 tabular-nums">{formatCellCount(nr.range)}</span>
                        <span aria-hidden="true" className="text-slate-300">
                          ·
                        </span>
                        <span className="truncate font-mono text-slate-500">{preview}</span>
                        {nr.comment && (
                          <>
                            <span aria-hidden="true" className="text-slate-300 shrink-0">
                              ·
                            </span>
                            <span className="truncate italic text-slate-400">{nr.comment}</span>
                          </>
                        )}
                      </div>
                    </div>

                    <div className="flex shrink-0 items-center gap-1">
                      {isConfirmingDelete ? (
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              onDelete(nr.id);
                              setConfirmDeleteId(null);
                              if (isEditingThis) setForm(null);
                            }}
                            className="inline-flex h-7 items-center rounded-md bg-rose-600 px-2 text-[11px] font-medium text-white hover:bg-rose-700 cursor-pointer"
                          >
                            Delete
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(null)}
                            className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                          >
                            Keep
                          </button>
                        </div>
                      ) : (
                        <>
                          {sheetExists && (
                            <button
                              type="button"
                              onClick={() => {
                                onJumpToRange(nr);
                                onClose();
                              }}
                              className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 transition-colors hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                              title={`Jump to ${target}`}
                              aria-label={`Jump to ${nr.name}`}
                            >
                              <ExternalLink className="h-3.5 w-3.5" />
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => openEditForm(nr)}
                            className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 transition-colors hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer"
                            title={`Edit or rename ${nr.name}`}
                            aria-label={`Edit ${nr.name}`}
                          >
                            <Pencil className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(nr.id)}
                            className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 transition-colors hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                            title={`Delete ${nr.name}`}
                            aria-label={`Delete ${nr.name}`}
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between border-t border-slate-100 bg-slate-50/60 px-5 py-2.5 text-[11px] text-slate-500">
          <span>Saved inside this workbook automatically</span>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};
