import {
  Check,
  Crosshair,
  ExternalLink,
  FunctionSquare,
  Pencil,
  Plus,
  Search,
  Tag,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { getFormulaDoc } from '../spreadsheet/formulaDocs';
import {
  cellKey,
  formatDisplayValue,
  parseCellRef,
  validateNamedFunctionBodySyntax,
} from '../spreadsheet/formulaEngine';
import {
  countAllNamedFunctionUsages,
  formatNamedFunctionSignature,
  normalizeFunctionBody,
  validateNamedFunctionName,
  validateNamedFunctionParams,
} from '../spreadsheet/namedFunctionUtils';
import {
  formatNamedRangeTarget,
  normalizeRangeBounds,
  renameNamedRangeInFormula,
  validateNamedRangeName,
} from '../spreadsheet/namedRangeUtils';
import type { NamedRangeDraftSnapshot } from '../spreadsheet/rangePicker';
import { formatRangeA1, parseA1RangeInput } from '../spreadsheet/tableUtils';
import type {
  EvalValue,
  NamedFunction,
  NamedFunctionParam,
  NamedRange,
  NormalizedRange,
  WorkbookData,
} from '../spreadsheet/types';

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
  onCreateFunction: (payload: {
    name: string;
    params: NamedFunctionParam[];
    body: string;
    description?: string;
  }) => void;
  onUpdateFunction: (payload: {
    id: string;
    name: string;
    params: NamedFunctionParam[];
    body: string;
    description?: string;
  }) => void;
  onDeleteFunction: (id: string) => void;
  onClose: () => void;
}

type ManagerTab = 'ranges' | 'functions';

interface FormState {
  mode: 'create' | 'edit';
  editingId: string | null;
  name: string;
  sheetId: string;
  rangeText: string;
  comment: string;
}

interface FunctionFormState {
  mode: 'create' | 'edit';
  editingId: string | null;
  name: string;
  params: NamedFunctionParam[];
  body: string;
  description: string;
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
  onCreateFunction,
  onUpdateFunction,
  onDeleteFunction,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<ManagerTab>('ranges');
  const [search, setSearch] = useState('');
  const [fnSearch, setFnSearch] = useState('');
  const [form, setForm] = useState<FormState | null>(null);
  const [fnForm, setFnForm] = useState<FunctionFormState | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [confirmDeleteFnId, setConfirmDeleteFnId] = useState<string | null>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);
  const fnNameInputRef = useRef<HTMLInputElement>(null);
  const fnBodyRef = useRef<HTMLTextAreaElement>(null);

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
  const namedFunctions = workbook.namedFunctions ?? [];
  const allTableNames = useMemo(() => getAllTableNames(workbook), [workbook]);
  const allNamedRangeNames = useMemo(() => namedRanges.map((nr) => nr.name), [namedRanges]);
  const allNamedFunctionNames = useMemo(
    () => namedFunctions.map((nf) => nf.name),
    [namedFunctions],
  );

  // Reset/seed form on open or restored range pick
  useEffect(() => {
    if (!open) return;
    setConfirmDeleteId(null);
    setConfirmDeleteFnId(null);
    if (restoredDraft) {
      setActiveTab('ranges');
      setFnForm(null);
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
      setActiveTab('ranges');
      setFnForm(null);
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
    setFnForm(null);
  }, [open, restoredDraft, initialCreateSeed, fallbackSheetId]);

  useEffect(() => {
    if (open && activeTab === 'ranges' && form) {
      const t = window.setTimeout(() => nameInputRef.current?.focus(), 20);
      return () => window.clearTimeout(t);
    }
    return undefined;
  }, [open, activeTab, form?.mode, form?.editingId]);

  useEffect(() => {
    if (open && activeTab === 'functions' && fnForm) {
      const t = window.setTimeout(() => fnNameInputRef.current?.focus(), 20);
      return () => window.clearTimeout(t);
    }
    return undefined;
  }, [open, activeTab, fnForm?.mode, fnForm?.editingId]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        if (confirmDeleteId) {
          setConfirmDeleteId(null);
        } else if (confirmDeleteFnId) {
          setConfirmDeleteFnId(null);
        } else if (activeTab === 'ranges' && form && !initialCreateSeed) {
          setForm(null);
        } else if (activeTab === 'functions' && fnForm) {
          setFnForm(null);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, activeTab, confirmDeleteId, confirmDeleteFnId, form, fnForm, initialCreateSeed, onClose]);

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

  const filteredFunctions = useMemo(() => {
    const q = fnSearch.trim().toLowerCase();
    if (!q) return namedFunctions;
    return namedFunctions.filter(
      (nf) =>
        nf.name.toLowerCase().includes(q) ||
        nf.body.toLowerCase().includes(q) ||
        (nf.description?.toLowerCase().includes(q) ?? false) ||
        nf.params.some((p) => p.name.toLowerCase().includes(q)),
    );
  }, [namedFunctions, fnSearch]);

  const formValidation = useMemo(() => {
    if (!form) return { nameError: null, rangeError: null, parsedRange: null as NormalizedRange | null };
    const nameError =
      validateNamedRangeName(
        form.name,
        namedRanges,
        form.mode === 'edit' ? form.editingId : null,
        allTableNames,
      ) ??
      (allNamedFunctionNames.some(
        (fnName) => fnName.toUpperCase() === form.name.trim().toUpperCase(),
      )
        ? `A named function called "${allNamedFunctionNames.find((n) => n.toUpperCase() === form.name.trim().toUpperCase())}" already uses this name.`
        : null);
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
  }, [form, namedRanges, allTableNames, allNamedFunctionNames, workbook.sheets]);

  const fnFormValidation = useMemo(() => {
    if (!fnForm) {
      return {
        nameError: null as string | null,
        paramResult: { error: null as string | null, paramErrors: {} as Record<number, string> },
        bodyError: null as string | null,
      };
    }
    const nameError = validateNamedFunctionName(
      fnForm.name,
      namedFunctions,
      fnForm.mode === 'edit' ? fnForm.editingId : null,
      {
        existingNamedRangeNames: allNamedRangeNames,
        existingTableNames: allTableNames,
        isBuiltinName: (upper) => Boolean(getFormulaDoc(upper)),
      },
    );
    const paramResult = validateNamedFunctionParams(fnForm.params);
    const bodyError = validateNamedFunctionBodySyntax(fnForm.body);
    return { nameError, paramResult, bodyError };
  }, [fnForm, namedFunctions, allNamedRangeNames, allTableNames]);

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

  const editingFnOriginal = useMemo(
    () =>
      fnForm?.mode === 'edit' && fnForm.editingId
        ? namedFunctions.find((nf) => nf.id === fnForm.editingId) ?? null
        : null,
    [fnForm?.mode, fnForm?.editingId, namedFunctions],
  );
  const isRenamingFn = Boolean(
    editingFnOriginal &&
      fnForm &&
      fnForm.name.trim() &&
      fnForm.name.trim() !== editingFnOriginal.name,
  );
  const usageByFnId = useMemo(() => {
    if (!open || activeTab !== 'functions') return new Map<string, number>();
    return countAllNamedFunctionUsages(workbook);
  }, [open, activeTab, workbook]);
  const renameFnUsageCount =
    editingFnOriginal && isRenamingFn ? usageByFnId.get(editingFnOriginal.id) ?? 0 : 0;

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

  const openCreateFunctionForm = () => {
    setConfirmDeleteFnId(null);
    setFnForm({
      mode: 'create',
      editingId: null,
      name: '',
      params: [{ name: 'value', description: '' }],
      body: '',
      description: '',
    });
  };

  const openEditFunctionForm = (nf: NamedFunction) => {
    setConfirmDeleteFnId(null);
    setFnForm({
      mode: 'edit',
      editingId: nf.id,
      name: nf.name,
      params: nf.params.map((p) => ({ ...p })),
      body: nf.body,
      description: nf.description ?? '',
    });
  };

  const handleSubmitFunctionForm = (e: React.FormEvent) => {
    e.preventDefault();
    if (
      !fnForm ||
      fnFormValidation.nameError ||
      fnFormValidation.paramResult.error ||
      fnFormValidation.bodyError
    ) {
      return;
    }
    const cleanName = fnForm.name.trim();
    const cleanParams: NamedFunctionParam[] = fnForm.params.map((p) => ({
      name: p.name.trim(),
      ...(p.optional ? { optional: true } : {}),
      ...(p.description?.trim() ? { description: p.description.trim() } : {}),
    }));
    const cleanBody = normalizeFunctionBody(fnForm.body);
    const cleanDesc = fnForm.description.trim() || undefined;
    if (fnForm.mode === 'create') {
      onCreateFunction({
        name: cleanName,
        params: cleanParams,
        body: cleanBody,
        description: cleanDesc,
      });
    } else if (fnForm.editingId) {
      onUpdateFunction({
        id: fnForm.editingId,
        name: cleanName,
        params: cleanParams,
        body: cleanBody,
        description: cleanDesc,
      });
    }
    setFnForm(null);
  };

  const handleInsertParamIntoBody = (paramName: string) => {
    if (!fnForm || !paramName.trim()) return;
    const el = fnBodyRef.current;
    const insertText = paramName.trim();
    if (!el) {
      setFnForm({ ...fnForm, body: `${fnForm.body}${insertText}` });
      return;
    }
    const start = el.selectionStart ?? fnForm.body.length;
    const end = el.selectionEnd ?? fnForm.body.length;
    const nextBody = fnForm.body.slice(0, start) + insertText + fnForm.body.slice(end);
    setFnForm({ ...fnForm, body: nextBody });
    window.requestAnimationFrame(() => {
      el.focus();
      const pos = start + insertText.length;
      el.setSelectionRange(pos, pos);
    });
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
      <div className="flex max-h-[88vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5">
          <div className="flex min-w-0 items-center gap-2.5">
            <div
              className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
                activeTab === 'functions'
                  ? 'bg-indigo-50 text-indigo-600'
                  : 'bg-[#ECFDF5] text-[#0D6E52]'
              }`}
            >
              {activeTab === 'functions' ? (
                <FunctionSquare className="h-4 w-4" />
              ) : (
                <Tag className="h-4 w-4" />
              )}
            </div>
            <div className="min-w-0">
              <h2
                id="name-manager-title"
                className="text-sm font-semibold text-slate-900 truncate"
              >
                Name Manager
              </h2>
              <p className="text-xs text-slate-500 truncate">
                {activeTab === 'functions'
                  ? 'Create reusable custom formula functions powered by LAMBDA'
                  : 'Create, rename, and manage workbook-wide cell references for formulas'}
              </p>
            </div>
          </div>
          <div className="flex shrink-0 items-center gap-1.5">
            {activeTab === 'ranges' && !form && (
              <button
                type="button"
                onClick={openCreateForm}
                className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3 text-xs font-medium text-white shadow-xs transition-colors hover:bg-[#0A5A42] whitespace-nowrap cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>New name</span>
              </button>
            )}
            {activeTab === 'functions' && !fnForm && (
              <button
                type="button"
                onClick={openCreateFunctionForm}
                className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-indigo-600 px-3 text-xs font-medium text-white shadow-xs transition-colors hover:bg-indigo-700 whitespace-nowrap cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                <span>New function</span>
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

        {/* Distinct Tabs: Named Ranges vs Named Functions */}
        <div
          className="flex items-center gap-1 border-b border-slate-200 bg-slate-50/70 px-5 pt-2"
          role="tablist"
          aria-label="Name manager sections"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'ranges'}
            onClick={() => {
              setActiveTab('ranges');
              setConfirmDeleteFnId(null);
            }}
            className={`inline-flex items-center gap-1.5 rounded-t-lg border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              activeTab === 'ranges'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            <Tag className="h-3.5 w-3.5" />
            <span>Named ranges</span>
            <span
              className={`rounded px-1.5 py-0.5 text-[10px] font-semibold tabular-nums ${
                activeTab === 'ranges'
                  ? 'bg-[#ECFDF5] text-[#065F46]'
                  : 'bg-slate-200/70 text-slate-600'
              }`}
            >
              {namedRanges.length}
            </span>
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'functions'}
            onClick={() => {
              setActiveTab('functions');
              setConfirmDeleteId(null);
            }}
            className={`inline-flex items-center gap-1.5 rounded-t-lg border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              activeTab === 'functions'
                ? 'border-indigo-600 bg-white text-indigo-700'
                : 'border-transparent text-slate-500 hover:text-slate-800'
            }`}
          >
            <FunctionSquare className="h-3.5 w-3.5" />
            <span>Named functions</span>
            <span
              className={`rounded px-1.5 py-0.5 text-[10px] font-semibold tabular-nums ${
                activeTab === 'functions'
                  ? 'bg-indigo-50 text-indigo-700'
                  : 'bg-slate-200/70 text-slate-600'
              }`}
            >
              {namedFunctions.length}
            </span>
          </button>
        </div>

        {/* Inline Create / Edit Panel (Named Ranges) */}
        {activeTab === 'ranges' && form && (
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

        {/* Search bar when list grows (Named Ranges) */}
        {activeTab === 'ranges' && namedRanges.length > 4 && (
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

        {/* List (Named Ranges) */}
        {activeTab === 'ranges' && (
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
        )}

        {/* Named Functions Tab Content */}
        {activeTab === 'functions' && (
          <>
            {fnForm && (
              <form
                onSubmit={handleSubmitFunctionForm}
                className="border-b border-slate-200 bg-slate-50/80 px-5 py-4 overflow-y-auto max-h-[55vh]"
              >
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-800">
                    {fnForm.mode === 'create'
                      ? 'New named function'
                      : `Edit “${editingFnOriginal?.name ?? ''}”`}
                  </span>
                  <span className="rounded bg-indigo-50 px-2 py-0.5 font-mono text-[11px] font-medium text-indigo-700">
                    ={formatNamedFunctionSignature({ name: fnForm.name.trim() || 'FUNC', params: fnForm.params.filter((p) => p.name.trim()) })}
                  </span>
                </div>

                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label
                      htmlFor="nf-name-input"
                      className="mb-1 block text-[11px] font-medium text-slate-600"
                    >
                      Function name
                    </label>
                    <input
                      ref={fnNameInputRef}
                      id="nf-name-input"
                      type="text"
                      value={fnForm.name}
                      onChange={(e) => setFnForm({ ...fnForm, name: e.target.value })}
                      placeholder="e.g. MARGIN or NET_PRICE"
                      className={`h-9 w-full rounded-lg border bg-white px-3 font-mono text-xs text-slate-900 outline-none transition-colors ${
                        fnForm.name && fnFormValidation.nameError
                          ? 'border-rose-300 focus:border-rose-500 focus:ring-2 focus:ring-rose-100'
                          : 'border-slate-200 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100'
                      }`}
                    />
                    {fnForm.name && fnFormValidation.nameError ? (
                      <p className="mt-1 text-[11px] text-rose-600">{fnFormValidation.nameError}</p>
                    ) : isRenamingFn && renameFnUsageCount > 0 ? (
                      <p className="mt-1 text-[11px] text-indigo-600">
                        Will update {renameFnUsageCount}{' '}
                        {renameFnUsageCount === 1 ? 'formula' : 'formulas'} across the workbook
                      </p>
                    ) : null}
                  </div>

                  <div>
                    <label
                      htmlFor="nf-desc-input"
                      className="mb-1 block text-[11px] font-medium text-slate-600"
                    >
                      Description <span className="font-normal text-slate-400">(optional)</span>
                    </label>
                    <input
                      id="nf-desc-input"
                      type="text"
                      value={fnForm.description}
                      onChange={(e) => setFnForm({ ...fnForm, description: e.target.value })}
                      placeholder="What does this function calculate?"
                      maxLength={240}
                      className="h-9 w-full rounded-lg border border-slate-200 bg-white px-3 text-xs text-slate-900 outline-none transition-colors focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100"
                    />
                  </div>
                </div>

                {/* Arguments */}
                <div className="mt-3">
                  <div className="mb-1.5 flex items-center justify-between">
                    <span className="text-[11px] font-medium text-slate-600">
                      Arguments <span className="font-normal text-slate-400">({fnForm.params.length})</span>
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setFnForm({
                          ...fnForm,
                          params: [...fnForm.params, { name: '', description: '' }],
                        })
                      }
                      className="inline-flex h-6 items-center gap-1 rounded-md border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-700 hover:border-indigo-400 hover:text-indigo-700 cursor-pointer"
                    >
                      <Plus className="h-3 w-3" />
                      Add argument
                    </button>
                  </div>

                  {fnForm.params.length === 0 ? (
                    <p className="rounded-lg border border-dashed border-slate-200 bg-white/70 px-3 py-2 text-[11px] text-slate-500">
                      No arguments — this function can be called as{' '}
                      <span className="font-mono text-slate-700">
                        ={fnForm.name.trim() || 'FUNC'}()
                      </span>
                      .
                    </p>
                  ) : (
                    <div className="space-y-1.5">
                      {fnForm.params.map((param, idx) => {
                        const err = fnFormValidation.paramResult.paramErrors[idx];
                        return (
                          <div key={idx} className="space-y-0.5">
                            <div className="flex items-center gap-1.5">
                              <input
                                type="text"
                                value={param.name}
                                onChange={(e) => {
                                  const next = [...fnForm.params];
                                  next[idx] = { ...param, name: e.target.value };
                                  setFnForm({ ...fnForm, params: next });
                                }}
                                placeholder={`arg${idx + 1}`}
                                aria-label={`Argument ${idx + 1} name`}
                                className={`h-8 w-32 shrink-0 rounded-md border bg-white px-2.5 font-mono text-xs text-slate-900 outline-none ${
                                  err
                                    ? 'border-rose-300 focus:border-rose-500'
                                    : 'border-slate-200 focus:border-indigo-500'
                                }`}
                              />
                              <input
                                type="text"
                                value={param.description ?? ''}
                                onChange={(e) => {
                                  const next = [...fnForm.params];
                                  next[idx] = { ...param, description: e.target.value };
                                  setFnForm({ ...fnForm, params: next });
                                }}
                                placeholder="Short description (optional)"
                                maxLength={160}
                                aria-label={`Argument ${idx + 1} description`}
                                className="h-8 min-w-0 flex-1 rounded-md border border-slate-200 bg-white px-2.5 text-xs text-slate-800 outline-none focus:border-indigo-500"
                              />
                              <label className="inline-flex h-8 shrink-0 items-center gap-1 rounded-md border border-slate-200 bg-white px-2 text-[11px] text-slate-600 cursor-pointer select-none">
                                <input
                                  type="checkbox"
                                  checked={Boolean(param.optional)}
                                  onChange={(e) => {
                                    const next = [...fnForm.params];
                                    next[idx] = { ...param, optional: e.target.checked };
                                    setFnForm({ ...fnForm, params: next });
                                  }}
                                  className="h-3 w-3 rounded accent-indigo-600"
                                />
                                <span>Opt</span>
                              </label>
                              <button
                                type="button"
                                onClick={() => {
                                  const next = fnForm.params.filter((_, i) => i !== idx);
                                  setFnForm({ ...fnForm, params: next });
                                }}
                                className="inline-flex h-8 w-7 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                                title="Remove argument"
                                aria-label={`Remove argument ${idx + 1}`}
                              >
                                <X className="h-3.5 w-3.5" />
                              </button>
                            </div>
                            {err && <p className="pl-1 text-[11px] text-rose-600">{err}</p>}
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>

                {/* Formula Body */}
                <div className="mt-3">
                  <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
                    <label
                      htmlFor="nf-body-input"
                      className="text-[11px] font-medium text-slate-600"
                    >
                      Formula definition
                    </label>
                    {fnForm.params.some((p) => p.name.trim()) && (
                      <div className="flex flex-wrap items-center gap-1">
                        <span className="text-[10px] text-slate-400 mr-0.5">Insert:</span>
                        {fnForm.params
                          .filter((p) => p.name.trim())
                          .map((p, i) => (
                            <button
                              key={`${p.name}-${i}`}
                              type="button"
                              onClick={() => handleInsertParamIntoBody(p.name)}
                              className="rounded border border-indigo-200 bg-white px-1.5 py-0.5 font-mono text-[10px] font-medium text-indigo-700 hover:bg-indigo-50 cursor-pointer"
                              title={`Insert "${p.name.trim()}" into formula`}
                            >
                              {p.name.trim()}
                            </button>
                          ))}
                      </div>
                    )}
                  </div>
                  <textarea
                    ref={fnBodyRef}
                    id="nf-body-input"
                    rows={3}
                    value={fnForm.body}
                    onChange={(e) => setFnForm({ ...fnForm, body: e.target.value })}
                    placeholder="e.g. IF(ISOMITTED(rate), price, price * (1 - rate))"
                    className={`w-full rounded-lg border bg-white px-3 py-2 font-mono text-xs text-slate-900 outline-none transition-colors resize-y ${
                      fnForm.body.trim() && fnFormValidation.bodyError
                        ? 'border-rose-300 focus:border-rose-500 focus:ring-2 focus:ring-rose-100'
                        : 'border-slate-200 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100'
                    }`}
                  />
                  {fnForm.body.trim() ? (
                    fnFormValidation.bodyError ? (
                      <p className="mt-1 text-[11px] text-rose-600">{fnFormValidation.bodyError}</p>
                    ) : (
                      <p className="mt-1 text-[11px] text-[#0D6E52]">
                        Syntax looks good. Use <span className="font-mono">ISOMITTED(arg)</span> for optional defaults.
                      </p>
                    )
                  ) : (
                    <p className="mt-1 text-[11px] text-slate-400">
                      Supports <span className="font-mono">LET</span>, <span className="font-mono">LAMBDA</span>, <span className="font-mono">MAP</span>, <span className="font-mono">REDUCE</span>, <span className="font-mono">SCAN</span>, <span className="font-mono">BYROW</span>, <span className="font-mono">BYCOL</span>, <span className="font-mono">MAKEARRAY</span>, and all built-in functions.
                    </p>
                  )}
                </div>

                <div className="mt-3.5 flex items-center justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setFnForm(null)}
                    className="inline-flex h-8 items-center rounded-lg border border-slate-200 bg-white px-3 text-xs font-medium text-slate-600 transition-colors hover:bg-slate-50 cursor-pointer"
                  >
                    Cancel
                  </button>
                  <button
                    type="submit"
                    disabled={Boolean(
                      fnFormValidation.nameError ||
                        fnFormValidation.paramResult.error ||
                        fnFormValidation.bodyError,
                    )}
                    className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-indigo-600 px-3.5 text-xs font-medium text-white shadow-xs transition-colors hover:bg-indigo-700 disabled:cursor-not-allowed disabled:opacity-45 cursor-pointer"
                  >
                    <Check className="h-3.5 w-3.5" />
                    <span>{fnForm.mode === 'create' ? 'Save function' : 'Save changes'}</span>
                  </button>
                </div>
              </form>
            )}

            {namedFunctions.length > 4 && (
              <div className="border-b border-slate-100 px-5 py-2.5">
                <div className="relative">
                  <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                  <input
                    type="text"
                    value={fnSearch}
                    onChange={(e) => setFnSearch(e.target.value)}
                    placeholder="Filter named functions…"
                    className="h-8 w-full rounded-lg border border-slate-200 bg-slate-50/70 pl-8 pr-3 text-xs text-slate-800 outline-none transition-colors focus:border-indigo-500 focus:bg-white focus:ring-2 focus:ring-indigo-100"
                  />
                </div>
              </div>
            )}

            <div className="min-h-0 flex-1 overflow-y-auto px-5 py-3">
              {namedFunctions.length === 0 ? (
                <div className="flex flex-col items-center justify-center py-10 text-center">
                  <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-xl bg-indigo-50 text-indigo-500">
                    <FunctionSquare className="h-5 w-5" />
                  </div>
                  <p className="text-sm font-medium text-slate-800">No named functions yet</p>
                  <p className="mt-1 max-w-sm text-xs text-slate-500">
                    Turn complex formulas into clean reusable functions like{' '}
                    <span className="font-mono text-slate-700">NET_PRICE(price, rate)</span> ={' '}
                    <span className="font-mono text-slate-700">price * (1 - rate)</span>.
                  </p>
                  {!fnForm && (
                    <button
                      type="button"
                      onClick={openCreateFunctionForm}
                      className="mt-4 inline-flex h-8 items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 text-xs font-medium text-indigo-700 transition-colors hover:bg-indigo-100 cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      <span>Create your first function</span>
                    </button>
                  )}
                </div>
              ) : filteredFunctions.length === 0 ? (
                <div className="py-8 text-center text-xs text-slate-500">
                  No named functions match “{fnSearch}”.
                </div>
              ) : (
                <div className="divide-y divide-slate-100 rounded-lg border border-slate-200">
                  {filteredFunctions.map((nf) => {
                    const sig = formatNamedFunctionSignature(nf);
                    const isEditingThis = fnForm?.mode === 'edit' && fnForm.editingId === nf.id;
                    const isConfirmingDelete = confirmDeleteFnId === nf.id;
                    const usageCount = usageByFnId.get(nf.id) ?? 0;
                    return (
                      <div
                        key={nf.id}
                        className={`flex items-center justify-between gap-3 px-3.5 py-2.5 transition-colors ${
                          isEditingThis ? 'bg-indigo-50/60' : 'hover:bg-slate-50/70'
                        }`}
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center gap-2 min-w-0">
                            <span className="font-mono text-xs font-semibold text-slate-900 truncate">
                              {sig}
                            </span>
                            {usageCount > 0 && (
                              <span className="shrink-0 text-[10px] font-medium text-slate-500 tabular-nums">
                                {usageCount} {usageCount === 1 ? 'use' : 'uses'}
                              </span>
                            )}
                          </div>
                          <div className="mt-0.5 flex items-center gap-2 text-[11px] text-slate-500 min-w-0">
                            <span className="truncate font-mono text-indigo-700/90">
                              ={nf.body}
                            </span>
                            {nf.description && (
                              <>
                                <span aria-hidden="true" className="text-slate-300 shrink-0">
                                  ·
                                </span>
                                <span className="truncate italic text-slate-400">
                                  {nf.description}
                                </span>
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
                                  onDeleteFunction(nf.id);
                                  setConfirmDeleteFnId(null);
                                  if (isEditingThis) setFnForm(null);
                                }}
                                className="inline-flex h-7 items-center rounded-md bg-rose-600 px-2 text-[11px] font-medium text-white hover:bg-rose-700 cursor-pointer"
                              >
                                Delete
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteFnId(null)}
                                className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                              >
                                Keep
                              </button>
                            </div>
                          ) : (
                            <>
                              <button
                                type="button"
                                onClick={() => openEditFunctionForm(nf)}
                                className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 transition-colors hover:bg-indigo-50 hover:text-indigo-600 cursor-pointer"
                                title={`Edit or rename ${nf.name}`}
                                aria-label={`Edit ${nf.name}`}
                              >
                                <Pencil className="h-3.5 w-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setConfirmDeleteFnId(nf.id)}
                                className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 transition-colors hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                                title={`Delete ${nf.name}`}
                                aria-label={`Delete ${nf.name}`}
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
          </>
        )}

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
