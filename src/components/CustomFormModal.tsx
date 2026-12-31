import {
  AlertCircle,
  ArrowDown,
  ArrowLeft,
  ArrowUp,
  Calculator,
  Check,
  ChevronDownSquare,
  Copy,
  Link2,
  ListPlus,
  Pencil,
  Plus,
  Table2,
  Trash2,
  Unlink2,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  createCustomFormId,
  findLinkableMatchingFieldGroups,
  getAllWorkbookTables,
  linkMatchingInputs,
  resolveTargetField,
  resolveWorkbookTable,
  tableBindingKey,
  targetFieldKey,
} from '../spreadsheet/customFormUtils';
import { findDropdownById } from '../spreadsheet/dropdownUtils';
import {
  getTableColumnDropdown,
  getTableColumnFields,
  isTableColumnCalculated,
} from '../spreadsheet/tableUtils';
import type {
  CustomDataEntryForm,
  CustomFormInput,
  CustomFormTableBinding,
  CustomFormTargetField,
  WorkbookData,
} from '../spreadsheet/types';

export interface CustomFormModalProps {
  open: boolean;
  workbook: WorkbookData;
  initialFormId?: string | null;
  initialView?: 'list' | 'fill' | 'create';
  onClose: () => void;
  onSaveForm: (form: CustomDataEntryForm) => void;
  onDeleteForm: (formId: string) => void;
  onSubmitForm: (
    form: CustomDataEntryForm,
    valuesByInputId: Record<string, string>,
    keepOpen: boolean,
  ) => { insertedTables: string[]; skippedTables: string[] };
}

type ModalView = 'list' | 'fill' | 'edit';

const CUSTOM_OPTION_VALUE = '__foliogrid_custom_form_val__';

export const CustomFormModal: React.FC<CustomFormModalProps> = ({
  open,
  workbook,
  initialFormId = null,
  initialView,
  onClose,
  onSaveForm,
  onDeleteForm,
  onSubmitForm,
}) => {
  const allTables = useMemo(() => getAllWorkbookTables(workbook), [workbook]);
  const savedForms = workbook.customForms ?? [];
  const allDropdowns = workbook.dropdowns ?? [];

  const [view, setView] = useState<ModalView>('list');
  const [activeFormId, setActiveFormId] = useState<string | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  // Fill form state
  const [fillValues, setFillValues] = useState<Record<string, string>>({});
  const [customTextCols, setCustomTextCols] = useState<Record<string, boolean>>({});
  const [fillError, setFillError] = useState<string | null>(null);
  const [fillFeedback, setFillFeedback] = useState<string | null>(null);
  const firstFillInputRef = useRef<HTMLInputElement | HTMLSelectElement | null>(null);
  const feedbackTimerRef = useRef<number | null>(null);

  // Builder state
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingCreatedAt, setEditingCreatedAt] = useState<string | null>(null);
  const [draftName, setDraftName] = useState('');
  const [draftDesc, setDraftDesc] = useState('');
  const [draftTables, setDraftTables] = useState<CustomFormTableBinding[]>([]);
  const [draftInputs, setDraftInputs] = useState<CustomFormInput[]>([]);
  const [builderError, setBuilderError] = useState<string | null>(null);
  const [builderNotice, setBuilderNotice] = useState<string | null>(null);

  // Initialize when opened
  useEffect(() => {
    if (!open) return;
    setConfirmDeleteId(null);
    setFillError(null);
    setFillFeedback(null);
    setBuilderError(null);
    setBuilderNotice(null);
    setFillValues({});
    setCustomTextCols({});

    if (initialView === 'create') {
      startCreateForm();
      return;
    }
    if (initialFormId && savedForms.some((f) => f.id === initialFormId)) {
      setActiveFormId(initialFormId);
      setView(initialView === 'list' ? 'list' : 'fill');
      return;
    }
    if (initialView === 'fill' && savedForms.length > 0) {
      setActiveFormId(savedForms[0].id);
      setView('fill');
      return;
    }
    setActiveFormId(savedForms[0]?.id ?? null);
    setView('list');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, initialFormId, initialView]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  useEffect(() => {
    return () => {
      if (feedbackTimerRef.current !== null) window.clearTimeout(feedbackTimerRef.current);
    };
  }, []);

  useEffect(() => {
    if (open && view === 'fill') {
      window.setTimeout(() => firstFillInputRef.current?.focus(), 40);
    }
  }, [open, view, activeFormId]);

  const activeForm = useMemo(
    () => savedForms.find((f) => f.id === activeFormId) ?? null,
    [savedForms, activeFormId],
  );

  // Linkable groups inside builder
  const linkableGroups = useMemo(
    () => (view === 'edit' ? findLinkableMatchingFieldGroups(draftInputs) : []),
    [view, draftInputs],
  );

  // Table name lookup helper
  const getTableDisplay = (binding: CustomFormTableBinding) => {
    const resolved = resolveWorkbookTable(workbook, binding);
    if (!resolved) return { tableName: 'Deleted table', sheetName: '', missing: true };
    return {
      tableName: resolved.table.name,
      sheetName: resolved.sheet.name,
      missing: false,
    };
  };

  // All selected tables resolved in builder
  const resolvedDraftTables = useMemo(
    () =>
      draftTables
        .map((b) => resolveWorkbookTable(workbook, b))
        .filter((x): x is NonNullable<typeof x> => Boolean(x)),
    [draftTables, workbook],
  );

  // Set of target field keys currently assigned to any input in the builder
  const usedTargetKeys = useMemo(() => {
    const set = new Set<string>();
    for (const inp of draftInputs) {
      for (const tg of inp.targets) {
        set.add(targetFieldKey(tg));
      }
    }
    return set;
  }, [draftInputs]);

  // All unselected non-calculated fields across selected tables
  const availableFieldsByTable = useMemo(() => {
    return resolvedDraftTables.map(({ sheet, table }) => {
      const allCols = getTableColumnFields(table, sheet);
      const calcCols = allCols.filter((c) => isTableColumnCalculated(table, c.col));
      const inputCols = allCols.filter((c) => !isTableColumnCalculated(table, c.col));
      const unselectedCols = inputCols.filter(
        (c) =>
          !usedTargetKeys.has(
            targetFieldKey({ sheetId: sheet.id, tableId: table.id, col: c.col }),
          ),
      );
      return { sheet, table, inputCols, unselectedCols, calcCols };
    });
  }, [resolvedDraftTables, usedTargetKeys]);

  const flashFeedback = (msg: string) => {
    setFillFeedback(msg);
    if (feedbackTimerRef.current !== null) window.clearTimeout(feedbackTimerRef.current);
    feedbackTimerRef.current = window.setTimeout(() => setFillFeedback(null), 3200);
  };

  const flashBuilderNotice = (msg: string) => {
    setBuilderNotice(msg);
    window.setTimeout(() => {
      setBuilderNotice((cur) => (cur === msg ? null : cur));
    }, 2800);
  };

  const startCreateForm = () => {
    setEditingId(null);
    setEditingCreatedAt(null);
    setDraftName('');
    setDraftDesc('');
    setDraftTables([]);
    setDraftInputs([]);
    setBuilderError(null);
    setBuilderNotice(null);
    setView('edit');
  };

  const startEditForm = (form: CustomDataEntryForm) => {
    setEditingId(form.id);
    setEditingCreatedAt(form.createdAt);
    setDraftName(form.name);
    setDraftDesc(form.description ?? '');
    setDraftTables(form.tables.map((t) => ({ ...t })));
    setDraftInputs(
      form.inputs.map((inp) => ({
        ...inp,
        targets: inp.targets.map((tg) => ({ ...tg })),
      })),
    );
    setBuilderError(null);
    setBuilderNotice(null);
    setView('edit');
  };

  const startDuplicateForm = (form: CustomDataEntryForm) => {
    const now = new Date().toISOString();
    const copy: CustomDataEntryForm = {
      ...form,
      id: createCustomFormId(),
      name: `${form.name} Copy`,
      tables: form.tables.map((t) => ({ ...t })),
      inputs: form.inputs.map((inp) => ({
        ...inp,
        id: createCustomFormId('cfield'),
        targets: inp.targets.map((tg) => ({ ...tg })),
      })),
      createdAt: now,
      updatedAt: now,
    };
    onSaveForm(copy);
    setActiveFormId(copy.id);
  };

  const startFillForm = (form: CustomDataEntryForm) => {
    setActiveFormId(form.id);
    setFillValues({});
    setCustomTextCols({});
    setFillError(null);
    setFillFeedback(null);
    setView('fill');
  };

  const handleToggleTable = (sheetId: string, tableId: string) => {
    const key = tableBindingKey({ sheetId, tableId });
    const exists = draftTables.some((b) => tableBindingKey(b) === key);
    if (exists) {
      setDraftTables((prev) => prev.filter((b) => tableBindingKey(b) !== key));
      setDraftInputs((prev) =>
        prev
          .map((inp) => ({
            ...inp,
            targets: inp.targets.filter((tg) => tableBindingKey(tg) !== key),
          }))
          .filter((inp) => inp.targets.length > 0),
      );
    } else {
      setDraftTables((prev) => [...prev, { sheetId, tableId }]);
    }
    setBuilderError(null);
  };

  const handleAddSingleField = (
    sheetId: string,
    tableId: string,
    col: number,
    fieldName: string,
    boundDropdownId?: string,
  ) => {
    const newTarget: CustomFormTargetField = { sheetId, tableId, col, fieldName };
    if (usedTargetKeys.has(targetFieldKey(newTarget))) return;
    setDraftInputs((prev) => [
      ...prev,
      {
        id: createCustomFormId('cfield'),
        label: fieldName,
        targets: [newTarget],
        ...(boundDropdownId ? { dropdownId: undefined } : {}),
      },
    ]);
    setBuilderError(null);
  };

  const handleAddAllFieldsForTable = (sheetId: string, tableId: string) => {
    const resolved = resolveWorkbookTable(workbook, { sheetId, tableId });
    if (!resolved) return;
    const cols = getTableColumnFields(resolved.table, resolved.sheet).filter(
      (c) => !isTableColumnCalculated(resolved.table, c.col),
    );
    const additions: CustomFormInput[] = [];
    for (const c of cols) {
      const target: CustomFormTargetField = { sheetId, tableId, col: c.col, fieldName: c.name };
      if (usedTargetKeys.has(targetFieldKey(target))) continue;
      additions.push({
        id: createCustomFormId('cfield'),
        label: c.name,
        targets: [target],
      });
    }
    if (additions.length === 0) return;
    setDraftInputs((prev) => [...prev, ...additions]);
    setBuilderError(null);
  };

  const handleLinkAllMatching = () => {
    const result = linkMatchingInputs(draftInputs);
    if (result.linkedGroupsCount === 0) return;
    setDraftInputs(result.inputs);
    flashBuilderNotice(
      `Linked ${result.linkedGroupsCount} matching ${result.linkedGroupsCount === 1 ? 'field' : 'fields'} across tables`,
    );
  };

  const handleMoveInput = (idx: number, dir: -1 | 1) => {
    const nextIdx = idx + dir;
    if (nextIdx < 0 || nextIdx >= draftInputs.length) return;
    setDraftInputs((prev) => {
      const copy = [...prev];
      const [item] = copy.splice(idx, 1);
      copy.splice(nextIdx, 0, item);
      return copy;
    });
  };

  const handleRemoveInput = (inputId: string) => {
    setDraftInputs((prev) => prev.filter((inp) => inp.id !== inputId));
  };

  const handleUnlinkTarget = (inputId: string, target: CustomFormTargetField) => {
    const tKey = targetFieldKey(target);
    setDraftInputs((prev) => {
      const next: CustomFormInput[] = [];
      for (const inp of prev) {
        if (inp.id !== inputId) {
          next.push(inp);
          continue;
        }
        const remaining = inp.targets.filter((tg) => targetFieldKey(tg) !== tKey);
        if (remaining.length > 0) {
          next.push({ ...inp, targets: remaining });
        }
        next.push({
          id: createCustomFormId('cfield'),
          label: target.fieldName || inp.label,
          targets: [{ ...target }],
        });
      }
      return next;
    });
  };

  const handleRemoveTarget = (inputId: string, target: CustomFormTargetField) => {
    const tKey = targetFieldKey(target);
    setDraftInputs((prev) =>
      prev
        .map((inp) =>
          inp.id !== inputId
            ? inp
            : { ...inp, targets: inp.targets.filter((tg) => targetFieldKey(tg) !== tKey) },
        )
        .filter((inp) => inp.targets.length > 0),
    );
  };

  const handleLinkTargetIntoInput = (inputId: string, value: string) => {
    if (!value) return;
    if (value.startsWith('avail:')) {
      const raw = value.slice('avail:'.length);
      const [sheetId, tableId, colStr] = raw.split('::');
      const col = Number(colStr);
      const resolved = resolveWorkbookTable(workbook, { sheetId, tableId });
      if (!resolved) return;
      const colMeta = getTableColumnFields(resolved.table, resolved.sheet).find(
        (c) => c.col === col,
      );
      if (!colMeta) return;
      const newTarget: CustomFormTargetField = {
        sheetId: resolved.sheet.id,
        tableId: resolved.table.id,
        col: colMeta.col,
        fieldName: colMeta.name,
      };
      setDraftInputs((prev) =>
        prev.map((inp) =>
          inp.id !== inputId || inp.targets.some((t) => targetFieldKey(t) === targetFieldKey(newTarget))
            ? inp
            : { ...inp, targets: [...inp.targets, newTarget] },
        ),
      );
      return;
    }
    if (value.startsWith('input:')) {
      const otherInputId = value.slice('input:'.length);
      if (otherInputId === inputId) return;
      setDraftInputs((prev) => {
        const source = prev.find((i) => i.id === otherInputId);
        if (!source) return prev;
        return prev
          .filter((i) => i.id !== otherInputId)
          .map((inp) => {
            if (inp.id !== inputId) return inp;
            const seen = new Set(inp.targets.map(targetFieldKey));
            const mergedTargets = [...inp.targets];
            for (const tg of source.targets) {
              if (!seen.has(targetFieldKey(tg))) {
                seen.add(targetFieldKey(tg));
                mergedTargets.push(tg);
              }
            }
            return { ...inp, targets: mergedTargets };
          });
      });
    }
  };

  const handleSaveBuilder = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = draftName.trim();
    if (!cleanName) {
      setBuilderError('Enter a name for this custom form.');
      return;
    }
    if (draftTables.length === 0) {
      setBuilderError('Select at least one target table.');
      return;
    }
    if (draftInputs.length === 0) {
      setBuilderError('Add at least one table field to this form.');
      return;
    }
    const now = new Date().toISOString();
    const form: CustomDataEntryForm = {
      id: editingId ?? createCustomFormId(),
      name: cleanName,
      ...(draftDesc.trim() ? { description: draftDesc.trim() } : {}),
      tables: draftTables,
      inputs: draftInputs.map((inp) => ({
        ...inp,
        label: inp.label.trim() || inp.targets[0]?.fieldName || 'Field',
        ...(inp.placeholder?.trim() ? { placeholder: inp.placeholder.trim() } : { placeholder: undefined }),
      })),
      createdAt: editingCreatedAt ?? now,
      updatedAt: now,
    };
    onSaveForm(form);
    setActiveFormId(form.id);
    setFillValues({});
    setCustomTextCols({});
    setFillError(null);
    setFillFeedback(null);
    setView('fill');
  };

  const resolveInputDropdown = (input: CustomFormInput) => {
    if (input.dropdownId === '__none__') return null;
    if (input.dropdownId) {
      const explicit = findDropdownById(allDropdowns, input.dropdownId);
      if (explicit && explicit.options.length > 0) return explicit;
    }
    for (const target of input.targets) {
      const resolved = resolveTargetField(workbook, target);
      if (!resolved?.boundDropdownId) continue;
      const found = findDropdownById(allDropdowns, resolved.boundDropdownId);
      if (found && found.options.length > 0) return found;
    }
    return null;
  };

  const handleSubmitFill = (keepOpen: boolean) => {
    if (!activeForm) return;
    const missingReq = activeForm.inputs.filter(
      (inp) => inp.required && !(fillValues[inp.id] ?? '').trim(),
    );
    if (missingReq.length > 0) {
      setFillError(`Required: ${missingReq.map((m) => m.label).join(', ')}`);
      return;
    }
    const hasAnyValue = activeForm.inputs.some((inp) => (fillValues[inp.id] ?? '') !== '');
    if (!hasAnyValue) {
      setFillError('Enter at least one value before submitting.');
      return;
    }
    setFillError(null);
    const result = onSubmitForm(activeForm, fillValues, keepOpen);
    if (!keepOpen) {
      onClose();
      return;
    }
    setFillValues({});
    setCustomTextCols({});
    if (result.insertedTables.length > 0) {
      flashFeedback(
        `Added row to ${result.insertedTables.join(', ')}${
          result.skippedTables.length > 0
            ? ` (skipped missing: ${result.skippedTables.join(', ')})`
            : ''
        }`,
      );
    }
    window.setTimeout(() => firstFillInputRef.current?.focus(), 20);
  };

  if (!open) return null;

  const activeFormTables = activeForm
    ? activeForm.tables.map((b) => ({ binding: b, ...getTableDisplay(b) }))
    : [];

  const activeFormCalcSummary = (() => {
    if (!activeForm) return [];
    const items: Array<{ tableName: string; fields: string[] }> = [];
    for (const binding of activeForm.tables) {
      const resolved = resolveWorkbookTable(workbook, binding);
      if (!resolved) continue;
      const calcNames = getTableColumnFields(resolved.table, resolved.sheet)
        .filter((f) => isTableColumnCalculated(resolved.table, f.col))
        .map((f) => f.name);
      if (calcNames.length > 0) items.push({ tableName: resolved.table.name, fields: calcNames });
    }
    return items;
  })();

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="Custom Data Entry Forms"
    >
      <div className="flex max-h-[90vh] w-full max-w-[760px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            {view !== 'list' && (
              <button
                type="button"
                onClick={() => {
                  setView('list');
                  setFillError(null);
                  setBuilderError(null);
                }}
                className="flex h-7 w-7 items-center justify-center rounded-md border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer shrink-0"
                title="Back to all custom forms"
                aria-label="Back to all custom forms"
              >
                <ArrowLeft className="h-3.5 w-3.5" />
              </button>
            )}
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <ListPlus className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight truncate">
                {view === 'list'
                  ? 'Custom Data Entry Forms'
                  : view === 'fill'
                    ? activeForm?.name ?? 'Custom Form'
                    : editingId
                      ? 'Edit Custom Form'
                      : 'New Custom Form'}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {view === 'list'
                  ? 'Fill selected fields across one or more structured tables and link shared values.'
                  : view === 'fill'
                    ? activeForm?.description || 'One submission appends a row to every target table.'
                    : 'Choose target tables, pick the fields to include, and link matching fields.'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            {view === 'list' && allTables.length > 0 && (
              <button
                type="button"
                onClick={startCreateForm}
                className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-medium text-white hover:bg-[#095540] cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                New Form
              </button>
            )}
            {view === 'fill' && activeForm && (
              <button
                type="button"
                onClick={() => startEditForm(activeForm)}
                className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                <Pencil className="h-3 w-3" />
                Edit
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
              aria-label="Close"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 grid-scroll">
          {/* ---------------- VIEW: LIST ---------------- */}
          {view === 'list' && (
            <>
              {allTables.length === 0 ? (
                <div className="flex flex-col items-center justify-center rounded-xl border border-dashed border-slate-300 bg-slate-50/70 px-6 py-12 text-center">
                  <Table2 className="h-8 w-8 text-slate-400 mb-2.5" />
                  <h3 className="text-sm font-semibold text-slate-800">No structured tables yet</h3>
                  <p className="mt-1 max-w-sm text-xs text-slate-500">
                    Create at least one structured table on a worksheet first, then build custom
                    data entry forms that populate multiple tables at once.
                  </p>
                </div>
              ) : savedForms.length === 0 ? (
                <div className="flex flex-col items-center justify-center rounded-xl border border-dashed border-slate-300 bg-slate-50/70 px-6 py-12 text-center">
                  <ListPlus className="h-8 w-8 text-[#0D6E52] mb-2.5" />
                  <h3 className="text-sm font-semibold text-slate-800">
                    Create your first custom form
                  </h3>
                  <p className="mt-1 max-w-md text-xs text-slate-500 leading-relaxed">
                    Select specific fields from one or more tables, link shared fields so you only
                    type each value once, and save the form right inside this workbook.
                  </p>
                  <button
                    type="button"
                    onClick={startCreateForm}
                    className="mt-4 inline-flex h-9 items-center gap-1.5 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#095540] cursor-pointer"
                  >
                    <Plus className="h-4 w-4" />
                    New Custom Form
                  </button>
                </div>
              ) : (
                <div className="space-y-2.5">
                  {savedForms.map((form) => {
                    const linkedCount = form.inputs.filter((inp) => inp.targets.length > 1).length;
                    const tableSummaries = form.tables.map((b) => getTableDisplay(b));
                    const isDeleting = confirmDeleteId === form.id;
                    return (
                      <div
                        key={form.id}
                        className="rounded-xl border border-slate-200 bg-white p-3.5 transition-colors hover:border-[#0D6E52]/50"
                      >
                        <div className="flex flex-wrap items-start justify-between gap-3">
                          <div className="min-w-0 flex-1 space-y-1.5">
                            <div className="flex flex-wrap items-center gap-2">
                              <h3 className="text-sm font-semibold text-slate-900 truncate">
                                {form.name}
                              </h3>
                              <span className="inline-flex items-center gap-1 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 tabular-nums">
                                {form.tables.length} {form.tables.length === 1 ? 'table' : 'tables'}
                              </span>
                              <span className="inline-flex items-center gap-1 rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 tabular-nums">
                                {form.inputs.length} {form.inputs.length === 1 ? 'input' : 'inputs'}
                              </span>
                              {linkedCount > 0 && (
                                <span className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-1.5 py-0.5 text-[10px] font-medium text-[#065F46] tabular-nums">
                                  <Link2 className="h-2.5 w-2.5" />
                                  {linkedCount} linked
                                </span>
                              )}
                            </div>
                            {form.description && (
                              <p className="text-xs text-slate-500">{form.description}</p>
                            )}
                            <div className="flex flex-wrap gap-1.5 pt-0.5">
                              {tableSummaries.map((ts, i) => (
                                <span
                                  key={`${form.id}-tb-${i}`}
                                  className={`inline-flex items-center gap-1 rounded px-2 py-0.5 text-[10.5px] font-medium ${
                                    ts.missing
                                      ? 'bg-amber-50 text-amber-700 ring-1 ring-amber-200'
                                      : 'bg-slate-50 text-slate-700 ring-1 ring-slate-200'
                                  }`}
                                >
                                  <Table2 className="h-2.5 w-2.5 opacity-70" />
                                  {ts.tableName}
                                  {ts.sheetName && (
                                    <span className="text-slate-400">({ts.sheetName})</span>
                                  )}
                                </span>
                              ))}
                            </div>
                          </div>

                          <div className="flex items-center gap-1.5 shrink-0">
                            {isDeleting ? (
                              <>
                                <span className="text-[11px] text-rose-600 font-medium mr-1">
                                  Delete?
                                </span>
                                <button
                                  type="button"
                                  onClick={() => {
                                    onDeleteForm(form.id);
                                    setConfirmDeleteId(null);
                                  }}
                                  className="h-7 rounded bg-rose-600 px-2.5 text-[11px] font-medium text-white hover:bg-rose-700 cursor-pointer"
                                >
                                  Yes
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteId(null)}
                                  className="h-7 rounded border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                                >
                                  No
                                </button>
                              </>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  onClick={() => startFillForm(form)}
                                  className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-medium text-white hover:bg-[#095540] cursor-pointer"
                                >
                                  Open Form
                                </button>
                                <button
                                  type="button"
                                  onClick={() => startEditForm(form)}
                                  title="Edit form"
                                  aria-label={`Edit ${form.name}`}
                                  className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
                                >
                                  <Pencil className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => startDuplicateForm(form)}
                                  title="Duplicate form"
                                  aria-label={`Duplicate ${form.name}`}
                                  className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
                                >
                                  <Copy className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteId(form.id)}
                                  title="Delete form"
                                  aria-label={`Delete ${form.name}`}
                                  className="flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 text-slate-500 hover:bg-rose-50 hover:border-rose-200 hover:text-rose-600 cursor-pointer"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              </>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </>
          )}

          {/* ---------------- VIEW: FILL FORM ---------------- */}
          {view === 'fill' && activeForm && (
            <form
              onSubmit={(e) => {
                e.preventDefault();
                handleSubmitFill(true);
              }}
              className="space-y-4"
            >
              {/* Target tables strip */}
              <div className="flex flex-wrap items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50/75 px-3 py-2">
                <span className="text-[11px] font-semibold text-slate-600 mr-1">
                  Adds a row to:
                </span>
                {activeFormTables.map((t, i) => (
                  <span
                    key={`${t.binding.sheetId}-${t.binding.tableId}-${i}`}
                    className={`inline-flex items-center gap-1 rounded px-2 py-0.5 text-[11px] font-medium ${
                      t.missing
                        ? 'bg-amber-50 text-amber-700 ring-1 ring-amber-200'
                        : 'bg-white text-slate-700 ring-1 ring-slate-200'
                    }`}
                  >
                    <Table2 className="h-3 w-3 text-[#0D6E52]" />
                    {t.tableName}
                    {t.sheetName && <span className="text-slate-400">· {t.sheetName}</span>}
                  </span>
                ))}
              </div>

              {fillFeedback && (
                <div className="flex items-center gap-2 rounded-lg border border-[#A7F3D0] bg-[#ECFDF5] px-3 py-2 text-xs font-medium text-[#065F46]">
                  <Check className="h-3.5 w-3.5 shrink-0" />
                  <span>{fillFeedback}</span>
                </div>
              )}

              {fillError && (
                <div className="flex items-center gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
                  <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                  <span>{fillError}</span>
                </div>
              )}

              <div className="space-y-3">
                {activeForm.inputs.map((input, idx) => {
                  const boundDropdown = resolveInputDropdown(input);
                  const dropdownOptions = boundDropdown
                    ? Array.from(
                        new Set(
                          boundDropdown.options
                            .map((o) => o.label.trim())
                            .filter(Boolean),
                        ),
                      )
                    : [];
                  const hasDropdown = dropdownOptions.length > 0;
                  const forceText = Boolean(customTextCols[input.id]);
                  const useDropdown = hasDropdown && !forceText;
                  const currentVal = fillValues[input.id] ?? '';
                  const isLinked = input.targets.length > 1;
                  const targetLabels = input.targets.map((tg) => {
                    const resolved = resolveTargetField(workbook, tg);
                    if (!resolved) {
                      return { text: `${tg.fieldName || 'Field'} (missing)`, missing: true };
                    }
                    return {
                      text: `${resolved.table.name}.${resolved.fieldName}`,
                      missing: false,
                    };
                  });

                  return (
                    <div key={input.id} className="space-y-1">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <label
                          htmlFor={`cform-input-${input.id}`}
                          className="text-xs font-semibold text-slate-700 flex items-center gap-1.5"
                        >
                          <span>{input.label}</span>
                          {input.required && (
                            <span className="text-rose-500" title="Required">
                              *
                            </span>
                          )}
                        </label>
                        <div className="flex flex-wrap items-center gap-1.5">
                          {isLinked && (
                            <span
                              className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-1.5 py-0.5 text-[10px] font-medium text-[#065F46]"
                              title={`Populates: ${targetLabels.map((t) => t.text).join(', ')}`}
                            >
                              <Link2 className="h-2.5 w-2.5" />
                              Linked ({input.targets.length})
                            </span>
                          )}
                          {hasDropdown && (
                            <button
                              type="button"
                              onClick={() =>
                                setCustomTextCols((prev) => ({
                                  ...prev,
                                  [input.id]: !prev[input.id],
                                }))
                              }
                              className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                            >
                              {useDropdown ? 'Type custom' : 'Use dropdown'}
                            </button>
                          )}
                        </div>
                      </div>

                      {useDropdown ? (
                        <select
                          id={`cform-input-${input.id}`}
                          ref={
                            idx === 0
                              ? (el) => {
                                  firstFillInputRef.current = el;
                                }
                              : undefined
                          }
                          value={currentVal}
                          onChange={(e) => {
                            const val = e.target.value;
                            if (fillError) setFillError(null);
                            if (val === CUSTOM_OPTION_VALUE) {
                              setCustomTextCols((prev) => ({ ...prev, [input.id]: true }));
                              setFillValues((prev) => ({ ...prev, [input.id]: '' }));
                              return;
                            }
                            setFillValues((prev) => ({ ...prev, [input.id]: val }));
                          }}
                          className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                        >
                          <option value="">
                            {`— Select ${boundDropdown?.name ?? input.label} —`}
                          </option>
                          {dropdownOptions.map((opt) => (
                            <option key={opt} value={opt}>
                              {opt}
                            </option>
                          ))}
                          <option value={CUSTOM_OPTION_VALUE}>+ Enter new value…</option>
                        </select>
                      ) : (
                        <input
                          id={`cform-input-${input.id}`}
                          ref={
                            idx === 0
                              ? (el) => {
                                  firstFillInputRef.current = el;
                                }
                              : undefined
                          }
                          type="text"
                          value={currentVal}
                          onChange={(e) => {
                            if (fillError) setFillError(null);
                            setFillValues((prev) => ({ ...prev, [input.id]: e.target.value }));
                          }}
                          placeholder={input.placeholder || `Enter ${input.label}…`}
                          className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                        />
                      )}

                      <div className="flex flex-wrap items-center gap-1 pt-0.5">
                        {targetLabels.map((tl, ti) => (
                          <span
                            key={`${input.id}-tl-${ti}`}
                            className={`text-[10px] font-mono ${
                              tl.missing ? 'text-amber-600' : 'text-slate-400'
                            }`}
                          >
                            {tl.text}
                            {ti < targetLabels.length - 1 ? ' ·' : ''}
                          </span>
                        ))}
                      </div>
                    </div>
                  );
                })}
              </div>

              {activeFormCalcSummary.length > 0 && (
                <div className="rounded-lg border border-slate-200 bg-slate-50/75 px-3 py-2 space-y-1">
                  <div className="flex items-center gap-1.5 text-[11px] font-semibold text-slate-600">
                    <Calculator className="h-3 w-3" />
                    <span>Auto-calculated fields (carry down on submit)</span>
                  </div>
                  <div className="space-y-0.5 text-[11px] text-slate-500">
                    {activeFormCalcSummary.map((item) => (
                      <div key={item.tableName}>
                        <span className="font-medium text-slate-700">{item.tableName}:</span>{' '}
                        {item.fields.join(', ')}
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={() => onClose()}
                  className="h-9 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Close
                </button>
                <button
                  type="button"
                  onClick={() => handleSubmitFill(false)}
                  className="h-9 rounded-md border border-[#0D6E52] bg-white px-3.5 text-xs font-medium text-[#065F46] hover:bg-[#ECFDF5] cursor-pointer"
                >
                  Submit &amp; Close
                </button>
                <button
                  type="submit"
                  className="h-9 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#095540] cursor-pointer"
                >
                  Submit &amp; Add Another
                </button>
              </div>
            </form>
          )}

          {/* ---------------- VIEW: BUILDER (CREATE / EDIT) ---------------- */}
          {view === 'edit' && (
            <form onSubmit={handleSaveBuilder} className="space-y-5">
              {builderError && (
                <div className="flex items-center gap-2 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
                  <AlertCircle className="h-3.5 w-3.5 shrink-0" />
                  <span>{builderError}</span>
                </div>
              )}

              {builderNotice && (
                <div className="flex items-center gap-2 rounded-lg border border-[#A7F3D0] bg-[#ECFDF5] px-3 py-2 text-xs font-medium text-[#065F46]">
                  <Check className="h-3.5 w-3.5 shrink-0" />
                  <span>{builderNotice}</span>
                </div>
              )}

              {/* Name & description */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="space-y-1">
                  <label
                    htmlFor="cform-builder-name"
                    className="text-xs font-semibold text-slate-700"
                  >
                    Form name
                  </label>
                  <input
                    id="cform-builder-name"
                    type="text"
                    value={draftName}
                    onChange={(e) => {
                      setDraftName(e.target.value);
                      if (builderError) setBuilderError(null);
                    }}
                    placeholder="e.g. New Customer & Order"
                    className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                  />
                </div>
                <div className="space-y-1">
                  <label
                    htmlFor="cform-builder-desc"
                    className="text-xs font-semibold text-slate-700"
                  >
                    Description <span className="font-normal text-slate-400">(optional)</span>
                  </label>
                  <input
                    id="cform-builder-desc"
                    type="text"
                    value={draftDesc}
                    onChange={(e) => setDraftDesc(e.target.value)}
                    placeholder="Short note shown at the top of the form"
                    className="h-9 w-full rounded-md border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                  />
                </div>
              </div>

              {/* Step 1: Select tables */}
              <div className="space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <h3 className="text-xs font-semibold text-slate-800">
                    1. Target tables{' '}
                    <span className="font-normal text-slate-500">
                      ({draftTables.length} selected)
                    </span>
                  </h3>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {allTables.map(({ sheet, table }) => {
                    const key = tableBindingKey({ sheetId: sheet.id, tableId: table.id });
                    const checked = draftTables.some((b) => tableBindingKey(b) === key);
                    const fieldCount = getTableColumnFields(table, sheet).filter(
                      (c) => !isTableColumnCalculated(table, c.col),
                    ).length;
                    return (
                      <label
                        key={key}
                        className={`flex items-center gap-2.5 rounded-lg border px-3 py-2 cursor-pointer transition-colors ${
                          checked
                            ? 'border-[#0D6E52] bg-[#ECFDF5]/60'
                            : 'border-slate-200 bg-white hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => handleToggleTable(sheet.id, table.id)}
                          className="h-4 w-4 rounded border-slate-300 accent-[#0D6E52]"
                        />
                        <div className="min-w-0 flex-1">
                          <div className="text-xs font-semibold text-slate-800 truncate">
                            {table.name}
                          </div>
                          <div className="text-[10.5px] text-slate-500 truncate">
                            {sheet.name} · {fieldCount} editable {fieldCount === 1 ? 'field' : 'fields'}
                          </div>
                        </div>
                      </label>
                    );
                  })}
                </div>
              </div>

              {/* Step 2: Pick & link fields */}
              {resolvedDraftTables.length > 0 && (
                <div className="space-y-3 border-t border-slate-200 pt-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h3 className="text-xs font-semibold text-slate-800">
                        2. Select &amp; link fields ({draftInputs.length})
                      </h3>
                      <p className="text-[11px] text-slate-500">
                        Click fields below to add them, or link fields across tables so one entry
                        populates all of them.
                      </p>
                    </div>
                  </div>

                  {/* Auto-link suggestion banner */}
                  {linkableGroups.length > 0 && (
                    <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#A7F3D0] bg-[#ECFDF5] px-3 py-2">
                      <div className="text-[11.5px] text-[#065F46]">
                        <span className="font-semibold">Matching fields detected:</span>{' '}
                        {linkableGroups.map((g) => g.label).join(', ')}
                      </div>
                      <button
                        type="button"
                        onClick={handleLinkAllMatching}
                        className="inline-flex h-7 items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 text-[11px] font-medium text-white hover:bg-[#095540] cursor-pointer shrink-0"
                      >
                        <Link2 className="h-3 w-3" />
                        Link all matching fields
                      </button>
                    </div>
                  )}

                  {/* Selected Form Inputs */}
                  {draftInputs.length > 0 && (
                    <div className="space-y-2">
                      {draftInputs.map((inp, idx) => {
                        const isLinked = inp.targets.length > 1;
                        // Build linkable options: unselected fields + other inputs
                        const linkOptions: Array<{ value: string; label: string; group: string }> = [];
                        for (const tInfo of availableFieldsByTable) {
                          for (const c of tInfo.unselectedCols) {
                            linkOptions.push({
                              value: `avail:${tInfo.sheet.id}::${tInfo.table.id}::${c.col}`,
                              label: `${tInfo.table.name}.${c.name}`,
                              group: 'Add & link field',
                            });
                          }
                        }
                        for (const other of draftInputs) {
                          if (other.id === inp.id) continue;
                          linkOptions.push({
                            value: `input:${other.id}`,
                            label: `${other.label} (${other.targets
                              .map((t) => {
                                const r = resolveTargetField(workbook, t);
                                return r ? `${r.table.name}.${r.fieldName}` : t.fieldName;
                              })
                              .join(', ')})`,
                            group: 'Merge with existing input',
                          });
                        }

                        return (
                          <div
                            key={inp.id}
                            className={`rounded-lg border p-2.5 space-y-2 ${
                              isLinked
                                ? 'border-[#A7F3D0] bg-[#ECFDF5]/35'
                                : 'border-slate-200 bg-white'
                            }`}
                          >
                            <div className="flex flex-wrap items-center gap-2">
                              <div className="flex items-center gap-0.5 shrink-0">
                                <button
                                  type="button"
                                  disabled={idx === 0}
                                  onClick={() => handleMoveInput(idx, -1)}
                                  className="flex h-6 w-6 items-center justify-center rounded text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                                  title="Move up"
                                  aria-label="Move up"
                                >
                                  <ArrowUp className="h-3 w-3" />
                                </button>
                                <button
                                  type="button"
                                  disabled={idx === draftInputs.length - 1}
                                  onClick={() => handleMoveInput(idx, 1)}
                                  className="flex h-6 w-6 items-center justify-center rounded text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30 cursor-pointer"
                                  title="Move down"
                                  aria-label="Move down"
                                >
                                  <ArrowDown className="h-3 w-3" />
                                </button>
                              </div>

                              <input
                                type="text"
                                value={inp.label}
                                onChange={(e) => {
                                  const nextLabel = e.target.value;
                                  setDraftInputs((prev) =>
                                    prev.map((item) =>
                                      item.id === inp.id ? { ...item, label: nextLabel } : item,
                                    ),
                                  );
                                }}
                                aria-label="Input label"
                                placeholder="Field label"
                                className="h-7 flex-1 min-w-[140px] rounded border border-slate-300 bg-white px-2 text-xs font-medium text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-1 focus:ring-[#0D6E52]/30"
                              />

                              <label className="inline-flex items-center gap-1 text-[11px] text-slate-600 cursor-pointer shrink-0">
                                <input
                                  type="checkbox"
                                  checked={Boolean(inp.required)}
                                  onChange={(e) => {
                                    const req = e.target.checked;
                                    setDraftInputs((prev) =>
                                      prev.map((item) =>
                                        item.id === inp.id ? { ...item, required: req } : item,
                                      ),
                                    );
                                  }}
                                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                                />
                                Required
                              </label>

                              <button
                                type="button"
                                onClick={() => handleRemoveInput(inp.id)}
                                className="flex h-7 w-7 items-center justify-center rounded text-slate-400 hover:bg-rose-50 hover:text-rose-600 cursor-pointer shrink-0"
                                title="Remove input from form"
                                aria-label="Remove input from form"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </div>

                            {/* Target field chips + link dropdown + optional dropdown selector */}
                            <div className="flex flex-wrap items-center gap-1.5 pl-1">
                              {inp.targets.map((tg) => {
                                const resolved = resolveTargetField(workbook, tg);
                                const label = resolved
                                  ? `${resolved.table.name}.${resolved.fieldName}`
                                  : `${tg.fieldName || 'Field'} (missing)`;
                                return (
                                  <span
                                    key={targetFieldKey(tg)}
                                    className={`inline-flex items-center gap-1 rounded px-2 py-0.5 text-[10.5px] font-medium ${
                                      isLinked
                                        ? 'bg-white text-[#065F46] ring-1 ring-[#A7F3D0]'
                                        : 'bg-slate-100 text-slate-700'
                                    }`}
                                  >
                                    {isLinked && <Link2 className="h-2.5 w-2.5 shrink-0" />}
                                    <span className="font-mono">{label}</span>
                                    {isLinked && (
                                      <button
                                        type="button"
                                        onClick={() => handleUnlinkTarget(inp.id, tg)}
                                        className="ml-0.5 rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                                        title="Unlink into its own separate input"
                                        aria-label={`Unlink ${label}`}
                                      >
                                        <Unlink2 className="h-2.5 w-2.5" />
                                      </button>
                                    )}
                                    {isLinked && (
                                      <button
                                        type="button"
                                        onClick={() => handleRemoveTarget(inp.id, tg)}
                                        className="rounded p-0.5 text-slate-400 hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                                        title="Remove target from this input"
                                        aria-label={`Remove ${label}`}
                                      >
                                        <X className="h-2.5 w-2.5" />
                                      </button>
                                    )}
                                  </span>
                                );
                              })}

                              {linkOptions.length > 0 && (
                                <select
                                  value=""
                                  onChange={(e) => handleLinkTargetIntoInput(inp.id, e.target.value)}
                                  aria-label={`Link another field to ${inp.label}`}
                                  className="h-6 max-w-[200px] rounded border border-dashed border-[#0D6E52]/50 bg-white px-1.5 text-[10.5px] font-medium text-[#065F46] cursor-pointer focus:border-[#0D6E52] focus:outline-none"
                                >
                                  <option value="">+ Link field…</option>
                                  <optgroup label="Add & link unselected field">
                                    {linkOptions
                                      .filter((o) => o.value.startsWith('avail:'))
                                      .map((o) => (
                                        <option key={o.value} value={o.value}>
                                          {o.label}
                                        </option>
                                      ))}
                                  </optgroup>
                                  {linkOptions.some((o) => o.value.startsWith('input:')) && (
                                    <optgroup label="Merge with another input">
                                      {linkOptions
                                        .filter((o) => o.value.startsWith('input:'))
                                        .map((o) => (
                                          <option key={o.value} value={o.value}>
                                            {o.label}
                                          </option>
                                        ))}
                                    </optgroup>
                                  )}
                                </select>
                              )}

                              <div className="inline-flex items-center gap-1 ml-auto">
                                <ChevronDownSquare className="h-3 w-3 text-slate-400" />
                                <select
                                  value={inp.dropdownId ?? ''}
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setDraftInputs((prev) =>
                                      prev.map((item) =>
                                        item.id === inp.id
                                          ? { ...item, dropdownId: val || undefined }
                                          : item,
                                      ),
                                    );
                                  }}
                                  aria-label={`Dropdown for ${inp.label}`}
                                  className="h-6 max-w-[165px] rounded border border-slate-200 bg-white px-1.5 text-[10.5px] text-slate-600 cursor-pointer focus:border-[#0D6E52] focus:outline-none"
                                >
                                  <option value="">Auto dropdown</option>
                                  <option value="__none__">Manual text only</option>
                                  {allDropdowns.map((dd) => (
                                    <option key={dd.id} value={dd.id}>
                                      {dd.name}
                                    </option>
                                  ))}
                                </select>
                              </div>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  )}

                  {/* Available unselected fields per table */}
                  <div className="space-y-2 rounded-lg border border-slate-200 bg-slate-50/60 p-3">
                    <div className="text-[11px] font-semibold text-slate-700">
                      Available fields to add
                    </div>
                    {availableFieldsByTable.map(({ sheet, table, unselectedCols, calcCols }) => (
                      <div key={tableBindingKey({ sheetId: sheet.id, tableId: table.id })} className="space-y-1">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-[11px] font-medium text-slate-700">
                            {table.name}{' '}
                            <span className="text-slate-400 font-normal">({sheet.name})</span>
                          </span>
                          {unselectedCols.length > 0 && (
                            <button
                              type="button"
                              onClick={() => handleAddAllFieldsForTable(sheet.id, table.id)}
                              className="text-[10.5px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                            >
                              + Add all ({unselectedCols.length})
                            </button>
                          )}
                        </div>
                        {unselectedCols.length === 0 ? (
                          <div className="text-[10.5px] text-slate-400 italic">
                            All editable fields added.
                          </div>
                        ) : (
                          <div className="flex flex-wrap gap-1.5">
                            {unselectedCols.map((c) => {
                              const ddId = getTableColumnDropdown(table, c.col);
                              return (
                                <button
                                  key={c.col}
                                  type="button"
                                  onClick={() =>
                                    handleAddSingleField(sheet.id, table.id, c.col, c.name, ddId)
                                  }
                                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                                >
                                  <Plus className="h-3 w-3 opacity-70" />
                                  {c.name}
                                </button>
                              );
                            })}
                          </div>
                        )}
                        {calcCols.length > 0 && (
                          <div className="text-[10px] text-slate-400 flex items-center gap-1 pt-0.5">
                            <Calculator className="h-2.5 w-2.5" />
                            Auto-calculated (auto-fills on submit):{' '}
                            {calcCols.map((c) => c.name).join(', ')}
                          </div>
                        )}
                      </div>
                    ))}
                  </div>
                </div>
              )}

              <div className="flex items-center justify-end gap-2 border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={() => {
                    setView('list');
                    setBuilderError(null);
                  }}
                  className="h-9 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="h-9 rounded-md bg-[#0D6E52] px-4 text-xs font-medium text-white hover:bg-[#095540] cursor-pointer"
                >
                  {editingId ? 'Save Changes' : 'Save Form'}
                </button>
              </div>
            </form>
          )}
        </div>
      </div>
    </div>
  );
};
