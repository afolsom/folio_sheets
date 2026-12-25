import { AlertCircle, Check, ChevronDownSquare, Plus, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  type DistinctValuesExtraction,
  MAX_DROPDOWN_RANGE_OPTIONS,
  getDropdownColorPreset,
  pickNextDropdownColor,
} from '../spreadsheet/dropdownUtils';
import type { CellDropdown, NormalizedRange } from '../spreadsheet/types';

export interface DropdownFromRangeCommitPayload {
  mode: 'create' | 'add';
  name: string;
  targetDropdownId: string | null;
  selectedLabels: string[];
  applyToSelection: boolean;
  ranges: NormalizedRange[];
}

interface DropdownFromRangeModalProps {
  open: boolean;
  initialMode: 'create' | 'add';
  initialTargetDropdownId?: string | null;
  dropdowns: CellDropdown[];
  ranges: NormalizedRange[];
  extraction: DistinctValuesExtraction | null;
  onConfirm: (payload: DropdownFromRangeCommitPayload) => void;
  onClose: () => void;
}

export const DropdownFromRangeModal: React.FC<DropdownFromRangeModalProps> = ({
  open,
  initialMode,
  initialTargetDropdownId = null,
  dropdowns,
  ranges,
  extraction,
  onConfirm,
  onClose,
}) => {
  const hasExisting = dropdowns.length > 0;
  const [mode, setMode] = useState<'create' | 'add'>(
    initialMode === 'add' && hasExisting ? 'add' : 'create',
  );
  const [name, setName] = useState('');
  const [targetDropdownId, setTargetDropdownId] = useState<string>('');
  const [checkedSet, setCheckedSet] = useState<Set<string>>(() => new Set());
  const [applyToSelection, setApplyToSelection] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const nameInputRef = useRef<HTMLInputElement>(null);

  // Initialize cleanly each time the modal opens
  useEffect(() => {
    if (!open || !extraction) return;
    const nextMode: 'create' | 'add' =
      initialMode === 'add' && dropdowns.length > 0 ? 'add' : 'create';
    const nextTargetId =
      initialTargetDropdownId && dropdowns.some((d) => d.id === initialTargetDropdownId)
        ? initialTargetDropdownId
        : dropdowns[0]?.id ?? '';

    setMode(nextMode);
    setName(extraction.suggestedName);
    setTargetDropdownId(nextTargetId);
    setApplyToSelection(true);
    setError(null);
    setCheckedSet(new Set(extraction.values.map((v) => v.toLowerCase())));

    if (nextMode === 'create') {
      requestAnimationFrame(() => nameInputRef.current?.select());
    }
  }, [open, initialMode, initialTargetDropdownId, dropdowns, extraction]);

  // Escape closes the modal
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose]);

  const targetDropdown = useMemo(
    () =>
      mode === 'add'
        ? dropdowns.find((d) => d.id === targetDropdownId) ?? dropdowns[0] ?? null
        : null,
    [mode, dropdowns, targetDropdownId],
  );

  const existingLowerSet = useMemo(() => {
    const set = new Set<string>();
    if (!targetDropdown) return set;
    for (const opt of targetDropdown.options) {
      const k = opt.label.trim().toLowerCase();
      if (k) set.add(k);
    }
    return set;
  }, [targetDropdown]);

  const { availableValues, duplicateCount, checkedLabels, colorByLower } = useMemo(() => {
    const vals = extraction?.values ?? [];
    const available: string[] = [];
    let dupes = 0;
    const selected: string[] = [];
    const colors = new Map<string, string>();
    const colorStart = targetDropdown ? targetDropdown.options.length : 0;

    for (const v of vals) {
      const lower = v.toLowerCase();
      if (mode === 'add' && existingLowerSet.has(lower)) {
        dupes++;
        continue;
      }
      available.push(v);
      if (checkedSet.has(lower)) {
        colors.set(lower, pickNextDropdownColor(colorStart + selected.length));
        selected.push(v);
      }
    }
    return {
      availableValues: available,
      duplicateCount: dupes,
      checkedLabels: selected,
      colorByLower: colors,
    };
  }, [extraction, mode, existingLowerSet, checkedSet, targetDropdown]);

  if (!open || !extraction) return null;

  const hasUsableValues = extraction.values.length > 0;
  const allAlreadyPresent =
    mode === 'add' && hasUsableValues && availableValues.length === 0;
  const canConfirm =
    mode === 'create'
      ? checkedLabels.length > 0 && name.trim().length > 0
      : Boolean(targetDropdown) &&
        (checkedLabels.length > 0 || (allAlreadyPresent && applyToSelection));

  const toggleValue = (value: string) => {
    const lower = value.toLowerCase();
    setCheckedSet((prev) => {
      const next = new Set(prev);
      if (next.has(lower)) next.delete(lower);
      else next.add(lower);
      return next;
    });
    setError(null);
  };

  const selectAllAvailable = () => {
    setCheckedSet(new Set(availableValues.map((v) => v.toLowerCase())));
    setError(null);
  };

  const clearAllAvailable = () => {
    setCheckedSet(new Set());
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (mode === 'create') {
      const trimmed = name.trim();
      if (!trimmed) {
        setError('Enter a name for the new dropdown.');
        nameInputRef.current?.focus();
        return;
      }
      if (checkedLabels.length === 0) {
        setError('Select at least one value to include.');
        return;
      }
      onConfirm({
        mode: 'create',
        name: trimmed,
        targetDropdownId: null,
        selectedLabels: checkedLabels,
        applyToSelection,
        ranges,
      });
      onClose();
      return;
    }

    if (!targetDropdown) {
      setError('Choose a target dropdown.');
      return;
    }
    if (checkedLabels.length === 0 && !(allAlreadyPresent && applyToSelection)) {
      setError('Select at least one new value to add.');
      return;
    }
    onConfirm({
      mode: 'add',
      name: targetDropdown.name,
      targetDropdownId: targetDropdown.id,
      selectedLabels: checkedLabels,
      applyToSelection,
      ranges,
    });
    onClose();
  };

  const cellCount = extraction.totalCells;
  const confirmLabel =
    mode === 'create'
      ? `Create dropdown`
      : checkedLabels.length > 0
        ? `Add ${checkedLabels.length} ${checkedLabels.length === 1 ? 'value' : 'values'}`
        : 'Apply dropdown';

  return (
    <div
      className="fixed inset-0 z-[1200] flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-3 sm:p-4"
      onMouseDown={onClose}
    >
      <form
        onSubmit={handleSubmit}
        role="dialog"
        aria-modal="true"
        aria-labelledby="dd-from-range-title"
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => e.stopPropagation()}
        className="flex max-h-[88vh] w-full max-w-md flex-col overflow-hidden rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 shadow-2xl"
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-800/40 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] dark:bg-emerald-950/60 dark:text-emerald-300">
              <ChevronDownSquare className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="dd-from-range-title"
                className="truncate text-sm font-semibold text-slate-900 dark:text-slate-100 leading-tight"
              >
                Dropdown from selection
              </h2>
              <div className="mt-0.5 flex flex-wrap items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
                <span className="font-mono tabular-nums font-medium text-slate-700 dark:text-slate-300">
                  {extraction.rangeLabel || 'Selection'}
                </span>
                <span aria-hidden="true">·</span>
                <span className="tabular-nums">
                  {extraction.totalDistinct}{' '}
                  {extraction.totalDistinct === 1 ? 'distinct value' : 'distinct values'}
                </span>
                {mode === 'add' && duplicateCount > 0 && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="tabular-nums">{duplicateCount} already in list</span>
                  </>
                )}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200 cursor-pointer transition-colors"
            aria-label="Close dialog"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex flex-1 min-h-0 flex-col gap-3.5 p-4 overflow-y-auto">
          {/* Segmented mode switch */}
          <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 dark:bg-slate-800 p-1 shrink-0">
            <button
              type="button"
              onClick={() => {
                setMode('create');
                setError(null);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                mode === 'create'
                  ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
              }`}
            >
              New dropdown
            </button>
            <button
              type="button"
              disabled={!hasExisting}
              onClick={() => {
                setMode('add');
                setError(null);
                if (!targetDropdownId && dropdowns[0]) {
                  setTargetDropdownId(dropdowns[0].id);
                }
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                !hasExisting
                  ? 'text-slate-400 dark:text-slate-600 cursor-not-allowed'
                  : mode === 'add'
                    ? 'bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 shadow-sm cursor-pointer'
                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200 cursor-pointer'
              }`}
            >
              Add to existing
            </button>
          </div>

          {/* Target name or existing dropdown selector */}
          {mode === 'create' ? (
            <div className="shrink-0">
              <label
                htmlFor="dd-from-range-name"
                className="block text-xs font-medium text-slate-700 dark:text-slate-300 mb-1"
              >
                Dropdown name
              </label>
              <input
                ref={nameInputRef}
                id="dd-from-range-name"
                type="text"
                value={name}
                onChange={(e) => {
                  setName(e.target.value);
                  setError(null);
                }}
                placeholder="e.g. Status, Owner, Region"
                className="w-full rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-3 py-2 text-base sm:text-xs text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
              />
            </div>
          ) : (
            <div className="shrink-0">
              <label
                htmlFor="dd-from-range-target"
                className="block text-xs font-medium text-slate-700 dark:text-slate-300 mb-1"
              >
                Target dropdown
              </label>
              <select
                id="dd-from-range-target"
                value={targetDropdown?.id ?? ''}
                onChange={(e) => {
                  setTargetDropdownId(e.target.value);
                  setError(null);
                }}
                className="w-full rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-2.5 py-2 text-base sm:text-xs text-slate-900 dark:text-slate-100 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
              >
                {dropdowns.map((dd) => (
                  <option key={dd.id} value={dd.id}>
                    {dd.name} ({dd.options.length}{' '}
                    {dd.options.length === 1 ? 'option' : 'options'})
                  </option>
                ))}
              </select>
            </div>
          )}

          {/* Optional warnings (formula errors / cap) */}
          {(extraction.truncated || extraction.skippedErrors > 0) && (
            <div className="space-y-1 text-[11px] text-amber-800 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/35 border border-amber-200 dark:border-amber-800/60 rounded-lg px-3 py-2 shrink-0">
              {extraction.truncated && (
                <div>
                  Showing the first {MAX_DROPDOWN_RANGE_OPTIONS} of{' '}
                  <span className="font-mono tabular-nums">{extraction.totalDistinct}</span>{' '}
                  distinct values (sorted A–Z). Select a smaller range to target specific entries.
                </div>
              )}
              {extraction.skippedErrors > 0 && (
                <div>
                  Skipped{' '}
                  <span className="font-mono tabular-nums">{extraction.skippedErrors}</span>{' '}
                  formula error {extraction.skippedErrors === 1 ? 'cell' : 'cells'}.
                </div>
              )}
            </div>
          )}

          {/* Value checklist */}
          <div className="flex flex-1 min-h-[160px] flex-col">
            <div className="mb-1.5 flex items-center justify-between gap-2 shrink-0">
              <span className="text-xs font-medium text-slate-700 dark:text-slate-300">
                Values to include (A–Z)
              </span>
              {availableValues.length > 0 && (
                <div className="flex items-center gap-2 text-[11px]">
                  <button
                    type="button"
                    onClick={selectAllAvailable}
                    className="font-medium text-[#0D6E52] dark:text-emerald-400 hover:underline cursor-pointer"
                  >
                    Select all
                  </button>
                  <span aria-hidden="true" className="text-slate-300 dark:text-slate-700">
                    /
                  </span>
                  <button
                    type="button"
                    onClick={clearAllAvailable}
                    className="font-medium text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-200 hover:underline cursor-pointer"
                  >
                    Clear
                  </button>
                </div>
              )}
            </div>

            {!hasUsableValues ? (
              <div className="flex flex-1 flex-col items-center justify-center rounded-lg border border-dashed border-slate-300 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/30 px-4 py-8 text-center">
                <p className="text-xs font-medium text-slate-600 dark:text-slate-300">
                  No usable values found in {extraction.rangeLabel || 'the selection'}
                </p>
                <p className="mt-1 text-[11px] text-slate-400 dark:text-slate-500">
                  Select cells containing text or numbers (blank cells and formula errors are skipped).
                </p>
              </div>
            ) : (
              <div className="flex-1 overflow-y-auto rounded-lg border border-slate-200 dark:border-slate-800 divide-y divide-slate-100 dark:divide-slate-800/80 grid-scroll max-h-[260px]">
                {extraction.values.map((val) => {
                  const lower = val.toLowerCase();
                  const isDupe = mode === 'add' && existingLowerSet.has(lower);
                  const checked = !isDupe && checkedSet.has(lower);
                  const colorId = colorByLower.get(lower);
                  const preset = colorId ? getDropdownColorPreset(colorId) : null;
                  return (
                    <label
                      key={lower}
                      className={`flex items-center gap-2.5 px-3 py-2 text-xs select-none transition-colors ${
                        isDupe
                          ? 'bg-slate-50/60 dark:bg-slate-800/25 text-slate-400 dark:text-slate-500 cursor-not-allowed'
                          : 'text-slate-800 dark:text-slate-100 hover:bg-slate-50 dark:hover:bg-slate-800/60 cursor-pointer'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        disabled={isDupe}
                        onChange={() => toggleValue(val)}
                        className="h-3.5 w-3.5 shrink-0 rounded border-slate-300 dark:border-slate-600 accent-[#0D6E52] disabled:opacity-50"
                      />
                      <span
                        aria-hidden="true"
                        className="h-2.5 w-2.5 shrink-0 rounded-full border border-black/10"
                        style={{
                          backgroundColor: preset
                            ? preset.dot
                            : isDupe
                              ? '#CBD5E1'
                              : '#E2E8F0',
                        }}
                      />
                      <span className="min-w-0 flex-1 truncate font-medium">{val}</span>
                      {isDupe && (
                        <span className="shrink-0 text-[11px] text-slate-400 dark:text-slate-500">
                          Already in list
                        </span>
                      )}
                    </label>
                  );
                })}
              </div>
            )}

            {allAlreadyPresent && targetDropdown && (
              <p className="mt-2 text-[11px] text-slate-500 dark:text-slate-400">
                All distinct values are already in “{targetDropdown.name}”.
                {applyToSelection
                  ? ' Confirming will apply the dropdown to your selected cells without adding duplicates.'
                  : ''}
              </p>
            )}
          </div>

          {/* Apply-to-selection toggle */}
          <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer select-none shrink-0 pt-0.5">
            <input
              type="checkbox"
              checked={applyToSelection}
              onChange={(e) => setApplyToSelection(e.target.checked)}
              className="h-3.5 w-3.5 shrink-0 rounded border-slate-300 dark:border-slate-600 accent-[#0D6E52]"
            />
            <span>
              Apply dropdown to selected cells{' '}
              <span className="text-slate-400 dark:text-slate-500 tabular-nums">
                ({cellCount.toLocaleString()} {cellCount === 1 ? 'cell' : 'cells'})
              </span>
            </span>
          </label>

          {error && (
            <div className="flex items-center gap-1.5 rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-3 py-2 text-xs text-red-700 dark:text-red-300 shrink-0">
              <AlertCircle className="h-3.5 w-3.5 shrink-0" />
              <span>{error}</span>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 border-t border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-800/40 px-4 py-3 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-9 sm:h-8 items-center justify-center rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-3.5 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-700 cursor-pointer whitespace-nowrap transition-colors"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={!canConfirm}
            className={`inline-flex h-9 sm:h-8 items-center justify-center gap-1.5 rounded-lg px-3.5 text-xs font-semibold text-white whitespace-nowrap transition-colors ${
              canConfirm
                ? 'bg-[#0D6E52] hover:bg-[#0A5842] dark:bg-emerald-600 dark:hover:bg-emerald-500 cursor-pointer'
                : 'bg-slate-300 dark:bg-slate-700 cursor-not-allowed'
            }`}
          >
            {mode === 'create' ? <Plus className="h-3.5 w-3.5" /> : <Check className="h-3.5 w-3.5" />}
            <span>{confirmLabel}</span>
          </button>
        </div>
      </form>
    </div>
  );
};
