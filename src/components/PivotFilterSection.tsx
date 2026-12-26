import { Filter, Plus, Search, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { formatPivotLabel } from '../spreadsheet/pivotTableUtils';
import type { PivotFilterField } from '../spreadsheet/types';

export interface FilterCheckboxDropdownProps {
  field: string;
  options: string[];
  allowedValues: string[] | null;
  onChange: (next: string[] | null) => void;
  onRemove: () => void;
  missing?: boolean;
  defaultOpen?: boolean;
}

export const FilterCheckboxDropdown: React.FC<FilterCheckboxDropdownProps> = ({
  field,
  options,
  allowedValues,
  onChange,
  onRemove,
  missing = false,
  defaultOpen = false,
}) => {
  const [open, setOpen] = useState(defaultOpen);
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

  const isFiltered =
    !missing &&
    allowedValues !== null &&
    (options.length === 0 || allowedValues.length < options.length);
  const summary = missing
    ? 'Field missing'
    : !isFiltered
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
          missing
            ? 'border-amber-300 dark:border-amber-700/70 bg-amber-50 dark:bg-amber-950/40 text-amber-900 dark:text-amber-200'
            : isFiltered
              ? 'border-[#0D6E52]/50 bg-[#ECFDF5] dark:bg-emerald-950/45 text-[#065F46] dark:text-emerald-200'
              : 'border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800/70 text-slate-800 dark:text-slate-100'
        }`}
      >
        <button
          type="button"
          onClick={() => !missing && setOpen((o) => !o)}
          disabled={missing}
          className={`flex flex-1 min-w-0 items-center gap-1.5 text-left ${
            missing ? 'cursor-default' : 'cursor-pointer'
          }`}
        >
          <Filter className="h-3 w-3 shrink-0 opacity-75" />
          <div className="min-w-0">
            <div className="font-medium truncate">{field}</div>
            <div className="text-[10px] opacity-75">
              {missing ? summary : `${summary} shown`}
            </div>
          </div>
        </button>
        <button
          type="button"
          onClick={onRemove}
          className="rounded p-0.5 text-slate-400 hover:text-red-600 dark:hover:text-red-400 cursor-pointer shrink-0"
          aria-label={`Remove filter ${field}`}
        >
          <X className="h-3 w-3" />
        </button>
      </div>

      {open && !missing && (
        <div className="mt-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg overflow-hidden">
          <div className="flex items-center gap-1.5 border-b border-slate-200 dark:border-slate-700 px-2 py-1.5">
            <Search className="h-3 w-3 text-slate-400 shrink-0" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder={`Search ${field}...`}
              className="w-full bg-transparent text-[11px] text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none"
              autoFocus
            />
          </div>
          <div className="flex items-center justify-between border-b border-slate-100 dark:border-slate-800 bg-slate-50 dark:bg-slate-800/60 px-2 py-1 text-[10px]">
            <button
              type="button"
              onClick={() => onChange(null)}
              className="font-semibold text-[#0D6E52] dark:text-emerald-400 hover:underline cursor-pointer"
            >
              Select all
            </button>
            <button
              type="button"
              onClick={() => onChange([])}
              className="font-medium text-slate-500 dark:text-slate-400 hover:text-slate-800 dark:hover:text-slate-100 hover:underline cursor-pointer"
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
                  className="flex items-center gap-2 rounded px-1.5 py-1 text-[11px] text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer select-none"
                >
                  <input
                    type="checkbox"
                    checked={activeSet.has(opt)}
                    onChange={() => toggleVal(opt)}
                    className="h-3 w-3 rounded border-slate-300 dark:border-slate-600 text-[#0D6E52] focus:ring-[#0D6E52]"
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

export interface PivotFilterSectionProps {
  fields: string[];
  filters: PivotFilterField[];
  filterOptions: Record<string, string[]>;
  onChange: (next: PivotFilterField[]) => void;
  onPickerOpenChange?: (open: boolean) => void;
  emptyText?: string;
  compact?: boolean;
}

export const PivotFilterSection: React.FC<PivotFilterSectionProps> = ({
  fields,
  filters,
  filterOptions,
  onChange,
  onPickerOpenChange,
  emptyText = 'Add a field to filter rows before aggregating.',
  compact = false,
}) => {
  const [pickerOpen, setPickerOpen] = useState(false);
  const [fieldQuery, setFieldQuery] = useState('');
  const [justAddedField, setJustAddedField] = useState<string | null>(null);
  const pickerRef = useRef<HTMLDivElement>(null);

  const setPickerState = (next: boolean) => {
    setPickerOpen(next);
    if (!next) setFieldQuery('');
    onPickerOpenChange?.(next);
  };

  useEffect(() => {
    if (!pickerOpen) return;
    const onDocDown = (e: MouseEvent) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target as Node)) {
        setPickerOpen(false);
        setFieldQuery('');
        onPickerOpenChange?.(false);
      }
    };
    document.addEventListener('mousedown', onDocDown);
    return () => document.removeEventListener('mousedown', onDocDown);
  }, [pickerOpen, onPickerOpenChange]);

  const fieldSet = useMemo(
    () => new Set(fields.map((f) => f.toLowerCase())),
    [fields],
  );
  const usedLower = useMemo(
    () => new Set(filters.map((f) => f.field.toLowerCase())),
    [filters],
  );
  const availableFields = useMemo(
    () => fields.filter((f) => !usedLower.has(f.toLowerCase())),
    [fields, usedLower],
  );
  const filteredAvailable = useMemo(() => {
    const q = fieldQuery.trim().toLowerCase();
    if (!q) return availableFields;
    return availableFields.filter((f) => f.toLowerCase().includes(q));
  }, [availableFields, fieldQuery]);

  const handleAddField = (field: string) => {
    setJustAddedField(field);
    setPickerState(false);
    onChange([...filters, { field, allowedValues: null }]);
  };

  return (
    <section className="space-y-1.5">
      <div className="flex items-center justify-between gap-2">
        <span
          className={`uppercase tracking-wider text-slate-400 ${
            compact ? 'text-[10px] font-bold text-slate-500' : 'text-[11px] font-semibold'
          }`}
        >
          Filters ({filters.length})
        </span>
        <div ref={pickerRef} className="relative">
          <button
            type="button"
            disabled={availableFields.length === 0}
            onClick={() => setPickerState(!pickerOpen)}
            className="inline-flex items-center gap-1 rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-2 py-0.5 text-[11px] font-medium text-slate-700 dark:text-slate-200 hover:border-[#0D6E52] hover:text-[#0D6E52] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap shrink-0"
          >
            <Plus className="h-3 w-3" />
            Filter
          </button>

          {pickerOpen && (
            <div className="absolute right-0 top-full z-30 mt-1 w-48 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg overflow-hidden">
              {availableFields.length > 6 && (
                <div className="flex items-center gap-1.5 border-b border-slate-200 dark:border-slate-700 px-2 py-1.5">
                  <Search className="h-3 w-3 text-slate-400 shrink-0" />
                  <input
                    type="text"
                    value={fieldQuery}
                    onChange={(e) => setFieldQuery(e.target.value)}
                    placeholder="Search fields..."
                    className="w-full bg-transparent text-[11px] text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none"
                    autoFocus
                  />
                </div>
              )}
              <div className="max-h-48 overflow-y-auto p-1 space-y-0.5">
                {filteredAvailable.length === 0 ? (
                  <div className="px-2 py-2 text-center text-[11px] text-slate-400">
                    No matching fields
                  </div>
                ) : (
                  filteredAvailable.map((f) => (
                    <button
                      key={f}
                      type="button"
                      onClick={() => handleAddField(f)}
                      className="flex w-full items-center gap-1.5 rounded px-2 py-1 text-left text-[11px] text-slate-700 dark:text-slate-200 hover:bg-[#ECFDF5] dark:hover:bg-emerald-950/40 hover:text-[#065F46] dark:hover:text-emerald-300 cursor-pointer"
                    >
                      <Filter className="h-3 w-3 shrink-0 opacity-60" />
                      <span className="truncate">{f}</span>
                    </button>
                  ))
                )}
              </div>
            </div>
          )}
        </div>
      </div>

      {filters.length === 0 ? (
        <div className="rounded-md border border-dashed border-slate-200 dark:border-slate-700 px-2.5 py-2 text-[11px] text-slate-400">
          {emptyText}
        </div>
      ) : (
        <div className="space-y-1.5">
          {filters.map((flt) => {
            const isMissing = !fieldSet.has(flt.field.toLowerCase());
            return (
              <FilterCheckboxDropdown
                key={flt.field}
                field={flt.field}
                options={filterOptions[flt.field] ?? []}
                allowedValues={flt.allowedValues}
                missing={isMissing}
                defaultOpen={justAddedField === flt.field}
                onChange={(next) =>
                  onChange(
                    filters.map((f) =>
                      f.field === flt.field ? { ...f, allowedValues: next } : f,
                    ),
                  )
                }
                onRemove={() => {
                  if (justAddedField === flt.field) setJustAddedField(null);
                  onChange(filters.filter((f) => f.field !== flt.field));
                }}
              />
            );
          })}
        </div>
      )}
    </section>
  );
};
