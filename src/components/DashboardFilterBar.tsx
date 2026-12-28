import { ChevronDown, ChevronLeft, Filter, Plus, RotateCcw, Search, Table2, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  formatPivotLabel,
  getPivotFilterOptions,
  resolvePivotSource,
} from '../spreadsheet/pivotTableUtils';
import { getTableColumnFields, type ResolvedTableLocation } from '../spreadsheet/tableUtils';
import type { DashboardTableFilter, EvalValue, WorkbookData } from '../spreadsheet/types';

function makeFilterSummary(
  allowedValues: string[] | null,
  options: string[],
  missingTable: boolean,
  missingField: boolean,
): { text: string; active: boolean } {
  if (missingTable) return { text: 'Table missing', active: false };
  if (missingField) return { text: 'Field missing', active: false };
  if (allowedValues === null) return { text: 'All', active: false };
  if (options.length > 0 && allowedValues.length >= options.length) {
    return { text: 'All', active: false };
  }
  if (allowedValues.length === 0) return { text: 'None', active: true };
  if (allowedValues.length === 1) {
    return { text: formatPivotLabel(allowedValues[0]), active: true };
  }
  return { text: `${allowedValues.length} selected`, active: true };
}

interface DashboardFilterChipProps {
  filter: DashboardTableFilter;
  options: string[];
  missingTable: boolean;
  missingField: boolean;
  defaultOpen?: boolean;
  readOnly?: boolean;
  onChange: (allowedValues: string[] | null) => void;
  onRemove: () => void;
}

const DashboardFilterChip: React.FC<DashboardFilterChipProps> = ({
  filter,
  options,
  missingTable,
  missingField,
  defaultOpen = false,
  readOnly = false,
  onChange,
  onRemove,
}) => {
  const [open, setOpen] = useState(defaultOpen);
  const [query, setQuery] = useState('');
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onDocDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) setOpen(false);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [open]);

  const activeSet = useMemo(
    () => (filter.allowedValues === null ? new Set(options) : new Set(filter.allowedValues)),
    [filter.allowedValues, options],
  );

  const filteredOpts = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return options;
    return options.filter((o) => formatPivotLabel(o).toLowerCase().includes(q));
  }, [options, query]);

  const isMissing = missingTable || missingField;
  const { text: summaryText, active: isNarrowed } = makeFilterSummary(
    filter.allowedValues,
    options,
    missingTable,
    missingField,
  );

  const toggleVal = (val: string) => {
    const next = new Set(activeSet);
    if (next.has(val)) next.delete(val);
    else next.add(val);
    if (next.size === options.length && options.every((o) => next.has(o))) onChange(null);
    else onChange(Array.from(next));
  };

  return (
    <div ref={ref} className="relative shrink-0">
      <div
        className={`inline-flex h-7 items-center rounded-md border text-xs transition-colors ${
          isMissing
            ? 'border-amber-300 bg-amber-50 text-amber-900'
            : isNarrowed
              ? 'border-[#0D6E52]/55 bg-[#ECFDF5] text-[#065F46]'
              : 'border-slate-300 bg-white text-slate-700 hover:border-[#0D6E52]/60'
        }`}
      >
          <button
          type="button"
          onClick={() => !isMissing && setOpen((o) => !o)}
          disabled={isMissing}
          className={`inline-flex h-full items-center gap-1.5 pl-2 ${
            readOnly ? 'pr-2' : 'pr-1.5'
          } min-w-0 max-w-[260px] whitespace-nowrap ${
            isMissing ? 'cursor-default' : 'cursor-pointer'
          }`}
          title={`${filter.tableName} · ${filter.field}: ${summaryText}`}
        >
          <Filter className="h-3 w-3 shrink-0 opacity-70" />
          <span className="truncate font-semibold">
            {filter.tableName}
            <span className="mx-1 font-normal opacity-50">·</span>
            {filter.field}:
          </span>
          <span
            className={`truncate font-medium ${
              isNarrowed ? 'text-[#065F46]' : isMissing ? 'text-amber-800' : 'text-slate-500'
            }`}
          >
            {summaryText}
          </span>
          {!isMissing && <ChevronDown className="h-3 w-3 shrink-0 opacity-60" />}
        </button>
        {!readOnly && (
          <button
            type="button"
            onClick={onRemove}
            className={`inline-flex h-full items-center justify-center rounded-r-md px-1.5 border-l cursor-pointer ${
              isMissing
                ? 'border-amber-200 text-amber-700 hover:bg-amber-100'
                : isNarrowed
                  ? 'border-[#0D6E52]/20 text-[#065F46]/70 hover:bg-[#D1FAE5] hover:text-red-700'
                  : 'border-slate-200 text-slate-400 hover:bg-slate-100 hover:text-red-600'
            }`}
            aria-label={`Remove dashboard filter ${filter.tableName} ${filter.field}`}
            title="Remove filter"
          >
            <X className="h-3 w-3" />
          </button>
        )}
      </div>

      {open && !isMissing && (
        <div className="absolute left-0 top-full z-40 mt-1.5 w-60 rounded-lg border border-slate-200 bg-white shadow-xl overflow-hidden">
          <div className="flex items-center justify-between gap-2 border-b border-slate-100 bg-slate-50 px-2.5 py-1.5 text-[10px]">
            <span className="truncate font-semibold text-slate-700">
              {filter.tableName} · {filter.field}
            </span>
            <span className="shrink-0 tabular-nums text-slate-400">
              {activeSet.size}/{options.length}
            </span>
          </div>
          <div className="flex items-center gap-1.5 border-b border-slate-200 px-2.5 py-1.5">
            <Search className="h-3 w-3 text-slate-400 shrink-0" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder={`Search ${filter.field}...`}
              className="w-full bg-transparent text-[11px] text-slate-900 placeholder:text-slate-400 focus:outline-none"
              autoFocus
            />
          </div>
          <div className="flex items-center justify-between border-b border-slate-100 bg-slate-50 px-2.5 py-1 text-[10px]">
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
          <div className="max-h-56 overflow-y-auto p-1 space-y-0.5">
            {filteredOpts.length === 0 ? (
              <div className="px-2 py-3 text-center text-[11px] text-slate-400">
                No matching values
              </div>
            ) : (
              filteredOpts.map((opt) => (
                <label
                  key={opt === '' ? '__blank__' : opt}
                  className="flex items-center gap-2 rounded px-2 py-1 text-[11px] text-slate-700 hover:bg-slate-100 cursor-pointer select-none"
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

export interface DashboardAddFilterButtonProps {
  allTables: ResolvedTableLocation[];
  usedTableIds: Set<string>;
  existingFilters: DashboardTableFilter[];
  evalCache: Map<string, Record<string, EvalValue>>;
  label?: string;
  align?: 'left' | 'right';
  buttonClassName?: string;
  onAddFilter: (entry: { tableId: string; tableSheetId: string; tableName: string; field: string }) => void;
}

export const DashboardAddFilterButton: React.FC<DashboardAddFilterButtonProps> = ({
  allTables,
  usedTableIds,
  existingFilters,
  evalCache,
  label = 'Filter',
  align = 'right',
  buttonClassName,
  onAddFilter,
}) => {
  const [open, setOpen] = useState(false);
  const [selectedTableId, setSelectedTableId] = useState<string | null>(null);
  const [query, setQuery] = useState('');
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onDocDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) {
        setOpen(false);
        setSelectedTableId(null);
        setQuery('');
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setOpen(false);
        setSelectedTableId(null);
        setQuery('');
      }
    };
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [open]);

  // Sort tables used on this dashboard first
  const sortedTables = useMemo(() => {
    return [...allTables].sort((a, b) => {
      const aUsed = usedTableIds.has(a.table.id) ? 0 : 1;
      const bUsed = usedTableIds.has(b.table.id) ? 0 : 1;
      if (aUsed !== bUsed) return aUsed - bUsed;
      return a.table.name.localeCompare(b.table.name);
    });
  }, [allTables, usedTableIds]);

  const selectedEntry = useMemo(
    () => (selectedTableId ? allTables.find((t) => t.table.id === selectedTableId) ?? null : null),
    [allTables, selectedTableId],
  );

  const availableFields = useMemo(() => {
    if (!selectedEntry) return [];
    const used = new Set(
      existingFilters
        .filter((f) => f.tableId === selectedEntry.table.id)
        .map((f) => f.field.toLowerCase()),
    );
    return getTableColumnFields(
      selectedEntry.table,
      selectedEntry.sheet,
      evalCache.get(selectedEntry.sheet.id),
    )
      .map((c) => c.name)
      .filter((n) => Boolean(n) && !used.has(n.toLowerCase()));
  }, [selectedEntry, existingFilters, evalCache]);

  const filteredFields = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return availableFields;
    return availableFields.filter((f) => f.toLowerCase().includes(q));
  }, [availableFields, query]);

  const handleToggleOpen = () => {
    if (open) {
      setOpen(false);
      setSelectedTableId(null);
      setQuery('');
      return;
    }
    setOpen(true);
    setQuery('');
    // If only one table exists (or exactly one table is used on this dashboard), jump right to its fields
    const usedMatches = sortedTables.filter((t) => usedTableIds.has(t.table.id));
    if (sortedTables.length === 1) {
      setSelectedTableId(sortedTables[0].table.id);
    } else if (usedMatches.length === 1 && sortedTables.length > 0) {
      setSelectedTableId(usedMatches[0].table.id);
    } else {
      setSelectedTableId(null);
    }
  };

  return (
    <div ref={ref} className="relative shrink-0">
      <button
        type="button"
        disabled={allTables.length === 0}
        onClick={handleToggleOpen}
        className={
          buttonClassName ??
          'inline-flex h-7 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap'
        }
        title={
          allTables.length === 0
            ? 'Create a structured table on a worksheet first to add dashboard filters'
            : 'Add a dashboard-wide filter for a table'
        }
      >
        <Plus className="h-3.5 w-3.5" />
        <Filter className="h-3 w-3" />
        <span className={label === 'Filter' ? 'hidden sm:inline' : ''}>{label}</span>
      </button>

      {open && (
        <div
          className={`absolute ${
            align === 'right' ? 'right-0' : 'left-0'
          } top-full z-40 mt-1.5 w-60 rounded-lg border border-slate-200 bg-white shadow-xl overflow-hidden`}
        >
          {!selectedEntry ? (
            <>
              <div className="border-b border-slate-100 bg-slate-50 px-2.5 py-1.5 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                Choose table to filter
              </div>
              <div className="max-h-56 overflow-y-auto p-1 space-y-0.5">
                {sortedTables.map((entry) => {
                  const onDash = usedTableIds.has(entry.table.id);
                  return (
                    <button
                      key={entry.table.id}
                      type="button"
                      onClick={() => {
                        setSelectedTableId(entry.table.id);
                        setQuery('');
                      }}
                      className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                    >
                      <Table2 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                      <div className="min-w-0 flex-1">
                        <div className="truncate font-medium">{entry.table.name}</div>
                        <div className="truncate text-[10px] text-slate-400">
                          {entry.sheet.name}
                          {onDash ? ' · on this dashboard' : ''}
                        </div>
                      </div>
                    </button>
                  );
                })}
              </div>
            </>
          ) : (
            <>
              <div className="flex items-center gap-1.5 border-b border-slate-100 bg-slate-50 px-2 py-1.5">
                {sortedTables.length > 1 && (
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedTableId(null);
                      setQuery('');
                    }}
                    className="rounded p-0.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer shrink-0"
                    aria-label="Back to tables"
                    title="Choose a different table"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" />
                  </button>
                )}
                <div className="min-w-0 flex-1">
                  <div className="truncate text-[11px] font-semibold text-slate-800">
                    {selectedEntry.table.name}
                  </div>
                  <div className="text-[10px] text-slate-400">Pick a column to filter</div>
                </div>
              </div>
              {availableFields.length > 6 && (
                <div className="flex items-center gap-1.5 border-b border-slate-200 px-2.5 py-1.5">
                  <Search className="h-3 w-3 text-slate-400 shrink-0" />
                  <input
                    type="text"
                    value={query}
                    onChange={(e) => setQuery(e.target.value)}
                    placeholder="Search columns..."
                    className="w-full bg-transparent text-[11px] text-slate-900 placeholder:text-slate-400 focus:outline-none"
                    autoFocus
                  />
                </div>
              )}
              <div className="max-h-52 overflow-y-auto p-1 space-y-0.5">
                {filteredFields.length === 0 ? (
                  <div className="px-2 py-3 text-center text-[11px] text-slate-400">
                    {availableFields.length === 0
                      ? 'All columns are already filtered.'
                      : 'No matching columns'}
                  </div>
                ) : (
                  filteredFields.map((f) => (
                    <button
                      key={f}
                      type="button"
                      onClick={() => {
                        onAddFilter({
                          tableId: selectedEntry.table.id,
                          tableSheetId: selectedEntry.sheet.id,
                          tableName: selectedEntry.table.name,
                          field: f,
                        });
                        setOpen(false);
                        setSelectedTableId(null);
                        setQuery('');
                      }}
                      className="flex w-full items-center gap-1.5 rounded px-2 py-1 text-left text-[11px] text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                    >
                      <Filter className="h-3 w-3 shrink-0 opacity-60" />
                      <span className="truncate">{f}</span>
                    </button>
                  ))
                )}
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
};

interface DashboardFilterBarProps {
  filters: DashboardTableFilter[];
  allTables: ResolvedTableLocation[];
  usedTableIds: Set<string>;
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
  justAddedKey: string | null;
  readOnly?: boolean;
  onChangeFilter: (index: number, allowedValues: string[] | null) => void;
  onRemoveFilter: (index: number) => void;
  onAddFilter: (entry: { tableId: string; tableSheetId: string; tableName: string; field: string }) => void;
  onResetAll: () => void;
}

export const DashboardFilterBar: React.FC<DashboardFilterBarProps> = ({
  filters,
  allTables,
  usedTableIds,
  workbook,
  evalCache,
  justAddedKey,
  readOnly = false,
  onChangeFilter,
  onRemoveFilter,
  onAddFilter,
  onResetAll,
}) => {
  const tableById = useMemo(() => {
    const map = new Map<string, ResolvedTableLocation>();
    for (const entry of allTables) map.set(entry.table.id, entry);
    return map;
  }, [allTables]);

  // Compute distinct value options grouped per table (one resolvePivotSource per table)
  const optionsByFilterKey = useMemo(() => {
    const out = new Map<
      string,
      { options: string[]; missingTable: boolean; missingField: boolean }
    >();
    const fieldsByTable = new Map<string, string[]>();
    for (const f of filters) {
      const list = fieldsByTable.get(f.tableId) ?? [];
      list.push(f.field);
      fieldsByTable.set(f.tableId, list);
    }

    fieldsByTable.forEach((fields, tableId) => {
      const entry = tableById.get(tableId);
      if (!entry) {
        for (const field of fields) {
          out.set(`${tableId}::${field.toLowerCase()}`, {
            options: [],
            missingTable: true,
            missingField: false,
          });
        }
        return;
      }
      const source = resolvePivotSource(
        {
          kind: 'table',
          sheetId: entry.sheet.id,
          tableId: entry.table.id,
          tableName: entry.table.name,
        },
        workbook,
        evalCache,
      );
      const { filterOptions, missingFields } = getPivotFilterOptions(source, fields);
      const missingSet = new Set(missingFields.map((m) => m.toLowerCase()));
      for (const field of fields) {
        out.set(`${tableId}::${field.toLowerCase()}`, {
          options: filterOptions[field] ?? [],
          missingTable: false,
          missingField: missingSet.has(field.toLowerCase()),
        });
      }
    });

    return out;
  }, [filters, tableById, workbook, evalCache]);

  const hasNarrowedFilter = filters.some((f) => {
    if (f.allowedValues === null) return false;
    const meta = optionsByFilterKey.get(`${f.tableId}::${f.field.toLowerCase()}`);
    if (!meta || meta.missingTable || meta.missingField) return false;
    return meta.options.length === 0 || f.allowedValues.length < meta.options.length;
  });

  if (filters.length === 0) return null;

  return (
    <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-3.5 py-2 shrink-0 overflow-visible">
      <div className="flex flex-wrap items-center gap-1.5 min-w-0 flex-1">
        <span className="inline-flex items-center gap-1 pr-1 text-[10px] font-bold uppercase tracking-wider text-slate-400 whitespace-nowrap shrink-0">
          <Filter className="h-3 w-3" />
          Filters
        </span>

        {filters.map((flt, idx) => {
          const key = `${flt.tableId}::${flt.field.toLowerCase()}`;
          const meta = optionsByFilterKey.get(key) ?? {
            options: [],
            missingTable: false,
            missingField: false,
          };
          return (
            <DashboardFilterChip
              key={key}
              filter={flt}
              options={meta.options}
              missingTable={meta.missingTable}
              missingField={meta.missingField}
              defaultOpen={!readOnly && justAddedKey === key}
              readOnly={readOnly}
              onChange={(next) => onChangeFilter(idx, next)}
              onRemove={() => onRemoveFilter(idx)}
            />
          );
        })}

        {!readOnly && (
          <DashboardAddFilterButton
            allTables={allTables}
            usedTableIds={usedTableIds}
            existingFilters={filters}
            evalCache={evalCache}
            label="Add filter"
            align="left"
            buttonClassName="inline-flex h-7 items-center gap-1 rounded-md border border-dashed border-slate-300 bg-slate-50/70 px-2 text-[11px] font-medium text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
            onAddFilter={onAddFilter}
          />
        )}
      </div>

      {hasNarrowedFilter && (
        <button
          type="button"
          onClick={onResetAll}
          className="inline-flex h-7 items-center gap-1 rounded-md px-2 text-[11px] font-semibold text-slate-500 hover:bg-slate-100 hover:text-slate-900 cursor-pointer whitespace-nowrap shrink-0"
          title="Reset all dashboard filters to All"
        >
          <RotateCcw className="h-3 w-3" />
          Reset all
        </button>
      )}
    </div>
  );
};
