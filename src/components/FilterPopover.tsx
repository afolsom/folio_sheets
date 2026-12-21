import { ArrowDownZA, ArrowUpAZ, Filter, Search, X } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import type { FilterOption } from '../spreadsheet/filterUtils';

interface FilterPopoverProps {
  colLabel: string;
  headerText: string;
  anchorRect: DOMRect;
  options: FilterOption[];
  /** Currently allowed values for this column, or undefined if column is unfiltered */
  selectedValues: string[] | undefined;
  onApply: (values: string[] | null) => void;
  onSort: (asc: boolean) => void;
  onClose: () => void;
}

export const FilterPopover: React.FC<FilterPopoverProps> = ({
  colLabel,
  headerText,
  anchorRect,
  options,
  selectedValues,
  onApply,
  onSort,
  onClose,
}) => {
  const panelRef = useRef<HTMLDivElement>(null);
  const searchRef = useRef<HTMLInputElement>(null);
  const [search, setSearch] = useState('');

  // Initialize checked set: if unfiltered, check all values that are currently available (count > 0)
  // or all values if none are filtered out yet.
  const [checked, setChecked] = useState<Set<string>>(() => {
    if (selectedValues !== undefined) {
      return new Set(selectedValues);
    }
    const available = options.filter((o) => o.count > 0);
    return new Set((available.length > 0 ? available : options).map((o) => o.value));
  });

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    const onOutside = (e: MouseEvent | TouchEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('[data-filter-btn]')) return;
      if (panelRef.current && !panelRef.current.contains(target as Node)) {
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    document.addEventListener('mousedown', onOutside);
    document.addEventListener('touchstart', onOutside);
    return () => {
      document.removeEventListener('keydown', onKeyDown, true);
      document.removeEventListener('mousedown', onOutside);
      document.removeEventListener('touchstart', onOutside);
    };
  }, [onClose]);

  useEffect(() => {
    if (typeof window !== 'undefined' && window.innerWidth >= 640) {
      requestAnimationFrame(() => searchRef.current?.focus());
    }
  }, []);

  const filteredOptions = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return options;
    return options.filter((o) => o.label.toLowerCase().includes(q));
  }, [options, search]);

  const handleToggleValue = (value: string) => {
    setChecked((prev) => {
      const next = new Set(prev);
      if (next.has(value)) next.delete(value);
      else next.add(value);
      return next;
    });
  };

  const handleSelectAllVisible = () => {
    setChecked((prev) => {
      const next = new Set(prev);
      for (const opt of filteredOptions) next.add(opt.value);
      return next;
    });
  };

  const handleClearVisible = () => {
    setChecked((prev) => {
      const next = new Set(prev);
      for (const opt of filteredOptions) next.delete(opt.value);
      return next;
    });
  };

  const handleApply = () => {
    const allValues = options.map((o) => o.value);
    const allChecked = allValues.length > 0 && allValues.every((v) => checked.has(v));
    if (allChecked && selectedValues === undefined) {
      onClose();
      return;
    }
    if (allChecked) {
      onApply(null); // Clear filter on this column
    } else {
      onApply(Array.from(checked));
    }
    onClose();
  };

  // Compute safe desktop viewport position anchored below the header cell
  const isMobile = typeof window !== 'undefined' && window.innerWidth < 640;
  const popStyle: React.CSSProperties = useMemo(() => {
    if (isMobile) {
      return {};
    }
    const width = 272;
    const estHeight = 390;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    let left = anchorRect.left;
    if (left + width > vw - 12) left = vw - width - 12;
    if (left < 12) left = 12;
    let top = anchorRect.bottom + 4;
    if (top + estHeight > vh - 12) {
      top = Math.max(12, Math.min(vh - estHeight - 12, anchorRect.top - estHeight - 4));
    }
    return { left, top, width };
  }, [anchorRect, isMobile]);

  const isColFiltered = selectedValues !== undefined;

  return (
    <div
      ref={panelRef}
      role="dialog"
      aria-label={`Filter column ${colLabel}`}
      onMouseDown={(e) => e.stopPropagation()}
      onTouchStart={(e) => e.stopPropagation()}
      onClick={(e) => e.stopPropagation()}
      style={popStyle}
      className={
        isMobile
          ? 'fixed inset-x-3 bottom-3 z-50 flex max-h-[78vh] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl'
          : 'fixed z-50 flex max-h-[420px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl'
      }
    >
      {/* Header */}
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-3 py-2 shrink-0">
        <div className="flex items-center gap-1.5 min-w-0">
          <Filter className={`h-3.5 w-3.5 shrink-0 ${isColFiltered ? 'text-[#0D6E52]' : 'text-slate-400'}`} />
          <span className="truncate text-xs font-semibold text-slate-900">
            {headerText ? headerText : `Column ${colLabel}`}
          </span>
          <span className="shrink-0 text-[11px] font-mono text-slate-400">
            {colLabel}
          </span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="rounded p-1 text-slate-400 hover:bg-slate-200 hover:text-slate-700 cursor-pointer"
          aria-label="Close filter menu"
        >
          <X className="h-3.5 w-3.5" />
        </button>
      </div>

      {/* Sort actions */}
      <div className="grid grid-cols-2 gap-1 border-b border-slate-100 p-1.5 shrink-0">
        <button
          type="button"
          onClick={() => {
            onSort(true);
            onClose();
          }}
          className="inline-flex items-center justify-center gap-1.5 rounded-md px-2 py-2 sm:py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
        >
          <ArrowUpAZ className="h-3.5 w-3.5 text-slate-500" />
          Sort A–Z
        </button>
        <button
          type="button"
          onClick={() => {
            onSort(false);
            onClose();
          }}
          className="inline-flex items-center justify-center gap-1.5 rounded-md px-2 py-2 sm:py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
        >
          <ArrowDownZA className="h-3.5 w-3.5 text-slate-500" />
          Sort Z–A
        </button>
      </div>

      {/* Search & Select all / Clear */}
      <div className="px-2.5 pt-2 pb-1.5 space-y-1.5 border-b border-slate-100 shrink-0">
        <div className="relative">
          <Search className="pointer-events-none absolute left-2.5 top-1/2 -translate-y-1/2 h-3.5 w-3.5 text-slate-400" />
          <input
            ref={searchRef}
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Filter values…"
            className="w-full h-9 sm:h-7 rounded-md border border-slate-300 bg-white pl-8 pr-7 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
          />
          {search && (
            <button
              type="button"
              onClick={() => setSearch('')}
              className="absolute right-1.5 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:text-slate-600 cursor-pointer"
              aria-label="Clear search"
            >
              <X className="h-3 w-3" />
            </button>
          )}
        </div>
        <div className="flex items-center justify-between text-[11px]">
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={handleSelectAllVisible}
              className="font-medium text-[#0D6E52] hover:underline cursor-pointer"
            >
              Select all
            </button>
            <button
              type="button"
              onClick={handleClearVisible}
              className="font-medium text-slate-500 hover:text-slate-800 hover:underline cursor-pointer"
            >
              Clear
            </button>
          </div>
          <span className="text-slate-400 tabular-nums">
            {checked.size} of {options.length}
          </span>
        </div>
      </div>

      {/* Distinct Values Checklist */}
      <div className="flex-1 overflow-y-auto px-1.5 py-1 grid-scroll min-h-[100px]">
        {filteredOptions.length === 0 ? (
          <div className="py-6 text-center text-xs text-slate-400">
            No matching values in this range
          </div>
        ) : (
          filteredOptions.map((opt) => {
            const isChecked = checked.has(opt.value);
            const mutedByOtherFilter = opt.count === 0 && !isChecked;
            return (
              <div
                key={opt.value === '' ? '__blank__' : opt.value}
                className={`group flex items-center justify-between gap-2 rounded-md px-2 py-2 sm:py-1 text-xs hover:bg-slate-50 ${
                  mutedByOtherFilter ? 'opacity-55' : ''
                }`}
              >
                <label className="flex flex-1 items-center gap-2 min-w-0 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={isChecked}
                    onChange={() => handleToggleValue(opt.value)}
                    className="h-4 w-4 sm:h-3.5 sm:w-3.5 shrink-0 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52] cursor-pointer"
                  />
                  <span
                    className={`truncate ${
                      opt.value === '' ? 'italic text-slate-500' : 'text-slate-800'
                    }`}
                    title={opt.label}
                  >
                    {opt.label}
                  </span>
                </label>

                <div className="flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      setChecked(new Set([opt.value]));
                    }}
                    className="hidden sm:inline-block opacity-0 group-hover:opacity-100 focus:opacity-100 text-[10px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                  >
                    Only
                  </button>
                  <span className="text-[11px] text-slate-400 tabular-nums">
                    {opt.count}
                  </span>
                </div>
              </div>
            );
          })
        )}
      </div>

      {/* Footer Actions */}
      <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-2.5 py-2 shrink-0">
        {isColFiltered ? (
          <button
            type="button"
            onClick={() => {
              onApply(null);
              onClose();
            }}
            className="text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline cursor-pointer"
          >
            Clear filter
          </button>
        ) : (
          <button
            type="button"
            onClick={onClose}
            className="text-xs font-medium text-slate-500 hover:text-slate-800 cursor-pointer"
          >
            Cancel
          </button>
        )}

        <div className="flex items-center gap-1.5">
          {isColFiltered && (
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              Cancel
            </button>
          )}
          <button
            type="button"
            onClick={handleApply}
            className="rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
          >
            Apply
          </button>
        </div>
      </div>
    </div>
  );
};
