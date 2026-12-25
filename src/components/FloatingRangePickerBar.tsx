import { Check, Crosshair, X } from 'lucide-react';
import React from 'react';
import { formatPickReference, type RangePickKind } from '../spreadsheet/rangePicker';
import type { NormalizedRange } from '../spreadsheet/types';

interface FloatingRangePickerBarProps {
  label: string;
  kind: RangePickKind;
  sheetName: string;
  pickedRange: NormalizedRange;
  onConfirm: () => void;
  onCancel: () => void;
}

export const FloatingRangePickerBar: React.FC<FloatingRangePickerBarProps> = ({
  label,
  kind,
  sheetName,
  pickedRange,
  onConfirm,
  onCancel,
}) => {
  const refText = formatPickReference(sheetName, pickedRange, kind);
  const rows = kind === 'cell' ? 1 : Math.abs(pickedRange.maxRow - pickedRange.minRow) + 1;
  const cols = kind === 'cell' ? 1 : Math.abs(pickedRange.maxCol - pickedRange.minCol) + 1;
  const sizeHint = kind === 'cell' ? 'Single cell' : `${rows}×${cols}`;

  return (
    <div
      role="region"
      aria-label={label}
      data-range-picker-bar="true"
      className="pointer-events-none absolute inset-x-0 top-3 z-[60] flex justify-center px-3"
    >
      <div className="pointer-events-auto flex max-w-full flex-wrap items-center justify-between gap-2 sm:gap-3 rounded-xl border border-[#0D6E52]/35 bg-white/95 dark:bg-slate-900/95 dark:border-emerald-500/40 px-3 py-2 shadow-lg backdrop-blur-sm transition-all duration-150">
        <div className="flex items-center gap-2 min-w-0">
          <div className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] dark:bg-emerald-950/60 dark:text-emerald-300">
            <Crosshair className="h-3.5 w-3.5" />
          </div>
          <div className="min-w-0">
            <div className="truncate text-xs font-semibold text-slate-900 dark:text-slate-100 leading-tight">
              {label}
            </div>
            <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400 leading-tight mt-0.5">
              <span className="truncate font-mono tabular-nums font-semibold text-[#065F46] dark:text-emerald-300 max-w-[200px] sm:max-w-[260px]">
                {refText}
              </span>
              <span aria-hidden="true">·</span>
              <span className="shrink-0 tabular-nums">{sizeHint}</span>
              <span aria-hidden="true" className="hidden md:inline">·</span>
              <span className="hidden md:inline truncate">
                Switch sheets via bottom tabs
              </span>
            </div>
          </div>
        </div>

        <div className="flex items-center gap-1.5 shrink-0 ml-auto">
          <button
            type="button"
            onClick={onCancel}
            className="inline-flex h-9 sm:h-7 items-center gap-1 rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-3 sm:px-2.5 text-xs font-medium text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-700 whitespace-nowrap shrink-0 cursor-pointer transition-colors"
            title="Cancel selection (Escape)"
          >
            <X className="h-3.5 w-3.5" />
            Cancel
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className="inline-flex h-9 sm:h-7 items-center gap-1 rounded-lg bg-[#0D6E52] hover:bg-[#0A5842] dark:bg-emerald-600 dark:hover:bg-emerald-500 px-3 text-xs font-semibold text-white whitespace-nowrap shrink-0 cursor-pointer transition-colors"
            title="Confirm selection (Enter)"
          >
            <Check className="h-3.5 w-3.5" />
            {kind === 'cell' ? 'Use cell' : 'Use range'}
          </button>
        </div>
      </div>
    </div>
  );
};
