import { AlertTriangle, Columns3, Database, X } from 'lucide-react';
import React, { useEffect, useState } from 'react';

export interface SqlNewColumnOption {
  qIdx: number;
  name: string;
}

export interface SqlNewColumnsModalProps {
  open: boolean;
  tableName: string;
  sourceFileName: string;
  matchedCount: number;
  preservedManualCount: number;
  newColumns: SqlNewColumnOption[];
  overlappingTableName: string | null;
  onCancel: () => void;
  onSkipAndRefresh: () => void;
  onAddAndRefresh: (selectedQIndices: number[]) => void;
}

export const SqlNewColumnsModal: React.FC<SqlNewColumnsModalProps> = ({
  open,
  tableName,
  sourceFileName,
  matchedCount,
  preservedManualCount,
  newColumns,
  overlappingTableName,
  onCancel,
  onSkipAndRefresh,
  onAddAndRefresh,
}) => {
  const [selected, setSelected] = useState<Set<number>>(() => new Set());

  useEffect(() => {
    if (!open) return;
    setSelected(new Set(newColumns.map((c) => c.qIdx)));
  }, [open, newColumns]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onCancel();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onCancel]);

  if (!open) return null;

  const allSelected = newColumns.length > 0 && selected.size === newColumns.length;
  const canAdd = selected.size > 0 && !overlappingTableName;

  const toggleCol = (qIdx: number) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(qIdx)) next.delete(qIdx);
      else next.add(qIdx);
      return next;
    });
  };

  const toggleAll = () => {
    if (allSelected) setSelected(new Set());
    else setSelected(new Set(newColumns.map((c) => c.qIdx)));
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onCancel();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="New columns found in SQLite query"
    >
      <div className="flex w-full max-w-[460px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <Database className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">
                New query {newColumns.length === 1 ? 'column' : 'columns'} found
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {tableName} · {sourceFileName}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer shrink-0"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="space-y-3 p-4">
          <p className="text-xs leading-relaxed text-slate-600">
            The refreshed SQLite query includes{' '}
            <span className="font-semibold text-slate-800">{newColumns.length}</span>{' '}
            {newColumns.length === 1 ? 'field that is' : 'fields that are'} not currently in{' '}
            <span className="font-semibold text-slate-800">{tableName}</span>. Would you like to
            expand the table to add {newColumns.length === 1 ? 'it' : 'them'}?
          </p>

          <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="flex items-center gap-1.5 text-[11px] font-semibold text-slate-700">
                <Columns3 className="h-3.5 w-3.5 text-[#0D6E52]" />
                Select fields to add
              </span>
              {newColumns.length > 1 && (
                <button
                  type="button"
                  onClick={toggleAll}
                  className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                >
                  {allSelected ? 'Clear all' : 'Select all'}
                </button>
              )}
            </div>
            <div className="max-h-48 overflow-y-auto space-y-1 grid-scroll">
              {newColumns.map((col) => {
                const checked = selected.has(col.qIdx);
                return (
                  <label
                    key={col.qIdx}
                    className={`flex items-center gap-2 rounded-md border px-2.5 py-1.5 text-xs transition-colors cursor-pointer ${
                      checked
                        ? 'border-[#0D6E52]/35 bg-white text-slate-900'
                        : 'border-slate-200/80 bg-white/60 text-slate-500 hover:bg-white'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleCol(col.qIdx)}
                      className="h-3.5 w-3.5 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52] cursor-pointer"
                    />
                    <span className="font-mono text-[11px] truncate">{col.name}</span>
                  </label>
                );
              })}
            </div>
          </div>

          <p className="text-[11px] leading-relaxed text-slate-500">
            {matchedCount > 0 ? (
              <>
                <span className="font-medium text-slate-700">{matchedCount}</span> matching{' '}
                {matchedCount === 1 ? 'field' : 'fields'} will be refreshed.
              </>
            ) : (
              'No existing fields match this query.'
            )}
            {preservedManualCount > 0 && (
              <>
                {' '}
                Your <span className="font-medium text-slate-700">{preservedManualCount}</span>{' '}
                manually added {preservedManualCount === 1 ? 'field' : 'fields'} will be kept
                untouched.
              </>
            )}
          </p>

          {overlappingTableName && (
            <div className="flex items-start gap-2 rounded-lg border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-800">
              <AlertTriangle className="h-3.5 w-3.5 mt-0.5 shrink-0 text-amber-600" />
              <span>
                Expanding rightwards would overlap table{' '}
                <span className="font-semibold">{overlappingTableName}</span>. Move or resize that
                table first, or refresh without adding.
              </span>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-end gap-2 border-t border-slate-200 bg-slate-50/60 px-4 py-3">
          <button
            type="button"
            onClick={onCancel}
            className="h-8 rounded-md px-3 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            onClick={onSkipAndRefresh}
            className="h-8 rounded-md border border-slate-300 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
          >
            Refresh without adding
          </button>
          <button
            type="button"
            disabled={!canAdd}
            onClick={() => onAddAndRefresh(Array.from(selected))}
            className={`h-8 rounded-md px-3 text-xs font-semibold text-white transition-colors ${
              canAdd
                ? 'bg-[#0D6E52] hover:bg-[#095941] cursor-pointer'
                : 'bg-slate-300 cursor-not-allowed'
            }`}
          >
            Add {selected.size > 0 ? `${selected.size} ` : ''}and refresh
          </button>
        </div>
      </div>
    </div>
  );
};
