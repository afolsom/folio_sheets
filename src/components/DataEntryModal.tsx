import { ArrowRight, Database, ListPlus, Table2, X } from 'lucide-react';
import React, { useEffect } from 'react';

export interface DataEntryModalProps {
  open: boolean;
  hasWorkbook: boolean;
  tableCount: number;
  customFormCount?: number;
  activeTableName: string | null;
  sqliteConnectedName: string | null;
  sqliteTableCount: number;
  workspaceDbCount: number;
  onClose: () => void;
  onSelectTableForms: () => void;
  onSelectCustomForms?: () => void;
  onSelectSqliteEditor: () => void;
}

export const DataEntryModal: React.FC<DataEntryModalProps> = ({
  open,
  hasWorkbook,
  tableCount,
  customFormCount = 0,
  activeTableName,
  sqliteConnectedName,
  sqliteTableCount,
  workspaceDbCount,
  onClose,
  onSelectTableForms,
  onSelectCustomForms,
  onSelectSqliteEditor,
}) => {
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

  if (!open) return null;

  const tableActionLabel = !hasWorkbook
    ? 'Open a spreadsheet first'
    : tableCount === 0
      ? 'Create a table & start'
      : activeTableName
        ? `Add row to ${activeTableName}`
        : `Add row (${tableCount} ${tableCount === 1 ? 'table' : 'tables'})`;

  const sqliteActionLabel = sqliteConnectedName
    ? `${sqliteConnectedName} (${sqliteTableCount} ${sqliteTableCount === 1 ? 'table' : 'tables'})`
    : workspaceDbCount > 0
      ? `Open editor (${workspaceDbCount} DB ${workspaceDbCount === 1 ? 'file' : 'files'})`
      : 'Open SQLite editor';

  const customFormActionLabel = !hasWorkbook
    ? 'Open a spreadsheet first'
    : tableCount === 0
      ? 'Create a table first'
      : customFormCount > 0
        ? `Open forms (${customFormCount})`
        : 'Create custom form';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="Data Entry"
    >
      <div className="flex w-full max-w-[780px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <ListPlus className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">Data Entry</h2>
              <p className="text-[11px] text-slate-500 truncate">
                Choose how you want to add or update table data.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer shrink-0"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Choices */}
        <div className={`grid grid-cols-1 ${onSelectCustomForms ? 'sm:grid-cols-3' : 'sm:grid-cols-2'} gap-3 p-4`}>
          <button
            type="button"
            disabled={!hasWorkbook}
            onClick={() => {
              onClose();
              onSelectTableForms();
            }}
            className={`group flex flex-col justify-between rounded-xl border p-4 text-left transition-all ${
              hasWorkbook
                ? 'border-slate-200 bg-white hover:border-[#0D6E52] hover:bg-[#ECFDF5]/40 hover:shadow-sm cursor-pointer focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/30'
                : 'border-slate-200 bg-slate-50 opacity-60 cursor-not-allowed'
            }`}
          >
            <div>
              <div className="mb-3 flex h-10 w-10 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
                <Table2 className="h-5 w-5" />
              </div>
              <h3 className="text-sm font-semibold text-slate-900">Table Forms</h3>
              <p className="mt-1 text-xs leading-relaxed text-slate-600">
                Enter rows with a clean form, column dropdowns, and automatic calculated
                formulas.
              </p>
            </div>
            <div className="mt-4 flex items-center justify-between gap-2 border-t border-slate-100 pt-2.5 text-xs font-medium text-[#0D6E52]">
              <span className="truncate">{tableActionLabel}</span>
              {hasWorkbook && (
                <ArrowRight className="h-3.5 w-3.5 shrink-0 transition-transform group-hover:translate-x-0.5" />
              )}
            </div>
          </button>

          {onSelectCustomForms && (
            <button
              type="button"
              disabled={!hasWorkbook || tableCount === 0}
              onClick={() => {
                onClose();
                onSelectCustomForms();
              }}
              className={`group flex flex-col justify-between rounded-xl border p-4 text-left transition-all ${
                hasWorkbook && tableCount > 0
                  ? 'border-slate-200 bg-white hover:border-[#0D6E52] hover:bg-[#ECFDF5]/40 hover:shadow-sm cursor-pointer focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/30'
                  : 'border-slate-200 bg-slate-50 opacity-60 cursor-not-allowed'
              }`}
            >
              <div>
                <div className="mb-3 flex h-10 w-10 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
                  <ListPlus className="h-5 w-5" />
                </div>
                <h3 className="text-sm font-semibold text-slate-900">Custom Forms</h3>
                <p className="mt-1 text-xs leading-relaxed text-slate-600">
                  Build reusable forms that fill selected fields across multiple tables and link
                  shared values.
                </p>
              </div>
              <div className="mt-4 flex items-center justify-between gap-2 border-t border-slate-100 pt-2.5 text-xs font-medium text-[#0D6E52]">
                <span className="truncate">{customFormActionLabel}</span>
                {hasWorkbook && tableCount > 0 && (
                  <ArrowRight className="h-3.5 w-3.5 shrink-0 transition-transform group-hover:translate-x-0.5" />
                )}
              </div>
            </button>
          )}

          <button
            type="button"
            onClick={() => {
              onClose();
              onSelectSqliteEditor();
            }}
            className="group flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-4 text-left transition-all hover:border-[#0D6E52] hover:bg-[#ECFDF5]/40 hover:shadow-sm cursor-pointer focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/30"
          >
            <div>
              <div className="mb-3 flex h-10 w-10 items-center justify-center rounded-lg bg-slate-100 text-slate-700 transition-colors group-hover:bg-[#ECFDF5] group-hover:text-[#0D6E52]">
                <Database className="h-5 w-5" />
              </div>
              <h3 className="text-sm font-semibold text-slate-900">SQLite Editor</h3>
              <p className="mt-1 text-xs leading-relaxed text-slate-600">
                Write SQL queries, edit database tables directly, and pull results straight into a
                worksheet.
              </p>
            </div>
            <div className="mt-4 flex items-center justify-between gap-2 border-t border-slate-100 pt-2.5 text-xs font-medium text-[#0D6E52]">
              <span className="truncate">{sqliteActionLabel}</span>
              <ArrowRight className="h-3.5 w-3.5 shrink-0 transition-transform group-hover:translate-x-0.5" />
            </div>
          </button>
        </div>

        <div className="flex justify-end border-t border-slate-100 bg-slate-50/70 px-4 py-2.5">
          <button
            type="button"
            onClick={onClose}
            className="h-8 rounded-md border border-slate-200 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Cancel
          </button>
        </div>
      </div>
    </div>
  );
};
