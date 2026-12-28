import { Check, Copy, Database, FileCode2, Pencil, RefreshCw, Unlink2, X } from 'lucide-react';
import React, { useEffect, useState } from 'react';
import type { SheetSqlSource } from '../spreadsheet/types';

export interface SqlQueryInspectorModalProps {
  open: boolean;
  targetLabel: string;
  source: SheetSqlSource;
  refreshing: boolean;
  onClose: () => void;
  onRefresh: () => void;
  onEditInSqlEditor: () => void;
  onChooseSqlFile?: () => void;
  onUnlink: () => void;
}

export const SqlQueryInspectorModal: React.FC<SqlQueryInspectorModalProps> = ({
  open,
  targetLabel,
  source,
  refreshing,
  onClose,
  onRefresh,
  onEditInSqlEditor,
  onChooseSqlFile,
  onUnlink,
}) => {
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!open) {
      setCopied(false);
      return;
    }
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

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(source.query);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      // Clipboard unavailable in restricted context
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label="Saved SQL Query"
    >
      <div className="flex w-full max-w-[540px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <Database className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">
                Saved SQL Query
              </h2>
              <p className="text-[11px] text-slate-500 truncate">{targetLabel}</p>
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

        {/* Body */}
        <div className="space-y-3 p-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
            <div className="rounded-lg border border-slate-200 bg-slate-50/70 px-3 py-2 min-w-0">
              <div className="text-[10px] font-medium uppercase tracking-wide text-slate-400">
                Database file
              </div>
              <div
                className="mt-0.5 font-medium text-slate-800 truncate"
                title={source.sourcePath ?? source.fileName}
              >
                {source.fileName}
              </div>
              {source.sourcePath && source.sourcePath !== source.fileName && (
                <div className="text-[10px] text-slate-500 truncate" title={source.sourcePath}>
                  {source.sourcePath}
                </div>
              )}
            </div>
            <div className="rounded-lg border border-slate-200 bg-slate-50/70 px-3 py-2 min-w-0">
              <div className="text-[10px] font-medium uppercase tracking-wide text-slate-400">
                Last refreshed
              </div>
              <div className="mt-0.5 font-medium text-slate-800 truncate">
                {source.lastRefreshedAt || '—'}
              </div>
            </div>
          </div>

          {(source.sqlFilePath || source.sqlFileName) && (
            <div className="flex items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
              <div className="flex items-center gap-2 min-w-0">
                <FileCode2 className="h-4 w-4 shrink-0 text-[#0D6E52]" />
                <div className="min-w-0">
                  <div className="font-semibold truncate">
                    {source.sqlFileName || source.sqlFilePath}
                  </div>
                  {source.sqlFilePath && source.sqlFilePath !== source.sqlFileName && (
                    <div className="text-[10px] opacity-80 truncate" title={source.sqlFilePath}>
                      {source.sqlFilePath}
                    </div>
                  )}
                </div>
              </div>
              <span className="text-[10px] font-medium uppercase tracking-wide shrink-0">
                Linked .sql
              </span>
            </div>
          )}

          <div className="space-y-1.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold text-slate-700">SQL query</span>
              <button
                type="button"
                onClick={() => void handleCopy()}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:border-slate-300 hover:bg-slate-50 hover:text-slate-900 cursor-pointer"
              >
                {copied ? (
                  <>
                    <Check className="h-3 w-3 text-[#0D6E52]" />
                    <span className="text-[#0D6E52]">Copied</span>
                  </>
                ) : (
                  <>
                    <Copy className="h-3 w-3" />
                    <span>Copy SQL</span>
                  </>
                )}
              </button>
            </div>
            <pre className="max-h-56 overflow-auto rounded-lg border border-slate-200 bg-slate-950 px-3 py-2.5 font-mono text-[12px] leading-relaxed text-emerald-100 whitespace-pre-wrap break-words select-text grid-scroll">
              {source.query}
            </pre>
          </div>

          <p className="text-[11px] leading-relaxed text-slate-500">
            Unlinking removes the refresh connection while keeping all spreadsheet data, styles,
            and formulas. You can undo with Ctrl/Cmd+Z.
          </p>
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50/60 px-4 py-3">
          <button
            type="button"
            onClick={() => {
              onClose();
              onUnlink();
            }}
            className="inline-flex h-8 items-center gap-1.5 rounded-md border border-red-200 bg-white px-3 text-xs font-medium text-red-600 hover:bg-red-50 hover:border-red-300 cursor-pointer"
          >
            <Unlink2 className="h-3.5 w-3.5" />
            <span>Unlink query</span>
          </button>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="h-8 rounded-md px-3 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900 cursor-pointer"
            >
              Close
            </button>
            {onChooseSqlFile && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onChooseSqlFile();
                }}
                className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
              >
                <FileCode2 className="h-3.5 w-3.5" />
                <span>Choose .sql file…</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                onClose();
                onEditInSqlEditor();
              }}
              className="inline-flex h-8 items-center gap-1.5 rounded-md border border-[#0D6E52]/35 bg-[#ECFDF5] px-3 text-xs font-semibold text-[#065F46] hover:border-[#0D6E52]/60 hover:bg-[#D1FAE5] cursor-pointer"
            >
              {source.sqlFilePath ? <FileCode2 className="h-3.5 w-3.5" /> : <Pencil className="h-3.5 w-3.5" />}
              <span>{source.sqlFilePath ? 'Open .sql in IDE' : 'Edit in SQL editor'}</span>
            </button>
            <button
              type="button"
              disabled={refreshing}
              onClick={() => {
                onClose();
                onRefresh();
              }}
              className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#095941] disabled:opacity-60 cursor-pointer"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${refreshing ? 'animate-spin' : ''}`} />
              <span>{refreshing ? 'Refreshing…' : 'Refresh now'}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
