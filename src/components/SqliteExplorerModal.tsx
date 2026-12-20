import {
  ChevronDown,
  ChevronRight,
  Database,
  FilePlus,
  Play,
  Table2,
  Unplug,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  type SqliteQueryResult,
  type SqliteSession,
  type SqliteTableInfo,
  inferSheetNameFromSql,
} from '../spreadsheet/sqliteClient';
import type { WorkspaceEntry } from '../spreadsheet/types';

interface SqliteExplorerModalProps {
  open: boolean;
  session: SqliteSession | null;
  tables: SqliteTableInfo[];
  workspaceDbFiles: WorkspaceEntry[];
  hasActiveSheet: boolean;
  loading: boolean;
  errorMessage: string | null;
  onClose: () => void;
  onPickLocalDbFile: (file: File) => void;
  onOpenWorkspaceDb: (entry: WorkspaceEntry) => void;
  onDisconnect: () => void;
  onInsertResult: (
    result: SqliteQueryResult,
    tabName: string,
    mode: 'new-sheet' | 'replace-sheet',
    query: string,
  ) => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export const SqliteExplorerModal: React.FC<SqliteExplorerModalProps> = ({
  open,
  session,
  tables,
  workspaceDbFiles,
  hasActiveSheet,
  loading,
  errorMessage,
  onClose,
  onPickLocalDbFile,
  onOpenWorkspaceDb,
  onDisconnect,
  onInsertResult,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [expandedTable, setExpandedTable] = useState<string | null>(null);
  const [sql, setSql] = useState('');
  const [result, setResult] = useState<SqliteQueryResult | null>(null);
  const [queryError, setQueryError] = useState<string | null>(null);
  const [tabName, setTabName] = useState('SQL Query');
  const [insertMode, setInsertMode] = useState<'new-sheet' | 'replace-sheet'>('new-sheet');
  const [lastExecutedSql, setLastExecutedSql] = useState('');

  // Reset editor state when a different database is opened
  useEffect(() => {
    setResult(null);
    setQueryError(null);
    setLastExecutedSql('');
    if (session && tables.length > 0) {
      const first = tables[0];
      const initialSql = session.buildSelectPreview(first.name, 500);
      setSql(initialSql);
      setExpandedTable(first.name);
      setTabName(first.name.slice(0, 32));
    } else {
      setSql('');
      setExpandedTable(null);
      setTabName('SQL Query');
    }
  }, [session, tables]);

  useEffect(() => {
    if (!hasActiveSheet) setInsertMode('new-sheet');
  }, [hasActiveSheet]);

  const previewRows = useMemo(() => (result ? result.rows.slice(0, 100) : []), [result]);

  if (!open) return null;

  const runSql = (overrideSql?: string) => {
    if (!session) return;
    const text = overrideSql ?? sql;
    setQueryError(null);
    try {
      const res = session.runQuery(text);
      setResult(res);
      setLastExecutedSql(text.trim());
      if (res.columns.length > 0) {
        setTabName(inferSheetNameFromSql(text, tabName || 'SQL Query'));
      }
    } catch (err) {
      setResult(null);
      setLastExecutedSql('');
      setQueryError(err instanceof Error ? err.message : 'Query failed.');
    }
  };

  const handleSelectTable = (tableName: string) => {
    if (!session) return;
    const nextSql = session.buildSelectPreview(tableName, 500);
    setSql(nextSql);
    setExpandedTable(tableName);
    runSql(nextSql);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onPickLocalDbFile(file);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onClick={onClose}
    >
      <div
        className="flex h-[90vh] sm:h-[82vh] max-h-[760px] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-4 py-3 bg-slate-50/70 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <Database className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 truncate">
                {session ? session.fileName : 'SQLite Database'}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {session
                  ? `${formatBytes(session.byteSize)} · ${tables.length} ${tables.length === 1 ? 'table' : 'tables'} · Runs offline in browser`
                  : 'Connect a local .db or .sqlite file to inspect tables and run SQL queries'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap cursor-pointer"
            >
              <FilePlus className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">{session ? 'Change file' : 'Open .db file'}</span>
            </button>
            {session && (
              <button
                type="button"
                onClick={onDisconnect}
                className="inline-flex items-center gap-1 rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
                title="Disconnect database"
                aria-label="Disconnect database"
              >
                <Unplug className="h-4 w-4" />
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
              aria-label="Close SQLite Explorer"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Hidden DB File Picker */}
        <input
          ref={fileInputRef}
          type="file"
          accept=".db,.sqlite,.sqlite3,.s3db,application/x-sqlite3,application/vnd.sqlite3"
          onChange={handleFileChange}
          className="hidden"
        />

        {errorMessage && (
          <div className="border-b border-red-200 bg-red-50 px-4 py-2 text-xs text-red-700 shrink-0">
            {errorMessage}
          </div>
        )}

        {/* Body */}
        {loading ? (
          <div className="flex flex-1 items-center justify-center text-sm text-slate-500">
            Opening SQLite database…
          </div>
        ) : !session ? (
          <div className="flex flex-1 flex-col items-center justify-center p-6 text-center overflow-y-auto">
            <div className="mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ECFDF5] text-[#0D6E52]">
              <Database className="h-6 w-6" />
            </div>
            <h3 className="text-base font-semibold text-slate-900">
              Connect a SQLite database
            </h3>
            <p className="mt-1.5 max-w-md text-sm text-slate-500">
              Choose a local <span className="font-mono text-xs text-slate-700">.db</span>,{' '}
              <span className="font-mono text-xs text-slate-700">.sqlite</span>, or{' '}
              <span className="font-mono text-xs text-slate-700">.sqlite3</span> file. Everything runs locally on your device with no upload or sign-in.
            </p>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="mt-5 inline-flex items-center gap-2 rounded-lg bg-[#0D6E52] px-4 py-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] transition-colors cursor-pointer"
            >
              <Database className="h-3.5 w-3.5" />
              Choose SQLite file
            </button>

            {workspaceDbFiles.length > 0 && (
              <div className="mt-8 w-full max-w-md text-left">
                <div className="mb-2 text-xs font-medium text-slate-500">
                  Found in your connected folder
                </div>
                <div className="divide-y divide-slate-100 rounded-lg border border-slate-200 bg-white">
                  {workspaceDbFiles.map((entry) => (
                    <button
                      key={entry.path}
                      type="button"
                      onClick={() => onOpenWorkspaceDb(entry)}
                      className="flex w-full items-center justify-between gap-2 px-3 py-2.5 text-left text-xs hover:bg-[#ECFDF5] transition-colors cursor-pointer"
                    >
                      <span className="flex items-center gap-2 min-w-0">
                        <Database className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                        <span className="truncate font-medium text-slate-800">{entry.path}</span>
                      </span>
                      <span className="shrink-0 text-[11px] text-slate-400 tabular-nums">
                        {entry.size ? formatBytes(entry.size) : 'Open'}
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
        ) : (
          <div className="flex flex-1 flex-col md:flex-row min-h-0 overflow-hidden">
            {/* Left Pane: Tables & Schema */}
            <aside className="flex max-h-48 md:max-h-none md:w-64 shrink-0 flex-col border-b md:border-b-0 md:border-r border-slate-200 bg-slate-50/60 overflow-hidden">
              <div className="flex items-center justify-between px-3 py-2 border-b border-slate-200/80">
                <span className="text-xs font-semibold text-slate-700">Tables & Views</span>
                <span className="text-[11px] text-slate-400 tabular-nums">{tables.length}</span>
              </div>

              <div className="flex-1 overflow-y-auto p-1.5 grid-scroll">
                {tables.length === 0 ? (
                  <p className="px-3 py-4 text-xs text-slate-500">
                    No user tables found in this database.
                  </p>
                ) : (
                  tables.map((t) => {
                    const isOpen = expandedTable === t.name;
                    return (
                      <div key={t.name} className="mb-1">
                        <div
                          className={`group flex items-center gap-1 rounded-md px-1.5 py-1.5 text-xs transition-colors ${
                            isOpen
                              ? 'bg-[#ECFDF5] text-[#065F46]'
                              : 'text-slate-700 hover:bg-slate-200/60'
                          }`}
                        >
                          <button
                            type="button"
                            onClick={() => setExpandedTable(isOpen ? null : t.name)}
                            className="flex flex-1 items-center gap-1.5 min-w-0 text-left cursor-pointer"
                          >
                            {isOpen ? (
                              <ChevronDown className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                            ) : (
                              <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                            )}
                            <Table2
                              className={`h-3.5 w-3.5 shrink-0 ${
                                isOpen ? 'text-[#0D6E52]' : 'text-slate-500'
                              }`}
                            />
                            <span className="truncate font-medium">{t.name}</span>
                          </button>

                          <button
                            type="button"
                            onClick={() => handleSelectTable(t.name)}
                            className="rounded px-1.5 py-0.5 text-[11px] font-medium text-[#0D6E52] hover:bg-[#D1FAE5] shrink-0 cursor-pointer"
                            title={`Query ${t.name}`}
                          >
                            Query
                          </button>
                        </div>

                        {isOpen && (
                          <div className="ml-6 mt-0.5 mb-1.5 space-y-0.5 border-l border-slate-200 pl-2.5">
                            <div className="text-[11px] text-slate-400 pb-0.5 tabular-nums">
                              {t.type}
                              {t.rowCount !== null ? ` · ${t.rowCount.toLocaleString()} rows` : ''}
                            </div>
                            {t.columns.map((col) => (
                              <div
                                key={col.name}
                                className="flex items-center justify-between gap-2 text-[11px] text-slate-600 pr-2"
                              >
                                <span className="truncate font-mono">
                                  {col.name}
                                  {col.pk ? ' *' : ''}
                                </span>
                                <span className="shrink-0 text-[10px] text-slate-400 font-mono">
                                  {col.type}
                                </span>
                              </div>
                            ))}
                          </div>
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            </aside>

            {/* Right Pane: SQL Editor & Result Preview */}
            <div className="flex flex-1 flex-col min-w-0 min-h-0 overflow-hidden bg-white">
              {/* Query Editor */}
              <div className="border-b border-slate-200 p-3 shrink-0">
                <div className="flex items-center justify-between mb-1.5">
                  <label htmlFor="sqlite-query-input" className="text-xs font-semibold text-slate-700">
                    SQL Query
                  </label>
                  <div className="flex items-center gap-2">
                    <span className="hidden sm:inline text-[11px] text-slate-400">
                      Ctrl/Cmd + Enter to run
                    </span>
                    <button
                      type="button"
                      onClick={() => runSql()}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-3 py-1.5 text-xs font-semibold text-white hover:bg-slate-800 transition-colors cursor-pointer"
                    >
                      <Play className="h-3 w-3 fill-current" />
                      Run query
                    </button>
                  </div>
                </div>
                <textarea
                  id="sqlite-query-input"
                  value={sql}
                  onChange={(e) => setSql(e.target.value)}
                  onKeyDown={(e) => {
                    if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                      e.preventDefault();
                      runSql();
                    }
                  }}
                  rows={4}
                  placeholder={'SELECT * FROM "table_name" LIMIT 500;'}
                  className="w-full resize-y rounded-lg border border-slate-300 bg-slate-50/50 px-3 py-2 font-mono text-xs text-slate-900 leading-relaxed focus:border-[#0D6E52] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                  spellCheck={false}
                />
                {queryError && (
                  <p className="mt-2 text-xs text-red-600">{queryError}</p>
                )}
              </div>

              {/* Result Preview Table */}
              <div className="flex flex-1 flex-col min-h-0 overflow-hidden">
                {!result ? (
                  <div className="flex flex-1 items-center justify-center p-6 text-center text-xs text-slate-400">
                    Click <span className="font-semibold text-slate-600 mx-1">Query</span> on a table or run SQL above to preview results.
                  </div>
                ) : result.columns.length === 0 ? (
                  <div className="flex flex-1 items-center justify-center p-6 text-center text-xs text-slate-500">
                    {result.statementNote || 'No columns returned.'}
                  </div>
                ) : (
                  <>
                    <div className="flex items-center justify-between px-3 py-1.5 border-b border-slate-100 bg-slate-50/50 text-[11px] text-slate-500 shrink-0 tabular-nums">
                      <span>
                        {result.rowCount.toLocaleString()} {result.rowCount === 1 ? 'row' : 'rows'} ·{' '}
                        {result.columns.length} {result.columns.length === 1 ? 'column' : 'columns'} ·{' '}
                        {result.elapsedMs} ms
                      </span>
                      {result.rowCount > 100 && (
                        <span>Showing first 100 in preview (all rows will insert)</span>
                      )}
                    </div>
                    <div className="flex-1 overflow-auto grid-scroll">
                      <table className="w-full border-separate border-spacing-0 text-xs">
                        <thead className="sticky top-0 z-10 bg-slate-100">
                          <tr>
                            {result.columns.map((col, idx) => (
                              <th
                                key={`${col}-${idx}`}
                                className="border-b border-r border-slate-200 px-2.5 py-1.5 text-left font-mono text-[11px] font-semibold text-slate-700 whitespace-nowrap"
                              >
                                {col}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {previewRows.map((row, ri) => (
                            <tr key={ri} className="hover:bg-slate-50">
                              {row.map((val, ci) => (
                                <td
                                  key={ci}
                                  className="border-b border-r border-slate-100 px-2.5 py-1.5 text-slate-800 whitespace-nowrap max-w-[240px] truncate tabular-nums"
                                >
                                  {val === '' ? (
                                    <span className="text-slate-300">—</span>
                                  ) : (
                                    val
                                  )}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}
              </div>

              {/* Insert Action Bar */}
              <div className="flex flex-wrap items-center justify-between gap-2.5 border-t border-slate-200 bg-slate-50 px-3 py-2.5 shrink-0">
                <div className="flex flex-wrap items-center gap-2 min-w-0">
                  <input
                    value={tabName}
                    onChange={(e) => setTabName(e.target.value)}
                    placeholder="Tab name"
                    className="h-8 w-40 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    aria-label="Destination tab name"
                  />
                  <div className="flex items-center rounded-lg bg-slate-200/70 p-0.5 text-[11px] font-medium">
                    <button
                      type="button"
                      onClick={() => setInsertMode('new-sheet')}
                      className={`rounded-md px-2.5 py-1 transition-colors cursor-pointer ${
                        insertMode === 'new-sheet'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      New tab
                    </button>
                    <button
                      type="button"
                      disabled={!hasActiveSheet}
                      onClick={() => setInsertMode('replace-sheet')}
                      className={`rounded-md px-2.5 py-1 transition-colors disabled:opacity-40 cursor-pointer ${
                        insertMode === 'replace-sheet'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Replace active
                    </button>
                  </div>
                </div>

                <button
                  type="button"
                  disabled={!result || result.columns.length === 0}
                  onClick={() => {
                    if (!result || result.columns.length === 0) return;
                    onInsertResult(
                      result,
                      tabName.trim() || 'SQL Query',
                      insertMode,
                      lastExecutedSql || sql.trim(),
                    );
                    onClose();
                  }}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:pointer-events-none whitespace-nowrap cursor-pointer"
                >
                  Insert into spreadsheet
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
