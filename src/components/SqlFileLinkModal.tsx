import {
  AlertTriangle,
  Database,
  ExternalLink,
  FileCode2,
  FileSpreadsheet,
  Link2,
  Play,
  RefreshCw,
  Table2,
  Upload,
  X,
} from 'lucide-react';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  type SqliteQueryResult,
  type SqliteSession,
  SqliteSession as SqliteSessionClass,
  findDuplicateQueryColumns,
  inferSheetNameFromSql,
} from '../spreadsheet/sqliteClient';
import type { StorageBackend, WorkspaceEntry } from '../spreadsheet/types';
import { baseNameOf, readWorkspaceFile, readWorkspaceFileBinary } from '../storage/fileSystem';
import { SqlCodeEditor } from './SqlCodeEditor';

export interface SqlFileLinkModalProps {
  open: boolean;
  mode: 'insert' | 'link';
  targetLabel?: string;
  initialSqlFilePath?: string | null;
  initialDbSourcePath?: string | null;
  initialDbFileName?: string | null;
  workspaceSqlFiles: WorkspaceEntry[];
  workspaceDbFiles: WorkspaceEntry[];
  session: SqliteSession | null;
  backend: StorageBackend;
  localRoot: FileSystemDirectoryHandle | null;
  hasActiveSheet: boolean;
  darkMode?: boolean;
  onClose: () => void;
  onInsertResult: (
    result: SqliteQueryResult,
    tabName: string,
    mode: 'new-sheet' | 'replace-sheet',
    query: string,
    options: {
      createAsTable: boolean;
      tableName: string;
      sqlFilePath: string | null;
      sqlFileName: string;
      dbFileName: string;
      dbSourcePath: string | null;
    },
  ) => void;
  onLinkSqlFile: (params: {
    sqlFilePath: string | null;
    sqlFileName: string;
    dbFileName: string;
    dbSourcePath: string | null;
    query: string;
    alsoRefresh: boolean;
  }) => void;
  onOpenSqlInIde?: (entryPath: string) => void;
}

export const SqlFileLinkModal: React.FC<SqlFileLinkModalProps> = ({
  open,
  mode,
  targetLabel,
  initialSqlFilePath = null,
  initialDbSourcePath = null,
  initialDbFileName = null,
  workspaceSqlFiles,
  workspaceDbFiles,
  session,
  backend,
  localRoot,
  hasActiveSheet,
  darkMode = false,
  onClose,
  onInsertResult,
  onLinkSqlFile,
  onOpenSqlInIde,
}) => {
  const [selectedSqlPath, setSelectedSqlPath] = useState<string>('');
  const [uploadedSqlName, setUploadedSqlName] = useState<string | null>(null);
  const [sqlText, setSqlText] = useState<string>('');
  const [loadingSql, setLoadingSql] = useState(false);
  const [sqlError, setSqlError] = useState<string | null>(null);

  const [selectedDbPath, setSelectedDbPath] = useState<string>('__active__');
  const [running, setRunning] = useState(false);
  const [runError, setRunError] = useState<string | null>(null);
  const [previewResult, setPreviewResult] = useState<SqliteQueryResult | null>(null);

  const [tabName, setTabName] = useState('SQL Query');
  const [insertMode, setInsertMode] = useState<'new-sheet' | 'replace-sheet'>('new-sheet');
  const [createAsTable, setCreateAsTable] = useState(true);
  const [tableName, setTableName] = useState('SQL Query');
  const [confirmDupInsert, setConfirmDupInsert] = useState(false);

  const uploadInputRef = useRef<HTMLInputElement>(null);
  const openRef = useRef(open);
  openRef.current = open;
  const previewSeqRef = useRef(0);

  useEffect(() => {
    if (!open) return;
    setSqlError(null);
    setRunError(null);
    setPreviewResult(null);
    setConfirmDupInsert(false);
    setInsertMode('new-sheet');
    setCreateAsTable(true);
    setUploadedSqlName(null);

    const initialSql =
      initialSqlFilePath && workspaceSqlFiles.some((f) => f.path === initialSqlFilePath)
        ? initialSqlFilePath
        : workspaceSqlFiles[0]?.path ?? '';
    setSelectedSqlPath(initialSql);

    if (initialDbSourcePath && workspaceDbFiles.some((f) => f.path === initialDbSourcePath)) {
      setSelectedDbPath(initialDbSourcePath);
    } else if (session) {
      setSelectedDbPath('__active__');
    } else if (workspaceDbFiles[0]) {
      setSelectedDbPath(workspaceDbFiles[0].path);
    } else {
      setSelectedDbPath('__active__');
    }
  }, [
    open,
    initialSqlFilePath,
    initialDbSourcePath,
    workspaceSqlFiles,
    workspaceDbFiles,
    session,
  ]);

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
    if (!open || uploadedSqlName) return;
    if (!selectedSqlPath) {
      setSqlText('');
      return;
    }
    let cancelled = false;
    setLoadingSql(true);
    setSqlError(null);
    setPreviewResult(null);
    setRunError(null);
    setConfirmDupInsert(false);
    void (async () => {
      try {
        const text = await readWorkspaceFile(backend, localRoot, selectedSqlPath);
        if (cancelled) return;
        setSqlText(text);
        const inferred =
          inferSheetNameFromSql(text) ||
          baseNameOf(selectedSqlPath).replace(/\.sql$/i, '') ||
          'SQL Query';
        setTabName(inferred);
        setTableName(inferred);
      } catch (err) {
        if (cancelled) return;
        setSqlText('');
        setSqlError(err instanceof Error ? err.message : 'Could not read .sql file');
      } finally {
        if (!cancelled) setLoadingSql(false);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [open, selectedSqlPath, uploadedSqlName, backend, localRoot]);

  const activeSqlFileName = useMemo(() => {
    if (uploadedSqlName) return uploadedSqlName;
    if (selectedSqlPath) return baseNameOf(selectedSqlPath);
    return '';
  }, [uploadedSqlName, selectedSqlPath]);

  const resolvedDbMeta = useMemo(() => {
    if (selectedDbPath === '__active__' && session) {
      return { fileName: session.fileName, sourcePath: session.sourcePath };
    }
    const found = workspaceDbFiles.find((f) => f.path === selectedDbPath);
    if (found) return { fileName: found.name, sourcePath: found.path };
    if (initialDbFileName) return { fileName: initialDbFileName, sourcePath: initialDbSourcePath };
    return { fileName: '', sourcePath: null };
  }, [selectedDbPath, session, workspaceDbFiles, initialDbFileName, initialDbSourcePath]);

  const duplicateColumns = useMemo(
    () => (previewResult ? findDuplicateQueryColumns(previewResult.columns) : []),
    [previewResult],
  );

  const dupColNameSet = useMemo(
    () => new Set(duplicateColumns.map((d) => d.name.toLowerCase())),
    [duplicateColumns],
  );

  const previewRowsSlice = useMemo(
    () => (previewResult ? previewResult.rows.slice(0, 12) : []),
    [previewResult],
  );

  const executePreview = useCallback(async (): Promise<SqliteQueryResult | null> => {
    const trimmed = sqlText.trim();
    if (!trimmed) {
      setRunError('This .sql file is empty.');
      return null;
    }
    const seq = ++previewSeqRef.current;
    setRunning(true);
    setRunError(null);
    setConfirmDupInsert(false);
    let tempSession: SqliteSession | null = null;
    try {
      let runner: SqliteSession | null = null;
      if (selectedDbPath === '__active__' && session) {
        runner = session;
      } else if (selectedDbPath && selectedDbPath !== '__active__') {
        const bytes = await readWorkspaceFileBinary(backend, localRoot, selectedDbPath);
        if (!openRef.current || seq !== previewSeqRef.current) return null;
        tempSession = await SqliteSessionClass.open(bytes, baseNameOf(selectedDbPath), selectedDbPath);
        if (!openRef.current || seq !== previewSeqRef.current) return null;
        runner = tempSession;
      } else if (session) {
        runner = session;
      }
      if (!runner) {
        setRunError('Select a SQLite database file (.db) to run this query.');
        return null;
      }
      const res = runner.runQuery(trimmed);
      if (!openRef.current || seq !== previewSeqRef.current) return null;
      setPreviewResult(res);
      if (res.columns.length === 0) {
        setRunError(res.statementNote || 'Query returned no columns to insert.');
      }
      return res;
    } catch (err) {
      if (openRef.current && seq === previewSeqRef.current) {
        setPreviewResult(null);
        setRunError(err instanceof Error ? err.message : 'SQL execution failed');
      }
      return null;
    } finally {
      tempSession?.close();
      if (openRef.current && seq === previewSeqRef.current) setRunning(false);
    }
  }, [sqlText, selectedDbPath, session, backend, localRoot]);

  const handleUploadLocalSql = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const text = await file.text();
      setUploadedSqlName(file.name);
      setSelectedSqlPath('');
      setSqlText(text);
      setSqlError(null);
      setPreviewResult(null);
      setRunError(null);
      setConfirmDupInsert(false);
      const inferred =
        inferSheetNameFromSql(text) || file.name.replace(/\.sql$/i, '') || 'SQL Query';
      setTabName(inferred);
      setTableName(inferred);
    } catch (err) {
      setSqlError(err instanceof Error ? err.message : 'Could not read local .sql file');
    }
  };

  const handleInsertClick = async (bypassDupConfirm = false) => {
    let result = previewResult;
    if (!result || result.columns.length === 0) {
      result = await executePreview();
    }
    if (!result || result.columns.length === 0) return;

    const dups = findDuplicateQueryColumns(result.columns);
    if (createAsTable && dups.length > 0 && !bypassDupConfirm) {
      setConfirmDupInsert(true);
      return;
    }

    onInsertResult(
      result,
      tabName.trim() || 'SQL Query',
      insertMode === 'replace-sheet' && hasActiveSheet ? 'replace-sheet' : 'new-sheet',
      sqlText.trim(),
      {
        createAsTable,
        tableName: tableName.trim() || tabName.trim() || 'SQL Query',
        sqlFilePath: uploadedSqlName ? null : selectedSqlPath || null,
        sqlFileName: activeSqlFileName || 'query.sql',
        dbFileName: resolvedDbMeta.fileName || 'database.db',
        dbSourcePath: resolvedDbMeta.sourcePath,
      },
    );
    onClose();
  };

  const handleLinkClick = (alsoRefresh: boolean) => {
    const trimmed = sqlText.trim();
    if (!trimmed) {
      setSqlError('Choose a non-empty .sql file.');
      return;
    }
    onLinkSqlFile({
      sqlFilePath: uploadedSqlName ? null : selectedSqlPath || null,
      sqlFileName: activeSqlFileName || 'query.sql',
      dbFileName: resolvedDbMeta.fileName,
      dbSourcePath: resolvedDbMeta.sourcePath,
      query: trimmed,
      alsoRefresh,
    });
    onClose();
  };

  if (!open) return null;

  const canRun = Boolean(
    sqlText.trim() && (selectedDbPath === '__active__' ? Boolean(session) : Boolean(selectedDbPath)),
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-3 sm:p-4 backdrop-blur-[1px]"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      role="dialog"
      aria-modal="true"
      aria-label={mode === 'link' ? 'Choose SQL file for refresh' : 'Insert from SQL file'}
    >
      <div className="flex max-h-[92vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52] shrink-0">
              <FileCode2 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 leading-tight">
                {mode === 'link' ? 'Link .sql file to table' : 'Run .sql file into workbook'}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                {mode === 'link'
                  ? targetLabel
                    ? `Choose the .sql query file that refreshes ${targetLabel}`
                    : 'Choose a .sql file as the saved refresh query'
                  : 'Pick a saved .sql query file and a SQLite database to insert live results'}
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

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-4 space-y-4 grid-scroll">
          {/* File selectors */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1">
              <div className="flex items-center justify-between gap-2">
                <label className="text-[11px] font-semibold text-slate-700">SQL query file (.sql)</label>
                <div className="flex items-center gap-2">
                  {onOpenSqlInIde && !uploadedSqlName && selectedSqlPath && (
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenSqlInIde(selectedSqlPath);
                      }}
                      className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                    >
                      <ExternalLink className="h-3 w-3" />
                      Edit in IDE
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => uploadInputRef.current?.click()}
                    className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-600 hover:text-[#0D6E52] cursor-pointer"
                  >
                    <Upload className="h-3 w-3" />
                    Browse…
                  </button>
                  <input
                    ref={uploadInputRef}
                    type="file"
                    accept=".sql,text/sql,text/plain"
                    className="hidden"
                    onChange={(e) => void handleUploadLocalSql(e)}
                  />
                </div>
              </div>
              {uploadedSqlName ? (
                <div className="flex items-center justify-between gap-2 rounded-lg border border-[#0D6E52]/40 bg-[#ECFDF5] px-2.5 py-2 text-xs text-[#065F46]">
                  <span className="flex items-center gap-1.5 min-w-0 truncate">
                    <FileCode2 className="h-3.5 w-3.5 shrink-0" />
                    <span className="truncate font-medium">{uploadedSqlName}</span>
                    <span className="text-[10px] opacity-75 shrink-0">(snapshot)</span>
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setUploadedSqlName(null);
                      setSelectedSqlPath(workspaceSqlFiles[0]?.path ?? '');
                    }}
                    className="text-[11px] font-semibold underline shrink-0 cursor-pointer"
                  >
                    Clear
                  </button>
                </div>
              ) : (
                <select
                  value={selectedSqlPath}
                  onChange={(e) => setSelectedSqlPath(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                >
                  {workspaceSqlFiles.length === 0 ? (
                    <option value="">No .sql files in workspace — use Browse…</option>
                  ) : (
                    workspaceSqlFiles.map((f) => (
                      <option key={f.path} value={f.path}>
                        {f.path}
                      </option>
                    ))
                  )}
                </select>
              )}
              {!uploadedSqlName && selectedSqlPath && (
                <p className="text-[10px] text-slate-500">
                  Linked live: future refreshes always read the latest saved version of this file.
                </p>
              )}
            </div>

            <div className="space-y-1">
              <label className="text-[11px] font-semibold text-slate-700">SQLite database (.db)</label>
              <select
                value={selectedDbPath}
                onChange={(e) => {
                  setSelectedDbPath(e.target.value);
                  setPreviewResult(null);
                  setRunError(null);
                  setConfirmDupInsert(false);
                }}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
              >
                {session && (
                  <option value="__active__">
                    Open session: {session.fileName}
                    {session.sourcePath ? ` (${session.sourcePath})` : ''}
                  </option>
                )}
                {workspaceDbFiles
                  .filter((f) => !(session && session.sourcePath === f.path))
                  .map((f) => (
                    <option key={f.path} value={f.path}>
                      {f.path}
                    </option>
                  ))}
                {!session && workspaceDbFiles.length === 0 && (
                  <option value="">No SQLite database found in workspace</option>
                )}
              </select>
              <p className="text-[10px] text-slate-500 flex items-center gap-1">
                <Database className="h-3 w-3 text-slate-400 shrink-0" />
                <span>
                  {resolvedDbMeta.fileName
                    ? `Target DB: ${resolvedDbMeta.fileName}`
                    : 'Connect or add a .db file to preview and refresh results.'}
                </span>
              </p>
            </div>
          </div>

          {/* SQL preview */}
          <div className="space-y-1.5">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold text-slate-700">
                Query preview {loadingSql ? '(loading…)' : ''}
              </span>
              <button
                type="button"
                disabled={!canRun || running}
                onClick={() => void executePreview()}
                className="inline-flex h-7 items-center gap-1.5 rounded-md border border-[#0D6E52]/35 bg-[#ECFDF5] px-2.5 text-[11px] font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Play className="h-3 w-3" />
                {running ? 'Running…' : 'Preview output'}
              </button>
            </div>
            <div
              className={`h-44 overflow-hidden rounded-lg border ${
                darkMode ? 'border-slate-700 bg-[#020617]' : 'border-slate-300 bg-white'
              }`}
            >
              <SqlCodeEditor
                value={sqlText}
                onChange={setSqlText}
                readOnly
                dark={darkMode}
                fontSize={12}
                wordWrap
                placeholder="Select a .sql file above to preview its SQLite query…"
              />
            </div>
            {sqlError && (
              <p className="text-xs text-red-600">{sqlError}</p>
            )}
          </div>

          {/* Output preview & duplicate warning */}
          {runError && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {runError}
            </div>
          )}

          {previewResult && previewResult.columns.length > 0 && (
            <div className="space-y-2">
              <div className="flex items-center justify-between gap-2 text-[11px] text-slate-600">
                <span className="font-semibold text-slate-800">
                  Preview ({previewResult.rowCount.toLocaleString()} row
                  {previewResult.rowCount === 1 ? '' : 's'} × {previewResult.columns.length} column
                  {previewResult.columns.length === 1 ? '' : 's'})
                </span>
                <span className="tabular-nums text-slate-400">
                  {previewResult.elapsedMs.toFixed(1)} ms
                </span>
              </div>

              {duplicateColumns.length > 0 && (
                <div className="flex items-start gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                  <AlertTriangle className="h-4 w-4 text-amber-600 shrink-0 mt-0.5" />
                  <div className="space-y-0.5">
                    <div className="font-semibold">
                      Duplicate field name{duplicateColumns.length === 1 ? '' : 's'} detected
                    </div>
                    <p className="text-[11px] text-amber-800">
                      This query returns multiple columns named{' '}
                      <span className="font-mono font-semibold">
                        {duplicateColumns.map((d) => `${d.name} (×${d.count})`).join(', ')}
                      </span>
                      . Workbook tables work best with unique headers — add SQL{' '}
                      <span className="font-mono">AS</span> aliases in the .sql file to avoid
                      column conflicts on refresh.
                    </p>
                  </div>
                </div>
              )}

              <div className="max-h-40 overflow-auto rounded-lg border border-slate-200 grid-scroll">
                <table className="w-full border-collapse text-[11px]">
                  <thead className="sticky top-0 bg-slate-100 text-slate-700">
                    <tr>
                      {previewResult.columns.map((col, idx) => {
                        const isDup = dupColNameSet.has((col || '').trim().toLowerCase());
                        return (
                          <th
                            key={`${idx}-${col}`}
                            className={`border-b border-r border-slate-200 px-2 py-1 text-left font-semibold whitespace-nowrap ${
                              isDup ? 'bg-amber-100 text-amber-900' : ''
                            }`}
                          >
                            {col || `Column ${idx + 1}`}
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {previewRowsSlice.map((row, rIdx) => (
                      <tr key={rIdx} className="even:bg-slate-50/60">
                        {row.map((val, cIdx) => (
                          <td
                            key={cIdx}
                            className="border-b border-r border-slate-100 px-2 py-1 text-slate-700 whitespace-nowrap max-w-[200px] truncate"
                          >
                            {val}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {previewResult.rows.length > 12 && (
                <p className="text-[10px] text-slate-400">
                  Showing first 12 of {previewResult.rowCount.toLocaleString()} rows.
                </p>
              )}
            </div>
          )}

          {/* Insert destination controls */}
          {mode === 'insert' && (
            <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-3 space-y-2.5">
              <div className="flex flex-wrap items-center gap-3 text-xs">
                <label className="inline-flex items-center gap-1.5 font-medium text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={createAsTable}
                    onChange={(e) => {
                      setCreateAsTable(e.target.checked);
                      setConfirmDupInsert(false);
                    }}
                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                  />
                  <Table2 className="h-3.5 w-3.5 text-[#0D6E52]" />
                  Insert as refreshable workbook table
                </label>

                <div className="flex items-center gap-1.5 ml-auto">
                  <button
                    type="button"
                    onClick={() => setInsertMode('new-sheet')}
                    className={`rounded-md border px-2 py-1 text-[11px] font-medium cursor-pointer ${
                      insertMode === 'new-sheet'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-600'
                    }`}
                  >
                    New tab
                  </button>
                  <button
                    type="button"
                    disabled={!hasActiveSheet}
                    onClick={() => setInsertMode('replace-sheet')}
                    className={`rounded-md border px-2 py-1 text-[11px] font-medium disabled:opacity-40 cursor-pointer ${
                      insertMode === 'replace-sheet'
                        ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                        : 'border-slate-200 bg-white text-slate-600'
                    }`}
                  >
                    Replace active tab
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {insertMode === 'new-sheet' && (
                  <div>
                    <label className="block text-[10px] font-medium text-slate-500 mb-1">
                      Sheet tab name
                    </label>
                    <input
                      value={tabName}
                      onChange={(e) => setTabName(e.target.value)}
                      className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    />
                  </div>
                )}
                {createAsTable && (
                  <div>
                    <label className="block text-[10px] font-medium text-slate-500 mb-1">
                      Table name
                    </label>
                    <input
                      value={tableName}
                      onChange={(e) => setTableName(e.target.value)}
                      className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    />
                  </div>
                )}
              </div>

              {confirmDupInsert && duplicateColumns.length > 0 && (
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-md border border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                  <span>Insert table anyway with duplicate field names?</span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setConfirmDupInsert(false)}
                      className="rounded px-2 py-1 text-[11px] font-medium text-amber-800 hover:bg-amber-100 cursor-pointer"
                    >
                      Cancel
                    </button>
                    <button
                      type="button"
                      onClick={() => void handleInsertClick(true)}
                      className="rounded bg-amber-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-amber-700 cursor-pointer"
                    >
                      Insert anyway
                    </button>
                  </div>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="text-[11px] text-slate-500 truncate">
            {activeSqlFileName ? (
              <span>
                Selected: <span className="font-mono font-medium text-slate-700">{activeSqlFileName}</span>
              </span>
            ) : (
              'Select or browse for a .sql file'
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="h-8 rounded-md px-3 text-xs font-medium text-slate-600 hover:bg-slate-200/70 cursor-pointer"
            >
              Cancel
            </button>
            {mode === 'link' ? (
              <>
                <button
                  type="button"
                  disabled={!sqlText.trim()}
                  onClick={() => handleLinkClick(false)}
                  className="inline-flex h-8 items-center gap-1.5 rounded-md border border-[#0D6E52]/40 bg-[#ECFDF5] px-3 text-xs font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 cursor-pointer"
                >
                  <Link2 className="h-3.5 w-3.5" />
                  Link .sql file
                </button>
                <button
                  type="button"
                  disabled={!canRun}
                  onClick={() => handleLinkClick(true)}
                  className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#095941] disabled:opacity-45 cursor-pointer"
                >
                  <RefreshCw className="h-3.5 w-3.5" />
                  Link & refresh
                </button>
              </>
            ) : (
              <button
                type="button"
                disabled={!canRun || running}
                onClick={() => void handleInsertClick(false)}
                className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3.5 text-xs font-semibold text-white hover:bg-[#095941] disabled:opacity-45 cursor-pointer"
              >
                <FileSpreadsheet className="h-3.5 w-3.5" />
                {running ? 'Running…' : 'Insert into workbook'}
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
