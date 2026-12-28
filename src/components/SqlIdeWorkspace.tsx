import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BookOpen,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Clock,
  Code2,
  Copy,
  Database,
  Download,
  FileCode2,
  FileSpreadsheet,
  FolderOpen,
  History,
  KeyRound,
  Maximize2,
  Minimize2,
  Moon,
  PanelBottom,
  PanelLeftClose,
  PanelLeftOpen,
  Play,
  Plus,
  Search,
  Save,
  Sparkles,
  Sun,
  Table2,
  Trash2,
  WrapText,
  X,
} from 'lucide-react';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  SQL_SNIPPETS,
  formatSql,
  getSqlErrorLine,
  splitSqlStatements,
} from '../spreadsheet/sqlHighlight';
import {
  type SqliteQueryResult,
  type SqliteSession,
  type SqliteTableInfo,
  escapeIdent,
  findDuplicateQueryColumns,
  inferSheetNameFromSql,
} from '../spreadsheet/sqliteClient';
import type { WorkspaceEntry } from '../spreadsheet/types';
import { SqlCodeEditor, type SqlCodeEditorHandle } from './SqlCodeEditor';

interface SqlHistoryItem {
  id: string;
  sql: string;
  dbName: string;
  timestamp: string;
  rowCount: number;
  elapsedMs: number;
  error?: string;
}

interface SqlMessageEntry {
  id: string;
  time: string;
  tone: 'ok' | 'err' | 'info';
  text: string;
  detail?: string;
}

const HISTORY_STORAGE_KEY = 'foliosheets-sql-ide-history-v1';
const SPLIT_STORAGE_KEY = 'foliosheets-sql-ide-split-v1';
const THEME_STORAGE_KEY = 'foliosheets-sql-ide-dark-v1';
const RESULTS_PAGE_SIZE = 100;

function loadHistory(): SqlHistoryItem[] {
  try {
    const raw = window.localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as unknown;
    return Array.isArray(parsed) ? parsed.slice(0, 30) : [];
  } catch {
    return [];
  }
}

function saveHistory(items: SqlHistoryItem[]) {
  try {
    window.localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(items.slice(0, 30)));
  } catch {
    // Ignore storage quota issues
  }
}

const NATURAL_COLLATOR = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

function saveSplitPct(pct: number) {
  try {
    window.localStorage.setItem(SPLIT_STORAGE_KEY, String(Math.round(pct)));
  } catch {
    // Ignore storage quota issues
  }
}

function loadSplitPct(): number {
  try {
    const raw = window.localStorage.getItem(SPLIT_STORAGE_KEY);
    const n = raw ? Number(raw) : 52;
    return Number.isFinite(n) ? Math.max(15, Math.min(85, n)) : 52;
  } catch {
    return 52;
  }
}

function loadDarkPref(): boolean {
  try {
    const raw = window.localStorage.getItem(THEME_STORAGE_KEY);
    return raw === null ? true : raw === '1';
  } catch {
    return true;
  }
}

function downloadBlob(content: string, fileName: string, mime: string) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function csvEscape(v: string): string {
  if (/[",\n\r]/.test(v)) return `"${v.replace(/"/g, '""')}"`;
  return v;
}

export interface SqlIdeWorkspaceProps {
  filePath: string;
  fileName: string;
  content: string;
  isDirty: boolean;
  saving?: boolean;
  session: SqliteSession | null;
  tables: SqliteTableInfo[];
  workspaceDbFiles: WorkspaceEntry[];
  hasActiveWorkbook: boolean;
  hasActiveSheet: boolean;
  onChangeContent: (next: string) => void;
  onSaveFile: () => void | Promise<void>;
  onCloseIde: () => void;
  onOpenWorkspaceDb: (entry: WorkspaceEntry) => void | Promise<void>;
  onPickLocalDbFile: (file: File) => void | Promise<void>;
  onDatabaseChanged: () => void;
  onInsertResult: (
    result: SqliteQueryResult,
    tabName: string,
    mode: 'new-sheet' | 'replace-sheet',
    query: string,
    options: {
      createAsTable: boolean;
      tableName: string;
      sqlFilePath: string;
      sqlFileName: string;
    },
  ) => void;
  defaultSidebarOpen?: boolean;
  embeddedSplitHeader?: boolean;
  onNotify?: (message: string, tone?: 'ok' | 'err') => void;
}

export const SqlIdeWorkspace: React.FC<SqlIdeWorkspaceProps> = ({
  filePath,
  fileName,
  content,
  isDirty,
  saving = false,
  session,
  tables,
  workspaceDbFiles,
  hasActiveWorkbook,
  hasActiveSheet,
  onChangeContent,
  onSaveFile,
  onCloseIde,
  onOpenWorkspaceDb,
  onPickLocalDbFile,
  onDatabaseChanged,
  onInsertResult,
  defaultSidebarOpen = true,
  embeddedSplitHeader = false,
  onNotify,
}) => {
  const editorRef = useRef<SqlCodeEditorHandle>(null);
  const splitContainerRef = useRef<HTMLDivElement>(null);
  const dbFileInputRef = useRef<HTMLInputElement>(null);
  const copyTimerRef = useRef<number | null>(null);
  const splitDragCleanupRef = useRef<(() => void) | null>(null);
  const latestSplitPctRef = useRef<number>(52);

  const [sidebarOpen, setSidebarOpen] = useState(defaultSidebarOpen);
  const [sidebarWidth, setSidebarWidth] = useState<number>(() => {
    if (typeof window === 'undefined') return 264;
    try {
      const saved = Number(window.localStorage.getItem('foliosheets-sql-ide-sidebar-width-v1'));
      if (Number.isFinite(saved) && saved >= 180 && saved <= 520) return Math.round(saved);
    } catch {
      // Ignore storage errors
    }
    return 264;
  });
  const [sidebarResizing, setSidebarResizing] = useState(false);
  const sidebarResizeStartRef = useRef<{ startX: number; startW: number } | null>(null);
  const latestSidebarWidthRef = useRef(sidebarWidth);
  latestSidebarWidthRef.current = sidebarWidth;
  const [sidebarTab, setSidebarTab] = useState<'schema' | 'snippets' | 'history'>('schema');

  useEffect(() => {
    if (!sidebarResizing) return;
    const onMove = (e: PointerEvent) => {
      const st = sidebarResizeStartRef.current;
      if (!st) return;
      const maxW = Math.min(520, Math.max(220, window.innerWidth - 360));
      const next = Math.max(180, Math.min(maxW, Math.round(st.startW + (e.clientX - st.startX))));
      setSidebarWidth(next);
    };
    const onUp = () => {
      setSidebarResizing(false);
      sidebarResizeStartRef.current = null;
      try {
        window.localStorage.setItem(
          'foliosheets-sql-ide-sidebar-width-v1',
          String(latestSidebarWidthRef.current),
        );
      } catch {
        // Ignore storage errors
      }
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };
  }, [sidebarResizing]);
  const [expandedTable, setExpandedTable] = useState<string | null>(null);
  const [schemaFilter, setSchemaFilter] = useState('');

  const [editorDark, setEditorDark] = useState<boolean>(loadDarkPref);
  const [fontSize, setFontSize] = useState(13);
  const [wordWrap, setWordWrap] = useState(false);
  const [maximized, setMaximized] = useState(false);

  const [splitPct, setSplitPct] = useState<number>(loadSplitPct);
  const [isDraggingSplit, setIsDraggingSplit] = useState(false);

  const [outputTab, setOutputTab] = useState<'results' | 'messages' | 'explain'>('results');
  const [result, setResult] = useState<SqliteQueryResult | null>(null);
  const [lastExecutedSql, setLastExecutedSql] = useState('');
  const [explainResult, setExplainResult] = useState<SqliteQueryResult | null>(null);
  const [queryError, setQueryError] = useState<string | null>(null);
  const [messages, setMessages] = useState<SqlMessageEntry[]>([]);
  const [history, setHistory] = useState<SqlHistoryItem[]>(loadHistory);
  const [cursorInfo, setCursorInfo] = useState({ line: 1, col: 1, selectedChars: 0 });

  // Output viewer search, sort, pagination, copy feedback
  const [outputSearch, setOutputSearch] = useState('');
  const [sortCol, setSortCol] = useState<{ idx: number; dir: 'asc' | 'desc' } | null>(null);
  const [pageIdx, setPageIdx] = useState(0);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);

  // Insert into workbook controls
  const [tabName, setTabName] = useState(() =>
    fileName.replace(/\.sql$/i, '').slice(0, 32) || 'SQL Query',
  );
  const [createAsTable, setCreateAsTable] = useState(true);
  const [tableName, setTableName] = useState('');
  const [insertMode, setInsertMode] = useState<'new-sheet' | 'replace-sheet'>('new-sheet');
  const [confirmDuplicateInsert, setConfirmDuplicateInsert] = useState(false);

  useEffect(() => {
    setTabName(fileName.replace(/\.sql$/i, '').slice(0, 32) || 'SQL Query');
    setTableName('');
    setLastExecutedSql('');
    setResult(null);
    setExplainResult(null);
    setQueryError(null);
    setOutputSearch('');
    setSortCol(null);
    setPageIdx(0);
    setConfirmDuplicateInsert(false);
  }, [filePath, fileName]);

  useEffect(() => {
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, editorDark ? '1' : '0');
    } catch {
      // Ignore
    }
  }, [editorDark]);

  useEffect(() => {
    latestSplitPctRef.current = splitPct;
  }, [splitPct]);

  useEffect(() => {
    return () => {
      if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
      splitDragCleanupRef.current?.();
    };
  }, []);

  useEffect(() => {
    setConfirmDuplicateInsert(false);
  }, [result, createAsTable]);

  const flashCopy = useCallback(
    (key: string, text: string, label?: string) => {
      const markCopied = () => {
        setCopiedKey(key);
        if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
        copyTimerRef.current = window.setTimeout(() => {
          copyTimerRef.current = null;
          setCopiedKey((cur) => (cur === key ? null : cur));
        }, 1400);
        if (label) onNotify?.(`Copied ${label}`);
      };
      const fallbackCopy = (): boolean => {
        try {
          const ta = document.createElement('textarea');
          ta.value = text;
          ta.setAttribute('readonly', '');
          ta.style.position = 'fixed';
          ta.style.top = '-9999px';
          ta.style.left = '-9999px';
          document.body.appendChild(ta);
          ta.select();
          const ok = document.execCommand('copy');
          document.body.removeChild(ta);
          return ok;
        } catch {
          return false;
        }
      };
      if (navigator.clipboard?.writeText) {
        navigator.clipboard
          .writeText(text)
          .then(markCopied)
          .catch(() => {
            if (fallbackCopy()) markCopied();
            else onNotify?.('Could not copy to clipboard', 'err');
          });
      } else if (fallbackCopy()) {
        markCopied();
      } else {
        onNotify?.('Could not copy to clipboard', 'err');
      }
    },
    [onNotify],
  );

  const appendMessage = useCallback(
    (tone: 'ok' | 'err' | 'info', text: string, detail?: string) => {
      const time = new Date().toLocaleTimeString([], {
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
      });
      setMessages((prev) => [
        {
          id: `msg-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          time,
          tone,
          text,
          detail,
        },
        ...prev.slice(0, 99),
      ]);
    },
    [],
  );

  const pushHistory = useCallback((entry: Omit<SqlHistoryItem, 'id' | 'timestamp'>) => {
    const timestamp = new Date().toLocaleTimeString([], {
      hour: '2-digit',
      minute: '2-digit',
    });
    setHistory((prev) => {
      const next: SqlHistoryItem[] = [
        {
          ...entry,
          id: `hist-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          timestamp,
        },
        ...prev.filter((item) => item.sql.trim() !== entry.sql.trim()),
      ].slice(0, 30);
      saveHistory(next);
      return next;
    });
  }, []);

  const executeSql = useCallback(
    (mode: 'auto' | 'all', explicitSql?: string) => {
      if (!session) {
        const msg = 'Select or open a SQLite database (.db) first to run queries.';
        setQueryError(msg);
        appendMessage('err', msg);
        setOutputTab('messages');
        onNotify?.(msg, 'err');
        return;
      }

      const hasExplicitSelection =
        (explicitSql !== undefined && explicitSql.trim().length > 0) ||
        Boolean(editorRef.current?.getSelectionText().trim());
      const rawSource =
        explicitSql !== undefined && explicitSql.trim().length > 0
          ? explicitSql.trim()
          : mode === 'all'
            ? content.trim()
            : (editorRef.current?.getSelectionText() || content).trim();

      if (!rawSource) {
        onNotify?.('Write a SQL query to run.', 'err');
        return;
      }

      const stmts = splitSqlStatements(rawSource);
      let targets = stmts;
      if (mode === 'auto' && !hasExplicitSelection && stmts.length > 1) {
        const cursorPos = editorRef.current?.getCursorPosition() ?? 0;
        const rawLeadWs = content.length - content.trimStart().length;
        const adjustedCursor = Math.max(0, cursorPos - rawLeadWs);
        const atCursor =
          stmts.find((s) => adjustedCursor >= s.startOffset && adjustedCursor <= s.endOffset) ??
          stmts.find((s) => adjustedCursor < s.startOffset) ??
          stmts[stmts.length - 1];
        targets = atCursor ? [atCursor] : stmts;
      }

      if (targets.length === 0) {
        onNotify?.('No executable SQL statements found.', 'err');
        return;
      }

      setQueryError(null);
      setOutputSearch('');
      setSortCol(null);
      setPageIdx(0);

      let lastSelectResult: SqliteQueryResult | null = null;
      let lastQueryText = rawSource;
      let mutated = false;
      let totalElapsed = 0;

      for (let i = 0; i < targets.length; i++) {
        const stmt = targets[i].text;
        try {
          const res = session.runQuery(stmt);
          totalElapsed += res.elapsedMs;
          if (res.didMutate) mutated = true;
          if (res.columns.length > 0) {
            lastSelectResult = res;
            lastQueryText = stmt;
            appendMessage(
              'ok',
              `Statement ${i + 1}: ${res.rowCount.toLocaleString()} ${res.rowCount === 1 ? 'row' : 'rows'}, ${res.columns.length} ${res.columns.length === 1 ? 'col' : 'cols'} (${res.elapsedMs} ms)`,
              stmt.slice(0, 140),
            );
          } else {
            appendMessage(
              'ok',
              `Statement ${i + 1}: ${res.statementNote || 'Executed'} (${res.elapsedMs} ms)`,
              stmt.slice(0, 140),
            );
          }
          if (targets.length === 1) {
            lastSelectResult = res;
            lastQueryText = stmt;
          }
        } catch (err) {
          const msg = err instanceof Error ? err.message : 'SQL execution failed.';
          setQueryError(`Statement ${i + 1}: ${msg}`);
          appendMessage('err', `Statement ${i + 1} failed: ${msg}`, stmt.slice(0, 140));
          pushHistory({
            sql: stmt,
            dbName: session.fileName,
            rowCount: 0,
            elapsedMs: totalElapsed,
            error: msg,
          });
          setOutputTab('messages');
          return;
        }
      }

      if (mutated) onDatabaseChanged();

      if (lastSelectResult) {
        setResult(lastSelectResult);
        setLastExecutedSql(lastQueryText);
        if (!tableName.trim()) {
          const inferred = inferSheetNameFromSql(lastQueryText, '');
          if (inferred) setTabName(inferred);
        }
        setOutputTab(lastSelectResult.columns.length > 0 ? 'results' : 'messages');
      } else {
        setOutputTab('messages');
      }

      pushHistory({
        sql: lastQueryText,
        dbName: session.fileName,
        rowCount: lastSelectResult?.rowCount ?? 0,
        elapsedMs: Math.round(totalElapsed * 10) / 10,
      });
    },
    [session, content, appendMessage, onDatabaseChanged, pushHistory, onNotify, tableName],
  );

  const handleExplain = useCallback(() => {
    if (!session) {
      onNotify?.('Connect a SQLite database (.db) first to explain a query plan.', 'err');
      return;
    }
    const sel = editorRef.current?.getSelectionText() || '';
    const candidate = (sel || content).trim();
    const stmts = splitSqlStatements(candidate);
    const first = stmts[0]?.text;
    if (!first) return;
    try {
      const cleaned = first.replace(/^EXPLAIN(\s+QUERY\s+PLAN)?\s+/i, '');
      const plan = session.runQuery(`EXPLAIN QUERY PLAN ${cleaned}`);
      setExplainResult(plan);
      setQueryError(null);
      setOutputTab('explain');
      appendMessage('info', `Explained query plan (${plan.rowCount} steps, ${plan.elapsedMs} ms)`, cleaned.slice(0, 120));
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Could not explain query plan.';
      setQueryError(msg);
      appendMessage('err', `Explain failed: ${msg}`);
      setOutputTab('messages');
    }
  }, [session, content, appendMessage, onNotify]);

  const handleFormat = useCallback(() => {
    if (!content.trim()) return;
    const formatted = formatSql(content);
    if (formatted && formatted !== content) {
      onChangeContent(formatted);
      onNotify?.('Formatted SQL');
    }
  }, [content, onChangeContent, onNotify]);

  const applySplitPreset = useCallback((pct: number) => {
    const clamped = Math.max(15, Math.min(85, pct));
    setSplitPct(clamped);
    saveSplitPct(clamped);
  }, []);

  // Split pane vertical drag
  const handleSplitPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    e.preventDefault();
    splitDragCleanupRef.current?.();
    setIsDraggingSplit(true);
    const onMove = (ev: PointerEvent) => {
      const box = splitContainerRef.current?.getBoundingClientRect();
      if (!box || box.height <= 0) return;
      const pct = ((ev.clientY - box.top) / box.height) * 100;
      const clamped = Math.max(15, Math.min(85, pct));
      latestSplitPctRef.current = clamped;
      setSplitPct(clamped);
    };
    const cleanup = () => {
      setIsDraggingSplit(false);
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
      splitDragCleanupRef.current = null;
    };
    const onUp = () => {
      cleanup();
      saveSplitPct(latestSplitPctRef.current);
    };
    splitDragCleanupRef.current = cleanup;
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  };

  // Duplicate columns detection
  const duplicateColumns = useMemo(
    () => (result && result.columns.length > 0 ? findDuplicateQueryColumns(result.columns) : []),
    [result],
  );
  const duplicateColKeySet = useMemo(
    () => new Set(duplicateColumns.map((d) => d.name.toLowerCase())),
    [duplicateColumns],
  );
  const showDuplicateWarning = duplicateColumns.length > 0 && createAsTable;

  // Filtered + sorted rows for the Results grid
  const filteredAndSortedRows = useMemo(() => {
    if (!result || result.columns.length === 0) return [];
    const q = outputSearch.trim().toLowerCase();
    const base = q
      ? result.rows.filter((row) => row.some((v) => String(v ?? '').toLowerCase().includes(q)))
      : result.rows;
    if (!sortCol) return base;
    const { idx, dir } = sortCol;
    const decorated = base.map((row) => {
      const str = String(row[idx] ?? '');
      const num = str !== '' ? Number(str) : NaN;
      return { row, str, num, isNum: str !== '' && Number.isFinite(num) };
    });
    decorated.sort((a, b) => {
      const cmp =
        a.isNum && b.isNum ? a.num - b.num : NATURAL_COLLATOR.compare(a.str, b.str);
      return dir === 'asc' ? cmp : -cmp;
    });
    return decorated.map((d) => d.row);
  }, [result, outputSearch, sortCol]);

  const totalPages = Math.max(1, Math.ceil(filteredAndSortedRows.length / RESULTS_PAGE_SIZE));
  const safePage = Math.min(pageIdx, totalPages - 1);
  const pageRows = useMemo(
    () =>
      filteredAndSortedRows.slice(
        safePage * RESULTS_PAGE_SIZE,
        (safePage + 1) * RESULTS_PAGE_SIZE,
      ),
    [filteredAndSortedRows, safePage],
  );

  const filteredTables = useMemo(() => {
    const q = schemaFilter.trim().toLowerCase();
    if (!q) return tables;
    return tables.filter(
      (t) =>
        t.name.toLowerCase().includes(q) ||
        t.columns.some((c) => c.name.toLowerCase().includes(q)),
    );
  }, [tables, schemaFilter]);

  const errorLine = useMemo(() => (queryError ? getSqlErrorLine(queryError) : null), [queryError]);

  const handleExportCsv = () => {
    if (!result || result.columns.length === 0) return;
    const lines = [
      result.columns.map(csvEscape).join(','),
      ...filteredAndSortedRows.map((row) => row.map((v) => csvEscape(String(v ?? ''))).join(',')),
    ];
    const base = fileName.replace(/\.sql$/i, '') || 'query-result';
    downloadBlob(lines.join('\r\n'), `${base}.csv`, 'text/csv;charset=utf-8');
    onNotify?.(`Exported ${filteredAndSortedRows.length} rows to CSV`);
  };

  const handleExportJson = () => {
    if (!result || result.columns.length === 0) return;
    const objects = filteredAndSortedRows.map((row) => {
      const obj: Record<string, string> = {};
      result.columns.forEach((col, i) => {
        obj[col || `col_${i + 1}`] = row[i] ?? '';
      });
      return obj;
    });
    const base = fileName.replace(/\.sql$/i, '') || 'query-result';
    downloadBlob(JSON.stringify(objects, null, 2), `${base}.json`, 'application/json');
    onNotify?.(`Exported ${objects.length} rows to JSON`);
  };

  const handleTriggerInsert = (skipConfirm = false) => {
    if (!result || result.columns.length === 0) return;
    if (createAsTable && duplicateColumns.length > 0 && !skipConfirm) {
      setConfirmDuplicateInsert(true);
      return;
    }
    setConfirmDuplicateInsert(false);
    onInsertResult(
      result,
      tabName.trim() || fileName.replace(/\.sql$/i, '') || 'SQL Query',
      insertMode,
      lastExecutedSql || content.trim(),
      {
        createAsTable,
        tableName: tableName.trim() || tabName.trim() || fileName.replace(/\.sql$/i, '') || 'SQL_Query',
        sqlFilePath: filePath,
        sqlFileName: fileName,
      },
    );
  };

  return (
    <div
      className={
        maximized
          ? 'fixed inset-0 z-50 flex flex-col bg-slate-50 overflow-hidden'
          : 'flex flex-1 min-h-0 flex-col bg-slate-50 overflow-hidden'
      }
      data-sql-ide="true"
    >
      <input
        ref={dbFileInputRef}
        type="file"
        accept=".db,.sqlite,.sqlite3,.s3db"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (f) void onPickLocalDbFile(f);
        }}
      />

      {/* IDE Top Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-3 py-2 shrink-0">
        <div className="flex items-center gap-2 min-w-0">
          <button
            type="button"
            onClick={() => setSidebarOpen((v) => !v)}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer shrink-0"
            title={sidebarOpen ? 'Hide schema & tools panel' : 'Show schema & tools panel'}
          >
            {sidebarOpen ? (
              <PanelLeftClose className="h-3.5 w-3.5" />
            ) : (
              <PanelLeftOpen className="h-3.5 w-3.5" />
            )}
          </button>

          {!embeddedSplitHeader && (
            <>
              <div className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
                <FileCode2 className="h-4 w-4" />
              </div>

              <div className="min-w-0">
                <div className="flex items-center gap-1.5">
                  <span className="truncate text-sm font-semibold text-slate-900">{fileName}</span>
                  {isDirty && (
                    <span
                      className="h-2 w-2 rounded-full bg-amber-500 shrink-0"
                      title="Unsaved changes"
                      aria-label="Unsaved changes"
                    />
                  )}
                  <span className="hidden md:inline-block rounded bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-medium text-slate-500">
                    SQLite
                  </span>
                </div>
                <p className="truncate text-[10px] text-slate-400">{filePath}</p>
              </div>
            </>
          )}
        </div>

        {/* Center/Right Controls */}
        <div className="flex flex-wrap items-center gap-1.5 shrink-0 max-w-full">
          {/* Database Connection Picker */}
          <div className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2 h-8">
            <Database
              className={`h-3.5 w-3.5 shrink-0 ${session ? 'text-[#0D6E52]' : 'text-slate-400'}`}
            />
            <select
              value={session?.sourcePath ?? (session ? '__local__' : '')}
              onChange={(e) => {
                const val = e.target.value;
                if (!val) return;
                if (val === '__open_local__') {
                  dbFileInputRef.current?.click();
                  return;
                }
                const entry = workspaceDbFiles.find((f) => f.path === val);
                if (entry) void onOpenWorkspaceDb(entry);
              }}
              aria-label="Select SQLite database"
              className="max-w-[170px] bg-transparent text-xs font-medium text-slate-800 outline-none cursor-pointer"
            >
              {!session && <option value="">No database…</option>}
              {session && !session.sourcePath && (
                <option value="__local__">{session.fileName} (local)</option>
              )}
              {workspaceDbFiles.map((db) => (
                <option key={db.path} value={db.path}>
                  {db.name}
                </option>
              ))}
              <option value="__open_local__">Open local .db file…</option>
            </select>
          </div>

          {/* Run Controls */}
          <button
            type="button"
            onClick={() => executeSql('auto')}
            className="inline-flex h-8 items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer whitespace-nowrap"
            title="Run selection or query (Ctrl/Cmd+Enter)"
          >
            <Play className="h-3.5 w-3.5 fill-current" />
            <span>Run</span>
          </button>
          <button
            type="button"
            onClick={() => executeSql('all')}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-[#0D6E52]/40 bg-[#ECFDF5] px-2.5 text-xs font-semibold text-[#065F46] hover:bg-[#D1FAE5] cursor-pointer whitespace-nowrap"
            title="Run all statements in script (Ctrl/Cmd+Shift+Enter)"
          >
            <Play className="h-3 w-3" />
            <span className="hidden sm:inline">Run All</span>
          </button>
          <button
            type="button"
            onClick={handleExplain}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
            title="Inspect SQLite query plan (EXPLAIN QUERY PLAN)"
          >
            <Sparkles className="h-3.5 w-3.5" />
            <span className="hidden md:inline">Explain</span>
          </button>
          <button
            type="button"
            onClick={handleFormat}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
            title="Format SQL (Ctrl/Cmd+Shift+F)"
          >
            <Code2 className="h-3.5 w-3.5" />
            <span className="hidden md:inline">Format</span>
          </button>

          <span className="hidden sm:inline-block h-5 w-px bg-slate-200 mx-0.5" aria-hidden="true" />

          {/* Editor Utilities */}
          <button
            type="button"
            onClick={() => editorRef.current?.openFind()}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
            title="Find & Replace (Ctrl/Cmd+F)"
            aria-label="Find and Replace"
          >
            <Search className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setWordWrap((w) => !w)}
            className={`inline-flex h-8 w-8 items-center justify-center rounded-md border cursor-pointer ${
              wordWrap
                ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                : 'border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46]'
            }`}
            title="Toggle word wrap"
            aria-label="Toggle word wrap"
          >
            <WrapText className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setEditorDark((d) => !d)}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
            title={editorDark ? 'Switch editor to light theme' : 'Switch editor to dark theme'}
            aria-label="Toggle editor theme"
          >
            {editorDark ? <Sun className="h-3.5 w-3.5" /> : <Moon className="h-3.5 w-3.5" />}
          </button>
          <div className="hidden lg:inline-flex h-8 items-center rounded-md border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              onClick={() => setFontSize((s) => Math.max(11, s - 1))}
              className="px-2 h-full text-[11px] font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer"
              title="Decrease font size"
            >
              A-
            </button>
            <span className="px-1.5 text-[10px] font-mono text-slate-400 tabular-nums border-x border-slate-200">
              {fontSize}
            </span>
            <button
              type="button"
              onClick={() => setFontSize((s) => Math.min(20, s + 1))}
              className="px-2 h-full text-[11px] font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer"
              title="Increase font size"
            >
              A+
            </button>
          </div>

          <button
            type="button"
            onClick={() => void onSaveFile()}
            disabled={saving}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-50 cursor-pointer whitespace-nowrap"
            title="Save .sql file (Ctrl/Cmd+S)"
          >
            <Save className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">{saving ? 'Saving…' : 'Save'}</span>
          </button>
          <button
            type="button"
            onClick={() => {
              downloadBlob(content, fileName.endsWith('.sql') ? fileName : `${fileName}.sql`, 'text/sql;charset=utf-8');
              onNotify?.(`Downloaded ${fileName}`);
            }}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
            title="Download .sql file"
            aria-label="Download .sql file"
          >
            <Download className="h-3.5 w-3.5" />
          </button>
          {!embeddedSplitHeader && (
            <>
              <button
                type="button"
                onClick={() => setMaximized((m) => !m)}
                className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                title={maximized ? 'Exit full screen IDE' : 'Maximize SQL IDE'}
                aria-label={maximized ? 'Exit full screen IDE' : 'Maximize SQL IDE'}
              >
                {maximized ? <Minimize2 className="h-3.5 w-3.5" /> : <Maximize2 className="h-3.5 w-3.5" />}
              </button>
              <button
                type="button"
                onClick={onCloseIde}
                className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer whitespace-nowrap"
                title={hasActiveWorkbook ? 'Return to workbook' : 'Close SQL IDE'}
              >
                {hasActiveWorkbook ? (
                  <>
                    <FileSpreadsheet className="h-3.5 w-3.5 text-[#0D6E52]" />
                    <span className="hidden sm:inline">Workbook</span>
                  </>
                ) : (
                  <X className="h-3.5 w-3.5" />
                )}
              </button>
            </>
          )}
        </div>
      </div>

      {/* Main Split: Left Schema/Snippets/History Sidebar + Right Resizable Editor/Output */}
      <div
        className={`flex flex-1 min-h-0 overflow-hidden relative ${
          sidebarResizing ? 'select-none cursor-col-resize' : ''
        }`}
      >
        {sidebarOpen && (
          <aside
            style={{ width: sidebarWidth }}
            className="shrink-0 border-r border-slate-200 bg-white flex flex-col min-h-0 overflow-hidden"
          >
            {/* Sub-tabs */}
            <div className="grid grid-cols-3 border-b border-slate-200 bg-slate-50 text-[11px] font-semibold shrink-0">
              {(
                [
                  { id: 'schema', label: 'Schema', Icon: Database },
                  { id: 'snippets', label: 'Snippets', Icon: BookOpen },
                  { id: 'history', label: 'History', Icon: History },
                ] as const
              ).map(({ id, label, Icon }) => {
                const active = sidebarTab === id;
                return (
                  <button
                    key={id}
                    type="button"
                    onClick={() => setSidebarTab(id)}
                    className={`flex items-center justify-center gap-1 py-2 border-b-2 transition-colors cursor-pointer ${
                      active
                        ? 'border-[#0D6E52] bg-white text-[#065F46]'
                        : 'border-transparent text-slate-500 hover:text-slate-800'
                    }`}
                  >
                    <Icon className="h-3 w-3" />
                    <span>{label}</span>
                  </button>
                );
              })}
            </div>

            {sidebarTab === 'schema' && (
              <div className="flex flex-1 min-h-0 flex-col">
                <div className="p-2 border-b border-slate-100 shrink-0">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2 top-1/2 -translate-y-1/2 h-3 w-3 text-slate-400" />
                    <input
                      type="text"
                      value={schemaFilter}
                      onChange={(e) => setSchemaFilter(e.target.value)}
                      placeholder="Filter tables & columns…"
                      className="h-7 w-full rounded-md border border-slate-200 bg-slate-50 pl-6 pr-2 text-[11px] text-slate-800 outline-none focus:border-[#0D6E52] focus:bg-white"
                    />
                  </div>
                </div>
                <div className="flex-1 overflow-y-auto p-1.5 space-y-0.5 grid-scroll">
                  {!session ? (
                    <div className="p-4 text-center text-xs text-slate-500 space-y-2.5">
                      <Database className="h-6 w-6 text-slate-300 mx-auto" />
                      <p>Connect a SQLite database to browse tables, autocomplete, and run queries.</p>
                      <button
                        type="button"
                        onClick={() => dbFileInputRef.current?.click()}
                        className="inline-flex items-center gap-1.5 rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
                      >
                        <FolderOpen className="h-3.5 w-3.5" />
                        Open .db file
                      </button>
                    </div>
                  ) : filteredTables.length === 0 ? (
                    <div className="p-4 text-center text-xs text-slate-400">
                      No matching tables or views.
                    </div>
                  ) : (
                    filteredTables.map((tbl) => {
                      const isExp = expandedTable === tbl.name;
                      return (
                        <div key={tbl.name} className="rounded-md overflow-hidden">
                          <div className="group flex items-center gap-1 rounded-md px-1.5 py-1.5 text-xs hover:bg-slate-100">
                            <button
                              type="button"
                              onClick={() => setExpandedTable(isExp ? null : tbl.name)}
                              className="flex flex-1 min-w-0 items-center gap-1.5 text-left cursor-pointer"
                              title={`${tbl.name} (${tbl.type}, ${tbl.rowCount} rows)`}
                            >
                              {isExp ? (
                                <ChevronDown className="h-3 w-3 shrink-0 text-slate-400" />
                              ) : (
                                <ChevronRight className="h-3 w-3 shrink-0 text-slate-400" />
                              )}
                              <Table2
                                className={`h-3.5 w-3.5 shrink-0 ${
                                  tbl.type === 'view' ? 'text-sky-600' : 'text-[#0D6E52]'
                                }`}
                              />
                              <span className="truncate font-medium text-slate-800">{tbl.name}</span>
                            </button>
                            <span className="text-[10px] text-slate-400 tabular-nums shrink-0 group-hover:hidden">
                              {tbl.rowCount}
                            </span>
                            <div className="hidden group-hover:flex items-center gap-0.5 shrink-0">
                              <button
                                type="button"
                                onClick={() => flashCopy(`tbl:${tbl.name}`, tbl.name, tbl.name)}
                                className="rounded p-0.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700 cursor-pointer"
                                title="Copy table name"
                              >
                                {copiedKey === `tbl:${tbl.name}` ? (
                                  <Check className="h-3 w-3 text-[#0D6E52]" />
                                ) : (
                                  <Copy className="h-3 w-3" />
                                )}
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  editorRef.current?.insertAtCursor(
                                    /^[A-Za-z_][A-Za-z0-9_]*$/.test(tbl.name)
                                      ? tbl.name
                                      : escapeIdent(tbl.name),
                                  )
                                }
                                className="rounded p-0.5 text-slate-400 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                                title="Insert table name at cursor"
                              >
                                <Plus className="h-3 w-3" />
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  const q = `SELECT *\nFROM ${escapeIdent(tbl.name)}\nLIMIT 100;`;
                                  onChangeContent(q);
                                  executeSql('auto', q);
                                }}
                                className="rounded p-0.5 text-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer"
                                title="Query first 100 rows"
                              >
                                <Play className="h-3 w-3" />
                              </button>
                            </div>
                          </div>
                          {isExp && (
                            <div className="ml-5 mr-1 mb-1 border-l border-slate-200 pl-2 space-y-0.5">
                              {tbl.columns.map((col) => (
                                <div
                                  key={col.name}
                                  className="group flex items-center justify-between gap-1 rounded px-1.5 py-0.5 text-[11px] hover:bg-slate-100"
                                >
                                  <button
                                    type="button"
                                    onClick={() => flashCopy(`col:${tbl.name}.${col.name}`, col.name, col.name)}
                                    className="flex flex-1 min-w-0 items-center gap-1 text-left cursor-pointer"
                                    title={`Click to copy "${col.name}"`}
                                  >
                                    {col.pk && (
                                      <KeyRound className="h-2.5 w-2.5 shrink-0 text-amber-500" />
                                    )}
                                    <span className="truncate font-mono text-slate-700">
                                      {copiedKey === `col:${tbl.name}.${col.name}` ? 'Copied!' : col.name}
                                    </span>
                                  </button>
                                  <span className="text-[9px] font-mono text-slate-400 shrink-0 group-hover:hidden">
                                    {col.type || 'ANY'}
                                  </span>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      editorRef.current?.insertAtCursor(
                                        /^[A-Za-z_][A-Za-z0-9_]*$/.test(col.name)
                                          ? col.name
                                          : escapeIdent(col.name),
                                      )
                                    }
                                    className="hidden group-hover:inline-flex rounded p-0.5 text-slate-400 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                                    title="Insert field name at cursor"
                                  >
                                    <Plus className="h-2.5 w-2.5" />
                                  </button>
                                </div>
                              ))}
                            </div>
                          )}
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            )}

            {sidebarTab === 'snippets' && (
              <div className="flex-1 overflow-y-auto p-2 space-y-1.5 grid-scroll">
                <p className="px-1 text-[10px] text-slate-400">
                  Click a template to insert it at your cursor.
                </p>
                {SQL_SNIPPETS.map((snip) => (
                  <button
                    key={snip.id}
                    type="button"
                    onClick={() =>
                      editorRef.current?.insertAtCursor(
                        content.trim() ? `\n\n${snip.code}` : snip.code,
                      )
                    }
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-left hover:border-[#0D6E52] hover:bg-[#ECFDF5]/50 transition-colors cursor-pointer"
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="text-xs font-semibold text-slate-800">{snip.title}</span>
                      <span className="text-[9px] font-semibold uppercase tracking-wide text-[#065F46] bg-[#ECFDF5] px-1.5 py-0.5 rounded">
                        {snip.category}
                      </span>
                    </div>
                    <p className="mt-0.5 text-[10px] text-slate-500 leading-snug">
                      {snip.description}
                    </p>
                  </button>
                ))}
              </div>
            )}

            {sidebarTab === 'history' && (
              <div className="flex flex-1 min-h-0 flex-col">
                <div className="flex items-center justify-between px-2.5 py-1.5 border-b border-slate-100 shrink-0">
                  <span className="text-[10px] font-medium text-slate-500">
                    {history.length} recent {history.length === 1 ? 'query' : 'queries'}
                  </span>
                  {history.length > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        setHistory([]);
                        saveHistory([]);
                      }}
                      className="inline-flex items-center gap-1 text-[10px] font-medium text-slate-400 hover:text-red-600 cursor-pointer"
                    >
                      <Trash2 className="h-3 w-3" />
                      Clear
                    </button>
                  )}
                </div>
                <div className="flex-1 overflow-y-auto p-2 space-y-1.5 grid-scroll">
                  {history.length === 0 ? (
                    <div className="p-4 text-center text-xs text-slate-400">
                      Executed queries appear here automatically (stored locally in your browser).
                    </div>
                  ) : (
                    history.map((item) => (
                      <div
                        key={item.id}
                        className="rounded-lg border border-slate-200 bg-white p-2 text-left hover:border-[#0D6E52] transition-colors"
                      >
                        <div className="flex items-center justify-between text-[10px] text-slate-400 mb-1">
                          <span className="inline-flex items-center gap-1 truncate">
                            <Clock className="h-2.5 w-2.5 shrink-0" />
                            {item.timestamp} · {item.dbName}
                          </span>
                          <span className="tabular-nums shrink-0">
                            {item.error ? (
                              <span className="text-red-500 font-semibold">ERR</span>
                            ) : (
                              `${item.rowCount}r · ${item.elapsedMs}ms`
                            )}
                          </span>
                        </div>
                        <pre className="font-mono text-[10px] text-slate-700 whitespace-pre-wrap line-clamp-3 leading-snug">
                          {item.sql}
                        </pre>
                        <div className="mt-1.5 flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => editorRef.current?.insertAtCursor(item.sql)}
                            className="rounded border border-slate-200 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                          >
                            Insert
                          </button>
                          <button
                            type="button"
                            onClick={() => onChangeContent(item.sql)}
                            className="rounded border border-slate-200 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                          >
                            Replace
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>
              </div>
            )}
          </aside>
        )}
        {sidebarOpen && (
          <div
            role="separator"
            aria-orientation="vertical"
            aria-label="Resize SQL sidebar"
            aria-valuemin={180}
            aria-valuemax={520}
            aria-valuenow={sidebarWidth}
            title="Drag to resize sidebar · Double-click to reset"
            onPointerDown={(e) => {
              e.preventDefault();
              sidebarResizeStartRef.current = { startX: e.clientX, startW: sidebarWidth };
              setSidebarResizing(true);
            }}
            onDoubleClick={() => {
              setSidebarWidth(264);
              try {
                window.localStorage.setItem('foliosheets-sql-ide-sidebar-width-v1', '264');
              } catch {
                // Ignore storage errors
              }
            }}
            className={`w-1.5 -mx-[3px] z-20 shrink-0 cursor-col-resize transition-colors ${
              sidebarResizing ? 'bg-[#0D6E52]/55' : 'hover:bg-[#0D6E52]/30'
            }`}
          />
        )}

        {/* Right Vertical Split: Code Editor + Resizable Output Viewer */}
        <div
          ref={splitContainerRef}
          className={`flex flex-1 min-w-0 min-h-0 flex-col overflow-hidden ${
            isDraggingSplit ? 'select-none cursor-row-resize' : ''
          }`}
        >
          {/* Top Pane: Syntax-Highlighted SQL Editor */}
          <div
            style={{ height: `${splitPct}%` }}
            className="flex min-h-[110px] flex-col overflow-hidden shrink-0"
          >
            <SqlCodeEditor
              ref={editorRef}
              value={content}
              onChange={onChangeContent}
              tables={tables}
              dark={editorDark}
              fontSize={fontSize}
              wordWrap={wordWrap}
              errorLine={errorLine}
              onRun={(sel) => executeSql('auto', sel || undefined)}
              onRunAll={() => executeSql('all')}
              onSave={() => void onSaveFile()}
              onCursorChange={setCursorInfo}
            />
            {/* Editor Micro Status Bar */}
            <div
              className={`flex items-center justify-between gap-2 border-t px-3 py-1 text-[10px] font-mono shrink-0 ${
                editorDark
                  ? 'border-slate-800 bg-slate-900 text-slate-400'
                  : 'border-slate-200 bg-slate-50 text-slate-500'
              }`}
            >
              <div className="flex items-center gap-3">
                <span className="tabular-nums">
                  Ln {cursorInfo.line}, Col {cursorInfo.col}
                </span>
                {cursorInfo.selectedChars > 0 && (
                  <span className="text-emerald-500 tabular-nums">
                    ({cursorInfo.selectedChars} selected)
                  </span>
                )}
              </div>
              <div className="hidden sm:flex items-center gap-3">
                <span>Ctrl+Enter Run</span>
                <span>Ctrl+/ Comment</span>
                <span>Ctrl+Shift+F Format</span>
                <span>Ctrl+Space Complete</span>
              </div>
            </div>
          </div>

          {/* Resizable Horizontal Drag Divider */}
          <div
            role="separator"
            aria-orientation="horizontal"
            aria-label="Resize query output panel"
            title="Drag to resize output viewer (double-click to reset)"
            onPointerDown={handleSplitPointerDown}
            onDoubleClick={() => applySplitPreset(52)}
            className={`group relative flex h-2 shrink-0 items-center justify-center border-y border-slate-200 bg-slate-100 hover:bg-[#ECFDF5] cursor-row-resize transition-colors ${
              isDraggingSplit ? 'bg-[#D1FAE5]' : ''
            }`}
          >
            <div className="h-0.5 w-10 rounded-full bg-slate-300 group-hover:bg-[#0D6E52]" />
          </div>

          {/* Bottom Pane: Size-Adjustable Output Viewer */}
          <div className="flex flex-1 min-h-[120px] flex-col bg-white overflow-hidden">
            {/* Output Tabs & Toolbar */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-2.5 py-1.5 shrink-0">
              <div className="flex items-center gap-1">
                {(
                  [
                    {
                      id: 'results',
                      label:
                        result && result.columns.length > 0
                          ? `Results (${result.rowCount.toLocaleString()})`
                          : 'Results',
                    },
                    {
                      id: 'messages',
                      label: messages.length > 0 ? `Messages (${messages.length})` : 'Messages',
                    },
                    {
                      id: 'explain',
                      label: 'Query Plan',
                    },
                  ] as const
                ).map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setOutputTab(t.id)}
                    className={`rounded-md px-2.5 py-1 text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                      outputTab === t.id
                        ? 'bg-white text-[#065F46] shadow-xs border border-slate-200'
                        : 'text-slate-600 hover:text-slate-900 border border-transparent'
                    }`}
                  >
                    {t.label}
                  </button>
                ))}
              </div>

              <div className="flex flex-wrap items-center gap-1.5">
                {outputTab === 'results' && result && result.columns.length > 0 && (
                  <>
                    <div className="relative">
                      <Search className="pointer-events-none absolute left-2 top-1/2 -translate-y-1/2 h-3 w-3 text-slate-400" />
                      <input
                        type="text"
                        value={outputSearch}
                        onChange={(e) => {
                          setOutputSearch(e.target.value);
                          setPageIdx(0);
                        }}
                        placeholder="Filter output…"
                        className="h-6 w-32 sm:w-40 rounded border border-slate-200 bg-white pl-6 pr-2 text-[11px] text-slate-800 outline-none focus:border-[#0D6E52]"
                      />
                    </div>
                    <span className="hidden lg:inline text-[10px] text-slate-400 whitespace-nowrap">
                      Click field name to copy · + inserts in editor
                    </span>
                    <button
                      type="button"
                      onClick={handleExportCsv}
                      className="inline-flex h-6 items-center gap-1 rounded border border-slate-200 bg-white px-2 text-[10px] font-medium text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                      title="Download output as CSV"
                    >
                      <Download className="h-2.5 w-2.5" />
                      CSV
                    </button>
                    <button
                      type="button"
                      onClick={handleExportJson}
                      className="inline-flex h-6 items-center gap-1 rounded border border-slate-200 bg-white px-2 text-[10px] font-medium text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                      title="Download output as JSON"
                    >
                      <Download className="h-2.5 w-2.5" />
                      JSON
                    </button>
                  </>
                )}

                {/* Quick Size Presets */}
                <div
                  className="inline-flex items-center rounded border border-slate-200 bg-white overflow-hidden"
                  title="Quick output viewer size"
                >
                  <button
                    type="button"
                    onClick={() => applySplitPreset(80)}
                    className={`px-1.5 h-6 text-[10px] font-medium cursor-pointer hover:bg-slate-100 ${
                      splitPct >= 75 ? 'bg-[#ECFDF5] text-[#065F46]' : 'text-slate-500'
                    }`}
                    title="Minimize output viewer"
                  >
                    S
                  </button>
                  <button
                    type="button"
                    onClick={() => applySplitPreset(52)}
                    className={`px-1.5 h-6 text-[10px] font-medium border-x border-slate-200 cursor-pointer hover:bg-slate-100 ${
                      splitPct > 35 && splitPct < 75
                        ? 'bg-[#ECFDF5] text-[#065F46]'
                        : 'text-slate-500'
                    }`}
                    title="Balanced split"
                  >
                    M
                  </button>
                  <button
                    type="button"
                    onClick={() => applySplitPreset(22)}
                    className={`inline-flex items-center px-1.5 h-6 text-[10px] font-medium cursor-pointer hover:bg-slate-100 ${
                      splitPct <= 35 ? 'bg-[#ECFDF5] text-[#065F46]' : 'text-slate-500'
                    }`}
                    title="Maximize output viewer"
                  >
                    <PanelBottom className="h-3 w-3" />
                  </button>
                </div>
              </div>
            </div>

            {/* Duplicate Field Name Warning Banner */}
            {outputTab === 'results' && showDuplicateWarning && (
              <div
                role="alert"
                className="flex items-start gap-2 border-b border-amber-200 bg-amber-50 px-3 py-1.5 text-[11px] text-amber-900 shrink-0"
              >
                <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600 mt-0.5" />
                <div className="min-w-0 leading-snug">
                  <span className="font-semibold">Duplicate table field names: </span>
                  <span>{duplicateColumns.map((d) => `${d.name} (×${d.count})`).join(', ')}</span>
                  <span className="text-amber-800">
                    . Consider adding SQL <code className="rounded bg-amber-100 px-1 font-mono">AS</code> aliases before inserting as a workbook table.
                  </span>
                </div>
              </div>
            )}

            {/* Output Body */}
            <div className="flex-1 min-h-0 overflow-auto grid-scroll">
              {outputTab === 'results' && (
                <>
                  {queryError && !result ? (
                    <div className="p-4 text-xs text-red-700 font-mono whitespace-pre-wrap">
                      {queryError}
                    </div>
                  ) : !result || result.columns.length === 0 ? (
                    <div className="flex h-full flex-col items-center justify-center p-6 text-center text-xs text-slate-400">
                      <Database className="h-6 w-6 text-slate-300 mb-2" />
                      {result?.statementNote ? (
                        <p className="text-[#065F46] font-medium">{result.statementNote}</p>
                      ) : (
                        <p>Run a query (Ctrl+Enter) to view results here.</p>
                      )}
                    </div>
                  ) : (
                    <table className="w-full border-separate border-spacing-0 text-xs">
                      <thead className="sticky top-0 z-10 bg-slate-100">
                        <tr>
                          <th className="border-b border-r border-slate-200 bg-slate-100 px-2 py-1.5 text-right font-mono text-[10px] font-medium text-slate-400 w-10">
                            #
                          </th>
                          {result.columns.map((col, idx) => {
                            const key = `hdr:${idx}:${col}`;
                            const isCopied = copiedKey === key;
                            const isDup =
                              showDuplicateWarning &&
                              duplicateColKeySet.has((col ?? '').trim().toLowerCase());
                            const isSorted = sortCol?.idx === idx;
                            return (
                              <th
                                key={`${col}-${idx}`}
                                className={`group border-b border-r px-2 py-1 text-left font-mono text-[11px] font-semibold whitespace-nowrap ${
                                  isDup
                                    ? 'border-amber-200 bg-amber-100/90 text-amber-900'
                                    : 'border-slate-200 bg-slate-100 text-slate-700'
                                }`}
                              >
                                <div className="inline-flex items-center gap-1">
                                  {isDup && (
                                    <AlertTriangle className="h-3 w-3 shrink-0 text-amber-600" />
                                  )}
                                  <button
                                    type="button"
                                    onClick={() => flashCopy(key, col, `"${col}"`)}
                                    className="inline-flex items-center gap-1 rounded px-1 py-0.5 hover:bg-slate-200/80 cursor-pointer"
                                    title={`Click to copy field name "${col}"`}
                                  >
                                    <span>{isCopied ? 'Copied!' : col}</span>
                                    {isCopied ? (
                                      <Check className="h-3 w-3 text-[#0D6E52]" />
                                    ) : (
                                      <Copy className="h-2.5 w-2.5 opacity-0 group-hover:opacity-60" />
                                    )}
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      editorRef.current?.insertAtCursor(
                                        /^[A-Za-z_][A-Za-z0-9_]*$/.test(col)
                                          ? col
                                          : escapeIdent(col),
                                      )
                                    }
                                    className="rounded p-0.5 text-slate-400 opacity-0 group-hover:opacity-100 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                                    title={`Insert "${col}" into editor`}
                                    aria-label={`Insert ${col} into editor`}
                                  >
                                    <Plus className="h-3 w-3" />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setSortCol((prev) =>
                                        prev && prev.idx === idx
                                          ? prev.dir === 'asc'
                                            ? { idx, dir: 'desc' }
                                            : null
                                          : { idx, dir: 'asc' },
                                      )
                                    }
                                    className={`rounded p-0.5 hover:bg-slate-200/80 cursor-pointer ${
                                      isSorted
                                        ? 'text-[#0D6E52] opacity-100'
                                        : 'text-slate-400 opacity-0 group-hover:opacity-100'
                                    }`}
                                    title={`Sort by ${col}`}
                                    aria-label={`Sort by ${col}`}
                                  >
                                    {isSorted && sortCol.dir === 'desc' ? (
                                      <ArrowDown className="h-3 w-3" />
                                    ) : (
                                      <ArrowUp className="h-3 w-3" />
                                    )}
                                  </button>
                                </div>
                              </th>
                            );
                          })}
                        </tr>
                      </thead>
                      <tbody>
                        {pageRows.length === 0 ? (
                          <tr>
                            <td
                              colSpan={result.columns.length + 1}
                              className="px-3 py-6 text-center text-xs text-slate-400"
                            >
                              {outputSearch ? 'No rows match your filter.' : 'Query returned 0 rows.'}
                            </td>
                          </tr>
                        ) : (
                          pageRows.map((row, ri) => {
                            const absRow = safePage * RESULTS_PAGE_SIZE + ri + 1;
                            return (
                              <tr key={absRow} className="hover:bg-slate-50">
                                <td className="border-b border-r border-slate-100 bg-slate-50/60 px-2 py-1 text-right font-mono text-[10px] text-slate-400 tabular-nums">
                                  {absRow}
                                </td>
                                {row.map((val, ci) => {
                                  const cellStr = String(val ?? '');
                                  const cKey = `c:${absRow}:${ci}`;
                                  return (
                                    <td
                                      key={ci}
                                      onClick={() => cellStr && flashCopy(cKey, cellStr, 'cell value')}
                                      title={cellStr ? `${cellStr}\n(click to copy)` : undefined}
                                      className={`border-b border-r border-slate-100 px-2.5 py-1 whitespace-nowrap max-w-[260px] truncate tabular-nums ${
                                        cellStr ? 'text-slate-800 cursor-pointer hover:bg-[#ECFDF5]/60' : 'text-slate-300'
                                      }`}
                                    >
                                      {cellStr === '' ? '—' : cellStr}
                                    </td>
                                  );
                                })}
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  )}
                </>
              )}

              {outputTab === 'messages' && (
                <div className="p-2.5 space-y-1.5 font-mono text-[11px]">
                  {messages.length === 0 ? (
                    <p className="p-4 text-center font-sans text-xs text-slate-400">
                      Execution log messages will appear here.
                    </p>
                  ) : (
                    messages.map((m) => (
                      <div
                        key={m.id}
                        className={`rounded-md border px-2.5 py-1.5 ${
                          m.tone === 'err'
                            ? 'border-red-200 bg-red-50 text-red-800'
                            : m.tone === 'info'
                              ? 'border-sky-200 bg-sky-50 text-sky-900'
                              : 'border-slate-200 bg-slate-50 text-slate-800'
                        }`}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <span className="font-semibold">{m.text}</span>
                          <span className="text-[10px] opacity-60 shrink-0">{m.time}</span>
                        </div>
                        {m.detail && (
                          <div className="mt-0.5 text-[10px] opacity-75 truncate">{m.detail}</div>
                        )}
                      </div>
                    ))
                  )}
                </div>
              )}

              {outputTab === 'explain' && (
                <>
                  {!explainResult ? (
                    <div className="flex h-full flex-col items-center justify-center p-6 text-center text-xs text-slate-400">
                      <Sparkles className="h-6 w-6 text-slate-300 mb-2" />
                      <p>Click Explain in the toolbar to inspect SQLite&apos;s query execution plan.</p>
                    </div>
                  ) : (
                    <table className="w-full border-separate border-spacing-0 text-xs font-mono">
                      <thead className="sticky top-0 bg-slate-100">
                        <tr>
                          {explainResult.columns.map((c) => (
                            <th
                              key={c}
                              className="border-b border-r border-slate-200 px-3 py-1.5 text-left text-[11px] font-semibold text-slate-700"
                            >
                              {c}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {explainResult.rows.map((row, ri) => (
                          <tr key={ri} className="hover:bg-slate-50">
                            {row.map((val, ci) => (
                              <td
                                key={ci}
                                className="border-b border-r border-slate-100 px-3 py-1.5 text-slate-800 whitespace-pre-wrap"
                              >
                                {val}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </>
              )}
            </div>

            {/* Duplicate Field Name Inline Confirm */}
            {confirmDuplicateInsert && duplicateColumns.length > 0 && (
              <div
                role="alertdialog"
                className="flex flex-wrap items-center justify-between gap-2 border-t border-amber-300 bg-amber-50 px-3 py-2 text-xs text-amber-950 shrink-0"
              >
                <div className="flex items-center gap-2 min-w-0">
                  <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600" />
                  <span className="truncate">
                    Duplicate fields ({duplicateColumns.map((d) => `${d.name} ×${d.count}`).join(', ')}). Insert as table anyway?
                  </span>
                </div>
                <div className="flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmDuplicateInsert(false);
                      editorRef.current?.focus();
                    }}
                    className="rounded border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-medium text-amber-900 hover:bg-amber-100 cursor-pointer"
                  >
                    Edit SQL
                  </button>
                  <button
                    type="button"
                    onClick={() => handleTriggerInsert(true)}
                    className="rounded bg-amber-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-amber-700 cursor-pointer"
                  >
                    Insert anyway
                  </button>
                </div>
              </div>
            )}

            {/* Output Footer: Pagination + Insert into Workbook */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-3 py-2 shrink-0">
              <div className="flex items-center gap-2 text-[11px] text-slate-500 tabular-nums">
                {result && result.columns.length > 0 ? (
                  <>
                    <span>
                      {filteredAndSortedRows.length.toLocaleString()} row
                      {filteredAndSortedRows.length === 1 ? '' : 's'} · {result.columns.length} col
                      {result.columns.length === 1 ? '' : 's'} · {result.elapsedMs} ms
                    </span>
                    {totalPages > 1 && (
                      <div className="inline-flex items-center gap-0.5 rounded border border-slate-200 bg-white px-1">
                        <button
                          type="button"
                          disabled={safePage === 0}
                          onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                          className="p-0.5 disabled:opacity-30 cursor-pointer"
                          aria-label="Previous page"
                        >
                          <ChevronLeft className="h-3 w-3" />
                        </button>
                        <span className="px-1 text-[10px]">
                          {safePage + 1}/{totalPages}
                        </span>
                        <button
                          type="button"
                          disabled={safePage >= totalPages - 1}
                          onClick={() => setPageIdx((p) => Math.min(totalPages - 1, p + 1))}
                          className="p-0.5 disabled:opacity-30 cursor-pointer"
                          aria-label="Next page"
                        >
                          <ChevronRight className="h-3 w-3" />
                        </button>
                      </div>
                    )}
                  </>
                ) : (
                  <span>Ready · Offline SQLite IDE</span>
                )}
              </div>

              {/* Insert into Workbook Controls */}
              <div className="flex flex-wrap items-center gap-1.5">
                <input
                  value={tabName}
                  onChange={(e) => setTabName(e.target.value)}
                  placeholder="Tab name"
                  className="h-7 w-28 sm:w-32 rounded border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                  aria-label="Workbook tab name"
                />
                <label className="inline-flex h-7 items-center gap-1 rounded border border-slate-200 bg-white px-2 text-[11px] font-medium text-slate-700 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={createAsTable}
                    onChange={(e) => setCreateAsTable(e.target.checked)}
                    className="h-3 w-3 rounded border-slate-300 accent-[#0D6E52]"
                  />
                  <span>Table</span>
                </label>
                {createAsTable && (
                  <input
                    value={tableName}
                    onChange={(e) => setTableName(e.target.value)}
                    placeholder="Table name"
                    className="h-7 w-28 rounded border border-slate-300 bg-white px-2 font-mono text-[11px] text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                    aria-label="Workbook table name"
                  />
                )}
                <div className="inline-flex rounded border border-slate-200 bg-slate-200/70 p-0.5 text-[10px] font-medium">
                  <button
                    type="button"
                    onClick={() => setInsertMode('new-sheet')}
                    className={`rounded px-2 py-0.5 cursor-pointer ${
                      insertMode === 'new-sheet' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                    }`}
                  >
                    New tab
                  </button>
                  <button
                    type="button"
                    disabled={!hasActiveSheet}
                    onClick={() => setInsertMode('replace-sheet')}
                    className={`rounded px-2 py-0.5 disabled:opacity-40 cursor-pointer ${
                      insertMode === 'replace-sheet' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600'
                    }`}
                  >
                    Replace
                  </button>
                </div>
                <button
                  type="button"
                  disabled={!result || result.columns.length === 0}
                  onClick={() => handleTriggerInsert(false)}
                  className="inline-flex h-7 items-center gap-1 rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:pointer-events-none cursor-pointer whitespace-nowrap"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                  <span>{createAsTable ? 'Insert table' : 'Insert'}</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
