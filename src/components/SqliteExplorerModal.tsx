import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  Check,
  ChevronDown,
  ChevronRight,
  Copy,
  Database,
  Download,
  FileCode2,
  FilePlus,
  FileText,
  GripVertical,
  Link2,
  ListChecks,
  Maximize2,
  Minimize2,
  Pencil,
  Play,
  Plus,
  RefreshCw,
  Save,
  Table2,
  Trash2,
  Unplug,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  type NewColumnDef,
  SQLITE_COLUMN_TYPES,
  type SqliteColumnInfo,
  type SqliteColumnType,
  type SqliteFieldDropdownConfig,
  type SqliteQueryResult,
  type SqliteSession,
  type SqliteTableInfo,
  buildCreateTableSql,
  escapeIdent,
  findDuplicateQueryColumns,
  inferSheetNameFromSql,
  moveItemByOffset,
  moveItemToTarget,
} from '../spreadsheet/sqliteClient';
import {
  getSqlAutocomplete,
  type SqlAutocompleteResult,
  type SqlSuggestion,
} from '../spreadsheet/sqlAutocomplete';
import type { SheetSqlSource, WorkspaceEntry } from '../spreadsheet/types';
import {
  type CaretCoords,
  SqlAutocompletePopup,
  getTextareaCaretCoords,
} from './SqlAutocompletePopup';
import { SqliteEditTablePane } from './SqliteEditTablePane';

const SqliteRelationalMapPane = React.lazy(() =>
  import('./SqliteRelationalMapPane').then((m) => ({ default: m.SqliteRelationalMapPane })),
);

type RightPaneMode = 'query' | 'edit-table' | 'create-table' | 'add-row' | 'relational-map';

export interface EditingSqlLink {
  sheetId: string;
  tableId: string | null;
  targetLabel: string;
  source: SheetSqlSource;
}

interface SqliteExplorerModalProps {
  open: boolean;
  session: SqliteSession | null;
  tables: SqliteTableInfo[];
  workspaceDbFiles: WorkspaceEntry[];
  hasActiveSheet: boolean;
  loading: boolean;
  errorMessage: string | null;
  isDirty: boolean;
  workspaceLabel: string;
  onClose: () => void;
  onPickLocalDbFile: (file: File) => void;
  onOpenWorkspaceDb: (entry: WorkspaceEntry) => void;
  onCreateNewDb: (fileName: string) => Promise<void> | void;
  onDownloadDb: () => void;
  onDownloadSqlDump?: (mode: 'full' | 'schema') => void;
  onDatabaseChanged: () => Promise<void> | void;
  onDisconnect: () => void;
  onInsertResult: (
    result: SqliteQueryResult,
    tabName: string,
    mode: 'new-sheet' | 'replace-sheet',
    query: string,
    options?: { createAsTable: boolean; tableName: string },
  ) => void;
  editingLink?: EditingSqlLink | null;
  onCancelEditLink?: () => void;
  onSaveLinkedQuery?: (query: string, alsoRefresh: boolean) => void;
  onSendFromSheet?: () => void;
}

interface BuilderColumn extends NewColumnDef {
  id: string;
}

function makeColumnId(): string {
  return `col-${Math.random().toString(36).slice(2, 9)}`;
}

function createStarterColumns(): BuilderColumn[] {
  return [
    {
      id: makeColumnId(),
      name: 'id',
      type: 'INTEGER',
      primaryKey: true,
      autoIncrement: true,
      notNull: false,
      defaultValue: '',
    },
    {
      id: makeColumnId(),
      name: 'name',
      type: 'TEXT',
      primaryKey: false,
      autoIncrement: false,
      notNull: true,
      defaultValue: '',
    },
  ];
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function isNumericSqliteType(type: string): boolean {
  const upper = type.toUpperCase();
  return (
    upper.includes('INT') ||
    upper.includes('REAL') ||
    upper.includes('FLOA') ||
    upper.includes('DOUB') ||
    upper.includes('NUM') ||
    upper.includes('DEC')
  );
}

function isIntegerSqliteType(type: string): boolean {
  return type.toUpperCase().includes('INT');
}

function isBlobSqliteType(type: string): boolean {
  return type.toUpperCase().includes('BLOB');
}

export const SqliteExplorerModal: React.FC<SqliteExplorerModalProps> = ({
  open,
  session,
  tables,
  workspaceDbFiles,
  hasActiveSheet,
  loading,
  errorMessage,
  isDirty,
  workspaceLabel,
  onClose,
  onPickLocalDbFile,
  onOpenWorkspaceDb,
  onCreateNewDb,
  onDownloadDb,
  onDownloadSqlDump,
  onDatabaseChanged,
  onDisconnect,
  onInsertResult,
  editingLink = null,
  onCancelEditLink,
  onSaveLinkedQuery,
  onSendFromSheet,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const newDbInputRef = useRef<HTMLInputElement>(null);
  const tableNameInputRef = useRef<HTMLInputElement>(null);
  const downloadMenuRef = useRef<HTMLDivElement>(null);
  const sqlTextareaRef = useRef<HTMLTextAreaElement>(null);
  const editingLinkRef = useRef<EditingSqlLink | null>(editingLink);
  editingLinkRef.current = editingLink;

  const [expandedTable, setExpandedTable] = useState<string | null>(null);
  const [rightMode, setRightMode] = useState<RightPaneMode>('query');
  const [downloadMenuOpen, setDownloadMenuOpen] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [isDesktop, setIsDesktop] = useState(() =>
    typeof window !== 'undefined' ? window.matchMedia('(min-width: 768px)').matches : true,
  );
  const [sidebarWidth, setSidebarWidth] = useState<number>(() => {
    if (typeof window === 'undefined') return 280;
    try {
      const saved = Number(window.localStorage.getItem('foliosheets-sqlite-sidebar-width'));
      if (Number.isFinite(saved) && saved >= 200 && saved <= 560) return Math.round(saved);
    } catch {
      // Ignore storage errors
    }
    return 280;
  });
  const [sidebarResizing, setSidebarResizing] = useState(false);
  const sidebarResizeStartRef = useRef<{ startX: number; startW: number } | null>(null);
  const latestSidebarWidthRef = useRef(sidebarWidth);
  latestSidebarWidthRef.current = sidebarWidth;

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const mq = window.matchMedia('(min-width: 768px)');
    const onChange = (e: MediaQueryListEvent) => setIsDesktop(e.matches);
    setIsDesktop(mq.matches);
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  useEffect(() => {
    if (!sidebarResizing) return;
    const onMove = (e: PointerEvent) => {
      const st = sidebarResizeStartRef.current;
      if (!st) return;
      const maxW = Math.min(560, Math.max(240, window.innerWidth - 360));
      const next = Math.max(200, Math.min(maxW, Math.round(st.startW + (e.clientX - st.startX))));
      setSidebarWidth(next);
    };
    const onUp = () => {
      setSidebarResizing(false);
      sidebarResizeStartRef.current = null;
      try {
        window.localStorage.setItem(
          'foliosheets-sqlite-sidebar-width',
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

  useEffect(() => {
    if (!downloadMenuOpen) return;
    const onDocDown = (e: MouseEvent) => {
      if (downloadMenuRef.current && !downloadMenuRef.current.contains(e.target as Node)) {
        setDownloadMenuOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setDownloadMenuOpen(false);
      }
    };
    document.addEventListener('mousedown', onDocDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onDocDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [downloadMenuOpen]);

  // Create new DB inline form
  const [showNewDbForm, setShowNewDbForm] = useState(false);
  const [newDbName, setNewDbName] = useState('');
  const [newDbError, setNewDbError] = useState<string | null>(null);
  const [creatingDb, setCreatingDb] = useState(false);

  // Query editor state
  const [sql, setSql] = useState('');
  const [result, setResult] = useState<SqliteQueryResult | null>(null);
  const [queryError, setQueryError] = useState<string | null>(null);
  const [tabName, setTabName] = useState('SQL Query');
  const [createAsTable, setCreateAsTable] = useState(true);
  const [queryTableName, setQueryTableName] = useState('');
  const [insertMode, setInsertMode] = useState<'new-sheet' | 'replace-sheet'>('new-sheet');
  const [lastExecutedSql, setLastExecutedSql] = useState('');
  const [confirmDuplicateInsert, setConfirmDuplicateInsert] = useState<'insert' | 'refresh' | null>(null);
  const [sqlAc, setSqlAc] = useState<{
    result: SqlAutocompleteResult;
    activeIndex: number;
    coords: CaretCoords;
    containerWidth: number;
  } | null>(null);
  const acBlurTimerRef = useRef<number | null>(null);

  const duplicateColumns = useMemo(
    () => (result && result.columns.length > 0 ? findDuplicateQueryColumns(result.columns) : []),
    [result],
  );
  const duplicateColKeySet = useMemo(
    () => new Set(duplicateColumns.map((d) => d.name.toLowerCase())),
    [duplicateColumns],
  );
  const showDuplicateFieldWarning =
    duplicateColumns.length > 0 && (createAsTable || Boolean(editingLink));

  useEffect(() => {
    setConfirmDuplicateInsert(null);
  }, [result, createAsTable, open, rightMode]);

  useEffect(() => {
    return () => {
      if (acBlurTimerRef.current !== null) {
        window.clearTimeout(acBlurTimerRef.current);
      }
    };
  }, []);

  // GUI table builder state
  const [newTableName, setNewTableName] = useState('');
  const [builderCols, setBuilderCols] = useState<BuilderColumn[]>(() => createStarterColumns());
  const [dragBuilderColId, setDragBuilderColId] = useState<string | null>(null);
  const [dropBuilderTarget, setDropBuilderTarget] = useState<{
    id: string;
    position: 'before' | 'after';
  } | null>(null);
  const armedBuilderDragRef = useRef<string | null>(null);
  const [builderError, setBuilderError] = useState<string | null>(null);
  const [builderSuccess, setBuilderSuccess] = useState<{ tableName: string; sql: string } | null>(
    null,
  );

  // Add row form state
  const [rowTableName, setRowTableName] = useState('');
  const [rowValues, setRowValues] = useState<Record<string, string>>({});
  const [rowNulls, setRowNulls] = useState<Record<string, boolean>>({});
  const [rowManualEntry, setRowManualEntry] = useState<Record<string, boolean>>({});
  const [rowError, setRowError] = useState<string | null>(null);
  const [rowSuccess, setRowSuccess] = useState<{ tableName: string; count: number } | null>(null);

  // Shared custom field dropdowns state (stored inside the .db file)
  const [fieldDropdowns, setFieldDropdowns] = useState<
    Record<string, SqliteFieldDropdownConfig>
  >({});
  const [openDropdownEditorCol, setOpenDropdownEditorCol] = useState<string | null>(null);
  const [newDropdownOptionDraft, setNewDropdownOptionDraft] = useState('');
  const [newDropdownOptionError, setNewDropdownOptionError] = useState<string | null>(null);
  const dropdownOptionInputRef = useRef<HTMLInputElement>(null);

  // Edit table schema state
  const [editTableName, setEditTableName] = useState('');
  const [confirmDropView, setConfirmDropView] = useState<string | null>(null);

  const editableTables = useMemo(() => tables.filter((t) => t.type === 'table'), [tables]);
  const selectedRowTable = useMemo(
    () => editableTables.find((t) => t.name === rowTableName) ?? editableTables[0] ?? null,
    [editableTables, rowTableName],
  );

  // Reset editor state ONLY when a different database session is opened
  useEffect(() => {
    setResult(null);
    setQueryError(null);
    setLastExecutedSql('');
    setBuilderError(null);
    setBuilderSuccess(null);
    setDragBuilderColId(null);
    setDropBuilderTarget(null);
    armedBuilderDragRef.current = null;
    setRowError(null);
    setRowSuccess(null);
    setRowValues({});
    setRowNulls({});
    setRowManualEntry({});
    setOpenDropdownEditorCol(null);
    setNewDropdownOptionDraft('');
    setNewDropdownOptionError(null);
    setSqlAc(null);
    setConfirmDropView(null);
    setShowNewDbForm(false);
    setNewDbError(null);
    setCreateAsTable(true);
    setQueryTableName('');

    const activeEdit = editingLinkRef.current;
    if (session) {
      setFieldDropdowns(session.getFieldDropdowns());
      const initialTables = session.listTableSchemas();
      if (activeEdit) {
        setSql(activeEdit.source.query);
        setRightMode('query');
        if (initialTables.length > 0) {
          setExpandedTable(initialTables[0].name);
          const firstTable = initialTables.find((t) => t.type === 'table');
          setRowTableName(firstTable ? firstTable.name : '');
        } else {
          setExpandedTable(null);
          setRowTableName('');
        }
      } else if (initialTables.length > 0) {
        const first = initialTables[0];
        setSql(session.buildSelectPreview(first.name, 500));
        setExpandedTable(first.name);
        setTabName(first.name.slice(0, 32));
        const firstTable = initialTables.find((t) => t.type === 'table');
        setRowTableName(firstTable ? firstTable.name : '');
        setRightMode('query');
      } else {
        setSql('');
        setExpandedTable(null);
        setTabName('SQL Query');
        setRowTableName('');
        setRightMode('create-table');
      }
      const firstEditable = initialTables.find((t) => t.type === 'table');
      setEditTableName(firstEditable ? firstEditable.name : '');
    } else {
      setFieldDropdowns({});
      setEditTableName('');
      setSql(activeEdit ? activeEdit.source.query : '');
      setExpandedTable(null);
      setTabName('SQL Query');
      setRowTableName('');
      setRightMode('query');
    }
  }, [session]);

  // Seed editor immediately when entering linked-query edit mode on an already-open session
  useEffect(() => {
    if (!open || !editingLink) return;
    setRightMode('query');
    setSql(editingLink.source.query);
    setResult(null);
    setQueryError(null);
    setLastExecutedSql('');
  }, [open, editingLink]);

  // Keep selectedRowTable & editTableName valid if tables are dropped or added via SQL
  useEffect(() => {
    if (editableTables.length === 0) {
      setRowTableName('');
      setEditTableName('');
      return;
    }
    if (!editableTables.some((t) => t.name === rowTableName)) {
      setRowTableName(editableTables[0].name);
    }
    if (!editableTables.some((t) => t.name === editTableName)) {
      setEditTableName(editableTables[0].name);
    }
  }, [editableTables, rowTableName, editTableName]);

  useEffect(() => {
    if (!hasActiveSheet) setInsertMode('new-sheet');
  }, [hasActiveSheet]);

  useEffect(() => {
    if (showNewDbForm) {
      requestAnimationFrame(() => newDbInputRef.current?.focus());
    }
  }, [showNewDbForm]);

  const previewRows = useMemo(() => (result ? result.rows.slice(0, 100) : []), [result]);

  const createTablePreview = useMemo(() => {
    try {
      return {
        sql: buildCreateTableSql(newTableName, builderCols),
        error: null as string | null,
      };
    } catch (err) {
      return {
        sql: '',
        error: err instanceof Error ? err.message : 'Invalid table definition.',
      };
    }
  }, [newTableName, builderCols]);

  const pkColumnCount = useMemo(
    () => builderCols.filter((c) => c.primaryKey).length,
    [builderCols],
  );

  // Map lowercase field name -> editable tables that contain that field name
  const fieldTableUsage = useMemo(() => {
    const map = new Map<string, string[]>();
    if (!open) return map;
    for (const t of editableTables) {
      const seenInTable = new Set<string>();
      for (const col of t.columns) {
        const key = col.name.trim().toLowerCase();
        if (!key || seenInTable.has(key)) continue;
        seenInTable.add(key);
        const list = map.get(key) ?? [];
        list.push(t.name);
        map.set(key, list);
      }
    }
    return map;
  }, [open, editableTables]);

  // All relational candidate fields grouped by existing table (for New Table builder)
  const dbRelationalTables = useMemo(
    () =>
      open
        ? editableTables
            .filter((t) => t.columns.length > 0)
            .map((t) => ({ tableName: t.name, columns: t.columns }))
        : [],
    [open, editableTables],
  );

  // Stable key of columns with custom dropdowns enabled so adding/removing options
  // doesn't trigger redundant SELECT DISTINCT scans across the entire database.
  const enabledDropdownColsKey = useMemo(() => {
    if (!open || !session || !selectedRowTable || rightMode !== 'add-row') return '';
    return selectedRowTable.columns
      .map((col) => col.name.trim().toLowerCase())
      .filter((key) => Boolean(fieldDropdowns[key]?.enabled))
      .sort()
      .join('\0');
  }, [open, session, selectedRowTable, rightMode, fieldDropdowns]);

  // Distinct values across the DB file for each relational or custom-dropdown column in Add Row
  const relationalValuesByCol = useMemo(() => {
    const map = new Map<string, { values: string[]; sources: string[] }>();
    if (!open || !session || !selectedRowTable || rightMode !== 'add-row') return map;
    const enabledSet = enabledDropdownColsKey ? new Set(enabledDropdownColsKey.split('\0')) : null;
    for (const col of selectedRowTable.columns) {
      const fieldKey = col.name.trim().toLowerCase();
      if (col.references || enabledSet?.has(fieldKey)) {
        map.set(
          col.name,
          session.getDistinctValuesAcrossDb(col.name, col.references, 300, editableTables),
        );
      }
    }
    return map;
  }, [open, session, selectedRowTable, rightMode, editableTables, enabledDropdownColsKey]);

  if (!open) return null;

  const resetRowInputs = () => {
    setRowValues({});
    setRowNulls({});
    setRowManualEntry({});
    setOpenDropdownEditorCol(null);
    setNewDropdownOptionDraft('');
    setNewDropdownOptionError(null);
    setRowError(null);
  };

  const focusDropdownOptionInput = () => {
    requestAnimationFrame(() => dropdownOptionInputRef.current?.focus());
  };

  const handleToggleCustomDropdown = (colName: string) => {
    if (!session) return;
    const key = colName.trim().toLowerCase();
    const current = fieldDropdowns[key];
    const nextEnabled = !current?.enabled;
    const existingOptions = current?.options ?? [];
    try {
      const saved = session.setFieldDropdown(colName, {
        enabled: nextEnabled,
        options: existingOptions,
      });
      setFieldDropdowns((prev) => ({ ...prev, [key]: saved }));
      setRowError(null);
      setNewDropdownOptionDraft('');
      setNewDropdownOptionError(null);
      if (nextEnabled) {
        setRowManualEntry((prev) => ({ ...prev, [colName]: false }));
        setOpenDropdownEditorCol(colName);
        focusDropdownOptionInput();
      } else if (openDropdownEditorCol === colName) {
        setOpenDropdownEditorCol(null);
      }
      void onDatabaseChanged();
    } catch (err) {
      setRowError(err instanceof Error ? err.message : 'Could not update dropdown setting.');
    }
  };

  const handleAddDropdownOption = (colName: string, selectAfter = true) => {
    if (!session) return;
    const trimmed = newDropdownOptionDraft.trim();
    if (!trimmed) {
      setNewDropdownOptionError('Enter a choice to add.');
      return;
    }
    const key = colName.trim().toLowerCase();
    try {
      const existing = fieldDropdowns[key];
      const existingMatch = existing?.options.find(
        (opt) => opt.toLowerCase() === trimmed.toLowerCase(),
      );
      if (existingMatch) {
        if (selectAfter) {
          setRowValues((prev) => ({ ...prev, [colName]: existingMatch }));
          setRowNulls((prev) => ({ ...prev, [colName]: false }));
          setRowManualEntry((prev) => ({ ...prev, [colName]: false }));
        }
        setNewDropdownOptionDraft('');
        setNewDropdownOptionError(`"${existingMatch}" is already in this list.`);
        return;
      }

      const saved = session.addFieldDropdownOption(colName, trimmed);
      setFieldDropdowns((prev) => ({ ...prev, [key]: saved }));
      if (selectAfter) {
        setRowValues((prev) => ({ ...prev, [colName]: trimmed }));
        setRowNulls((prev) => ({ ...prev, [colName]: false }));
        setRowManualEntry((prev) => ({ ...prev, [colName]: false }));
      }
      setNewDropdownOptionDraft('');
      setNewDropdownOptionError(null);
      setRowError(null);
      void onDatabaseChanged();
      focusDropdownOptionInput();
    } catch (err) {
      setNewDropdownOptionError(
        err instanceof Error ? err.message : 'Could not add dropdown option.',
      );
    }
  };

  const handleRemoveDropdownOption = (colName: string, option: string) => {
    if (!session) return;
    const key = colName.trim().toLowerCase();
    try {
      const saved = session.removeFieldDropdownOption(colName, option);
      setFieldDropdowns((prev) => ({ ...prev, [key]: saved }));
      setRowValues((prev) =>
        (prev[colName] ?? '').toLowerCase() === option.toLowerCase()
          ? { ...prev, [colName]: '' }
          : prev,
      );
      setNewDropdownOptionError(null);
      void onDatabaseChanged();
    } catch (err) {
      setNewDropdownOptionError(
        err instanceof Error ? err.message : 'Could not remove dropdown option.',
      );
    }
  };

  const handleOpenCreateDb = () => {
    setNewDbName('');
    setNewDbError(null);
    setShowNewDbForm(true);
  };

  const handleSubmitNewDb = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newDbName.trim();
    if (!trimmed) {
      setNewDbError('Enter a name for the new database file.');
      return;
    }
    setNewDbError(null);
    setCreatingDb(true);
    try {
      await onCreateNewDb(trimmed);
      setShowNewDbForm(false);
      setNewDbName('');
    } catch (err) {
      setNewDbError(err instanceof Error ? err.message : 'Could not create database file.');
    } finally {
      setCreatingDb(false);
    }
  };

  const closeSqlAc = () => setSqlAc(null);

  const updateSqlAutocomplete = (nextSql: string, cursor: number, el?: HTMLTextAreaElement | null) => {
    const target = el ?? sqlTextareaRef.current;
    if (!target || tables.length === 0) {
      setSqlAc(null);
      return;
    }
    const ac = getSqlAutocomplete(nextSql, cursor, tables);
    if (!ac || ac.items.length === 0) {
      setSqlAc(null);
      return;
    }
    const coords = getTextareaCaretCoords(target, cursor);
    const containerWidth = target.clientWidth || 400;
    setSqlAc((prev) => ({
      result: ac,
      activeIndex:
        prev && prev.result.contextLabel === ac.contextLabel
          ? Math.min(prev.activeIndex, ac.items.length - 1)
          : 0,
      coords,
      containerWidth,
    }));
  };

  const applySqlSuggestion = (item: SqlSuggestion) => {
    const el = sqlTextareaRef.current;
    const nextSql = sql.slice(0, item.replaceStart) + item.insertText + sql.slice(item.replaceEnd);
    const nextCursor = item.replaceStart + item.insertText.length;
    setSql(nextSql);

    requestAnimationFrame(() => {
      const activeEl = el ?? sqlTextareaRef.current;
      if (activeEl) {
        activeEl.focus();
        activeEl.setSelectionRange(nextCursor, nextCursor);
      }
      if (item.keepOpen) {
        updateSqlAutocomplete(nextSql, nextCursor, activeEl);
      } else {
        setSqlAc(null);
      }
    });
  };

  const runSql = (overrideSql?: string) => {
    if (!session) return;
    setSqlAc(null);
    const text = overrideSql ?? sql;
    setQueryError(null);
    try {
      const res = session.runQuery(text);
      setResult(res);
      setLastExecutedSql(text.trim());
      if (res.columns.length > 0) {
        setTabName(inferSheetNameFromSql(text, tabName || 'SQL Query'));
      }
      if (res.didMutate) {
        void onDatabaseChanged();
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
    setRightMode('query');
    runSql(nextSql);
  };

  const handleOpenAddRowForTable = (tableName: string) => {
    setRowTableName(tableName);
    setExpandedTable(tableName);
    resetRowInputs();
    setRowSuccess(null);
    setRightMode('add-row');
  };

  const handleOpenEditTable = (tableName: string) => {
    setEditTableName(tableName);
    setExpandedTable(tableName);
    setConfirmDropView(null);
    setRightMode('edit-table');
  };

  const handleDropView = (viewName: string) => {
    if (!session) return;
    try {
      session.dropTable(viewName, 'view');
      setConfirmDropView(null);
      if (expandedTable === viewName) setExpandedTable(null);
      void onDatabaseChanged();
    } catch (err) {
      setConfirmDropView(null);
      setQueryError(err instanceof Error ? err.message : 'Failed to delete view.');
    }
  };

  const handleOpenCreateTableMode = () => {
    setBuilderError(null);
    setBuilderSuccess(null);
    setRightMode('create-table');
    requestAnimationFrame(() => tableNameInputRef.current?.focus());
  };

  const mapToBuilderColumnType = (rawType: string): SqliteColumnType => {
    const upper = rawType.trim().toUpperCase();
    if (SQLITE_COLUMN_TYPES.includes(upper as SqliteColumnType)) {
      return upper as SqliteColumnType;
    }
    if (upper.includes('INT')) return 'INTEGER';
    if (upper.includes('REAL') || upper.includes('FLOA') || upper.includes('DOUB')) return 'REAL';
    if (upper.includes('NUM') || upper.includes('DEC') || upper.includes('BOOL')) return 'NUMERIC';
    if (upper.includes('BLOB')) return 'BLOB';
    return 'TEXT';
  };

  const handleCopyTableToBuilder = (sourceTable: SqliteTableInfo) => {
    const existingLower = new Set(tables.map((t) => t.name.toLowerCase()));
    let candidate = `${sourceTable.name}_copy`;
    let suffix = 2;
    while (existingLower.has(candidate.toLowerCase())) {
      candidate = `${sourceTable.name}_copy_${suffix}`;
      suffix += 1;
    }

    const copiedCols: BuilderColumn[] =
      sourceTable.columns.length > 0
        ? sourceTable.columns.map((col) => {
            const mappedType = mapToBuilderColumnType(col.type);
            const validRef =
              col.references && existingLower.has(col.references.table.toLowerCase())
                ? col.references
                : undefined;
            return {
              id: makeColumnId(),
              name: col.name,
              type: mappedType,
              primaryKey: col.pk,
              autoIncrement: col.autoIncrement && col.pk && mappedType === 'INTEGER',
              notNull: col.notnull,
              defaultValue: col.defaultValue ?? '',
              ...(validRef ? { references: validRef } : {}),
            };
          })
        : createStarterColumns();

    setNewTableName(candidate);
    setBuilderCols(copiedCols);
    setBuilderError(null);
    setBuilderSuccess(null);
    setSqlAc(null);
    setRightMode('create-table');
    requestAnimationFrame(() => {
      const input = tableNameInputRef.current;
      if (input) {
        input.focus();
        input.select();
      }
    });
  };

  const handleInsertCreateTableTemplate = () => {
    setSql(
      `CREATE TABLE "items" (\n  "id" INTEGER PRIMARY KEY AUTOINCREMENT,\n  "name" TEXT NOT NULL,\n  "quantity" INTEGER DEFAULT 0,\n  "price" REAL,\n  "created_at" TEXT DEFAULT CURRENT_TIMESTAMP\n);`,
    );
    setQueryError(null);
    setRightMode('query');
  };

  const handleInsertInsertTemplate = () => {
    const target =
      editableTables.find((t) => t.name === expandedTable) ?? editableTables[0] ?? null;
    if (!target) {
      setSql(`INSERT INTO "table_name" ("col1", "col2") VALUES ('value1', 123);`);
      return;
    }
    const nonAutoCols = target.columns.filter((c) => !c.autoIncrement);
    const colsToUse = nonAutoCols.length > 0 ? nonAutoCols : target.columns;
    const colList = colsToUse.map((c) => escapeIdent(c.name)).join(', ');
    const valList = colsToUse
      .map((c) => (isNumericSqliteType(c.type) ? '0' : `'${c.name}'`))
      .join(', ');
    setSql(`INSERT INTO ${escapeIdent(target.name)} (${colList})\nVALUES (${valList});`);
    setQueryError(null);
  };

  const handleAddBuilderColumn = () => {
    setBuilderCols((prev) => [
      ...prev,
      {
        id: makeColumnId(),
        name: '',
        type: 'TEXT',
        primaryKey: false,
        autoIncrement: false,
        notNull: false,
        defaultValue: '',
      },
    ]);
    setBuilderError(null);
    setBuilderSuccess(null);
  };

  const handleUpdateBuilderColumn = (
    id: string,
    patch: Partial<Omit<BuilderColumn, 'id'>>,
  ) => {
    setBuilderCols((prev) =>
      prev.map((c) => {
        if (c.id !== id) return c;
        const next = { ...c, ...patch };
        if (!next.primaryKey || next.type !== 'INTEGER') {
          next.autoIncrement = false;
        }
        return next;
      }),
    );
    setBuilderError(null);
    setBuilderSuccess(null);
  };

  const handleRemoveBuilderColumn = (id: string) => {
    setBuilderCols((prev) => (prev.length > 1 ? prev.filter((c) => c.id !== id) : prev));
    setBuilderError(null);
    setBuilderSuccess(null);
  };

  const handleMoveBuilderColumn = (index: number, delta: -1 | 1) => {
    setBuilderCols((prev) => moveItemByOffset(prev, index, delta));
    setBuilderError(null);
    setBuilderSuccess(null);
  };

  const handleDropBuilderColumn = (targetId: string, position: 'before' | 'after') => {
    if (!dragBuilderColId || dragBuilderColId === targetId) return;
    setBuilderCols((prev) => {
      const fromIndex = prev.findIndex((c) => c.id === dragBuilderColId);
      const toIndex = prev.findIndex((c) => c.id === targetId);
      return moveItemToTarget(prev, fromIndex, toIndex, position);
    });
    setBuilderError(null);
    setBuilderSuccess(null);
  };

  const handleCreateTableSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!session) return;
    setBuilderError(null);
    setBuilderSuccess(null);
    try {
      const createdName = newTableName.trim();
      const createdSql = session.createTable(createdName, builderCols);
      setBuilderSuccess({ tableName: createdName, sql: createdSql });
      setExpandedTable(createdName);
      setRowTableName(createdName);
      setNewTableName('');
      setBuilderCols(createStarterColumns());
      void onDatabaseChanged();
    } catch (err) {
      setBuilderError(err instanceof Error ? err.message : 'Could not create table.');
    }
  };

  const handleCustomizeTableSql = () => {
    if (!createTablePreview.sql) {
      setBuilderError(createTablePreview.error || 'Fix the table definition first.');
      return;
    }
    setSql(createTablePreview.sql);
    setQueryError(null);
    setRightMode('query');
  };

  const handleAddRowSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!session || !selectedRowTable) return;
    setRowError(null);

    const payload: Record<string, string | number | Uint8Array | null> = {};

    try {
      for (const col of selectedRowTable.columns) {
        const isNull = !!rowNulls[col.name];
        const raw = rowValues[col.name] ?? '';
        const trimmed = raw.trim();

        if (isNull) {
          if (col.notnull && !col.autoIncrement && col.defaultValue === null) {
            throw new Error(`Column "${col.name}" cannot be NULL.`);
          }
          payload[col.name] = null;
          continue;
        }

        if (raw === '' || (isNumericSqliteType(col.type) && trimmed === '')) {
          if (col.autoIncrement || col.defaultValue !== null) {
            // Omit so SQLite auto-generates ID or applies column DEFAULT
            continue;
          }
          if (col.notnull) {
            if (isNumericSqliteType(col.type) || isBlobSqliteType(col.type)) {
              throw new Error(`Column "${col.name}" is required.`);
            }
            // Allow empty string for NOT NULL TEXT columns
            payload[col.name] = '';
            continue;
          }
          payload[col.name] = null;
          continue;
        }

        if (isIntegerSqliteType(col.type)) {
          if (!/^-?\d+$/.test(trimmed)) {
            throw new Error(`Column "${col.name}" must be a whole number.`);
          }
          payload[col.name] = Number(trimmed);
        } else if (isNumericSqliteType(col.type)) {
          const parsed = Number(trimmed);
          if (!Number.isFinite(parsed)) {
            throw new Error(`Column "${col.name}" must be a valid number.`);
          }
          payload[col.name] = parsed;
        } else if (isBlobSqliteType(col.type)) {
          payload[col.name] = new TextEncoder().encode(raw);
        } else {
          payload[col.name] = raw;
        }
      }

      session.insertRow(selectedRowTable.name, payload);
      setRowValues({});
      setRowNulls({});
      setRowSuccess((prev) => ({
        tableName: selectedRowTable.name,
        count: prev && prev.tableName === selectedRowTable.name ? prev.count + 1 : 1,
      }));
      void onDatabaseChanged();
    } catch (err) {
      setRowError(err instanceof Error ? err.message : 'Could not insert row.');
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    onPickLocalDbFile(file);
  };

  const renderColumnMeta = (col: SqliteColumnInfo): string => {
    const parts: string[] = [col.type || 'ANY'];
    if (col.pk) parts.push('PK');
    if (col.autoIncrement) parts.push('Auto');
    else if (col.notnull) parts.push('Required');
    if (col.defaultValue !== null) parts.push(`Default: ${col.defaultValue}`);
    return parts.join(' · ');
  };

  const saveStatusText = session
    ? session.sourcePath
      ? isDirty
        ? 'Saving…'
        : `Saved in ${workspaceLabel}`
      : isDirty
        ? 'Unsaved edits — download to keep'
        : 'Opened locally'
    : '';

  return (
    <div
      className={`fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] ${
        isFullscreen ? 'p-0' : 'p-1.5 sm:p-4'
      }`}
      onClick={onClose}
    >
      <div
        className={`flex flex-col overflow-hidden bg-white ${
          isFullscreen
            ? 'h-full w-full max-w-none rounded-none border-0 shadow-none'
            : 'h-[95vh] sm:h-[92vh] w-full max-w-[1440px] rounded-xl border border-slate-200 shadow-2xl'
        }`}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-3 sm:px-4 py-2.5 sm:py-3 bg-slate-50/70 shrink-0">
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
                  ? `${formatBytes(session.byteSize)} · ${tables.length} ${tables.length === 1 ? 'table' : 'tables'} · ${saveStatusText}`
                  : 'Open an existing .db file or create a brand new database locally'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={handleOpenCreateDb}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap cursor-pointer"
              title="Create a new SQLite database file"
            >
              <Plus className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">New .db</span>
            </button>
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap cursor-pointer"
              title={session ? 'Open another .db file' : 'Open .db file'}
            >
              <FilePlus className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">{session ? 'Change' : 'Open .db'}</span>
            </button>
            {session && (
              <div ref={downloadMenuRef} className="relative inline-flex">
                <div
                  className={`inline-flex items-stretch rounded-lg border overflow-hidden transition-colors ${
                    !session.sourcePath && isDirty
                      ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                      : 'border-slate-300 bg-white text-slate-700'
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => {
                      setDownloadMenuOpen(false);
                      onDownloadDb();
                    }}
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium whitespace-nowrap cursor-pointer transition-colors ${
                      !session.sourcePath && isDirty
                        ? 'hover:bg-[#D1FAE5]'
                        : 'hover:bg-slate-50 hover:text-[#0D6E52]'
                    }`}
                    title="Download .db file"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span className="hidden sm:inline">Download</span>
                  </button>
                  {onDownloadSqlDump && (
                    <button
                      type="button"
                      onClick={() => setDownloadMenuOpen((o) => !o)}
                      className={`inline-flex items-center justify-center border-l px-1.5 py-1.5 cursor-pointer transition-colors ${
                        !session.sourcePath && isDirty
                          ? 'border-[#0D6E52]/30 hover:bg-[#D1FAE5]'
                          : 'border-slate-300 hover:bg-slate-50 hover:text-[#0D6E52]'
                      }`}
                      title="Download options (.db or .sql dump)"
                      aria-label="Download options"
                      aria-expanded={downloadMenuOpen}
                      aria-haspopup="menu"
                    >
                      <ChevronDown className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>

                {downloadMenuOpen && onDownloadSqlDump && (
                  <div
                    role="menu"
                    className="absolute right-0 top-full mt-1.5 z-50 w-64 rounded-lg border border-slate-200 bg-white p-1 shadow-xl"
                  >
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setDownloadMenuOpen(false);
                        onDownloadDb();
                      }}
                      className="flex w-full items-start gap-2.5 rounded-md px-2.5 py-2 text-left hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                    >
                      <Download className="h-3.5 w-3.5 mt-0.5 shrink-0 text-[#0D6E52]" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-slate-900">
                          Database file (.db)
                        </div>
                        <div className="text-[11px] text-slate-500">
                          Binary SQLite database
                        </div>
                      </div>
                    </button>
                    <div className="my-1 border-t border-slate-100" />
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setDownloadMenuOpen(false);
                        onDownloadSqlDump('full');
                      }}
                      className="flex w-full items-start gap-2.5 rounded-md px-2.5 py-2 text-left hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                    >
                      <FileText className="h-3.5 w-3.5 mt-0.5 shrink-0 text-[#0D6E52]" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-slate-900">
                          Full SQL dump (.sql)
                        </div>
                        <div className="text-[11px] text-slate-500">
                          Schema + all table data (INSERTs)
                        </div>
                      </div>
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setDownloadMenuOpen(false);
                        onDownloadSqlDump('schema');
                      }}
                      className="flex w-full items-start gap-2.5 rounded-md px-2.5 py-2 text-left hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                    >
                      <FileCode2 className="h-3.5 w-3.5 mt-0.5 shrink-0 text-[#0D6E52]" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-slate-900">
                          Structure only (.sql)
                        </div>
                        <div className="text-[11px] text-slate-500">
                          Tables, views, indexes &amp; triggers
                        </div>
                      </div>
                    </button>
                  </div>
                )}
              </div>
            )}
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
              onClick={() => setIsFullscreen((f) => !f)}
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
              title={isFullscreen ? 'Exit fullscreen' : 'Fullscreen'}
              aria-label={isFullscreen ? 'Exit fullscreen' : 'Fullscreen'}
            >
              {isFullscreen ? (
                <Minimize2 className="h-4 w-4" />
              ) : (
                <Maximize2 className="h-4 w-4" />
              )}
            </button>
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

        {/* Inline New Database Form */}
        {showNewDbForm && (
          <form
            onSubmit={(e) => void handleSubmitNewDb(e)}
            className="border-b border-emerald-200 bg-[#ECFDF5]/60 px-4 py-3 shrink-0"
          >
            <div className="flex flex-col sm:flex-row sm:items-end gap-2.5">
              <div className="flex-1 min-w-0">
                <label
                  htmlFor="new-sqlite-db-name"
                  className="block text-xs font-semibold text-slate-800 mb-1"
                >
                  New SQLite database name
                </label>
                <input
                  ref={newDbInputRef}
                  id="new-sqlite-db-name"
                  type="text"
                  value={newDbName}
                  onChange={(e) => {
                    setNewDbName(e.target.value);
                    setNewDbError(null);
                  }}
                  placeholder="inventory.db"
                  className="w-full h-9 rounded-lg border border-slate-300 bg-white px-3 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                />
                <p className="mt-1 text-[11px] text-slate-600">
                  Saves automatically to {workspaceLabel}. Adds <span className="font-mono">.db</span> if no SQLite extension is provided.
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0 sm:pb-5">
                <button
                  type="submit"
                  disabled={creatingDb}
                  className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  <Database className="h-3.5 w-3.5" />
                  {creatingDb ? 'Creating…' : 'Create database'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setShowNewDbForm(false);
                    setNewDbError(null);
                  }}
                  className="inline-flex h-9 items-center rounded-lg border border-slate-300 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
              </div>
            </div>
            {newDbError && <p className="mt-1.5 text-xs text-red-600">{newDbError}</p>}
          </form>
        )}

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
              Open or create a SQLite database
            </h3>
            <p className="mt-1.5 max-w-md text-sm text-slate-500">
              Create a new <span className="font-mono text-xs text-slate-700">.db</span> file in{' '}
              {workspaceLabel}, or open an existing{' '}
              <span className="font-mono text-xs text-slate-700">.db</span> /{' '}
              <span className="font-mono text-xs text-slate-700">.sqlite</span> file. Everything runs locally on your device.
            </p>
            <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={handleOpenCreateDb}
                className="inline-flex items-center gap-2 rounded-lg bg-[#0D6E52] px-4 py-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] transition-colors cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Create new database
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
              >
                <Database className="h-3.5 w-3.5" />
                Open existing file
              </button>
            </div>

            {workspaceDbFiles.length > 0 && (
              <div className="mt-8 w-full max-w-md text-left">
                <div className="mb-2 text-xs font-medium text-slate-500">
                  Found in {workspaceLabel}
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
          <div
            className={`flex flex-1 flex-col md:flex-row min-h-0 overflow-hidden ${
              sidebarResizing ? 'select-none cursor-col-resize' : ''
            }`}
          >
            {/* Left Pane: Tables & Schema */}
            <aside
              style={isDesktop ? { width: sidebarWidth } : undefined}
              className="flex max-h-44 md:max-h-none shrink-0 flex-col border-b md:border-b-0 md:border-r border-slate-200 bg-slate-50/60 overflow-hidden"
            >
              <div className="flex items-center justify-between gap-2 px-3 py-2 border-b border-slate-200/80">
                <span className="text-xs font-semibold text-slate-700 truncate">
                  Tables & Views{' '}
                  <span className="font-normal text-slate-400 tabular-nums">{tables.length}</span>
                </span>
                <div className="flex items-center gap-1 shrink-0">
                  {hasActiveSheet && onSendFromSheet && (
                    <button
                      type="button"
                      onClick={onSendFromSheet}
                      className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-600 hover:bg-slate-200/70 hover:text-[#0D6E52] shrink-0 cursor-pointer"
                      title="Create table or insert rows from workbook table or cell range"
                    >
                      From sheet
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleOpenCreateTableMode}
                    className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[11px] font-semibold text-[#0D6E52] hover:bg-[#D1FAE5] shrink-0 cursor-pointer"
                    title="Create a new table"
                  >
                    <Plus className="h-3 w-3" />
                    New
                  </button>
                </div>
              </div>

              <div className="flex-1 overflow-y-auto p-1.5 grid-scroll">
                {tables.length === 0 ? (
                  <div className="px-3 py-4 text-xs text-slate-500 space-y-2">
                    <p>No tables yet in this database.</p>
                    <button
                      type="button"
                      onClick={handleOpenCreateTableMode}
                      className="inline-flex items-center gap-1 text-xs font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      Create your first table
                    </button>
                  </div>
                ) : (
                  tables.map((t) => {
                    const isOpen = expandedTable === t.name;
                    return (
                      <div key={t.name} className="mb-1">
                        <div
                          className={`group flex items-center gap-0.5 rounded-md px-1.5 py-1.5 text-xs transition-colors ${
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

                          {t.type === 'table' && (
                            <>
                              <button
                                type="button"
                                onClick={() => handleOpenAddRowForTable(t.name)}
                                className="rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-600 hover:bg-white hover:text-[#0D6E52] shrink-0 cursor-pointer"
                                title={`Add a row to ${t.name}`}
                              >
                                + Row
                              </button>
                              <button
                                type="button"
                                onClick={() => handleCopyTableToBuilder(t)}
                                className="rounded p-1 text-slate-500 hover:bg-white hover:text-[#0D6E52] shrink-0 cursor-pointer"
                                title={`Copy ${t.name} structure into New Table editor`}
                                aria-label={`Copy table ${t.name}`}
                              >
                                <Copy className="h-3 w-3" />
                              </button>
                            </>
                          )}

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
                            <div className="flex items-center justify-between gap-2 pr-1.5 pb-1">
                              <span className="text-[11px] text-slate-400 tabular-nums truncate">
                                {t.type}
                                {t.rowCount !== null ? ` · ${t.rowCount.toLocaleString()} rows` : ''}
                              </span>
                              {t.type === 'table' ? (
                                <button
                                  type="button"
                                  onClick={() => handleOpenEditTable(t.name)}
                                  className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-semibold text-[#0D6E52] hover:bg-[#D1FAE5] shrink-0 cursor-pointer"
                                  title={`Edit schema for ${t.name}`}
                                >
                                  <Pencil className="h-2.5 w-2.5" />
                                  Edit
                                </button>
                              ) : confirmDropView === t.name ? (
                                <span className="inline-flex items-center gap-1.5 text-[10px] shrink-0">
                                  <button
                                    type="button"
                                    onClick={() => handleDropView(t.name)}
                                    className="font-semibold text-red-700 hover:underline cursor-pointer"
                                  >
                                    Delete
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDropView(null)}
                                    className="text-slate-500 hover:text-slate-800 cursor-pointer"
                                  >
                                    Cancel
                                  </button>
                                </span>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => setConfirmDropView(t.name)}
                                  className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-medium text-red-600 hover:bg-red-50 shrink-0 cursor-pointer"
                                  title={`Delete view ${t.name}`}
                                >
                                  <Trash2 className="h-2.5 w-2.5" />
                                  Delete
                                </button>
                              )}
                            </div>
                            {t.columns.map((col) => (
                              <div
                                key={col.name}
                                className="flex items-center justify-between gap-2 text-[11px] text-slate-600 pr-2"
                              >
                                <span className="truncate font-mono flex items-center gap-1 min-w-0">
                                  <span className="truncate">
                                    {col.name}
                                    {col.pk ? ' *' : ''}
                                  </span>
                                  {col.references && (
                                    <span
                                      className="inline-flex items-center gap-0.5 rounded bg-[#ECFDF5] px-1 py-0 text-[9px] font-medium text-[#065F46] shrink-0"
                                      title={`Links to ${col.references.table}.${col.references.column}`}
                                    >
                                      <Link2 className="h-2.5 w-2.5" />
                                      {col.references.table}
                                    </span>
                                  )}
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

            {/* Desktop Sidebar Resize Handle */}
            <div
              role="separator"
              aria-orientation="vertical"
              aria-label="Resize tables sidebar"
              aria-valuemin={200}
              aria-valuemax={560}
              aria-valuenow={sidebarWidth}
              title="Drag to resize sidebar · Double-click to reset"
              onPointerDown={(e) => {
                e.preventDefault();
                sidebarResizeStartRef.current = { startX: e.clientX, startW: sidebarWidth };
                setSidebarResizing(true);
              }}
              onDoubleClick={() => {
                setSidebarWidth(280);
                try {
                  window.localStorage.setItem('foliosheets-sqlite-sidebar-width', '280');
                } catch {
                  // Ignore storage errors
                }
              }}
              className={`hidden md:block w-1.5 -mx-[3px] z-20 shrink-0 cursor-col-resize transition-colors ${
                sidebarResizing ? 'bg-[#0D6E52]/55' : 'hover:bg-[#0D6E52]/30'
              }`}
            />

            {/* Right Pane: Mode Switch + Content */}
            <div className="flex flex-1 flex-col min-w-0 min-h-0 overflow-hidden bg-white">
              {/* Right-pane mode bar */}
              <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-3 py-2 bg-slate-50/40 shrink-0 overflow-x-auto">
                <div className="inline-flex items-center rounded-lg bg-slate-200/70 p-0.5 text-xs font-medium shrink-0">
                  <button
                    type="button"
                    onClick={() => setRightMode('query')}
                    className={`rounded-md px-2.5 py-1 transition-colors whitespace-nowrap cursor-pointer ${
                      rightMode === 'query'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    SQL Query
                  </button>
                  <button
                    type="button"
                    disabled={editableTables.length === 0}
                    onClick={() => {
                      if (editableTables.length === 0) return;
                      if (!editableTables.some((t) => t.name === editTableName)) {
                        setEditTableName(editableTables[0].name);
                      }
                      setRightMode('edit-table');
                    }}
                    className={`rounded-md px-2.5 py-1 transition-colors whitespace-nowrap disabled:opacity-40 disabled:pointer-events-none cursor-pointer ${
                      rightMode === 'edit-table'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Edit Table
                  </button>
                  <button
                    type="button"
                    onClick={handleOpenCreateTableMode}
                    className={`rounded-md px-2.5 py-1 transition-colors whitespace-nowrap cursor-pointer ${
                      rightMode === 'create-table'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    New Table
                  </button>
                  <button
                    type="button"
                    disabled={editableTables.length === 0}
                    onClick={() => {
                      if (editableTables.length === 0) return;
                      if (!editableTables.some((t) => t.name === rowTableName)) {
                        setRowTableName(editableTables[0].name);
                      }
                      setRowError(null);
                      setRightMode('add-row');
                    }}
                    className={`rounded-md px-2.5 py-1 transition-colors whitespace-nowrap disabled:opacity-40 disabled:pointer-events-none cursor-pointer ${
                      rightMode === 'add-row'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Add Row
                  </button>
                  <button
                    type="button"
                    disabled={editableTables.length === 0}
                    onClick={() => {
                      if (editableTables.length === 0) return;
                      setRightMode('relational-map');
                    }}
                    className={`rounded-md px-2.5 py-1 transition-colors whitespace-nowrap disabled:opacity-40 disabled:pointer-events-none cursor-pointer ${
                      rightMode === 'relational-map'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Relational Map
                  </button>
                </div>

                {!session.sourcePath && isDirty && (
                  <span className="hidden sm:inline text-[11px] font-medium text-[#0D6E52]">
                    Remember to download .db to save changes
                  </span>
                )}
              </div>

              {/* MODE 1: SQL QUERY */}
              {rightMode === 'query' && (
                <>
                  <div className="border-b border-slate-200 p-3 shrink-0">
                    <div className="flex flex-wrap items-center justify-between gap-2 mb-1.5">
                      <div className="flex flex-wrap items-center gap-2">
                        <label
                          htmlFor="sqlite-query-input"
                          className="text-xs font-semibold text-slate-700"
                        >
                          SQL Query
                        </label>
                        <button
                          type="button"
                          onClick={handleInsertCreateTableTemplate}
                          className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                        >
                          CREATE TABLE template
                        </button>
                        {editableTables.length > 0 && (
                          <button
                            type="button"
                            onClick={handleInsertInsertTemplate}
                            className="text-[11px] font-medium text-slate-500 hover:text-[#0D6E52] hover:underline cursor-pointer"
                          >
                            INSERT template
                          </button>
                        )}
                      </div>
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
                    {editingLink && (
                      <div className="mb-2 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#0D6E52]/25 bg-[#ECFDF5]/80 px-3 py-1.5 text-[11px] text-[#065F46]">
                        <span className="font-medium truncate">
                          Editing saved query for{' '}
                          <span className="font-semibold">{editingLink.targetLabel}</span>
                        </span>
                        {onCancelEditLink && (
                          <button
                            type="button"
                            onClick={onCancelEditLink}
                            className="font-medium text-[#0D6E52] hover:underline shrink-0 cursor-pointer"
                          >
                            Switch to new query
                          </button>
                        )}
                      </div>
                    )}
                    <div className="relative">
                      <textarea
                        ref={sqlTextareaRef}
                        id="sqlite-query-input"
                        value={sql}
                        onChange={(e) => {
                          const val = e.target.value;
                          const cursor = e.target.selectionStart ?? val.length;
                          setSql(val);
                          updateSqlAutocomplete(val, cursor, e.target);
                        }}
                        onClick={(e) => {
                          const target = e.currentTarget;
                          // Don't pop open unexpectedly on initial focus unless right after FROM/JOIN/alias.
                          if (sqlAc) {
                            updateSqlAutocomplete(
                              target.value,
                              target.selectionStart ?? target.value.length,
                              target,
                            );
                          }
                        }}
                        onKeyUp={(e) => {
                          if (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'Home' || e.key === 'End') {
                            const target = e.currentTarget;
                            updateSqlAutocomplete(
                              target.value,
                              target.selectionStart ?? target.value.length,
                              target,
                            );
                          }
                        }}
                        onFocus={() => {
                          if (acBlurTimerRef.current !== null) {
                            window.clearTimeout(acBlurTimerRef.current);
                            acBlurTimerRef.current = null;
                          }
                        }}
                        onBlur={() => {
                          if (acBlurTimerRef.current !== null) {
                            window.clearTimeout(acBlurTimerRef.current);
                          }
                          acBlurTimerRef.current = window.setTimeout(() => {
                            acBlurTimerRef.current = null;
                            setSqlAc(null);
                          }, 120);
                        }}
                        onScroll={() => {
                          if (sqlAc && sqlTextareaRef.current) {
                            const cursor = sqlTextareaRef.current.selectionStart ?? sql.length;
                            setSqlAc((prev) =>
                              prev && sqlTextareaRef.current
                                ? {
                                    ...prev,
                                    coords: getTextareaCaretCoords(sqlTextareaRef.current, cursor),
                                  }
                                : null,
                            );
                          }
                        }}
                        onKeyDown={(e) => {
                          if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
                            e.preventDefault();
                            runSql();
                            return;
                          }
                          if (e.ctrlKey && e.key === ' ') {
                            e.preventDefault();
                            const target = e.currentTarget;
                            updateSqlAutocomplete(
                              target.value,
                              target.selectionStart ?? target.value.length,
                              target,
                            );
                            return;
                          }
                          if (!sqlAc || sqlAc.result.items.length === 0) return;

                          if (e.key === 'ArrowDown') {
                            e.preventDefault();
                            setSqlAc((prev) =>
                              prev
                                ? {
                                    ...prev,
                                    activeIndex: (prev.activeIndex + 1) % prev.result.items.length,
                                  }
                                : null,
                            );
                          } else if (e.key === 'ArrowUp') {
                            e.preventDefault();
                            setSqlAc((prev) =>
                              prev
                                ? {
                                    ...prev,
                                    activeIndex:
                                      (prev.activeIndex - 1 + prev.result.items.length) %
                                      prev.result.items.length,
                                  }
                                : null,
                            );
                          } else if (e.key === 'Enter' || e.key === 'Tab') {
                            e.preventDefault();
                            const chosen = sqlAc.result.items[sqlAc.activeIndex];
                            if (chosen) applySqlSuggestion(chosen);
                          } else if (e.key === 'Escape') {
                            e.preventDefault();
                            e.stopPropagation();
                            closeSqlAc();
                          }
                        }}
                        rows={4}
                        placeholder={'SELECT * FROM "table_name" LIMIT 500;'}
                        className="w-full resize-y rounded-lg border border-slate-300 bg-slate-50/50 px-3 py-2 font-mono text-base sm:text-xs text-slate-900 leading-relaxed focus:border-[#0D6E52] focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                        spellCheck={false}
                        autoComplete="off"
                      />
                      {sqlAc && sqlAc.result.items.length > 0 && (
                        <SqlAutocompletePopup
                          result={sqlAc.result}
                          activeIndex={sqlAc.activeIndex}
                          coords={sqlAc.coords}
                          containerWidth={sqlAc.containerWidth}
                          onSelect={applySqlSuggestion}
                          onHover={(idx) =>
                            setSqlAc((prev) => (prev ? { ...prev, activeIndex: idx } : null))
                          }
                        />
                      )}
                    </div>
                    {queryError && <p className="mt-2 text-xs text-red-600">{queryError}</p>}
                  </div>

                  {/* Result Preview Table */}
                  <div className="flex flex-1 flex-col min-h-0 overflow-hidden">
                    {!result ? (
                      <div className="flex flex-1 items-center justify-center p-6 text-center text-xs text-slate-400">
                        Run a <span className="font-mono text-slate-600 mx-1">SELECT</span>,{' '}
                        <span className="font-mono text-slate-600 mx-1">CREATE TABLE</span>, or{' '}
                        <span className="font-mono text-slate-600 mx-1">INSERT</span> query above,
                        or use the tabs for guided forms.
                      </div>
                    ) : result.columns.length === 0 ? (
                      <div className="flex flex-1 flex-col items-center justify-center p-6 text-center gap-2">
                        <div className="flex items-center gap-1.5 text-xs font-medium text-[#065F46]">
                          <Check className="h-4 w-4 text-[#0D6E52]" />
                          {result.statementNote || 'Statement executed successfully.'}
                        </div>
                        <span className="text-[11px] text-slate-400 tabular-nums">
                          {result.elapsedMs} ms
                        </span>
                      </div>
                    ) : (
                      <>
                        <div className="flex items-center justify-between px-3 py-1.5 border-b border-slate-100 bg-slate-50/50 text-[11px] text-slate-500 shrink-0 tabular-nums">
                          <span>
                            {result.rowCount.toLocaleString()}{' '}
                            {result.rowCount === 1 ? 'row' : 'rows'} · {result.columns.length}{' '}
                            {result.columns.length === 1 ? 'column' : 'columns'} ·{' '}
                            {result.elapsedMs} ms
                          </span>
                          {result.rowCount > 100 && (
                            <span>Showing first 100 in preview (all rows will insert)</span>
                          )}
                        </div>
                        {showDuplicateFieldWarning && (
                          <div
                            role="alert"
                            className="flex items-start gap-2 border-b border-amber-200 bg-amber-50 px-3 py-2 text-[11px] text-amber-900 shrink-0"
                          >
                            <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600 mt-0.5" />
                            <div className="min-w-0 leading-snug">
                              <span className="font-semibold">Duplicate table field names: </span>
                              <span>
                                {duplicateColumns
                                  .map((d) => `${d.name} (×${d.count})`)
                                  .join(', ')}
                              </span>
                              <span className="text-amber-800">
                                . Formulas, filters, pivot tables, and refreshes expect unique field
                                names—consider renaming them with SQL{' '}
                                <code className="rounded bg-amber-100 px-1 font-mono text-[10px]">
                                  AS
                                </code>{' '}
                                aliases.
                              </span>
                            </div>
                          </div>
                        )}
                        <div className="flex-1 overflow-auto grid-scroll">
                          <table className="w-full border-separate border-spacing-0 text-xs">
                            <thead className="sticky top-0 z-10 bg-slate-100">
                              <tr>
                                {result.columns.map((col, idx) => {
                                  const trimmed = (col ?? '').trim().toLowerCase();
                                  const dupInfo =
                                    showDuplicateFieldWarning && duplicateColKeySet.has(trimmed)
                                      ? duplicateColumns.find(
                                          (d) => d.name.toLowerCase() === trimmed,
                                        )
                                      : undefined;
                                  return (
                                    <th
                                      key={`${col}-${idx}`}
                                      title={
                                        dupInfo
                                          ? `Duplicate field name (${dupInfo.name} appears ${dupInfo.count} times at columns ${dupInfo.positions.join(', ')})`
                                          : undefined
                                      }
                                      className={`border-b border-r px-2.5 py-1.5 text-left font-mono text-[11px] font-semibold whitespace-nowrap ${
                                        dupInfo
                                          ? 'border-amber-200 bg-amber-100/90 text-amber-900'
                                          : 'border-slate-200 text-slate-700'
                                      }`}
                                    >
                                      <span className="inline-flex items-center gap-1">
                                        {dupInfo && (
                                          <AlertTriangle className="h-3 w-3 shrink-0 text-amber-600" />
                                        )}
                                        <span>{col}</span>
                                      </span>
                                    </th>
                                  );
                                })}
                              </tr>
                            </thead>
                            <tbody>
                              {previewRows.length === 0 ? (
                                <tr>
                                  <td
                                    colSpan={result.columns.length}
                                    className="border-b border-slate-100 px-3 py-6 text-center text-xs text-slate-400"
                                  >
                                    {createAsTable
                                      ? 'No rows yet — inserting as a table adds headers and a blank row.'
                                      : 'No rows yet — inserting adds column headers.'}
                                  </td>
                                </tr>
                              ) : (
                                previewRows.map((row, ri) => (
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
                                ))
                              )}
                            </tbody>
                          </table>
                        </div>
                      </>
                    )}
                  </div>

                  {/* Duplicate Field Name Confirmation Notice (inline, no native confirm dialog) */}
                  {confirmDuplicateInsert && duplicateColumns.length > 0 && (
                    <div
                      role="alertdialog"
                      aria-label="Duplicate table field names warning"
                      className="flex flex-wrap items-center justify-between gap-2.5 border-t border-amber-300 bg-amber-50 px-3 py-2.5 text-xs text-amber-950 shrink-0"
                    >
                      <div className="flex items-start gap-2 min-w-0 flex-1">
                        <AlertTriangle className="h-4 w-4 shrink-0 text-amber-600 mt-0.5" />
                        <div className="min-w-0 leading-snug">
                          <p className="font-semibold">
                            Insert with duplicate field names?
                          </p>
                          <p className="text-[11px] text-amber-900 mt-0.5">
                            Multiple columns share the same name:{' '}
                            <span className="font-mono font-semibold">
                              {duplicateColumns
                                .map((d) => `${d.name} (×${d.count})`)
                                .join(', ')}
                            </span>
                            . This can affect table formulas, filters, pivot tables, and refresh
                            matching. Rename them with <code className="font-mono">AS</code>{' '}
                            aliases or continue anyway.
                          </p>
                        </div>
                      </div>
                      <div className="flex items-center gap-2 shrink-0">
                        <button
                          type="button"
                          onClick={() => {
                            setConfirmDuplicateInsert(null);
                            sqlTextareaRef.current?.focus();
                          }}
                          className="rounded-lg border border-amber-300 bg-white px-3 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100 whitespace-nowrap cursor-pointer"
                        >
                          Edit SQL
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            const action = confirmDuplicateInsert;
                            setConfirmDuplicateInsert(null);
                            if (action === 'refresh') {
                              onSaveLinkedQuery?.(sql.trim(), true);
                            } else if (result && result.columns.length > 0) {
                              onInsertResult(
                                result,
                                tabName.trim() || 'SQL Query',
                                insertMode,
                                lastExecutedSql || sql.trim(),
                                {
                                  createAsTable,
                                  tableName:
                                    queryTableName.trim() || tabName.trim() || 'SQL_Query',
                                },
                              );
                              onClose();
                            }
                          }}
                          className="rounded-lg bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-700 whitespace-nowrap cursor-pointer"
                        >
                          {confirmDuplicateInsert === 'refresh' ? 'Save & refresh anyway' : 'Insert anyway'}
                        </button>
                      </div>
                    </div>
                  )}

                  {/* Insert / Save Linked Query Action Bar */}
                  {editingLink && onSaveLinkedQuery ? (
                    <div className="flex flex-wrap items-center justify-between gap-2.5 border-t border-slate-200 bg-slate-50 px-3 py-2.5 shrink-0">
                      <span className="text-xs text-slate-600 truncate">
                        Linked to <span className="font-semibold text-slate-800">{editingLink.targetLabel}</span>
                      </span>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          disabled={!sql.trim()}
                          onClick={() => onSaveLinkedQuery(sql.trim(), false)}
                          className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] disabled:opacity-40 disabled:pointer-events-none whitespace-nowrap cursor-pointer"
                        >
                          <Save className="h-3.5 w-3.5" />
                          <span>Save query</span>
                        </button>
                        <button
                          type="button"
                          disabled={!sql.trim()}
                          onClick={() => {
                            if (
                              duplicateColumns.length > 0 &&
                              lastExecutedSql.trim() === sql.trim()
                            ) {
                              setConfirmDuplicateInsert('refresh');
                              return;
                            }
                            onSaveLinkedQuery(sql.trim(), true);
                          }}
                          className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:pointer-events-none whitespace-nowrap cursor-pointer"
                        >
                          <RefreshCw className="h-3.5 w-3.5" />
                          <span>Save &amp; refresh</span>
                        </button>
                      </div>
                    </div>
                  ) : (
                    <div className="flex flex-wrap items-center justify-between gap-2.5 border-t border-slate-200 bg-slate-50 px-3 py-2.5 shrink-0">
                      <div className="flex flex-wrap items-center gap-2 min-w-0">
                        <input
                          value={tabName}
                          onChange={(e) => setTabName(e.target.value)}
                          placeholder="Tab name"
                          className="h-8 w-36 rounded-lg border border-slate-300 bg-white px-2.5 text-base sm:text-xs font-medium text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                          aria-label="Destination tab name"
                        />
                        <label className="inline-flex h-8 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 cursor-pointer select-none">
                          <input
                            type="checkbox"
                            checked={createAsTable}
                            onChange={(e) => setCreateAsTable(e.target.checked)}
                            className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                          />
                          <span>As table</span>
                        </label>
                        {createAsTable && (
                          <input
                            value={queryTableName}
                            onChange={(e) => setQueryTableName(e.target.value)}
                            placeholder={
                              (tabName.trim() || 'QueryTable')
                                .replace(/\s+/g, '_')
                                .replace(/[^A-Za-z0-9_.]/g, '') || 'QueryTable'
                            }
                            className="h-8 w-36 rounded-lg border border-slate-300 bg-white px-2.5 font-mono text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                            aria-label="Table name"
                            title="Name for the created table (used in formulas like TableName[Field])"
                          />
                        )}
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
                          if (createAsTable && duplicateColumns.length > 0) {
                            setConfirmDuplicateInsert('insert');
                            return;
                          }
                          onInsertResult(
                            result,
                            tabName.trim() || 'SQL Query',
                            insertMode,
                            lastExecutedSql || sql.trim(),
                            {
                              createAsTable,
                              tableName: queryTableName.trim() || tabName.trim() || 'SQL_Query',
                            },
                          );
                          onClose();
                        }}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:pointer-events-none whitespace-nowrap cursor-pointer"
                      >
                        {createAsTable ? 'Insert as table' : 'Insert into spreadsheet'}
                      </button>
                    </div>
                  )}
                </>
              )}

              {/* MODE 1B: EDIT TABLE SCHEMA */}
              {rightMode === 'edit-table' && (
                <SqliteEditTablePane
                  session={session}
                  editableTables={editableTables}
                  selectedTableName={editTableName}
                  isDirty={isDirty}
                  onSelectTableName={(name) => {
                    setEditTableName(name);
                    setExpandedTable(name);
                  }}
                  onSchemaChanged={onDatabaseChanged}
                  onTableRenamed={(oldName, newName) => {
                    setEditTableName(newName);
                    if (expandedTable === oldName) setExpandedTable(newName);
                    if (rowTableName === oldName) setRowTableName(newName);
                  }}
                  onTableDeleted={(deletedName) => {
                    if (expandedTable === deletedName) setExpandedTable(null);
                    if (rowTableName === deletedName) setRowTableName('');
                    if (editableTables.length <= 1) {
                      setRightMode('create-table');
                    }
                  }}
                />
              )}

              {/* MODE 1C: RELATIONAL MAP */}
              {rightMode === 'relational-map' && (
                <React.Suspense
                  fallback={
                    <div className="flex flex-1 items-center justify-center p-8 text-xs text-slate-500">
                      Loading relational map…
                    </div>
                  }
                >
                  <SqliteRelationalMapPane
                    tables={tables}
                    onQueryTable={handleSelectTable}
                    onEditTable={handleOpenEditTable}
                  />
                </React.Suspense>
              )}

              {/* MODE 2: GUI TABLE BUILDER */}
              {rightMode === 'create-table' && (
                <form
                  onSubmit={handleCreateTableSubmit}
                  className="flex flex-1 flex-col min-h-0 overflow-hidden"
                >
                  <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-4 grid-scroll">
                    {builderSuccess && (
                      <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
                        <span className="flex items-center gap-1.5 font-medium">
                          <Check className="h-4 w-4 text-[#0D6E52]" />
                          Created table “{builderSuccess.tableName}”
                        </span>
                        <div className="flex items-center gap-3">
                          <button
                            type="button"
                            onClick={() => handleOpenAddRowForTable(builderSuccess.tableName)}
                            className="font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                          >
                            Add first row
                          </button>
                          <button
                            type="button"
                            onClick={() => handleSelectTable(builderSuccess.tableName)}
                            className="font-medium text-slate-700 hover:underline cursor-pointer"
                          >
                            Query table
                          </button>
                        </div>
                      </div>
                    )}

                    <div>
                      <label
                        htmlFor="sqlite-new-table-name"
                        className="block text-xs font-semibold text-slate-700 mb-1"
                      >
                        Table name
                      </label>
                      <input
                        ref={tableNameInputRef}
                        id="sqlite-new-table-name"
                        type="text"
                        value={newTableName}
                        onChange={(e) => {
                          setNewTableName(e.target.value);
                          setBuilderError(null);
                          setBuilderSuccess(null);
                        }}
                        placeholder="e.g. expenses, customers, products"
                        className="w-full sm:max-w-sm h-9 rounded-lg border border-slate-300 bg-white px-3 text-base sm:text-xs font-mono text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                      />
                    </div>

                    <div>
                      <div className="flex items-center justify-between mb-2">
                        <span className="text-xs font-semibold text-slate-700">Columns</span>
                        <button
                          type="button"
                          onClick={handleAddBuilderColumn}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                        >
                          <Plus className="h-3.5 w-3.5" />
                          Add column
                        </button>
                      </div>

                      <div className="space-y-2">
                        {builderCols.map((col, idx) => {
                          const canAutoInc =
                            col.primaryKey && col.type === 'INTEGER' && pkColumnCount === 1;
                          const canReorder = builderCols.length > 1;
                          const isDragging = dragBuilderColId === col.id;
                          const isDropBefore =
                            dropBuilderTarget?.id === col.id &&
                            dropBuilderTarget.position === 'before' &&
                            !isDragging;
                          const isDropAfter =
                            dropBuilderTarget?.id === col.id &&
                            dropBuilderTarget.position === 'after' &&
                            !isDragging;
                          return (
                            <div
                              key={col.id}
                              draggable={canReorder}
                              onDragStart={(e) => {
                                if (armedBuilderDragRef.current !== col.id) {
                                  e.preventDefault();
                                  return;
                                }
                                setDragBuilderColId(col.id);
                                e.dataTransfer.effectAllowed = 'move';
                                e.dataTransfer.setData('text/plain', col.id);
                              }}
                              onDragOver={(e) => {
                                if (!dragBuilderColId || dragBuilderColId === col.id) return;
                                e.preventDefault();
                                e.dataTransfer.dropEffect = 'move';
                                const rect = e.currentTarget.getBoundingClientRect();
                                const position: 'before' | 'after' =
                                  e.clientY < rect.top + rect.height / 2 ? 'before' : 'after';
                                setDropBuilderTarget((prev) =>
                                  prev?.id === col.id && prev.position === position
                                    ? prev
                                    : { id: col.id, position },
                                );
                              }}
                              onDragLeave={(e) => {
                                if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                                  setDropBuilderTarget((prev) =>
                                    prev?.id === col.id ? null : prev,
                                  );
                                }
                              }}
                              onDrop={(e) => {
                                if (!dragBuilderColId) return;
                                e.preventDefault();
                                const rect = e.currentTarget.getBoundingClientRect();
                                const position: 'before' | 'after' =
                                  e.clientY < rect.top + rect.height / 2 ? 'before' : 'after';
                                handleDropBuilderColumn(col.id, position);
                                setDragBuilderColId(null);
                                setDropBuilderTarget(null);
                                armedBuilderDragRef.current = null;
                              }}
                              onDragEnd={() => {
                                setDragBuilderColId(null);
                                setDropBuilderTarget(null);
                                armedBuilderDragRef.current = null;
                              }}
                              onMouseUp={() => {
                                if (!dragBuilderColId) armedBuilderDragRef.current = null;
                              }}
                              className={`relative rounded-lg border border-slate-200 bg-slate-50/50 p-2.5 space-y-2 transition-opacity ${
                                isDragging ? 'opacity-50' : ''
                              }`}
                            >
                              {isDropBefore && (
                                <div
                                  aria-hidden="true"
                                  className="pointer-events-none absolute -top-[5px] left-2 right-2 h-[3px] rounded-full bg-[#0D6E52]"
                                />
                              )}
                              {isDropAfter && (
                                <div
                                  aria-hidden="true"
                                  className="pointer-events-none absolute -bottom-[5px] left-2 right-2 h-[3px] rounded-full bg-[#0D6E52]"
                                />
                              )}
                              <div className="flex flex-wrap sm:flex-nowrap items-center gap-2">
                                <div className="flex items-center gap-1 shrink-0">
                                  {canReorder && (
                                    <button
                                      type="button"
                                      onMouseDown={() => {
                                        armedBuilderDragRef.current = col.id;
                                      }}
                                      className="inline-flex h-7 w-5 items-center justify-center rounded text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-grab active:cursor-grabbing touch-none"
                                      title={`Drag to reorder column ${idx + 1}`}
                                      aria-label={`Drag handle for column ${col.name || idx + 1}`}
                                    >
                                      <GripVertical className="h-3.5 w-3.5" />
                                    </button>
                                  )}
                                  <span className="w-4 text-center text-[11px] font-mono text-slate-400 tabular-nums shrink-0">
                                    {idx + 1}
                                  </span>
                                  {canReorder && (
                                    <div className="flex flex-col gap-0.5 shrink-0">
                                      <button
                                        type="button"
                                        disabled={idx === 0}
                                        onClick={() => handleMoveBuilderColumn(idx, -1)}
                                        className="inline-flex h-3.5 w-4 items-center justify-center rounded text-slate-400 hover:bg-slate-200/70 hover:text-[#0D6E52] disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                                        title={`Move column "${col.name || idx + 1}" up`}
                                        aria-label={`Move column ${col.name || idx + 1} up`}
                                      >
                                        <ArrowUp className="h-2.5 w-2.5" />
                                      </button>
                                      <button
                                        type="button"
                                        disabled={idx === builderCols.length - 1}
                                        onClick={() => handleMoveBuilderColumn(idx, 1)}
                                        className="inline-flex h-3.5 w-4 items-center justify-center rounded text-slate-400 hover:bg-slate-200/70 hover:text-[#0D6E52] disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                                        title={`Move column "${col.name || idx + 1}" down`}
                                        aria-label={`Move column ${col.name || idx + 1} down`}
                                      >
                                        <ArrowDown className="h-2.5 w-2.5" />
                                      </button>
                                    </div>
                                  )}
                                </div>
                                <input
                                  type="text"
                                  value={col.name}
                                  onChange={(e) =>
                                    handleUpdateBuilderColumn(col.id, { name: e.target.value })
                                  }
                                  placeholder="column_name"
                                  aria-label={`Column ${idx + 1} name`}
                                  className="flex-1 min-w-[130px] h-8 rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs font-mono text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                                />
                                <select
                                  value={col.type}
                                  onChange={(e) =>
                                    handleUpdateBuilderColumn(col.id, {
                                      type: e.target.value as SqliteColumnType,
                                    })
                                  }
                                  aria-label={`Column ${idx + 1} type`}
                                  className="h-8 rounded-md border border-slate-300 bg-white px-2 text-base sm:text-xs font-mono text-slate-800 focus:border-[#0D6E52] focus:outline-none"
                                >
                                  {SQLITE_COLUMN_TYPES.map((t) => (
                                    <option key={t} value={t}>
                                      {t}
                                    </option>
                                  ))}
                                </select>
                                <input
                                  type="text"
                                  value={col.defaultValue}
                                  onChange={(e) =>
                                    handleUpdateBuilderColumn(col.id, {
                                      defaultValue: e.target.value,
                                    })
                                  }
                                  placeholder="Default (optional)"
                                  aria-label={`Column ${idx + 1} default value`}
                                  className="w-full sm:w-36 h-8 rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-800 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none"
                                />
                                <button
                                  type="button"
                                  disabled={builderCols.length === 1}
                                  onClick={() => handleRemoveBuilderColumn(col.id)}
                                  className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-400 hover:bg-red-50 hover:text-red-600 disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                                  title="Remove column"
                                  aria-label={`Remove column ${idx + 1}`}
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              </div>

                              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 pl-6 text-xs text-slate-600">
                                <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                                  <input
                                    type="checkbox"
                                    checked={col.primaryKey}
                                    onChange={(e) =>
                                      handleUpdateBuilderColumn(col.id, {
                                        primaryKey: e.target.checked,
                                        autoIncrement:
                                          e.target.checked && col.type === 'INTEGER'
                                            ? col.autoIncrement
                                            : false,
                                      })
                                    }
                                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                  />
                                  Primary key
                                </label>
                                <label
                                  className={`inline-flex items-center gap-1.5 select-none ${
                                    canAutoInc ? 'cursor-pointer' : 'opacity-45 cursor-not-allowed'
                                  }`}
                                >
                                  <input
                                    type="checkbox"
                                    checked={col.autoIncrement && canAutoInc}
                                    disabled={!canAutoInc}
                                    onChange={(e) =>
                                      handleUpdateBuilderColumn(col.id, {
                                        autoIncrement: e.target.checked,
                                      })
                                    }
                                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                  />
                                  Autoincrement
                                </label>
                                <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                                  <input
                                    type="checkbox"
                                    checked={col.notNull}
                                    onChange={(e) =>
                                      handleUpdateBuilderColumn(col.id, {
                                        notNull: e.target.checked,
                                      })
                                    }
                                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                  />
                                  Not null
                                </label>
                                <label
                                  className={`inline-flex items-center gap-1.5 select-none ${
                                    dbRelationalTables.length > 0
                                      ? 'cursor-pointer'
                                      : 'opacity-45 cursor-not-allowed'
                                  }`}
                                  title={
                                    dbRelationalTables.length > 0
                                      ? 'Link this field to an existing field in the database'
                                      : 'Create a table first to link relational fields'
                                  }
                                >
                                  <input
                                    type="checkbox"
                                    checked={Boolean(col.references)}
                                    disabled={dbRelationalTables.length === 0}
                                    onChange={(e) => {
                                      const checked = e.target.checked;
                                      if (!checked) {
                                        handleUpdateBuilderColumn(col.id, {
                                          references: undefined,
                                        });
                                      } else if (dbRelationalTables.length > 0) {
                                        const firstTbl = dbRelationalTables[0];
                                        const firstCol = firstTbl.columns[0];
                                        if (firstCol) {
                                          handleUpdateBuilderColumn(col.id, {
                                            name: firstCol.name,
                                            type: mapToBuilderColumnType(firstCol.type),
                                            references: {
                                              table: firstTbl.tableName,
                                              column: firstCol.name,
                                            },
                                          });
                                        }
                                      }
                                    }}
                                    className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                  />
                                  <Link2 className="h-3 w-3 text-[#0D6E52]" />
                                  Relational
                                </label>
                                {col.references && dbRelationalTables.length > 0 && (
                                  <select
                                    value={`${col.references.table}::${col.references.column}`}
                                    onChange={(e) => {
                                      const [refTbl, refCol] = e.target.value.split('::');
                                      const tbl = dbRelationalTables.find(
                                        (t) => t.tableName === refTbl,
                                      );
                                      const targetCol = tbl?.columns.find((c) => c.name === refCol);
                                      if (tbl && targetCol) {
                                        handleUpdateBuilderColumn(col.id, {
                                          name: targetCol.name,
                                          type: mapToBuilderColumnType(targetCol.type),
                                          references: {
                                            table: tbl.tableName,
                                            column: targetCol.name,
                                          },
                                        });
                                      }
                                    }}
                                    aria-label={`Column ${idx + 1} relational source field`}
                                    className="h-7 rounded-md border border-[#0D6E52]/50 bg-[#ECFDF5] px-2 font-mono text-[11px] font-medium text-[#065F46] focus:border-[#0D6E52] focus:outline-none"
                                  >
                                    {dbRelationalTables.map((grp) => (
                                      <optgroup key={grp.tableName} label={grp.tableName}>
                                        {grp.columns.map((c) => (
                                          <option
                                            key={`${grp.tableName}::${c.name}`}
                                            value={`${grp.tableName}::${c.name}`}
                                          >
                                            {grp.tableName}.{c.name} ({c.type})
                                          </option>
                                        ))}
                                      </optgroup>
                                    ))}
                                  </select>
                                )}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>

                    {/* Live SQL Preview */}
                    <div>
                      <div className="flex items-center justify-between mb-1">
                        <span className="text-[11px] font-semibold text-slate-500">
                          Generated SQL preview
                        </span>
                        <button
                          type="button"
                          onClick={handleCustomizeTableSql}
                          className="text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
                        >
                          Open in SQL editor
                        </button>
                      </div>
                      <pre className="rounded-lg border border-slate-200 bg-slate-900 px-3 py-2.5 text-[11px] font-mono text-emerald-100 overflow-x-auto leading-relaxed">
                        {createTablePreview.sql ||
                          `-- ${createTablePreview.error || 'Complete the table name and columns to preview SQL.'}`}
                      </pre>
                    </div>

                    {builderError && <p className="text-xs text-red-600">{builderError}</p>}
                  </div>

                  {/* Table Builder Footer */}
                  <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-3 sm:px-4 py-2.5 shrink-0">
                    <span className="text-[11px] text-slate-500 truncate">
                      {session.sourcePath
                        ? `Saves straight to ${session.fileName}`
                        : 'Use Download .db after creating tables'}
                    </span>
                    <button
                      type="submit"
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] whitespace-nowrap cursor-pointer"
                    >
                      <Table2 className="h-3.5 w-3.5" />
                      Create table
                    </button>
                  </div>
                </form>
              )}

              {/* MODE 3: ADD ROW FORM */}
              {rightMode === 'add-row' && (
                <form
                  onSubmit={handleAddRowSubmit}
                  className="flex flex-1 flex-col min-h-0 overflow-hidden"
                >
                  <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-4 grid-scroll">
                    {!selectedRowTable ? (
                      <div className="py-10 text-center text-xs text-slate-500">
                        Create a table first before adding rows.
                      </div>
                    ) : (
                      <>
                        {rowSuccess && rowSuccess.tableName === selectedRowTable.name && (
                          <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46]">
                            <span className="flex items-center gap-1.5 font-medium tabular-nums">
                              <Check className="h-4 w-4 text-[#0D6E52]" />
                              Added {rowSuccess.count}{' '}
                              {rowSuccess.count === 1 ? 'row' : 'rows'} to “{rowSuccess.tableName}”
                              {selectedRowTable.rowCount !== null
                                ? ` · ${selectedRowTable.rowCount.toLocaleString()} total`
                                : ''}
                            </span>
                            <button
                              type="button"
                              onClick={() => handleSelectTable(selectedRowTable.name)}
                              className="font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                            >
                              Preview table
                            </button>
                          </div>
                        )}

                        <div className="flex flex-wrap items-end justify-between gap-3">
                          <div className="min-w-[200px] flex-1 max-w-xs">
                            <label
                              htmlFor="sqlite-add-row-table"
                              className="block text-xs font-semibold text-slate-700 mb-1"
                            >
                              Destination table
                            </label>
                            <select
                              id="sqlite-add-row-table"
                              value={selectedRowTable.name}
                              onChange={(e) => {
                                setRowTableName(e.target.value);
                                setExpandedTable(e.target.value);
                                resetRowInputs();
                                setRowSuccess(null);
                              }}
                              className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-base sm:text-xs font-medium text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                            >
                              {editableTables.map((t) => (
                                <option key={t.name} value={t.name}>
                                  {t.name}
                                  {t.rowCount !== null
                                    ? ` (${t.rowCount.toLocaleString()} rows)`
                                    : ''}
                                </option>
                              ))}
                            </select>
                          </div>
                          <span className="text-[11px] text-slate-500 pb-2">
                            {selectedRowTable.columns.length}{' '}
                            {selectedRowTable.columns.length === 1 ? 'column' : 'columns'} · Values
                            inserted safely with bound parameters
                          </span>
                        </div>

                        <div className="space-y-3 border-t border-slate-100 pt-3">
                          {selectedRowTable.columns.map((col) => {
                            const isNullChecked = !!rowNulls[col.name];
                            const canToggleNull =
                              !col.notnull || col.autoIncrement || col.defaultValue !== null;
                            const isInt = isIntegerSqliteType(col.type);
                            const isNum = isNumericSqliteType(col.type);
                            const isBlob = isBlobSqliteType(col.type);

                            let placeholder = 'Leave blank for NULL';
                            if (col.autoIncrement) {
                              placeholder = 'Auto-generated if left blank';
                            } else if (col.defaultValue !== null) {
                              placeholder = `Default: ${col.defaultValue}`;
                            } else if (col.notnull && !isNum && !isBlob) {
                              placeholder = 'Required text value';
                            } else if (col.notnull) {
                              placeholder = 'Required value';
                            } else if (isBlob) {
                              placeholder = 'UTF-8 text stored as BLOB (or blank for NULL)';
                            }

                            const relData = relationalValuesByCol.get(col.name);
                            const hasRel = Boolean(col.references);
                            const relValues = relData?.values ?? [];
                            const fieldKey = col.name.trim().toLowerCase();
                            const customDropdown = fieldDropdowns[fieldKey];
                            const customEnabled = Boolean(customDropdown?.enabled);
                            const customOptions = customDropdown?.options ?? [];
                            const canHaveCustomDropdown = !col.autoIncrement && !isBlob;
                            const sharedTables = fieldTableUsage.get(fieldKey) ?? [];
                            const isSharedField = sharedTables.length > 1;
                            const customOptionLowerSet = new Set(
                              customOptions.map((opt) => opt.toLowerCase()),
                            );
                            const extraRelValues = customEnabled
                              ? relValues.filter((v) => !customOptionLowerSet.has(v.toLowerCase()))
                              : relValues;
                            const allDropdownValues = customEnabled
                              ? [...customOptions, ...extraRelValues]
                              : relValues;
                            const hasAnyDropdown = hasRel || customEnabled;
                            const hasAnyOptions = allDropdownValues.length > 0;
                            const isDropdownEditorOpen =
                              customEnabled &&
                              !isNullChecked &&
                              (openDropdownEditorCol === col.name ||
                                (!hasAnyOptions && !hasRel));
                            const useManual =
                              !hasAnyDropdown ||
                              Boolean(rowManualEntry[col.name]) ||
                              !hasAnyOptions;
                            const NEW_ENTRY_SENTINEL = '__foliosheets_new_entry__';
                            const ADD_OPTION_SENTINEL = '__foliosheets_add_option__';

                            return (
                              <div key={col.name} className="space-y-1.5">
                                <div className="flex flex-wrap items-baseline justify-between gap-2">
                                  <label
                                    htmlFor={`sqlite-col-${col.name}`}
                                    className="text-xs font-mono font-semibold text-slate-800 inline-flex flex-wrap items-center gap-1.5"
                                  >
                                    <span>{col.name}</span>
                                    <span className="font-sans font-normal text-[11px] text-slate-400">
                                      {renderColumnMeta(col)}
                                    </span>
                                    {col.references && (
                                      <span
                                        className="inline-flex items-center gap-1 rounded bg-[#ECFDF5] px-1.5 py-0.5 font-mono text-[10px] font-medium text-[#065F46]"
                                        title={`Relational field linked to ${col.references.table}.${col.references.column}${
                                          relData && relData.sources.length > 0
                                            ? ` · values from ${relData.sources.join(', ')}`
                                            : ''
                                        }`}
                                      >
                                        <Link2 className="h-2.5 w-2.5" />
                                        {col.references.table}.{col.references.column}
                                      </span>
                                    )}
                                    {customEnabled && isSharedField && (
                                      <span
                                        className="inline-flex items-center rounded bg-slate-100 px-1.5 py-0.5 font-sans text-[10px] font-medium text-slate-600"
                                        title={`Shared dropdown list used in: ${sharedTables.join(', ')}`}
                                      >
                                        Shared · {sharedTables.length} tables
                                      </span>
                                    )}
                                  </label>

                                  <div className="flex flex-wrap items-center gap-2.5">
                                    {canHaveCustomDropdown && !isNullChecked && (
                                      <button
                                        type="button"
                                        onClick={() => handleToggleCustomDropdown(col.name)}
                                        className={`inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[11px] font-medium transition-colors cursor-pointer ${
                                          customEnabled
                                            ? 'bg-[#ECFDF5] text-[#065F46] hover:bg-[#D1FAE5]'
                                            : 'text-slate-500 hover:bg-slate-100 hover:text-[#0D6E52]'
                                        }`}
                                        title={
                                          customEnabled
                                            ? `Turn off custom dropdown for "${col.name}" (choices stay saved)`
                                            : isSharedField
                                              ? `Enable custom dropdown for "${col.name}" across ${sharedTables.join(', ')}`
                                              : `Enable custom dropdown choices for "${col.name}"`
                                        }
                                      >
                                        <ListChecks className="h-3 w-3" />
                                        <span>{customEnabled ? 'Dropdown on' : 'Dropdown'}</span>
                                      </button>
                                    )}
                                    {customEnabled && !isNullChecked && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          if (openDropdownEditorCol === col.name) {
                                            setOpenDropdownEditorCol(null);
                                            setNewDropdownOptionDraft('');
                                            setNewDropdownOptionError(null);
                                          } else {
                                            setOpenDropdownEditorCol(col.name);
                                            setNewDropdownOptionDraft('');
                                            setNewDropdownOptionError(null);
                                            focusDropdownOptionInput();
                                          }
                                        }}
                                        className="text-[11px] font-semibold text-[#0D6E52] hover:underline cursor-pointer"
                                      >
                                        {openDropdownEditorCol === col.name
                                          ? 'Hide choices'
                                          : customOptions.length > 0
                                            ? `Edit choices (${customOptions.length})`
                                            : '+ Add choices'}
                                      </button>
                                    )}
                                    {hasAnyDropdown && hasAnyOptions && !isNullChecked && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setRowManualEntry((prev) => ({
                                            ...prev,
                                            [col.name]: !useManual,
                                          }));
                                          setRowError(null);
                                        }}
                                        className="text-[11px] font-medium text-slate-600 hover:text-[#0D6E52] hover:underline cursor-pointer"
                                      >
                                        {useManual
                                          ? `Use list (${allDropdownValues.length})`
                                          : 'Type manually'}
                                      </button>
                                    )}
                                    {canToggleNull && (
                                      <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-500 cursor-pointer select-none">
                                        <input
                                          type="checkbox"
                                          checked={isNullChecked}
                                          onChange={(e) => {
                                            const checked = e.target.checked;
                                            setRowNulls((prev) => ({
                                              ...prev,
                                              [col.name]: checked,
                                            }));
                                            if (checked) {
                                              setRowValues((prev) => ({ ...prev, [col.name]: '' }));
                                              if (openDropdownEditorCol === col.name) {
                                                setOpenDropdownEditorCol(null);
                                              }
                                            }
                                            setRowError(null);
                                          }}
                                          className="rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                                        />
                                        Set NULL
                                      </label>
                                    )}
                                  </div>
                                </div>

                                {hasAnyDropdown && !useManual && !isNullChecked ? (
                                  <select
                                    id={`sqlite-col-${col.name}`}
                                    value={
                                      allDropdownValues.includes(rowValues[col.name] ?? '')
                                        ? (rowValues[col.name] ?? '')
                                        : ''
                                    }
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      if (val === ADD_OPTION_SENTINEL) {
                                        setOpenDropdownEditorCol(col.name);
                                        setNewDropdownOptionDraft('');
                                        setNewDropdownOptionError(null);
                                        focusDropdownOptionInput();
                                      } else if (val === NEW_ENTRY_SENTINEL) {
                                        setRowManualEntry((prev) => ({
                                          ...prev,
                                          [col.name]: true,
                                        }));
                                        setRowValues((prev) => ({ ...prev, [col.name]: '' }));
                                      } else {
                                        setRowValues((prev) => ({ ...prev, [col.name]: val }));
                                      }
                                      setRowError(null);
                                    }}
                                    className="w-full h-9 rounded-lg border border-slate-300 bg-white px-3 text-base sm:text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                                  >
                                    <option value="">
                                      Select “{col.name}” ({allDropdownValues.length}{' '}
                                      {allDropdownValues.length === 1 ? 'option' : 'options'})…
                                    </option>
                                    {customEnabled && extraRelValues.length > 0 ? (
                                      <>
                                        {customOptions.length > 0 && (
                                          <optgroup label="Custom choices">
                                            {customOptions.map((v) => (
                                              <option key={`custom-${v}`} value={v}>
                                                {v}
                                              </option>
                                            ))}
                                          </optgroup>
                                        )}
                                        <optgroup label="From database">
                                          {extraRelValues.map((v) => (
                                            <option key={`rel-${v}`} value={v}>
                                              {v}
                                            </option>
                                          ))}
                                        </optgroup>
                                      </>
                                    ) : (
                                      allDropdownValues.map((v) => (
                                        <option key={v} value={v}>
                                          {v}
                                        </option>
                                      ))
                                    )}
                                    {customEnabled && (
                                      <option value={ADD_OPTION_SENTINEL}>
                                        + Add new choice to dropdown…
                                      </option>
                                    )}
                                    <option value={NEW_ENTRY_SENTINEL}>
                                      Type a one-off value…
                                    </option>
                                  </select>
                                ) : (
                                  <input
                                    id={`sqlite-col-${col.name}`}
                                    type="text"
                                    inputMode={isInt ? 'numeric' : isNum ? 'decimal' : 'text'}
                                    disabled={isNullChecked}
                                    value={rowValues[col.name] ?? ''}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setRowValues((prev) => ({ ...prev, [col.name]: val }));
                                      setRowError(null);
                                    }}
                                    placeholder={
                                      isNullChecked
                                        ? 'NULL'
                                        : customEnabled && customOptions.length === 0
                                          ? 'Add dropdown choices below or type a value'
                                          : hasRel && relValues.length === 0
                                            ? 'No existing values yet — type a new entry'
                                            : hasRel
                                              ? 'Type a new value for this relational field'
                                              : placeholder
                                    }
                                    className="w-full h-9 rounded-lg border border-slate-300 bg-white px-3 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 disabled:bg-slate-100 disabled:text-slate-400 disabled:italic focus:border-[#0D6E52] focus:outline-none focus:ring-2 focus:ring-[#0D6E52]/20"
                                  />
                                )}

                                {isDropdownEditorOpen && (
                                  <div className="rounded-lg border border-slate-200 bg-slate-50/90 p-2.5 space-y-2">
                                    <div className="flex flex-wrap items-center justify-between gap-2">
                                      <span className="text-[11px] font-semibold text-slate-700">
                                        Dropdown choices for{' '}
                                        <span className="font-mono text-slate-900">{col.name}</span>
                                        {isSharedField && (
                                          <span className="ml-1.5 font-normal text-slate-500">
                                            (shared with{' '}
                                            {sharedTables
                                              .filter((t) => t !== selectedRowTable.name)
                                              .join(', ')}
                                            )
                                          </span>
                                        )}
                                      </span>
                                      {hasAnyOptions && (
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setOpenDropdownEditorCol(null);
                                            setNewDropdownOptionDraft('');
                                            setNewDropdownOptionError(null);
                                          }}
                                          className="text-[11px] font-medium text-slate-500 hover:text-slate-800 cursor-pointer"
                                        >
                                          Done
                                        </button>
                                      )}
                                    </div>

                                    {extraRelValues.length > 0 && (
                                      <p
                                        className="text-[11px] text-slate-500"
                                        title={
                                          relData && relData.sources.length > 0
                                            ? `Pulled live from: ${relData.sources.join(', ')}`
                                            : undefined
                                        }
                                      >
                                        Automatically includes {extraRelValues.length} distinct{' '}
                                        {extraRelValues.length === 1 ? 'value' : 'values'} from the
                                        database
                                        {relData && relData.sources.length > 0
                                          ? ` (${relData.sources.join(', ')})`
                                          : ''}
                                        .
                                      </p>
                                    )}

                                    {customOptions.length > 0 && (
                                      <div className="flex flex-wrap gap-1.5">
                                        {customOptions.map((opt) => {
                                          const isSelected = (rowValues[col.name] ?? '') === opt;
                                          return (
                                            <span
                                              key={opt}
                                              className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[11px] ${
                                                isSelected
                                                  ? 'border-[#0D6E52] bg-[#ECFDF5] font-medium text-[#065F46]'
                                                  : 'border-slate-200 bg-white text-slate-700'
                                              }`}
                                            >
                                              <button
                                                type="button"
                                                onClick={() => {
                                                  setRowValues((prev) => ({
                                                    ...prev,
                                                    [col.name]: opt,
                                                  }));
                                                  setRowNulls((prev) => ({
                                                    ...prev,
                                                    [col.name]: false,
                                                  }));
                                                  setRowManualEntry((prev) => ({
                                                    ...prev,
                                                    [col.name]: false,
                                                  }));
                                                  setRowError(null);
                                                }}
                                                className="cursor-pointer hover:underline"
                                                title={`Select "${opt}"`}
                                              >
                                                {opt}
                                              </button>
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  handleRemoveDropdownOption(col.name, opt)
                                                }
                                                className="text-slate-400 hover:text-red-600 cursor-pointer"
                                                aria-label={`Remove choice "${opt}"`}
                                                title={`Remove "${opt}"`}
                                              >
                                                <X className="h-3 w-3" />
                                              </button>
                                            </span>
                                          );
                                        })}
                                      </div>
                                    )}

                                    <div className="flex items-center gap-2">
                                      <input
                                        ref={
                                          openDropdownEditorCol === col.name
                                            ? dropdownOptionInputRef
                                            : undefined
                                        }
                                        type="text"
                                        inputMode={isInt ? 'numeric' : isNum ? 'decimal' : 'text'}
                                        value={
                                          openDropdownEditorCol === col.name
                                            ? newDropdownOptionDraft
                                            : ''
                                        }
                                        onFocus={() => {
                                          if (openDropdownEditorCol !== col.name) {
                                            setOpenDropdownEditorCol(col.name);
                                            setNewDropdownOptionDraft('');
                                            setNewDropdownOptionError(null);
                                          }
                                        }}
                                        onChange={(e) => {
                                          setOpenDropdownEditorCol(col.name);
                                          setNewDropdownOptionDraft(e.target.value);
                                          if (newDropdownOptionError) {
                                            setNewDropdownOptionError(null);
                                          }
                                        }}
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            e.preventDefault();
                                            e.stopPropagation();
                                            handleAddDropdownOption(col.name, true);
                                          }
                                        }}
                                        placeholder="Add a dropdown choice (press Enter)"
                                        aria-label={`New dropdown choice for ${col.name}`}
                                        className="flex-1 min-w-0 h-8 rounded-md border border-slate-300 bg-white px-2.5 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0D6E52] focus:outline-none"
                                      />
                                      <button
                                        type="button"
                                        onClick={() => handleAddDropdownOption(col.name, true)}
                                        className="inline-flex h-8 items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] shrink-0 cursor-pointer"
                                      >
                                        <Plus className="h-3 w-3" />
                                        Add
                                      </button>
                                    </div>

                                    {openDropdownEditorCol === col.name &&
                                      newDropdownOptionError && (
                                        <p className="text-[11px] text-red-600">
                                          {newDropdownOptionError}
                                        </p>
                                      )}
                                  </div>
                                )}
                              </div>
                            );
                          })}
                        </div>

                        {rowError && <p className="text-xs text-red-600">{rowError}</p>}
                      </>
                    )}
                  </div>

                  {/* Add Row Footer */}
                  <div className="flex items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-3 sm:px-4 py-2.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => {
                        resetRowInputs();
                        setRowSuccess(null);
                      }}
                      className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
                    >
                      Clear form
                    </button>
                    <button
                      type="submit"
                      disabled={!selectedRowTable}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-40 disabled:pointer-events-none whitespace-nowrap cursor-pointer"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      Add row
                    </button>
                  </div>
                </form>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
