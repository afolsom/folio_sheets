import {
  ArrowDownToLine,
  BookOpen,
  Check,
  ChevronRight,
  ClipboardPaste,
  Copy,
  Database,
  Filter,
  FolderOpen,
  FunctionSquare,
  HelpCircle,
  Keyboard,
  Menu,
  PanelLeft,
  PanelLeftClose,
  PanelLeftOpen,
  PanelRight,
  Plus,
  RefreshCw,
  Save,
  SaveAll,
  Scissors,
  Share2,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import React, { Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { FileSidebar } from './components/FileSidebar';
import { FilterPopover } from './components/FilterPopover';
import { FormatToolbar } from './components/FormatToolbar';
import { FormulaHelperPopup } from './components/FormulaHelperPopup';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallButton';
import { SpreadsheetGrid } from './components/SpreadsheetGrid';
import { type SplitPaneHandle, SplitPaneViewer } from './components/SplitPaneViewer';
import { type ModalState, WorkspaceModals } from './components/WorkspaceModals';
import {
  type FormulaAutocompleteItem,
  analyzeFormulaAtCaret,
} from './spreadsheet/formulaDocs';

const ChartsModal = React.lazy(() =>
  import('./components/ChartsModal').then((m) => ({ default: m.ChartsModal })),
);
const FunctionDocsModal = React.lazy(() =>
  import('./components/FunctionDocsModal').then((m) => ({ default: m.FunctionDocsModal })),
);
const KeyboardShortcutsModal = React.lazy(() =>
  import('./components/KeyboardShortcutsModal').then((m) => ({ default: m.KeyboardShortcutsModal })),
);
const ShareModal = React.lazy(() =>
  import('./components/ShareModal').then((m) => ({ default: m.ShareModal })),
);
const SqliteExplorerModal = React.lazy(() =>
  import('./components/SqliteExplorerModal').then((m) => ({ default: m.SqliteExplorerModal })),
);
const TableModal = React.lazy(() =>
  import('./components/TableModal').then((m) => ({ default: m.TableModal })),
);

const EMPTY_HIDDEN_ROWS = new Set<number>();
import {
  type ParsedShareTarget,
  buildWorkspaceShareUrl,
  clearShareUrlFromAddressBar,
  findSheetByName,
  makeUniqueCopyName,
  parseIncomingShareUrl,
  parseShareRange,
} from './spreadsheet/shareLink';
import {
  FORMULA_CATALOG,
  buildCellData,
  cellKey,
  colIndexToLetter,
  createEmptySheet,
  createEmptyWorkbook,
  evaluateSheetWithSpills,
  formatDisplayValue,
  formatRangeLabel,
  getSelectionStats,
  isErrorValue,
  normalizeRange,
  parseCellRef,
  parseDelimited,
  parseWorkbookContent,
  rowsToSheet,
  serializeDelimited,
  serializeWorkbookContent,
  shiftFormula,
} from './spreadsheet/formulaEngine';
import type {
  BorderPreset,
  CellAddress,
  CellBorders,
  CellData,
  CellStyle,
  ChartLayout,
  HorizontalAlign,
  NormalizedRange,
  NumberFormatType,
  OpenDocument,
  SelectionRange,
  SheetChart,
  SheetData,
  SheetSqlSource,
  SheetTable,
  StorageBackend,
  TableStyleId,
  WorkbookData,
  WorkspaceEntry,
} from './spreadsheet/types';
import {
  TABLE_THEME_LIST,
  buildDefaultTotalFormula,
  buildWorkbookTableAutocompleteList,
  createTableId,
  findTableAt,
  formatRangeA1,
  getTableColumnFields,
  getTableDataBounds,
  renameTableInFormula,
  shiftTablesOnDeleteCol,
  shiftTablesOnDeleteRow,
  shiftTablesOnInsertCol,
  shiftTablesOnInsertRow,
  suggestTableNameFromLabel,
} from './spreadsheet/tableUtils';
import {
  computeDefaultChartLayout,
  duplicateChart,
  getNextChartZIndex,
} from './spreadsheet/chartUtils';
import {
  type SqliteQueryResult,
  SqliteSession,
  type SqliteTableInfo,
} from './spreadsheet/sqliteClient';
import {
  MAX_SAVED_ROOT_FOLDERS,
  type SavedRootFolder,
  baseNameOf,
  classifyFileKind,
  clearLastOpenedPath,
  clearSavedRootHandle,
  createWorkspaceFolder,
  createWorkspaceSpreadsheet,
  createWorkspaceSqliteFile,
  deleteWorkspaceEntry,
  getActiveRootFolderId,
  getLastOpenedPath,
  getSavedRootFolders,
  getSavedRootHandle,
  joinPath,
  listWorkspaceTree,
  moveWorkspaceEntry,
  parentDirOf,
  pickLocalRootDirectory,
  queryDirPermission,
  readWorkspaceFile,
  readWorkspaceFileBinary,
  removeSavedRootFolder,
  requestDirPermission,
  saveFileToDevice,
  saveLastOpenedPath,
  setActiveRootFolder,
  supportsLocalFolderAccess,
  upsertSavedRootFolder,
  writeWorkspaceFile,
  writeWorkspaceFileBinary,
} from './storage/fileSystem';
import {
  findCurrentRegion,
  findDataEdge,
  getPopulatedBounds,
  isCellPopulated,
} from './spreadsheet/navigation';
import {
  expandRangeForMerges,
  findMergeAt,
  findOverlappingMerges,
  shiftMergesOnDeleteCol,
  shiftMergesOnDeleteRow,
  shiftMergesOnInsertCol,
  shiftMergesOnInsertRow,
} from './spreadsheet/mergeUtils';
import {
  computeHiddenRows,
  getActiveFilterColumnCount,
  getCellFilterValue,
  getFilterOptionsForColumn,
  sortAutoFilterRange,
} from './spreadsheet/filterUtils';

const MAX_HISTORY = 60;

interface LaunchParamsLike {
  targetURL?: string;
}

interface LaunchQueueLike {
  setConsumer: (consumer: (params: LaunchParamsLike) => void) => void;
}

export default function App() {
  // Workspace / Storage state
  const [backend, setBackend] = useState<StorageBackend>('browser');
  const [localRoot, setLocalRoot] = useState<FileSystemDirectoryHandle | null>(null);
  const [pendingHandle, setPendingHandle] = useState<FileSystemDirectoryHandle | null>(null);
  const [savedRoots, setSavedRoots] = useState<SavedRootFolder[]>([]);
  const [activeRootId, setActiveRootId] = useState<string | null>(null);
  const [entries, setEntries] = useState<WorkspaceEntry[]>([]);
  const [sidebarOpen, setSidebarOpen] = useState<boolean>(() =>
    typeof window !== 'undefined' ? window.innerWidth >= 768 : true,
  );
  const [isInitializing, setIsInitializing] = useState(true);

  // Document & Editor state
  const [doc, setDoc] = useState<OpenDocument | null>(null);
  const [history, setHistory] = useState<WorkbookData[]>([]);
  const [future, setFuture] = useState<WorkbookData[]>([]);
  const [saveState, setSaveState] = useState<'idle' | 'saving' | 'saved' | 'error'>('saved');

  // Grid Selection & Editing
  const [selection, setSelection] = useState<SelectionRange>({
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  });
  const [selectedCols, setSelectedCols] = useState<number[]>([]);
  const [editingCell, setEditingCell] = useState<CellAddress | null>(null);
  const [editValue, setEditValue] = useState('');
  const [addressDraft, setAddressDraft] = useState('A1');
  const [showFnMenu, setShowFnMenu] = useState(false);

  // Sheet Tab Renaming
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [sheetRenameDraft, setSheetRenameDraft] = useState('');

  // Modals & Toast
  const [modal, setModal] = useState<ModalState>({ type: 'none' });
  const [shareModalOpen, setShareModalOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [chartsOpen, setChartsOpen] = useState(false);
  const [tableModalState, setTableModalState] = useState<{
    open: boolean;
    mode: 'create' | 'add-row' | 'add-field' | 'manage';
    tableId?: string | null;
  }>({ open: false, mode: 'create', tableId: null });
  const [selectedChartId, setSelectedChartId] = useState<string | null>(null);
  const [editingChartId, setEditingChartId] = useState<string | null>(null);
  const [functionDocsState, setFunctionDocsState] = useState<{
    open: boolean;
    fnName: string | null;
  }>({ open: false, fnName: null });
  const [confirmDiscardPreview, setConfirmDiscardPreview] = useState(false);
  const [missingLinkPath, setMissingLinkPath] = useState<string | null>(null);
  const [pendingReconnectLink, setPendingReconnectLink] = useState<
    Extract<ParsedShareTarget, { kind: 'workspace' }> | null
  >(null);
  const [toast, setToast] = useState<{ text: string; tone?: 'ok' | 'err' } | null>(null);

  // SQLite Explorer state
  const [sqliteOpen, setSqliteOpen] = useState(false);
  const [sqliteSession, setSqliteSession] = useState<SqliteSession | null>(null);
  const [sqliteTables, setSqliteTables] = useState<SqliteTableInfo[]>([]);
  const [sqliteLoading, setSqliteLoading] = useState(false);
  const [sqliteError, setSqliteError] = useState<string | null>(null);
  const [sqliteDirty, setSqliteDirty] = useState(false);
  const [sqlRefreshing, setSqlRefreshing] = useState(false);
  const sqliteSessionRef = useRef<SqliteSession | null>(null);
  sqliteSessionRef.current = sqliteSession;

  const csvInputRef = useRef<HTMLInputElement>(null);
  const sqlRefreshInputRef = useRef<HTMLInputElement>(null);
  const pendingSqlRefreshRef = useRef<{ sheetId: string; source: SheetSqlSource } | null>(null);
  const pendingLinkTargetRef = useRef<Extract<ParsedShareTarget, { kind: 'workspace' }> | null>(
    null,
  );
  const queuedLaunchUrlRef = useRef<string | null>(null);
  const fnMenuRef = useRef<HTMLDivElement>(null);
  const formulaBarRef = useRef<HTMLInputElement>(null);
  const autoSaveTimerRef = useRef<number | null>(null);
  const deletedPathsRef = useRef<Set<string>>(new Set());

  // Split-screen secondary file state
  const [splitFilePath, setSplitFilePath] = useState<string | null>(null);
  const [splitSide, setSplitSide] = useState<'left' | 'right'>('right');
  const [splitRatio, setSplitRatio] = useState(0.5);
  const [splitResizing, setSplitResizing] = useState(false);
  const [draggingSidebarFile, setDraggingSidebarFile] = useState<WorkspaceEntry | null>(null);
  const [dropHoverSide, setDropHoverSide] = useState<'left' | 'right' | null>(null);
  const [splitRenameSignal, setSplitRenameSignal] = useState<{
    from: string;
    to: string;
    seq: number;
  } | null>(null);
  const splitPaneRef = useRef<SplitPaneHandle | null>(null);
  const splitContainerRef = useRef<HTMLDivElement>(null);
  const splitRenameSeqRef = useRef(0);
  const splitFilePathRef = useRef<string | null>(null);
  splitFilePathRef.current = splitFilePath;

  // Formula point-and-click reference tracking
  const activeEditorRef = useRef<'cell' | 'bar'>('cell');
  const formulaCaretRef = useRef<{ start: number; end: number }>({ start: 0, end: 0 });
  const formulaPickedSpanRef = useRef<{
    start: number;
    end: number;
    anchor: CellAddress;
  } | null>(null);
  const pendingCaretSeqRef = useRef(0);
  const editValueRef = useRef(editValue);
  editValueRef.current = editValue;
  const [pendingCaret, setPendingCaret] = useState<{
    pos: number;
    seq: number;
    target: 'cell' | 'bar';
  } | null>(null);
  const [formulaHelperOpen, setFormulaHelperOpen] = useState(true);
  const [formulaCaretPos, setFormulaCaretPos] = useState(0);
  const [helperActiveIndex, setHelperActiveIndex] = useState(0);
  const [openFilterMenu, setOpenFilterMenu] = useState<{ col: number; rect: DOMRect } | null>(null);

  const toastTimerRef = useRef<number | null>(null);
  const showToast = useCallback((text: string, tone: 'ok' | 'err' = 'ok') => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
    }
    setToast({ text, tone });
    toastTimerRef.current = window.setTimeout(() => {
      toastTimerRef.current = null;
      setToast((prev) => (prev?.text === text ? null : prev));
    }, 3200);
  }, []);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current !== null) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  // Derived active sheet & formula evaluation
  const activeSheet: SheetData | null = useMemo(() => {
    if (!doc) return null;
    return doc.workbook.sheets.find((s) => s.id === doc.workbook.activeSheetId) || doc.workbook.sheets[0];
  }, [doc?.workbook.sheets, doc?.workbook.activeSheetId]);

  const evalResult = useMemo(() => {
    if (!activeSheet) {
      return {
        values: {},
        spilledFrom: {},
        spillRanges: {},
        spillErrors: {},
      };
    }
    return evaluateSheetWithSpills(activeSheet, doc?.workbook);
  }, [activeSheet, doc?.workbook]);
  const evaluated = evalResult.values;

  const workbookTableCount = useMemo(
    () => (doc?.workbook.sheets ?? []).reduce((sum, s) => sum + (s.tables?.length ?? 0), 0),
    [doc?.workbook.sheets],
  );
  const workbookTableHints = useMemo(
    () => buildWorkbookTableAutocompleteList(doc?.workbook, activeSheet, evaluated),
    [doc?.workbook, activeSheet, evaluated],
  );
  const activeTable = useMemo(
    () =>
      activeSheet
        ? findTableAt(activeSheet.tables, selection.start.row, selection.start.col) ?? null
        : null,
    [activeSheet, selection.start.row, selection.start.col],
  );

  const activeKey = cellKey(selection.start.row, selection.start.col);
  const activeCell = activeSheet?.cells[activeKey];
  const activeStyle: CellStyle = activeCell?.style || {};

  const selectionStats = useMemo(() => {
    if (!activeSheet) return null;
    return getSelectionStats(activeSheet, evaluated, selection);
  }, [activeSheet, evaluated, selection]);

  const activeAutoFilter = activeSheet?.autoFilter;
  const filterColCount = getActiveFilterColumnCount(activeAutoFilter);
  const hiddenRows = useMemo(
    () =>
      activeSheet && activeAutoFilter
        ? computeHiddenRows(activeSheet, evaluated, activeAutoFilter)
        : EMPTY_HIDDEN_ROWS,
    [activeSheet, evaluated, activeAutoFilter],
  );
  const filterMenuOptions = useMemo(() => {
    if (!openFilterMenu || !activeSheet || !activeAutoFilter) return [];
    return getFilterOptionsForColumn(activeSheet, evaluated, activeAutoFilter, openFilterMenu.col);
  }, [openFilterMenu, activeSheet, evaluated, activeAutoFilter]);

  const selectedColsDisplayLabel = useMemo(() => {
    if (selectedCols.length > 0) {
      const sorted = Array.from(new Set(selectedCols)).sort((a, b) => a - b);
      const parts: string[] = [];
      let start = sorted[0];
      let end = sorted[0];
      for (let i = 1; i < sorted.length; i++) {
        if (sorted[i] === end + 1) {
          end = sorted[i];
        } else {
          parts.push(
            start === end
              ? colIndexToLetter(start)
              : `${colIndexToLetter(start)}:${colIndexToLetter(end)}`,
          );
          start = sorted[i];
          end = sorted[i];
        }
      }
      parts.push(
        start === end
          ? colIndexToLetter(start)
          : `${colIndexToLetter(start)}:${colIndexToLetter(end)}`,
      );
      return parts.join(', ');
    }
    if (activeSheet) {
      const n = normalizeRange(selection);
      if (n.minRow === 0 && n.maxRow === activeSheet.rowCount - 1) {
        return n.minCol === n.maxCol
          ? colIndexToLetter(n.minCol)
          : `${colIndexToLetter(n.minCol)}:${colIndexToLetter(n.maxCol)}`;
      }
    }
    return formatRangeLabel(selection);
  }, [selectedCols, selection, activeSheet]);

  useEffect(() => {
    setOpenFilterMenu(null);
    setSelectedCols([]);
  }, [doc?.path, doc?.workbook.activeSheetId]);

  useEffect(() => {
    setAddressDraft(selectedColsDisplayLabel);
  }, [selectedColsDisplayLabel]);

  useEffect(() => {
    const closeFn = (e: MouseEvent | TouchEvent) => {
      if (fnMenuRef.current && !fnMenuRef.current.contains(e.target as Node)) {
        setShowFnMenu(false);
      }
    };
    if (showFnMenu) {
      document.addEventListener('mousedown', closeFn);
      document.addEventListener('touchstart', closeFn);
      return () => {
        document.removeEventListener('mousedown', closeFn);
        document.removeEventListener('touchstart', closeFn);
      };
    }
  }, [showFnMenu]);

  // --- Refresh & Open File ---
  const refreshTree = useCallback(
    async (useBackend: StorageBackend = backend, handle: FileSystemDirectoryHandle | null = localRoot) => {
      try {
        const list = await listWorkspaceTree(useBackend, handle);
        setEntries(list);
        return list;
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not read folder contents', 'err');
        return [];
      }
    },
    [backend, localRoot, showToast],
  );

  // Clean up SQLite WASM instance on unmount
  useEffect(() => {
    return () => {
      sqliteSessionRef.current?.close();
    };
  }, []);

  const workspaceDbFiles = useMemo(() => findAllSqliteFiles(entries), [entries]);

  const openSqliteFromBytes = useCallback(
    async (bytes: ArrayBuffer, fileName: string, sourcePath: string | null) => {
      setSqliteOpen(true);
      setSqliteLoading(true);
      setSqliteError(null);
      try {
        const nextSession = await SqliteSession.open(bytes, fileName, sourcePath);
        const tables = nextSession.listTables();
        sqliteSessionRef.current?.close();
        setSqliteSession(nextSession);
        setSqliteTables(tables);
        setSqliteDirty(false);
      } catch (err) {
        setSqliteError(
          err instanceof Error ? err.message : 'Could not open SQLite database file.',
        );
      } finally {
        setSqliteLoading(false);
      }
    },
    [],
  );

  const handlePickLocalDbFile = useCallback(
    async (file: File) => {
      const buf = await file.arrayBuffer();
      await openSqliteFromBytes(buf, file.name, null);
    },
    [openSqliteFromBytes],
  );

  const handleCreateSqliteDb = useCallback(
    async (rawName: string) => {
      setSqliteError(null);
      let tempSession: SqliteSession | null = null;
      try {
        tempSession = await SqliteSession.createEmpty(rawName, null);
        const initialBytes = tempSession.exportBytes();
        const createdPath = await createWorkspaceSqliteFile(
          backend,
          localRoot,
          '',
          rawName,
          initialBytes,
        );
        const fileName = baseNameOf(createdPath);
        const nextSession = await SqliteSession.open(initialBytes, fileName, createdPath);
        const tables = nextSession.listTables();
        sqliteSessionRef.current?.close();
        setSqliteSession(nextSession);
        setSqliteTables(tables);
        setSqliteDirty(false);
        setSqliteOpen(true);
        await refreshTree();
        showToast(`Created ${fileName}`);
      } finally {
        tempSession?.close();
      }
    },
    [backend, localRoot, refreshTree, showToast],
  );

  const handlePersistSqliteChanges = useCallback(async () => {
    const active = sqliteSessionRef.current;
    if (!active) return;
    setSqliteTables(active.listTables());
    const bytes = active.exportBytes();
    if (!active.sourcePath) {
      setSqliteDirty(true);
      return;
    }
    setSqliteDirty(true);
    try {
      await writeWorkspaceFileBinary(backend, localRoot, active.sourcePath, bytes);
      setSqliteDirty(false);
      await refreshTree();
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Could not save SQLite database changes.';
      setSqliteError(msg);
      showToast(msg, 'err');
    }
  }, [backend, localRoot, refreshTree, showToast]);

  const handleDownloadSqliteDb = useCallback(() => {
    const active = sqliteSessionRef.current;
    if (!active) return;
    const bytes = active.exportBytes();
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const blob = new Blob([copy.buffer], { type: 'application/x-sqlite3' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = active.fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    if (!active.sourcePath) {
      setSqliteDirty(false);
    }
    showToast(`Downloaded ${active.fileName}`);
  }, [showToast]);

  const handleDisconnectSqlite = useCallback(() => {
    sqliteSessionRef.current?.close();
    setSqliteSession(null);
    setSqliteTables([]);
    setSqliteError(null);
    setSqliteDirty(false);
  }, []);

  const openFile = useCallback(
    async (
      entryPath: string,
      useBackend: StorageBackend = backend,
      handle: FileSystemDirectoryHandle | null = localRoot,
      deepLink?: { sheet?: string; range?: string },
    ) => {
      try {
        const name = baseNameOf(entryPath);
        const kind = classifyFileKind(name);
        if (kind === 'sqlite') {
          const bytes = await readWorkspaceFileBinary(useBackend, handle, entryPath);
          await openSqliteFromBytes(bytes, name, entryPath);
          return;
        }
        if (kind === 'text') {
          showToast('Only .lgrid.json, .csv, .tsv, and SQLite .db files can be opened', 'err');
          return;
        }
        const content = await readWorkspaceFile(useBackend, handle, entryPath);
        const sheetName = name.replace(/\.(lgrid\.json|sheet\.json|lgrid|csv|tsv)$/i, '') || 'Sheet 1';
        const workbook = parseWorkbookContent(content, kind, sheetName);

        const matchedSheet = findSheetByName(workbook.sheets, deepLink?.sheet);
        if (matchedSheet) {
          workbook.activeSheetId = matchedSheet.id;
        }
        const activeTargetSheet =
          workbook.sheets.find((s) => s.id === workbook.activeSheetId) ?? workbook.sheets[0];
        const nextSelection =
          (activeTargetSheet &&
            parseShareRange(
              deepLink?.range,
              activeTargetSheet.rowCount,
              activeTargetSheet.colCount,
            )) || { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };

        setDoc({
          path: entryPath,
          name,
          backend: useBackend,
          fileType: kind,
          workbook,
          isDirty: false,
          lastSavedAt: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }),
        });
        // Avoid two independent editors targeting the exact same file path
        if (splitFilePathRef.current === entryPath) {
          setSplitFilePath(null);
        }
        setHistory([]);
        setFuture([]);
        setEditingCell(null);
        setConfirmDiscardPreview(false);
        setMissingLinkPath(null);
        setSelection(nextSelection);
        setSaveState('saved');
        await saveLastOpenedPath(useBackend, entryPath);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not open file', 'err');
      }
    },
    [backend, localRoot, showToast, openSqliteFromBytes],
  );

  const openSplitFile = useCallback(
    async (entryPath: string, side: 'left' | 'right') => {
      const name = baseNameOf(entryPath);
      const kind = classifyFileKind(name);
      if (kind !== 'workbook' && kind !== 'csv' && kind !== 'tsv') {
        showToast('Only .lgrid.json, .csv, and .tsv files can open in split screen', 'err');
        return;
      }
      if (doc && !doc.isPreview && doc.path === entryPath) {
        showToast('That file is already open in the main pane');
        return;
      }
      if (splitFilePathRef.current === entryPath) {
        setSplitSide(side);
        return;
      }
      if (splitFilePathRef.current) {
        await splitPaneRef.current?.flushSave();
      }
      setSplitSide(side);
      setSplitFilePath(entryPath);
      setSidebarOpen((prev) => (window.innerWidth < 768 ? false : prev));
    },
    [doc, showToast],
  );

  const handleSwapSplitSides = useCallback(() => {
    setSplitSide((prev) => (prev === 'left' ? 'right' : 'left'));
    setSplitRatio((prev) => Math.max(0.25, Math.min(0.75, 1 - prev)));
  }, []);

  const handleCloseSplit = useCallback(() => {
    setSplitFilePath(null);
  }, []);

  const handlePromoteSplitToMain = useCallback(
    async (entryPath: string, chartId?: string) => {
      setSplitFilePath(null);
      await openFile(entryPath);
      if (chartId) {
        setSelectedChartId(chartId);
        setEditingChartId(chartId);
        setChartsOpen(true);
      }
    },
    [openFile],
  );

  // Clear sidebar drag state cleanly if drag ends or is canceled anywhere
  useEffect(() => {
    if (!draggingSidebarFile) return;
    const clearDrag = () => {
      setDraggingSidebarFile(null);
      setDropHoverSide(null);
    };
    window.addEventListener('dragend', clearDrag);
    window.addEventListener('drop', clearDrag);
    return () => {
      window.removeEventListener('dragend', clearDrag);
      window.removeEventListener('drop', clearDrag);
    };
  }, [draggingSidebarFile]);

  // Smooth desktop split divider resize
  useEffect(() => {
    if (!splitResizing) return;
    const onPointerMove = (e: PointerEvent) => {
      const container = splitContainerRef.current;
      if (!container) return;
      const rect = container.getBoundingClientRect();
      if (rect.width <= 0) return;
      const ratio = (e.clientX - rect.left) / rect.width;
      setSplitRatio(Math.max(0.25, Math.min(0.75, ratio)));
    };
    const onPointerUp = () => setSplitResizing(false);
    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
    window.addEventListener('pointercancel', onPointerUp);
    return () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
      window.removeEventListener('pointercancel', onPointerUp);
    };
  }, [splitResizing]);

  const openSnapshotPreview = useCallback(
    (target: Extract<ParsedShareTarget, { kind: 'snapshot' }>, useBackend: StorageBackend) => {
      const workbook: WorkbookData = {
        ...target.workbook,
        sheets: target.workbook.sheets.map((s) => ({ ...s })),
      };
      const matchedSheet = findSheetByName(workbook.sheets, target.sheet);
      if (matchedSheet) {
        workbook.activeSheetId = matchedSheet.id;
      }
      const activeTargetSheet =
        workbook.sheets.find((s) => s.id === workbook.activeSheetId) ?? workbook.sheets[0];
      const nextSelection =
        (activeTargetSheet &&
          parseShareRange(
            target.range,
            activeTargetSheet.rowCount,
            activeTargetSheet.colCount,
          )) || { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };

      setDoc({
        path: `__preview__/${target.name}`,
        name: target.name,
        backend: useBackend,
        fileType: target.fileType,
        workbook,
        isDirty: false,
        isPreview: true,
      });
      setHistory([]);
      setFuture([]);
      setEditingCell(null);
      setConfirmDiscardPreview(false);
      setMissingLinkPath(null);
      setSelection(nextSelection);
      setSaveState('saved');
      clearShareUrlFromAddressBar();
      showToast(`Opened shared preview “${target.name}”`);
    },
    [showToast],
  );

  const applyShareTarget = useCallback(
    async (
      target: ParsedShareTarget,
      useBackend: StorageBackend,
      handle: FileSystemDirectoryHandle | null,
      entryList: WorkspaceEntry[],
      hasPendingReconnect: boolean,
    ): Promise<boolean> => {
      if (target.kind === 'snapshot') {
        openSnapshotPreview(target, useBackend);
        return true;
      }

      const found = findEntryByPath(entryList, target.path);
      if (found && found.type === 'file') {
        pendingLinkTargetRef.current = null;
        setPendingReconnectLink(null);
        await openFile(found.path, useBackend, handle, {
          sheet: target.sheet,
          range: target.range,
        });
        clearShareUrlFromAddressBar();
        return true;
      }

      if (hasPendingReconnect) {
        pendingLinkTargetRef.current = target;
        setPendingReconnectLink(target);
        clearShareUrlFromAddressBar();
        return false;
      }

      pendingLinkTargetRef.current = null;
      setPendingReconnectLink(null);
      setMissingLinkPath(target.path);
      clearShareUrlFromAddressBar();
      return false;
    },
    [openFile, openSnapshotPreview],
  );

  const handleIncomingShareUrl = useCallback(
    async (rawUrl: string) => {
      try {
        const target = await parseIncomingShareUrl(rawUrl);
        if (!target) return;
        await applyShareTarget(target, backend, localRoot, entries, Boolean(pendingHandle));
      } catch (err) {
        clearShareUrlFromAddressBar();
        showToast(
          err instanceof Error ? err.message : 'Could not open share link.',
          'err',
        );
      }
    },
    [applyShareTarget, backend, localRoot, entries, pendingHandle, showToast],
  );

  const handleIncomingShareUrlRef = useRef(handleIncomingShareUrl);
  handleIncomingShareUrlRef.current = handleIncomingShareUrl;

  const isPathDeleted = useCallback((path: string) => {
    for (const del of deletedPathsRef.current) {
      if (path === del || path.startsWith(`${del}/`)) return true;
    }
    return false;
  }, []);

  const handleSavePreviewCopy = useCallback(async () => {
    if (!doc || !doc.isPreview) return;
    try {
      const rootNames = entries.filter((e) => e.type === 'file').map((e) => e.name);
      const uniqueName = makeUniqueCopyName(doc.name, rootNames);
      const content = serializeWorkbookContent(doc.workbook, doc.fileType);
      await writeWorkspaceFile(
        backend,
        backend === 'local' ? localRoot : null,
        uniqueName,
        content,
      );
      await refreshTree(backend, localRoot);
      const stamp = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
      setDoc({
        path: uniqueName,
        name: uniqueName,
        backend,
        fileType: doc.fileType,
        workbook: doc.workbook,
        isDirty: false,
        lastSavedAt: stamp,
      });
      setConfirmDiscardPreview(false);
      setSaveState('saved');
      await saveLastOpenedPath(backend, uniqueName);
      clearShareUrlFromAddressBar();
      showToast(`Saved copy as “${uniqueName}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Could not save copy', 'err');
    }
  }, [doc, entries, backend, localRoot, refreshTree, showToast]);

  const handleClosePreview = useCallback(async () => {
    if (!doc?.isPreview) return;
    setConfirmDiscardPreview(false);
    setEditingCell(null);
    setHistory([]);
    setFuture([]);
    clearShareUrlFromAddressBar();

    const last = await getLastOpenedPath();
    if (last && last.backend === backend && findEntryByPath(entries, last.path)) {
      await openFile(last.path, backend, localRoot);
      return;
    }
    const first = findFirstSpreadsheet(entries);
    if (first) {
      await openFile(first.path, backend, localRoot);
      return;
    }
    setDoc(null);
  }, [doc?.isPreview, backend, localRoot, entries, openFile]);

  const saveDocument = useCallback(
    async (targetDoc?: OpenDocument) => {
      const d = targetDoc || doc;
      if (!d || isPathDeleted(d.path)) return;
      if (d.isPreview) {
        if (!targetDoc) {
          await handleSavePreviewCopy();
        }
        return;
      }
      try {
        setSaveState('saving');
        const content = serializeWorkbookContent(d.workbook, d.fileType);
        if (isPathDeleted(d.path)) return;
        await writeWorkspaceFile(
          d.backend,
          d.backend === 'local' ? localRoot : null,
          d.path,
          content,
        );
        const stamp = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
        setDoc((prev) =>
          prev && prev.path === d.path
            ? { ...prev, isDirty: false, lastSavedAt: stamp }
            : prev,
        );
        setSaveState('saved');
      } catch (err) {
        setSaveState('error');
        showToast(err instanceof Error ? err.message : 'Failed to save file', 'err');
      }
    },
    [doc, localRoot, showToast, isPathDeleted, handleSavePreviewCopy],
  );

  const openSaveAsModal = useCallback(() => {
    if (!doc) return;
    setModal({
      type: 'save-as',
      currentPath: doc.path,
      currentName: doc.name,
      currentType: doc.fileType,
      sheetCount: doc.workbook.sheets.length,
      isPreview: doc.isPreview,
    });
  }, [doc]);

  const handleSaveAs = useCallback(
    async ({
      destination,
      parentDir,
      fileName,
      fileType,
    }: {
      destination: 'workspace' | 'device';
      parentDir: string;
      fileName: string;
      fileType: 'workbook' | 'csv';
    }) => {
      if (!doc) return;
      try {
        const content = serializeWorkbookContent(doc.workbook, fileType);
        if (destination === 'device') {
          const outcome = await saveFileToDevice(fileName, content, fileType);
          if (outcome === 'cancelled') return;
          showToast(
            outcome === 'saved'
              ? `Saved “${fileName}”`
              : `Downloaded “${fileName}”`,
          );
          return;
        }

        const targetPath = joinPath(parentDir, fileName);
        if (autoSaveTimerRef.current) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
        setSaveState('saving');
        await writeWorkspaceFile(
          backend,
          backend === 'local' ? localRoot : null,
          targetPath,
          content,
        );
        await refreshTree(backend, localRoot);
        const stamp = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
        const wasCsvConverted =
          (doc.fileType === 'csv' || doc.fileType === 'tsv') && fileType === 'workbook';
        setDoc({
          path: targetPath,
          name: fileName,
          backend,
          fileType,
          workbook: doc.workbook,
          isDirty: false,
          lastSavedAt: stamp,
        });
        setConfirmDiscardPreview(false);
        setSaveState('saved');
        await saveLastOpenedPath(backend, targetPath);
        if (doc.isPreview) {
          clearShareUrlFromAddressBar();
        }
        showToast(
          wasCsvConverted
            ? `Saved as workbook “${fileName}”`
            : `Saved as “${fileName}”`,
        );
      } catch (err) {
        setSaveState('error');
        showToast(err instanceof Error ? err.message : 'Failed to save file', 'err');
      }
    },
    [doc, backend, localRoot, refreshTree, showToast],
  );

  // Auto-save debounced whenever doc changes (skipped in preview mode)
  useEffect(() => {
    if (!doc || !doc.isDirty || doc.isPreview) return;
    if (autoSaveTimerRef.current) window.clearTimeout(autoSaveTimerRef.current);
    autoSaveTimerRef.current = window.setTimeout(() => {
      void saveDocument(doc);
    }, 650);
    return () => {
      if (autoSaveTimerRef.current) window.clearTimeout(autoSaveTimerRef.current);
    };
  }, [doc, saveDocument]);

  // --- PWA launchQueue listener for installed desktop/mobile app link launches ---
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const w = window as unknown as { launchQueue?: LaunchQueueLike };
    if (!w.launchQueue?.setConsumer) return;
    w.launchQueue.setConsumer((launchParams) => {
      const targetURL = launchParams?.targetURL;
      if (!targetURL) return;
      if (isInitializing) {
        queuedLaunchUrlRef.current = targetURL;
      } else {
        void handleIncomingShareUrlRef.current(targetURL);
      }
    });
  }, [isInitializing]);

  // Process any launchQueue URL that arrived while workspace was still initializing
  useEffect(() => {
    if (isInitializing) return;
    const queued = queuedLaunchUrlRef.current;
    if (!queued) return;
    queuedLaunchUrlRef.current = null;
    void handleIncomingShareUrlRef.current(queued);
  }, [isInitializing]);

  // --- Boot: Restore Saved Local Folder or Browser Workspace + Handle Share Links ---
  useEffect(() => {
    let active = true;
    const init = async () => {
      try {
        let initialTarget: ParsedShareTarget | null = null;
        try {
          initialTarget = await parseIncomingShareUrl(window.location.href);
        } catch (err) {
          clearShareUrlFromAddressBar();
          if (active) {
            showToast(
              err instanceof Error ? err.message : 'Could not open share link.',
              'err',
            );
          }
        }

        const initialRoots = await getSavedRootFolders();
        const [initialActiveRootId, savedHandle, lastOpened] = await Promise.all([
          getActiveRootFolderId(),
          getSavedRootHandle(),
          getLastOpenedPath(),
        ]);
        if (active) {
          setSavedRoots(initialRoots);
          setActiveRootId(initialActiveRootId);
        }
        let activePendingHandle: FileSystemDirectoryHandle | null = null;

        if (savedHandle) {
          if (!supportsLocalFolderAccess()) {
            // Clear stale active handle on browsers that don't support local folder access
            // (prevents endless reconnect prompts from blocking share links on mobile).
            await clearSavedRootHandle();
            if (active) setActiveRootId(null);
          } else {
            const perm = await queryDirPermission(savedHandle);
            if (perm === 'granted' && active) {
              setLocalRoot(savedHandle);
              setBackend('local');
              if (initialActiveRootId) {
                setActiveRootId(initialActiveRootId);
              } else if (initialRoots.length > 0) {
                setActiveRootId(initialRoots[0].id);
              }
              const list = await refreshTree('local', savedHandle);
              if (initialTarget) {
                const handled = await applyShareTarget(
                  initialTarget,
                  'local',
                  savedHandle,
                  list,
                  false,
                );
                if (handled) return;
              }
              if (lastOpened && lastOpened.backend === 'local') {
                try {
                  await openFile(lastOpened.path, 'local', savedHandle);
                } catch {
                  // Fall through to first spreadsheet
                }
              } else {
                const first = findFirstSpreadsheet(list);
                if (first) await openFile(first.path, 'local', savedHandle);
              }
              return;
            } else if (perm === 'denied') {
              await clearSavedRootHandle();
            } else if (active) {
              // Permission is 'prompt' — keep pending handle so user can reconnect with one tap
              activePendingHandle = savedHandle;
              setPendingHandle(savedHandle);
            }
          }
        }

        // Fall back to Browser Workspace
        if (!active) return;
        const list = await refreshTree('browser', null);
        if (initialTarget) {
          const handled = await applyShareTarget(
            initialTarget,
            'browser',
            null,
            list,
            Boolean(activePendingHandle),
          );
          if (handled) return;
        }
        if (lastOpened && lastOpened.backend === 'browser') {
          try {
            await openFile(lastOpened.path, 'browser', null);
            return;
          } catch {
            // Open first file instead
          }
        }
        const first = findFirstSpreadsheet(list);
        if (first) {
          await openFile(first.path, 'browser', null);
        }
      } finally {
        if (active) setIsInitializing(false);
      }
    };
    void init();
    return () => {
      active = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // --- Folder Connection & Multi-Root Switcher Actions ---
  const flushBeforeRootSwitch = async () => {
    if (autoSaveTimerRef.current !== null) {
      window.clearTimeout(autoSaveTimerRef.current);
      autoSaveTimerRef.current = null;
    }
    if (doc?.isDirty) {
      await saveDocument();
    }
    if (splitFilePathRef.current) {
      await splitPaneRef.current?.flushSave();
      setSplitFilePath(null);
    }
    setEditingCell(null);
    setSelectedChartId(null);
    setSelectedCols([]);
    setOpenFilterMenu(null);
    setHistory([]);
    setFuture([]);
  };

  const handleConnectLocalFolder = async () => {
    try {
      const handle = await pickLocalRootDirectory();
      const result = await upsertSavedRootFolder(handle);
      if (result.status === 'limit-reached') {
        setSavedRoots(result.folders);
        showToast(
          `Maximum ${MAX_SAVED_ROOT_FOLDERS} root folders saved — remove one to add another`,
          'err',
        );
        return;
      }
      await flushBeforeRootSwitch();
      setSavedRoots(result.folders);
      setActiveRootId(result.active.id);
      setLocalRoot(handle);
      setPendingHandle(null);
      setBackend('local');
      const list = await refreshTree('local', handle);
      const pendingPath = pendingLinkTargetRef.current?.path ?? missingLinkPath;
      if (pendingPath) {
        const target = pendingLinkTargetRef.current ?? { kind: 'workspace' as const, path: pendingPath };
        const found = findEntryByPath(list, target.path);
        if (found && found.type === 'file') {
          pendingLinkTargetRef.current = null;
          setMissingLinkPath(null);
          await openFile(found.path, 'local', handle, {
            sheet: target.sheet,
            range: target.range,
          });
          showToast(`Connected to “${handle.name}” and opened ${found.name}`);
          return;
        }
      }
      const first = findFirstSpreadsheet(list);
      if (first) {
        await openFile(first.path, 'local', handle);
      } else {
        setDoc(null);
      }
      showToast(
        result.isExisting
          ? `Switched to “${handle.name}”`
          : `Saved & connected “${handle.name}” (${result.folders.length}/${MAX_SAVED_ROOT_FOLDERS})`,
      );
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') return;
      showToast('Could not open local folder. Check browser permissions.', 'err');
    }
  };

  const handleSelectSavedRoot = async (folder: SavedRootFolder) => {
    if (backend === 'local' && activeRootId === folder.id) return;
    try {
      // Call requestPermission directly inside the click gesture so Chromium/Android
      // does not expire transient user activation before showing a prompt (if already
      // granted, Chromium resolves 'granted' immediately with no dialog).
      const perm = await requestDirPermission(folder.handle);
      if (perm !== 'granted') {
        showToast(
          `Access needed for “${folder.name}” — remove and re-add it if access was revoked`,
          'err',
        );
        return;
      }
      await flushBeforeRootSwitch();
      const updated = await setActiveRootFolder(folder);
      setSavedRoots(updated);
      setActiveRootId(folder.id);
      setLocalRoot(folder.handle);
      setPendingHandle(null);
      pendingLinkTargetRef.current = null;
      setPendingReconnectLink(null);
      setBackend('local');
      const list = await refreshTree('local', folder.handle);
      const first = findFirstSpreadsheet(list);
      if (first) {
        await openFile(first.path, 'local', folder.handle);
      } else {
        setDoc(null);
      }
      showToast(`Switched to “${folder.name}”`);
    } catch (err) {
      showToast(
        err instanceof Error ? err.message : `Could not open “${folder.name}”`,
        'err',
      );
    }
  };

  const handleRemoveSavedRoot = async (folder: SavedRootFolder) => {
    const wasActive = backend === 'local' && activeRootId === folder.id;
    const next = await removeSavedRootFolder(folder.id);
    setSavedRoots(next);
    if (pendingHandle && pendingHandle.name === folder.name && activeRootId === folder.id) {
      setPendingHandle(null);
      pendingLinkTargetRef.current = null;
      setPendingReconnectLink(null);
    }
    if (wasActive) {
      await flushBeforeRootSwitch();
      setActiveRootId(null);
      setLocalRoot(null);
      setBackend('browser');
      const list = await refreshTree('browser', null);
      const first = findFirstSpreadsheet(list);
      if (first) await openFile(first.path, 'browser', null);
      else setDoc(null);
    } else if (activeRootId === folder.id) {
      setActiveRootId(null);
    }
    showToast(`Removed “${folder.name}” from saved folders`);
  };

  const handleReconnectFolder = async () => {
    if (!pendingHandle) return;
    const perm = await requestDirPermission(pendingHandle);
    if (perm === 'granted') {
      const handle = pendingHandle;
      await flushBeforeRootSwitch();
      const updated = await upsertSavedRootFolder(handle);
      if (updated.status === 'saved') {
        setSavedRoots(updated.folders);
        setActiveRootId(updated.active.id);
      }
      setLocalRoot(handle);
      setPendingHandle(null);
      setBackend('local');
      const list = await refreshTree('local', handle);
      const pendingTarget = pendingLinkTargetRef.current;
      if (pendingTarget) {
        pendingLinkTargetRef.current = null;
        setPendingReconnectLink(null);
        const found = findEntryByPath(list, pendingTarget.path);
        if (found && found.type === 'file') {
          await openFile(found.path, 'local', handle, {
            sheet: pendingTarget.sheet,
            range: pendingTarget.range,
          });
          showToast(`Reconnected “${handle.name}” and opened ${found.name}`);
          return;
        }
        setMissingLinkPath(pendingTarget.path);
      }
      const last = await getLastOpenedPath();
      if (last && last.backend === 'local') {
        await openFile(last.path, 'local', handle);
      } else {
        const first = findFirstSpreadsheet(list);
        if (first) await openFile(first.path, 'local', handle);
      }
      showToast(`Reconnected “${handle.name}”`);
    } else {
      // Clear active handle so mobile browsers stop looping reconnect prompts
      const waitingLink = pendingLinkTargetRef.current;
      await clearSavedRootHandle();
      setActiveRootId(null);
      setPendingHandle(null);
      pendingLinkTargetRef.current = null;
      setPendingReconnectLink(null);
      if (waitingLink) {
        setMissingLinkPath(waitingLink.path);
      }
      showToast('Folder access unavailable — using Browser Workspace', 'err');
    }
  };

  const handleSwitchToBrowserWorkspace = async () => {
    await flushBeforeRootSwitch();
    await clearSavedRootHandle();
    setActiveRootId(null);
    setLocalRoot(null);
    setPendingHandle(null);
    pendingLinkTargetRef.current = null;
    setPendingReconnectLink(null);
    setBackend('browser');
    const list = await refreshTree('browser', null);
    const first = findFirstSpreadsheet(list);
    if (first) await openFile(first.path, 'browser', null);
    showToast('Switched to Browser Workspace');
  };

  const handleCopyWorkspaceLink = useCallback(
    async (entry: WorkspaceEntry) => {
      const built = buildWorkspaceShareUrl({
        path: entry.path,
        format: 'https',
      });
      try {
        await navigator.clipboard.writeText(built.url);
        showToast(`Copied link to “${entry.name}”`);
      } catch {
        showToast('Could not copy link to clipboard', 'err');
      }
    },
    [showToast],
  );

  // --- Immutable Workbook Update with History ---
  const updateWorkbook = useCallback(
    (updater: (wb: WorkbookData) => WorkbookData, pushHistory = true) => {
      setDoc((prev) => {
        if (!prev) return prev;
        if (pushHistory) {
          setHistory((h) => [...h.slice(-MAX_HISTORY + 1), prev.workbook]);
          setFuture([]);
        }
        const nextWb = updater(prev.workbook);
        return { ...prev, workbook: nextWb, isDirty: true };
      });
    },
    [],
  );

  const updateActiveSheet = useCallback(
    (updater: (sheet: SheetData) => SheetData, pushHistory = true) => {
      updateWorkbook(
        (wb) => ({
          ...wb,
          sheets: wb.sheets.map((s) => (s.id === wb.activeSheetId ? updater(s) : s)),
        }),
        pushHistory,
      );
    },
    [updateWorkbook],
  );

  // --- Range Filtering ---
  const handleToggleFilter = useCallback(() => {
    if (!activeSheet) return;
    if (activeSheet.autoFilter) {
      updateActiveSheet((s) => ({ ...s, autoFilter: undefined }));
      setOpenFilterMenu(null);
      showToast('Filter turned off');
      return;
    }
    const selNorm = normalizeRange(selection);
    const target =
      selNorm.maxRow > selNorm.minRow
        ? selNorm
        : findCurrentRegion(activeSheet, evaluated, selNorm.minRow, selNorm.minCol);
    if (target.maxRow <= target.minRow) {
      showToast('Select a range with a header row and data to filter', 'err');
      return;
    }
    updateActiveSheet((s) => ({
      ...s,
      autoFilter: { range: target, columns: {} },
    }));
    const rangeLabel = formatRangeLabel({
      start: { row: target.minRow, col: target.minCol },
      end: { row: target.maxRow, col: target.maxCol },
    });
    showToast(`Filter enabled on ${rangeLabel}`);
  }, [activeSheet, evaluated, selection, showToast, updateActiveSheet]);

  const handleApplyColumnFilter = useCallback(
    (col: number, values: string[] | null) => {
      updateActiveSheet((s) => {
        if (!s.autoFilter) return s;
        const nextCols = { ...s.autoFilter.columns };
        if (values === null) {
          delete nextCols[col];
        } else {
          nextCols[col] = values;
        }
        return {
          ...s,
          autoFilter: { ...s.autoFilter, columns: nextCols },
        };
      });
    },
    [updateActiveSheet],
  );

  // --- Structured Tables ---
  const handleCreateTable = useCallback(
    (opts: {
      name: string;
      range: NormalizedRange;
      hasHeaders: boolean;
      bandedRows: boolean;
      showTotalsRow: boolean;
      style: TableStyleId;
      seedBlankHeaders: boolean;
      customFields?: string[];
      initialDataRows?: number;
      openAddRowAfter?: boolean;
    }) => {
      if (!activeSheet) return;
      const isFormBuild = Boolean(opts.customFields && opts.customFields.length > 0);
      const dataRowCount = isFormBuild ? Math.max(1, Math.min(50, opts.initialDataRows ?? 1)) : 0;
      const tableRange: NormalizedRange = isFormBuild
        ? {
            minRow: opts.range.minRow,
            minCol: opts.range.minCol,
            maxCol: opts.range.minCol + opts.customFields!.length - 1,
            maxRow: opts.range.minRow + dataRowCount + (opts.showTotalsRow ? 1 : 0),
          }
        : opts.showTotalsRow && !opts.seedBlankHeaders
          ? { ...opts.range, maxRow: opts.range.maxRow + 1 }
          : { ...opts.range };

      const newTable: SheetTable = {
        id: createTableId(),
        name: opts.name,
        range: tableRange,
        hasHeaders: opts.hasHeaders,
        bandedRows: opts.bandedRows,
        showTotalsRow: opts.showTotalsRow,
        style: opts.style,
      };

      updateActiveSheet((sheet) => {
        const nextCells = { ...sheet.cells };
        const nextColWidths = { ...sheet.colWidths };
        const nextRowCount = Math.max(sheet.rowCount, tableRange.maxRow + 1);
        const nextColCount = Math.max(sheet.colCount, tableRange.maxCol + 1);

        if (isFormBuild && opts.customFields) {
          opts.customFields.forEach((fieldName, idx) => {
            const col = tableRange.minCol + idx;
            const hk = cellKey(tableRange.minRow, col);
            nextCells[hk] = { raw: fieldName.trim() };
            const neededWidth = Math.min(220, Math.max(110, fieldName.trim().length * 9 + 32));
            if ((nextColWidths[col] ?? 0) < neededWidth) {
              nextColWidths[col] = neededWidth;
            }
          });
        } else if (opts.seedBlankHeaders) {
          let idx = 1;
          for (let c = tableRange.minCol; c <= tableRange.maxCol; c++) {
            const hk = cellKey(tableRange.minRow, c);
            if (!nextCells[hk] || nextCells[hk].raw.trim() === '') {
              nextCells[hk] = { raw: `Column ${idx}` };
            }
            idx++;
          }
        }

        if (opts.showTotalsRow) {
          const tempSheet: SheetData = {
            ...sheet,
            cells: nextCells,
            colWidths: nextColWidths,
            rowCount: nextRowCount,
            colCount: nextColCount,
          };
          const fields = getTableColumnFields(newTable, tempSheet, isFormBuild ? {} : evaluated);
          fields.forEach((field, offset) => {
            const tk = cellKey(tableRange.maxRow, field.col);
            const val = buildDefaultTotalFormula(
              newTable,
              tempSheet,
              field.col,
              offset,
              field.name,
              isFormBuild ? {} : evaluated,
            );
            if (val) nextCells[tk] = { raw: val };
          });
        }

        return {
          ...sheet,
          rowCount: nextRowCount,
          colCount: nextColCount,
          cells: nextCells,
          colWidths: nextColWidths,
          tables: [...(sheet.tables ?? []), newTable],
        };
      });

      setSelection({
        start: { row: tableRange.minRow, col: tableRange.minCol },
        end: { row: tableRange.maxRow, col: tableRange.maxCol },
      });

      if (opts.openAddRowAfter) {
        setTableModalState({ open: true, mode: 'add-row', tableId: newTable.id });
      }
      showToast(`Table "${opts.name}" created (${formatRangeA1(tableRange)})`);
    },
    [activeSheet, evaluated, showToast, updateActiveSheet],
  );

  const handleUpdateTable = useCallback(
    (
      sheetId: string,
      tableId: string,
      updates: {
        name?: string;
        range?: NormalizedRange;
        bandedRows?: boolean;
        showTotalsRow?: boolean;
        style?: TableStyleId;
      },
    ) => {
      if (!doc) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const existing = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !existing) return;

      const oldName = existing.name;
      const nextName = updates.name?.trim() || oldName;
      const isRename = nextName !== oldName;
      const wasTotals = Boolean(existing.showTotalsRow);
      const wantTotals =
        updates.showTotalsRow !== undefined ? updates.showTotalsRow : wasTotals;

      updateWorkbook((wb) => {
        const sheets = wb.sheets.map((s) => {
          let cells = s.cells;
          let cellsCopied = false;
          const ensureCells = () => {
            if (!cellsCopied) {
              cells = { ...s.cells };
              cellsCopied = true;
            }
          };

          // Automatically update structured references across ALL sheets on rename
          if (isRename) {
            for (const [k, cell] of Object.entries(s.cells)) {
              if (cell?.raw?.startsWith('=')) {
                const updatedRaw = renameTableInFormula(cell.raw, oldName, nextName);
                if (updatedRaw !== cell.raw) {
                  ensureCells();
                  cells[k] = { ...cell, raw: updatedRaw };
                }
              }
            }
          }

          if (s.id !== sheetId) {
            return cellsCopied ? { ...s, cells } : s;
          }

          let nextRange: NormalizedRange = updates.range
            ? { ...updates.range }
            : { ...existing.range };
          let nextRowCount = Math.max(s.rowCount, nextRange.maxRow + 1);
          const nextColCount = Math.max(s.colCount, nextRange.maxCol + 1);

          // Safely append or remove the totals row when toggled (only if range wasn't manually resized)
          if (!updates.range && wantTotals !== wasTotals) {
            if (wantTotals) {
              nextRange = { ...nextRange, maxRow: nextRange.maxRow + 1 };
              nextRowCount = Math.max(nextRowCount, nextRange.maxRow + 1);
            } else {
              ensureCells();
              for (let c = existing.range.minCol; c <= existing.range.maxCol; c++) {
                delete cells[cellKey(existing.range.maxRow, c)];
              }
              nextRange = {
                ...nextRange,
                maxRow: Math.max(nextRange.minRow + 1, nextRange.maxRow - 1),
              };
            }
          }

          const updatedTable: SheetTable = {
            ...existing,
            name: nextName,
            range: nextRange,
            bandedRows:
              updates.bandedRows !== undefined ? updates.bandedRows : existing.bandedRows,
            showTotalsRow: wantTotals,
            style: updates.style !== undefined ? updates.style : existing.style,
            ...(existing.sqlSource
              ? { sqlSource: { ...existing.sqlSource, tableId: existing.id, tableName: nextName } }
              : {}),
          };

          const nextSheetSqlSource =
            s.sqlSource && s.sqlSource.tableId === existing.id
              ? { ...s.sqlSource, tableName: nextName }
              : s.sqlSource;

          // Seed default totals formulas when enabling totals row
          if (wantTotals && !wasTotals) {
            ensureCells();
            const sheetForEval: SheetData = {
              ...s,
              cells,
              rowCount: nextRowCount,
              colCount: nextColCount,
            };
            const evalForTotals = s.id === activeSheet?.id ? evaluated : {};
            const fields = getTableColumnFields(updatedTable, sheetForEval, evalForTotals);
            fields.forEach((field, offset) => {
              const tk = cellKey(nextRange.maxRow, field.col);
              const existingRaw = cells[tk]?.raw?.trim() ?? '';
              if (!existingRaw) {
                const formula = buildDefaultTotalFormula(
                  updatedTable,
                  sheetForEval,
                  field.col,
                  offset,
                  field.name,
                  evalForTotals,
                );
                if (formula) cells[tk] = { raw: formula };
              }
            });
          }

          return {
            ...s,
            rowCount: nextRowCount,
            colCount: nextColCount,
            cells,
            ...(nextSheetSqlSource ? { sqlSource: nextSheetSqlSource } : {}),
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        });
        return { ...wb, sheets };
      });

      if (isRename) {
        showToast(`Renamed table "${oldName}" to "${nextName}" and updated formulas`);
      } else {
        showToast(`Updated table "${nextName}"`);
      }
    },
    [activeSheet?.id, doc, evaluated, showToast, updateWorkbook],
  );

  const handleConvertTableToRange = useCallback(
    (sheetId: string, tableId: string) => {
      const targetSheet = doc?.workbook.sheets.find((s) => s.id === sheetId);
      const existing = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!existing) return;
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const next = (s.tables ?? []).filter((t) => t.id !== tableId);
          const nextSqlSource =
            s.sqlSource && s.sqlSource.tableId === tableId
              ? { ...s.sqlSource, tableId: undefined, tableName: undefined }
              : s.sqlSource;
          return {
            ...s,
            tables: next.length > 0 ? next : undefined,
            ...(nextSqlSource ? { sqlSource: nextSqlSource } : {}),
          };
        }),
      }));
      showToast(`Converted "${existing.name}" back to a normal range`);
    },
    [doc?.workbook.sheets, showToast, updateWorkbook],
  );

  const handleAddTableRow = useCallback(
    (tableId: string) => {
      if (!activeSheet) return;
      const target = activeSheet.tables?.find((t) => t.id === tableId);
      if (!target) return;
      const bounds = getTableDataBounds(target);
      const insertAt = target.showTotalsRow ? target.range.maxRow : bounds.maxRow + 1;

      updateActiveSheet((sheet) => {
        const nextRowCount = Math.max(sheet.rowCount, insertAt + 2);
        const cells: Record<string, CellData> = {};
        if (target.showTotalsRow) {
          // Shift cells within the table columns down by 1 starting at the totals row
          for (const [k, v] of Object.entries(sheet.cells)) {
            const ref = parseCellRef(k);
            if (!ref) continue;
            if (
              ref.row >= insertAt &&
              ref.col >= target.range.minCol &&
              ref.col <= target.range.maxCol
            ) {
              cells[cellKey(ref.row + 1, ref.col)] = v;
            } else {
              cells[k] = v;
            }
          }
        } else {
          Object.assign(cells, sheet.cells);
        }
        return {
          ...sheet,
          rowCount: nextRowCount,
          cells,
          tables: (sheet.tables ?? []).map((t) =>
            t.id === tableId
              ? { ...t, range: { ...t.range, maxRow: t.range.maxRow + 1 } }
              : t,
          ),
        };
      });

      setSelection({
        start: { row: insertAt, col: target.range.minCol },
        end: { row: insertAt, col: target.range.minCol },
      });
      showToast(`Added row to "${target.name}"`);
    },
    [activeSheet, showToast, updateActiveSheet],
  );

  const handleAddTableRowWithValues = useCallback(
    (
      sheetId: string,
      tableId: string,
      values: Record<number, string>,
      keepModalOpen?: boolean,
    ) => {
      if (!doc) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const target = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !target) return;

      const bounds = getTableDataBounds(target);
      const isSingleEmptyPlaceholderRow =
        bounds.hasDataRows &&
        bounds.minRow === bounds.maxRow &&
        Array.from({ length: bounds.maxCol - bounds.minCol + 1 }, (_, i) => bounds.minCol + i).every(
          (col) => (targetSheet.cells[cellKey(bounds.minRow, col)]?.raw?.trim() ?? '') === '',
        );

      const targetRow = isSingleEmptyPlaceholderRow
        ? bounds.minRow
        : target.showTotalsRow
          ? target.range.maxRow
          : bounds.maxRow + 1;

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const liveTable = s.tables?.find((t) => t.id === tableId);
          if (!liveTable) return s;

          const liveBounds = getTableDataBounds(liveTable);
          const reuseRow =
            liveBounds.hasDataRows &&
            liveBounds.minRow === liveBounds.maxRow &&
            Array.from(
              { length: liveBounds.maxCol - liveBounds.minCol + 1 },
              (_, i) => liveBounds.minCol + i,
            ).every((col) => (s.cells[cellKey(liveBounds.minRow, col)]?.raw?.trim() ?? '') === '');

          const insertAt = reuseRow
            ? liveBounds.minRow
            : liveTable.showTotalsRow
              ? liveTable.range.maxRow
              : liveBounds.maxRow + 1;

          const cells: Record<string, CellData> = {};
          if (!reuseRow && liveTable.showTotalsRow) {
            for (const [k, v] of Object.entries(s.cells)) {
              const ref = parseCellRef(k);
              if (!ref) continue;
              if (
                ref.row >= insertAt &&
                ref.col >= liveTable.range.minCol &&
                ref.col <= liveTable.range.maxCol
              ) {
                cells[cellKey(ref.row + 1, ref.col)] = v;
              } else {
                cells[k] = v;
              }
            }
          } else {
            Object.assign(cells, s.cells);
          }

          for (let col = liveTable.range.minCol; col <= liveTable.range.maxCol; col++) {
            const rawVal = values[col];
            if (rawVal !== undefined && rawVal !== '') {
              const k = cellKey(insertAt, col);
              cells[k] = { ...(cells[k] ?? {}), raw: rawVal };
            }
          }

          const nextMaxRow = reuseRow ? liveTable.range.maxRow : liveTable.range.maxRow + 1;
          const nextRowCount = Math.max(s.rowCount, nextMaxRow + 1);
          const autoFilterMatches =
            !reuseRow &&
            s.autoFilter &&
            s.autoFilter.range.minRow === liveTable.range.minRow &&
            s.autoFilter.range.maxRow === liveTable.range.maxRow &&
            s.autoFilter.range.minCol === liveTable.range.minCol &&
            s.autoFilter.range.maxCol === liveTable.range.maxCol;

          return {
            ...s,
            rowCount: nextRowCount,
            cells,
            ...(autoFilterMatches && s.autoFilter
              ? {
                  autoFilter: {
                    ...s.autoFilter,
                    range: { ...s.autoFilter.range, maxRow: nextMaxRow },
                  },
                }
              : {}),
            tables: (s.tables ?? []).map((t) =>
              t.id === tableId ? { ...t, range: { ...t.range, maxRow: nextMaxRow } } : t,
            ),
          };
        }),
      }));

      if (sheetId === activeSheet?.id && !keepModalOpen) {
        setSelection({
          start: { row: targetRow, col: target.range.minCol },
          end: { row: targetRow, col: target.range.maxCol },
        });
      }
      showToast(`Added row to "${target.name}"`);
    },
    [activeSheet?.id, doc, showToast, updateWorkbook],
  );

  const handleAddTableField = useCallback(
    (sheetId: string, tableId: string, fieldName: string, defaultValue?: string) => {
      if (!doc) return;
      const cleanName = fieldName.trim();
      if (!cleanName) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const target = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !target) return;

      const defaultTrim = defaultValue?.trim() ?? '';

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const liveTable = s.tables?.find((t) => t.id === tableId);
          if (!liveTable) return s;

          const newCol = liveTable.range.maxCol + 1;
          const columnOccupied = Object.entries(s.cells).some(([k, cell]) => {
            if (!cell || cell.raw.trim() === '') return false;
            const ref = parseCellRef(k);
            return ref !== null && ref.col === newCol;
          });
          const tableOccupied = (s.tables ?? []).some(
            (t) => t.id !== tableId && t.range.minCol <= newCol && t.range.maxCol >= newCol,
          );
          const mergeOccupied = (s.merges ?? []).some(
            (m) => m.minCol <= newCol && m.maxCol >= newCol,
          );
          const mustShiftRight = columnOccupied || tableOccupied || mergeOccupied;

          let cells: Record<string, CellData>;
          let colWidths: Record<number, number>;
          let merges = s.merges;
          let autoFilter = s.autoFilter;
          let tables = s.tables ?? [];
          let nextColCount = Math.max(s.colCount, newCol + 1);

          if (mustShiftRight) {
            cells = {};
            for (const [k, v] of Object.entries(s.cells)) {
              const ref = parseCellRef(k);
              if (!ref) continue;
              const nc = ref.col >= newCol ? ref.col + 1 : ref.col;
              cells[cellKey(ref.row, nc)] = v;
            }
            colWidths = {};
            for (const [cStr, w] of Object.entries(s.colWidths)) {
              const c = Number(cStr);
              colWidths[c >= newCol ? c + 1 : c] = w;
            }
            merges = shiftMergesOnInsertCol(s.merges, newCol);
            if (autoFilter) {
              const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
              const matchesTable =
                minRow === liveTable.range.minRow &&
                maxRow === liveTable.range.maxRow &&
                minCol === liveTable.range.minCol &&
                maxCol === liveTable.range.maxCol;
              const nextColumns: Record<number, string[]> = {};
              for (const [cStr, vals] of Object.entries(autoFilter.columns)) {
                const c = Number(cStr);
                nextColumns[c >= newCol ? c + 1 : c] = vals;
              }
              autoFilter = {
                range: {
                  minRow,
                  maxRow,
                  minCol: newCol <= minCol ? minCol + 1 : minCol,
                  maxCol: matchesTable || newCol <= maxCol ? maxCol + 1 : maxCol,
                },
                columns: nextColumns,
              };
            }
            tables = tables.map((t) => {
              if (t.id === tableId) {
                return { ...t, range: { ...t.range, maxCol: newCol } };
              }
              return {
                ...t,
                range: {
                  ...t.range,
                  minCol: newCol <= t.range.minCol ? t.range.minCol + 1 : t.range.minCol,
                  maxCol: newCol <= t.range.maxCol ? t.range.maxCol + 1 : t.range.maxCol,
                },
              };
            });
            nextColCount = Math.max(s.colCount + 1, newCol + 1);
          } else {
            cells = { ...s.cells };
            colWidths = { ...s.colWidths };
            if (
              autoFilter &&
              autoFilter.range.minRow === liveTable.range.minRow &&
              autoFilter.range.maxRow === liveTable.range.maxRow &&
              autoFilter.range.minCol === liveTable.range.minCol &&
              autoFilter.range.maxCol === liveTable.range.maxCol
            ) {
              autoFilter = {
                ...autoFilter,
                range: { ...autoFilter.range, maxCol: newCol },
              };
            }
            tables = tables.map((t) =>
              t.id === tableId ? { ...t, range: { ...t.range, maxCol: newCol } } : t,
            );
          }

          // Write new header cell
          cells[cellKey(liveTable.range.minRow, newCol)] = { raw: cleanName };

          // Optionally populate default value in existing data rows
          const bounds = getTableDataBounds(liveTable);
          if (defaultTrim && bounds.hasDataRows) {
            for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
              cells[cellKey(r, newCol)] = { raw: defaultTrim };
            }
          }

          // If totals row is active and default value looks numeric, seed a SUM formula
          if (liveTable.showTotalsRow && defaultTrim) {
            const cleanedNum = defaultTrim.replace(/[$,€£%\s]/g, '');
            if (cleanedNum !== '' && Number.isFinite(Number(cleanedNum))) {
              const updatedTable = tables.find((t) => t.id === tableId)!;
              const tempSheet: SheetData = { ...s, cells, colCount: nextColCount };
              const fields = getTableColumnFields(updatedTable, tempSheet);
              const newFieldInfo = fields.find((f) => f.col === newCol);
              if (newFieldInfo) {
                const totalFormula = buildDefaultTotalFormula(
                  updatedTable,
                  tempSheet,
                  newCol,
                  newFieldInfo.index,
                  newFieldInfo.name,
                  {},
                );
                if (totalFormula) {
                  cells[cellKey(liveTable.range.maxRow, newCol)] = { raw: totalFormula };
                }
              }
            }
          }

          const neededWidth = Math.min(
            220,
            Math.max(110, Math.max(cleanName.length, defaultTrim.length) * 9 + 32),
          );
          if ((colWidths[newCol] ?? 0) < neededWidth) {
            colWidths[newCol] = neededWidth;
          }

          return {
            ...s,
            colCount: nextColCount,
            cells,
            colWidths,
            autoFilter,
            ...(merges ? { merges } : { merges: undefined }),
            tables,
          };
        }),
      }));

      showToast(`Added field "${cleanName}" to "${target.name}"`);
    },
    [doc, showToast, updateWorkbook],
  );

  const handleJumpToTable = useCallback(
    (sheetId: string, range: NormalizedRange) => {
      if (doc && doc.workbook.activeSheetId !== sheetId) {
        updateWorkbook((wb) => ({ ...wb, activeSheetId: sheetId }));
      }
      setSelection({
        start: { row: range.minRow, col: range.minCol },
        end: { row: range.maxRow, col: range.maxCol },
      });
    },
    [doc, updateWorkbook],
  );

  const handleToggleTableFilter = useCallback(
    (table: SheetTable) => {
      if (!activeSheet) return;
      const sameRange =
        activeSheet.autoFilter &&
        activeSheet.autoFilter.range.minRow === table.range.minRow &&
        activeSheet.autoFilter.range.maxRow === table.range.maxRow &&
        activeSheet.autoFilter.range.minCol === table.range.minCol &&
        activeSheet.autoFilter.range.maxCol === table.range.maxCol;
      if (sameRange) {
        updateActiveSheet((s) => ({ ...s, autoFilter: undefined }));
        setOpenFilterMenu(null);
        showToast(`Filter turned off for "${table.name}"`);
      } else {
        const filterEndRow = table.showTotalsRow
          ? Math.max(table.range.minRow, table.range.maxRow - 1)
          : table.range.maxRow;
        updateActiveSheet((s) => ({
          ...s,
          autoFilter: {
            range: {
              minRow: table.range.minRow,
              maxRow: filterEndRow,
              minCol: table.range.minCol,
              maxCol: table.range.maxCol,
            },
            columns: {},
          },
        }));
        showToast(`Filter enabled on "${table.name}"`);
      }
    },
    [activeSheet, showToast, updateActiveSheet],
  );

  const handleCopyTableText = useCallback(
    (text: string, label: string) => {
      if (navigator.clipboard?.writeText) {
        navigator.clipboard
          .writeText(text)
          .then(() => showToast(`Copied ${label}`))
          .catch(() => showToast(`Ready: ${label}`));
      } else {
        showToast(`Ready: ${label}`);
      }
    },
    [showToast],
  );

  const handleClearAllFilters = useCallback(() => {
    updateActiveSheet((s) => {
      if (!s.autoFilter) return s;
      return {
        ...s,
        autoFilter: { ...s.autoFilter, columns: {} },
      };
    });
    setOpenFilterMenu(null);
    showToast('Filters cleared');
  }, [showToast, updateActiveSheet]);

  const handleSortFilteredRange = useCallback(
    (col: number, asc: boolean) => {
      if (!activeSheet?.autoFilter) return;
      const af = activeSheet.autoFilter;
      updateActiveSheet((s) => sortAutoFilterRange(s, evaluated, af, col, asc));
      showToast(`Sorted ${colIndexToLetter(col)} ${asc ? 'A–Z' : 'Z–A'}`);
    },
    [activeSheet, evaluated, showToast, updateActiveSheet],
  );

  // --- Charts (live floating cards on the sheet) ---
  useEffect(() => {
    setSelectedChartId(null);
  }, [activeSheet?.id]);

  const selectedChartRange = useMemo(() => {
    if (!selectedChartId || !activeSheet?.charts) return null;
    const found = activeSheet.charts.find((c) => c.id === selectedChartId);
    return found ? found.range : null;
  }, [selectedChartId, activeSheet?.charts]);

  const handleSaveChart = useCallback(
    (chart: SheetChart) => {
      let isNew = false;
      updateActiveSheet((s) => {
        const existing = s.charts ?? [];
        const idx = existing.findIndex((c) => c.id === chart.id);
        if (idx >= 0) {
          const prev = existing[idx];
          const updated: SheetChart = {
            ...chart,
            layout: chart.layout ?? prev.layout,
          };
          return {
            ...s,
            charts: existing.map((c, i) => (i === idx ? updated : c)),
          };
        }
        isNew = true;
        const layout = chart.layout ?? computeDefaultChartLayout(s, chart.range, existing);
        return {
          ...s,
          charts: [...existing, { ...chart, layout }],
        };
      });
      setSelectedChartId(chart.id);
      showToast(
        isNew
          ? `Inserted “${chart.title || 'Chart'}” on sheet`
          : `Updated “${chart.title || 'Chart'}”`,
      );
    },
    [showToast, updateActiveSheet],
  );

  const handleDeleteChart = useCallback(
    (chartId: string) => {
      updateActiveSheet((s) => {
        const next = (s.charts ?? []).filter((c) => c.id !== chartId);
        return { ...s, charts: next.length > 0 ? next : undefined };
      });
      setSelectedChartId((prev) => (prev === chartId ? null : prev));
      showToast('Chart deleted');
    },
    [showToast, updateActiveSheet],
  );

  const handleSelectChart = useCallback(
    (chartId: string | null) => {
      setSelectedChartId(chartId);
      if (!chartId) return;
      updateActiveSheet((s) => {
        const existing = s.charts ?? [];
        const target = existing.find((c) => c.id === chartId);
        if (!target) return s;
        const maxZ = getNextChartZIndex(existing) - 1;
        if ((target.layout?.zIndex ?? 0) >= maxZ && target.layout) return s;
        const baseLayout =
          target.layout ??
          computeDefaultChartLayout(
            s,
            target.range,
            existing.filter((c) => c.id !== chartId),
          );
        return {
          ...s,
          charts: existing.map((c) =>
            c.id === chartId ? { ...c, layout: { ...baseLayout, zIndex: maxZ + 1 } } : c,
          ),
        };
      }, false);
    },
    [updateActiveSheet],
  );

  const handleEditChart = useCallback((chartId: string) => {
    setSelectedChartId(chartId);
    setEditingChartId(chartId);
    setChartsOpen(true);
  }, []);

  const handleDuplicateChart = useCallback(
    (chartId: string) => {
      let clonedId: string | null = null;
      updateActiveSheet((s) => {
        const existing = s.charts ?? [];
        const source = existing.find((c) => c.id === chartId);
        if (!source) return s;
        const cloned = duplicateChart(source, s, existing);
        clonedId = cloned.id;
        return { ...s, charts: [...existing, cloned] };
      });
      if (clonedId) {
        setSelectedChartId(clonedId);
        showToast('Duplicated chart');
      }
    },
    [showToast, updateActiveSheet],
  );

  const handleCommitChartLayout = useCallback(
    (chartId: string, layout: ChartLayout) => {
      updateActiveSheet((s) => {
        const existing = s.charts ?? [];
        if (!existing.some((c) => c.id === chartId)) return s;
        return {
          ...s,
          charts: existing.map((c) => (c.id === chartId ? { ...c, layout } : c)),
        };
      });
    },
    [updateActiveSheet],
  );

  // --- Merge / Unmerge Cells ---
  const mergesRef = useRef<NormalizedRange[] | undefined>(activeSheet?.merges);
  mergesRef.current = activeSheet?.merges;

  const handleGridSelect = useCallback((range: SelectionRange) => {
    setSelectedCols([]);
    const merges = mergesRef.current;
    if (!merges || merges.length === 0) {
      setSelection(range);
      return;
    }
    const rawNorm = normalizeRange(range);
    const expanded = expandRangeForMerges(rawNorm, merges);
    if (
      expanded.minRow === rawNorm.minRow &&
      expanded.maxRow === rawNorm.maxRow &&
      expanded.minCol === rawNorm.minCol &&
      expanded.maxCol === rawNorm.maxCol
    ) {
      setSelection(range);
      return;
    }
    setSelection({
      start: { row: expanded.minRow, col: expanded.minCol },
      end: { row: expanded.maxRow, col: expanded.maxCol },
    });
  }, []);

  const handleSelectColumns = useCallback(
    (cols: number[], anchorCol: number) => {
      if (!activeSheet) return;
      const unique = Array.from(new Set(cols))
        .filter((c) => c >= 0 && c < activeSheet.colCount)
        .sort((a, b) => a - b);
      if (unique.length === 0) return;
      // Normalize single contiguous run into regular selection so Shift/drag continues smoothly
      const isContiguous = unique.every((col, idx) => idx === 0 || col === unique[idx - 1] + 1);
      if (isContiguous && unique.length === 1) {
        setSelectedCols([]);
        setSelection({
          start: { row: 0, col: unique[0] },
          end: { row: activeSheet.rowCount - 1, col: unique[0] },
        });
        return;
      }
      if (isContiguous) {
        setSelectedCols([]);
        setSelection({
          start: { row: 0, col: unique[0] },
          end: { row: activeSheet.rowCount - 1, col: unique[unique.length - 1] },
        });
        return;
      }
      setSelectedCols(unique);
      setSelection({
        start: { row: 0, col: anchorCol },
        end: { row: activeSheet.rowCount - 1, col: anchorCol },
      });
    },
    [activeSheet],
  );

  const mergeSelectionState = useMemo(() => {
    const norm = normalizeRange(selection);
    const isMulti = norm.maxRow > norm.minRow || norm.maxCol > norm.minCol;
    const overlapping = findOverlappingMerges(activeSheet?.merges, norm);
    return {
      isMergedSelection: selectedCols.length === 0 && overlapping.length > 0,
      canMergeCells: selectedCols.length === 0 && isMulti && overlapping.length === 0,
    };
  }, [activeSheet?.merges, selection, selectedCols.length]);

  const { isMergedSelection, canMergeCells } = mergeSelectionState;

  const handleToggleMerge = useCallback(() => {
    if (!activeSheet) return;
    const norm = normalizeRange(selection);
    const overlapping = findOverlappingMerges(activeSheet.merges, norm);

    if (overlapping.length > 0) {
      updateActiveSheet((s) => {
        const nextMerges = (s.merges ?? []).filter(
          (m) =>
            !overlapping.some(
              (o) =>
                o.minRow === m.minRow &&
                o.maxRow === m.maxRow &&
                o.minCol === m.minCol &&
                o.maxCol === m.maxCol,
            ),
        );
        return { ...s, merges: nextMerges.length > 0 ? nextMerges : undefined };
      });
      showToast(overlapping.length > 1 ? `Unmerged ${overlapping.length} regions` : 'Unmerged cells');
      return;
    }

    if (norm.maxRow === norm.minRow && norm.maxCol === norm.minCol) return;

    const anchorKey = cellKey(norm.minRow, norm.minCol);
    let keptValue = activeSheet.cells[anchorKey]?.raw ?? '';
    let nonEmptyCount = keptValue !== '' ? 1 : 0;
    let promoted = false;

    for (let r = norm.minRow; r <= norm.maxRow; r++) {
      for (let c = norm.minCol; c <= norm.maxCol; c++) {
        if (r === norm.minRow && c === norm.minCol) continue;
        const raw = activeSheet.cells[cellKey(r, c)]?.raw ?? '';
        if (raw !== '') {
          nonEmptyCount++;
          if (keptValue === '') {
            keptValue = raw;
            promoted = true;
          }
        }
      }
    }

    updateActiveSheet((s) => {
      const cells = { ...s.cells };
      if (promoted) {
        cells[anchorKey] = cells[anchorKey]
          ? { ...cells[anchorKey], raw: keptValue }
          : { raw: keptValue };
      }
      for (let r = norm.minRow; r <= norm.maxRow; r++) {
        for (let c = norm.minCol; c <= norm.maxCol; c++) {
          if (r === norm.minRow && c === norm.minCol) continue;
          const k = cellKey(r, c);
          if (cells[k]) {
            if (cells[k].style) {
              cells[k] = { ...cells[k], raw: '' };
            } else {
              delete cells[k];
            }
          }
        }
      }
      const nextMerges = [...(s.merges ?? []), norm];
      return { ...s, cells, merges: nextMerges };
    });

    setSelection({
      start: { row: norm.minRow, col: norm.minCol },
      end: { row: norm.maxRow, col: norm.maxCol },
    });
    showToast(nonEmptyCount > 1 ? 'Merged cells (kept first value)' : 'Merged cells');
  }, [activeSheet, selection, updateActiveSheet, showToast]);

  const applySqlRefreshFromSession = useCallback(
    (session: SqliteSession, targetSheetId: string, source: SheetSqlSource) => {
      const result = session.runQuery(source.query);
      if (result.columns.length === 0) {
        showToast('Query returned no columns to display.', 'err');
        return;
      }
      const refreshedAt = new Date().toLocaleTimeString([], {
        hour: '2-digit',
        minute: '2-digit',
      });
      const nextSource: SheetSqlSource = {
        ...source,
        lastRefreshedAt: refreshedAt,
      };

      const targetSheet = docRef.current?.workbook.sheets.find((s) => s.id === targetSheetId);
      const linkedTable = targetSheet?.tables?.find(
        (t) =>
          (source.tableId && t.id === source.tableId) ||
          (!source.tableId && source.tableName && t.name.toLowerCase() === source.tableName.toLowerCase()),
      );

      if (targetSheet && linkedTable) {
        const oldRange = linkedTable.range;
        const newMinRow = oldRange.minRow;
        const newMinCol = oldRange.minCol;
        const newMaxCol = newMinCol + result.columns.length - 1;
        const hasTotals = Boolean(linkedTable.showTotalsRow);
        const dataRowCount = result.rows.length;
        // Keep at least 1 data row slot inside the table so structure stays valid even for empty results
        const newDataMaxRow = newMinRow + Math.max(1, dataRowCount);
        const newMaxRow = hasTotals ? newDataMaxRow + 1 : newDataMaxRow;
        const newRange: NormalizedRange = {
          minRow: newMinRow,
          maxRow: newMaxRow,
          minCol: newMinCol,
          maxCol: newMaxCol,
        };
        const updatedTableSource: SheetSqlSource = {
          ...nextSource,
          tableId: linkedTable.id,
          tableName: linkedTable.name,
        };

        updateWorkbook((wb) => ({
          ...wb,
          sheets: wb.sheets.map((s) => {
            if (s.id !== targetSheetId) return s;
            const cells = { ...s.cells };
            // Clear stale cells from the previous table footprint (headers, data, and old totals row)
            for (let r = oldRange.minRow; r <= oldRange.maxRow; r++) {
              for (let c = oldRange.minCol; c <= oldRange.maxCol; c++) {
                delete cells[cellKey(r, c)];
              }
            }

            // Write fresh header row (no hardcoded bg/color so table theme applies seamlessly)
            result.columns.forEach((col, offset) => {
              cells[cellKey(newMinRow, newMinCol + offset)] = { raw: col };
            });

            // Write fresh data rows
            result.rows.forEach((rowVals, rOffset) => {
              const targetR = newMinRow + 1 + rOffset;
              rowVals.forEach((val, cOffset) => {
                if (val !== '') {
                  cells[cellKey(targetR, newMinCol + cOffset)] = { raw: val };
                }
              });
            });

            // Ensure sheet dimensions comfortably fit new rows & columns
            const nextRowCount = Math.max(s.rowCount, newMaxRow + 10);
            const nextColCount = Math.max(s.colCount, newMaxCol + 5);

            // Auto-size columns for the refreshed table (preserving wider custom widths)
            const nextColWidths = { ...s.colWidths };
            result.columns.forEach((col, offset) => {
              const cIdx = newMinCol + offset;
              let maxLen = col.length;
              const sampleLimit = Math.min(result.rows.length, 40);
              for (let r = 0; r < sampleLimit; r++) {
                maxLen = Math.max(maxLen, (result.rows[r][offset] || '').length);
              }
              const ideal = Math.min(260, Math.max(100, Math.round(maxLen * 8 + 24)));
              nextColWidths[cIdx] = Math.max(nextColWidths[cIdx] ?? 0, ideal);
            });

            const updatedTable: SheetTable = {
              ...linkedTable,
              range: newRange,
              hasHeaders: true,
              sqlSource: updatedTableSource,
            };

            // Refresh default totals formulas when the table has a Totals row enabled
            if (hasTotals) {
              const tempSheet: SheetData = {
                ...s,
                cells,
                rowCount: nextRowCount,
                colCount: nextColCount,
              };
              const fields = getTableColumnFields(updatedTable, tempSheet);
              fields.forEach((field, offset) => {
                const formula = buildDefaultTotalFormula(
                  updatedTable,
                  tempSheet,
                  field.col,
                  offset,
                  field.name,
                  {},
                );
                if (formula) cells[cellKey(newMaxRow, field.col)] = { raw: formula };
              });
            }

            // Keep autoFilter aligned if it matched the old table range
            let nextAutoFilter = s.autoFilter;
            if (nextAutoFilter) {
              const afR = nextAutoFilter.range;
              const matchesOldTable =
                afR.minRow === oldRange.minRow &&
                afR.minCol === oldRange.minCol &&
                afR.maxCol === oldRange.maxCol;
              if (matchesOldTable) {
                const keptCols: Record<number, string[]> = {};
                for (const [cStr, vals] of Object.entries(nextAutoFilter.columns)) {
                  const colNum = Number(cStr);
                  if (colNum >= newMinCol && colNum <= newMaxCol) {
                    keptCols[colNum] = vals;
                  }
                }
                nextAutoFilter = {
                  range: {
                    minRow: newMinRow,
                    maxRow: hasTotals ? Math.max(newMinRow, newMaxRow - 1) : newMaxRow,
                    minCol: newMinCol,
                    maxCol: newMaxCol,
                  },
                  columns: keptCols,
                };
              }
            }

            const syncSheetSqlSource =
              !s.sqlSource ||
              s.sqlSource.tableId === linkedTable.id ||
              (s.sqlSource.query === source.query && s.sqlSource.fileName === source.fileName);

            return {
              ...s,
              rowCount: nextRowCount,
              colCount: nextColCount,
              cells,
              colWidths: nextColWidths,
              autoFilter: nextAutoFilter,
              sqlSource: syncSheetSqlSource ? updatedTableSource : s.sqlSource,
              tables: (s.tables ?? []).map((t) =>
                t.id === linkedTable.id ? updatedTable : t,
              ),
            };
          }),
        }));

        showToast(
          `Refreshed table "${linkedTable.name}" (${result.rowCount.toLocaleString()} rows × ${result.columns.length} cols)`,
        );
        return;
      }

      // Legacy non-table SQL sheet fallback
      const rebuilt = buildSheetFromQueryResult(result, 'SQL Query', nextSource, undefined, false);
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.id === targetSheetId ? { ...rebuilt, id: s.id, name: s.name } : s,
        ),
      }));
      setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
      showToast(`Refreshed ${result.rowCount.toLocaleString()} rows from ${source.fileName}`);
    },
    [updateWorkbook, showToast],
  );

  const handleRefreshSqlSheet = useCallback(async (explicitTableId?: string) => {
    if (!activeSheet || sqlRefreshing) return;
    const activeTbl = explicitTableId
      ? activeSheet.tables?.find((t) => t.id === explicitTableId)
      : activeTable?.sqlSource
        ? activeTable
        : undefined;
    const source = activeTbl?.sqlSource ?? activeSheet.sqlSource;
    if (!source) return;
    const effectiveSource: SheetSqlSource = activeTbl
      ? { ...source, tableId: activeTbl.id, tableName: activeTbl.name }
      : source;
    const targetSheetId = activeSheet.id;

    if (effectiveSource.sourcePath) {
      setSqlRefreshing(true);
      let tempSession: SqliteSession | null = null;
      try {
        const bytes = await readWorkspaceFileBinary(backend, localRoot, effectiveSource.sourcePath);
        tempSession = await SqliteSession.open(
          bytes,
          effectiveSource.fileName,
          effectiveSource.sourcePath,
        );
        applySqlRefreshFromSession(tempSession, targetSheetId, effectiveSource);
      } catch (err) {
        showToast(
          err instanceof Error ? err.message : `Could not refresh from ${effectiveSource.fileName}`,
          'err',
        );
      } finally {
        tempSession?.close();
        setSqlRefreshing(false);
      }
      return;
    }

    const activeSession = sqliteSessionRef.current;
    if (activeSession && activeSession.fileName === effectiveSource.fileName) {
      setSqlRefreshing(true);
      try {
        applySqlRefreshFromSession(activeSession, targetSheetId, effectiveSource);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not re-run SQL query', 'err');
      } finally {
        setSqlRefreshing(false);
      }
      return;
    }

    pendingSqlRefreshRef.current = { sheetId: targetSheetId, source: effectiveSource };
    showToast(`Select ${effectiveSource.fileName} to refresh this table`);
    sqlRefreshInputRef.current?.click();
  }, [activeSheet, activeTable, sqlRefreshing, backend, localRoot, applySqlRefreshFromSession, showToast]);

  const handleSqlRefreshFilePicked = useCallback(
    async (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      const pending = pendingSqlRefreshRef.current;
      pendingSqlRefreshRef.current = null;
      if (!file || !pending) return;

      setSqlRefreshing(true);
      let tempSession: SqliteSession | null = null;
      try {
        const bytes = await file.arrayBuffer();
        tempSession = await SqliteSession.open(bytes, file.name, null);
        applySqlRefreshFromSession(tempSession, pending.sheetId, {
          ...pending.source,
          fileName: file.name,
        });
      } catch (err) {
        showToast(
          err instanceof Error ? err.message : `Could not refresh from ${file.name}`,
          'err',
        );
      } finally {
        tempSession?.close();
        setSqlRefreshing(false);
      }
    },
    [applySqlRefreshFromSession, showToast],
  );

  const historyRef = useRef(history);
  historyRef.current = history;
  const futureRef = useRef(future);
  futureRef.current = future;
  const docRef = useRef(doc);
  docRef.current = doc;

  const handleUndo = useCallback(() => {
    const h = historyRef.current;
    const curDoc = docRef.current;
    if (h.length === 0 || !curDoc) return;
    const prevWb = h[h.length - 1];
    setHistory(h.slice(0, -1));
    setFuture((f) => [curDoc.workbook, ...f.slice(0, MAX_HISTORY - 1)]);
    setDoc((cur) => (cur ? { ...cur, workbook: prevWb, isDirty: true } : cur));
  }, []);

  const handleRedo = useCallback(() => {
    const f = futureRef.current;
    const curDoc = docRef.current;
    if (f.length === 0 || !curDoc) return;
    const nextWb = f[0];
    setFuture(f.slice(1));
    setHistory((h) => [...h.slice(-MAX_HISTORY + 1), curDoc.workbook]);
    setDoc((cur) => (cur ? { ...cur, workbook: nextWb, isDirty: true } : cur));
  }, []);

  // --- Cell Editing & Formula Reference Pointing ---
  const clearFormulaPickState = useCallback(() => {
    formulaPickedSpanRef.current = null;
  }, []);

  const scheduleCaret = useCallback((pos: number, target: 'cell' | 'bar') => {
    pendingCaretSeqRef.current += 1;
    formulaCaretRef.current = { start: pos, end: pos };
    setFormulaCaretPos(pos);
    if (target === 'bar' && formulaBarRef.current) {
      window.requestAnimationFrame(() => {
        if (formulaBarRef.current) {
          formulaBarRef.current.focus();
          formulaBarRef.current.setSelectionRange(pos, pos);
        }
      });
    } else {
      setPendingCaret({ pos, seq: pendingCaretSeqRef.current, target });
    }
  }, []);

  const applyFormulaReference = useCallback(
    (addr: CellAddress, mode: 'down' | 'drag' | 'shift') => {
      const target = activeEditorRef.current;
      const currentValue = editValueRef.current;
      if (!currentValue.startsWith('=')) return;

      const prevSpan = formulaPickedSpanRef.current;
      const caretStart = Math.min(
        currentValue.length,
        Math.max(0, formulaCaretRef.current.start ?? currentValue.length),
      );
      const caretEnd = Math.min(
        currentValue.length,
        Math.max(caretStart, formulaCaretRef.current.end ?? caretStart),
      );

      // Extend active reference into a range while dragging or Shift+clicking
      if ((mode === 'drag' || mode === 'shift') && prevSpan) {
        const refText = formatRangeLabel({ start: prevSpan.anchor, end: addr });
        const next =
          currentValue.slice(0, prevSpan.start) +
          refText +
          currentValue.slice(prevSpan.end);
        const nextEnd = prevSpan.start + refText.length;
        formulaPickedSpanRef.current = {
          start: prevSpan.start,
          end: nextEnd,
          anchor: prevSpan.anchor,
        };
        editValueRef.current = next;
        setEditValue(next);
        scheduleCaret(nextEnd, target);
        return;
      }

      const refText = formatRangeLabel({ start: addr, end: addr });

      // If user just clicked a cell and clicks another without typing an operator,
      // replace the just-picked reference token in place (like Excel/Sheets).
      if (
        prevSpan &&
        caretStart === prevSpan.end &&
        caretEnd === prevSpan.end &&
        prevSpan.end <= currentValue.length
      ) {
        const next =
          currentValue.slice(0, prevSpan.start) +
          refText +
          currentValue.slice(prevSpan.end);
        const nextEnd = prevSpan.start + refText.length;
        formulaPickedSpanRef.current = {
          start: prevSpan.start,
          end: nextEnd,
          anchor: addr,
        };
        editValueRef.current = next;
        setEditValue(next);
        scheduleCaret(nextEnd, target);
        return;
      }

      // Otherwise check if cursor is right after an existing typed cell ref / range token
      // (and not a function name like SUM) — if so, replace it; else insert at cursor.
      const before = currentValue.slice(0, caretStart);
      const trailingRefMatch = before.match(
        /(?<![A-Za-z0-9_])(\$?[A-Za-z]{1,3}\$?\d{1,6}(?::\$?[A-Za-z]{1,3}\$?\d{1,6})?)$/,
      );

      let replaceStart = caretStart;
      const replaceEnd = caretEnd;
      if (trailingRefMatch && caretStart === caretEnd) {
        const parts = trailingRefMatch[1].split(':');
        if (parts.every((p) => parseCellRef(p) !== null)) {
          replaceStart = caretStart - trailingRefMatch[1].length;
        }
      }

      const next =
        currentValue.slice(0, replaceStart) +
        refText +
        currentValue.slice(replaceEnd);
      const nextEnd = replaceStart + refText.length;
      formulaPickedSpanRef.current = {
        start: replaceStart,
        end: nextEnd,
        anchor: addr,
      };
      editValueRef.current = next;
      setEditValue(next);
      scheduleCaret(nextEnd, target);
    },
    [scheduleCaret],
  );

  const startEdit = useCallback(
    (addr: CellAddress, initialValue?: string) => {
      if (!activeSheet) return;
      const k = cellKey(addr.row, addr.col);
      const nextVal = initialValue !== undefined ? initialValue : activeSheet.cells[k]?.raw ?? '';
      clearFormulaPickState();
      activeEditorRef.current = 'cell';
      formulaCaretRef.current = { start: nextVal.length, end: nextVal.length };
      setFormulaCaretPos(nextVal.length);
      setSelection({ start: addr, end: addr });
      setEditingCell(addr);
      setEditValue(nextVal);
    },
    [activeSheet, clearFormulaPickState],
  );

  const helperAnalysis = useMemo(() => {
    if (!editingCell || !editValue.startsWith('=')) {
      return { autocomplete: null, signature: null };
    }
    return analyzeFormulaAtCaret(editValue, formulaCaretPos, workbookTableHints);
  }, [editingCell, editValue, formulaCaretPos, workbookTableHints]);

  useEffect(() => {
    setHelperActiveIndex(0);
  }, [
    helperAnalysis.autocomplete?.mode,
    helperAnalysis.autocomplete?.tableContextName,
    helperAnalysis.autocomplete?.prefix,
    helperAnalysis.autocomplete?.items.length,
  ]);

  const isFormulaHelperVisible =
    formulaHelperOpen &&
    !showFnMenu &&
    editingCell !== null &&
    editValue.startsWith('=') &&
    (helperAnalysis.autocomplete !== null || helperAnalysis.signature !== null);

  const handleAcceptFormulaSuggestion = useCallback(
    (item: FormulaAutocompleteItem) => {
      const ac = helperAnalysis.autocomplete;
      const cur = editValueRef.current;
      const start = ac ? ac.replaceStart : cur.length;
      const end = ac ? ac.replaceEnd : cur.length;
      const insertion =
        item.kind === 'function' ? `${item.fn.name}(` : item.insertText;
      const nextValue = cur.slice(0, start) + insertion + cur.slice(end);
      const nextCaret = start + insertion.length;
      clearFormulaPickState();
      setEditValue(nextValue);
      setFormulaHelperOpen(true);
      scheduleCaret(nextCaret, activeEditorRef.current);
    },
    [helperAnalysis.autocomplete, clearFormulaPickState, scheduleCaret],
  );

  const handleFormulaEditorKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLInputElement>): boolean => {
      if (!isFormulaHelperVisible) return false;
      const items = helperAnalysis.autocomplete?.items ?? [];
      if (items.length > 0) {
        if (e.key === 'ArrowDown') {
          e.preventDefault();
          setHelperActiveIndex((i) => (i + 1) % items.length);
          return true;
        }
        if (e.key === 'ArrowUp') {
          e.preventDefault();
          setHelperActiveIndex((i) => (i - 1 + items.length) % items.length);
          return true;
        }
        if (e.key === 'Tab') {
          e.preventDefault();
          handleAcceptFormulaSuggestion(items[Math.min(helperActiveIndex, items.length - 1)]);
          return true;
        }
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        setFormulaHelperOpen(false);
        return true;
      }
      return false;
    },
    [
      isFormulaHelperVisible,
      helperAnalysis.autocomplete,
      helperActiveIndex,
      handleAcceptFormulaSuggestion,
    ],
  );

  const commitEdit = useCallback(
    (move: 'down' | 'up' | 'right' | 'left' | 'stay' = 'down') => {
      if (!editingCell || !activeSheet) return;
      const k = cellKey(editingCell.row, editingCell.col);
      const existing = activeSheet.cells[k];
      if ((existing?.raw ?? '') !== editValue) {
        updateActiveSheet((sheet) => {
          const cells = { ...sheet.cells };
          const updated = buildCellData(editValue, existing?.style);
          if (updated) cells[k] = updated;
          else delete cells[k];
          return { ...sheet, cells };
        });
      }
      const { row, col } = editingCell;
      clearFormulaPickState();
      setEditingCell(null);
      if (move !== 'stay') {
        const nextRow =
          move === 'down'
            ? Math.min(activeSheet.rowCount - 1, row + 1)
            : move === 'up'
              ? Math.max(0, row - 1)
              : row;
        const nextCol =
          move === 'right'
            ? Math.min(activeSheet.colCount - 1, col + 1)
            : move === 'left'
              ? Math.max(0, col - 1)
              : col;
        setSelection({ start: { row: nextRow, col: nextCol }, end: { row: nextRow, col: nextCol } });
      }
    },
    [editingCell, activeSheet, editValue, updateActiveSheet, clearFormulaPickState],
  );

  const cancelEdit = useCallback(() => {
    clearFormulaPickState();
    setEditingCell(null);
  }, [clearFormulaPickState]);

  // --- Formatting Actions ---
  const getTargetRanges = useCallback((): NormalizedRange[] => {
    if (!activeSheet) return [];
    if (selectedCols.length > 0) {
      const sorted = Array.from(new Set(selectedCols))
        .filter((c) => c >= 0 && c < activeSheet.colCount)
        .sort((a, b) => a - b);
      const runs: NormalizedRange[] = [];
      for (const col of sorted) {
        const last = runs[runs.length - 1];
        if (last && col === last.maxCol + 1) {
          last.maxCol = col;
        } else {
          runs.push({
            minRow: 0,
            maxRow: activeSheet.rowCount - 1,
            minCol: col,
            maxCol: col,
          });
        }
      }
      return runs;
    }
    return [normalizeRange(selection)];
  }, [activeSheet, selection, selectedCols]);

  const applyStyleToSelection = useCallback(
    (updater: (prev: CellStyle | undefined) => CellStyle | undefined) => {
      if (!activeSheet) return;
      const targets = getTargetRanges();
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        for (const n of targets) {
          for (let r = n.minRow; r <= n.maxRow; r++) {
            for (let c = n.minCol; c <= n.maxCol; c++) {
              const k = cellKey(r, c);
              const cur = cells[k];
              const nextStyle = updater(cur?.style);
              const nextCell = buildCellData(cur?.raw ?? '', nextStyle);
              if (nextCell) cells[k] = nextCell;
              else delete cells[k];
            }
          }
        }
        return { ...sheet, cells };
      });
    },
    [activeSheet, getTargetRanges, updateActiveSheet],
  );

  const handleToggleStyle = (key: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap') => {
    const turnOn = !activeStyle[key];
    applyStyleToSelection((prev) => ({ ...(prev || {}), [key]: turnOn || undefined }));
  };

  const handleSetAlign = (align: HorizontalAlign) => {
    applyStyleToSelection((prev) => ({ ...(prev || {}), align }));
  };

  const handleSetColor = (color: string | undefined) => {
    applyStyleToSelection((prev) => ({ ...(prev || {}), color }));
  };

  const handleSetBg = (bg: string | undefined) => {
    applyStyleToSelection((prev) => ({ ...(prev || {}), bg }));
  };

  const handleSetNumFormat = (numFormat: NumberFormatType) => {
    applyStyleToSelection((prev) => ({ ...(prev || {}), numFormat }));
  };

  const handleAdjustDecimals = (delta: number) => {
    const cur = activeStyle.decimals ?? (activeStyle.numFormat === 'percent' ? 1 : 2);
    const next = Math.max(0, Math.min(8, cur + delta));
    applyStyleToSelection((prev) => ({ ...(prev || {}), decimals: next }));
  };

  const handleSetBorders = (preset: BorderPreset) => {
    if (!activeSheet) return;
    const targets = getTargetRanges();
    const thin = '#64748B';
    const thick = '#0F172A';
    updateActiveSheet((sheet) => {
      const cells = { ...sheet.cells };
      for (const n of targets) {
        for (let r = n.minRow; r <= n.maxRow; r++) {
          for (let c = n.minCol; c <= n.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = cells[k];
            let borders: CellBorders | undefined;
            if (preset === 'none') borders = undefined;
            else if (preset === 'all') borders = { top: thin, right: thin, bottom: thin, left: thin };
            else if (preset === 'outer') {
              borders = {
                ...(cur?.style?.borders || {}),
                ...(r === n.minRow ? { top: thin } : {}),
                ...(r === n.maxRow ? { bottom: thin } : {}),
                ...(c === n.minCol ? { left: thin } : {}),
                ...(c === n.maxCol ? { right: thin } : {}),
              };
            } else if (preset === 'bottom') {
              borders = { ...(cur?.style?.borders || {}), bottom: thin };
            } else if (preset === 'thick-bottom') {
              borders = { ...(cur?.style?.borders || {}), bottom: thick };
            } else if (preset === 'top-bottom') {
              borders = { ...(cur?.style?.borders || {}), top: thin, bottom: thin };
            }
            const nextStyle: CellStyle = { ...(cur?.style || {}), borders };
            const nextCell = buildCellData(cur?.raw ?? '', nextStyle);
            if (nextCell) cells[k] = nextCell;
            else delete cells[k];
          }
        }
      }
      return { ...sheet, cells };
    });
  };

  const handleClearFormat = () => {
    applyStyleToSelection(() => undefined);
  };

  // --- Clear, Copy, Cut, Paste ---
  const clearSelectedCells = useCallback(() => {
    if (!activeSheet) return;
    const targets = getTargetRanges();
    updateActiveSheet((sheet) => {
      const cells = { ...sheet.cells };
      for (const n of targets) {
        for (let r = n.minRow; r <= n.maxRow; r++) {
          for (let c = n.minCol; c <= n.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = cells[k];
            if (!cur) continue;
            if (cur.style) cells[k] = { raw: '', style: cur.style };
            else delete cells[k];
          }
        }
      }
      return { ...sheet, cells };
    });
  }, [activeSheet, getTargetRanges, updateActiveSheet]);

  const internalClipboardRef = useRef<string | null>(null);

  const copySelectionToClipboard = useCallback(
    async (isCut = false) => {
      if (!activeSheet) return;
      const n = normalizeRange(selection);
      const lines: string[] = [];
      for (let r = n.minRow; r <= n.maxRow; r++) {
        const vals: string[] = [];
        for (let c = n.minCol; c <= n.maxCol; c++) {
          vals.push(activeSheet.cells[cellKey(r, c)]?.raw ?? '');
        }
        lines.push(vals.join('\t'));
      }
      const text = lines.join('\n');
      internalClipboardRef.current = text;
      try {
        await navigator.clipboard.writeText(text);
      } catch {
        // Internal clipboard still holds the copied/cut content
      }
      if (isCut) {
        clearSelectedCells();
        showToast('Cut to clipboard');
      } else {
        showToast('Copied to clipboard');
      }
    },
    [activeSheet, selection, clearSelectedCells, showToast],
  );

  const pasteTextAtSelection = useCallback(
    (text: string) => {
      if (!activeSheet || !text) return;
      const rows = parseDelimited(text, text.includes('\t') ? '\t' : ',');
      const startR = selection.start.row;
      const startC = selection.start.col;
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        rows.forEach((rVals, ri) => {
          rVals.forEach((val, ci) => {
            const k = cellKey(startR + ri, startC + ci);
            cells[k] = val === '' ? { raw: '' } : { raw: val, ...(cells[k]?.style ? { style: cells[k].style } : {}) };
          });
        });
        return {
          ...sheet,
          rowCount: Math.max(sheet.rowCount, startR + rows.length + 5),
          colCount: Math.max(sheet.colCount, startC + (rows[0]?.length || 1) + 2),
          cells,
        };
      });
    },
    [activeSheet, selection.start.row, selection.start.col, updateActiveSheet],
  );

  const pasteFromClipboard = useCallback(async () => {
    if (!activeSheet) return;
    let text = '';
    try {
      if (navigator.clipboard?.readText) {
        text = await navigator.clipboard.readText();
      }
    } catch {
      // Fall back to internal clipboard when browser blocks clipboard read
    }
    if (!text && internalClipboardRef.current) {
      text = internalClipboardRef.current;
    }
    if (!text) {
      showToast('Clipboard is empty');
      return;
    }
    pasteTextAtSelection(text);
    showToast('Pasted');
  }, [activeSheet, pasteTextAtSelection, showToast]);

  const insertAtFormulaCaret = useCallback(
    (token: string) => {
      if (!editingCell) return;
      const cur = editValue;
      const start = Math.max(0, Math.min(cur.length, formulaCaretRef.current.start ?? cur.length));
      const end = Math.max(start, Math.min(cur.length, formulaCaretRef.current.end ?? start));
      const next = cur.slice(0, start) + token + cur.slice(end);
      const nextPos = start + token.length;
      clearFormulaPickState();
      setEditValue(next);
      setFormulaCaretPos(nextPos);
      scheduleCaret(nextPos, activeEditorRef.current);
    },
    [editingCell, editValue, clearFormulaPickState, scheduleCaret],
  );

  // --- Fill Handle Autofill ---
  const handleFillRange = useCallback(
    (src: NormalizedRange, target: NormalizedRange) => {
      if (!activeSheet) return;
      if (
        src.minRow === target.minRow &&
        src.maxRow === target.maxRow &&
        src.minCol === target.minCol &&
        src.maxCol === target.maxCol
      ) {
        return;
      }
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        const srcH = src.maxRow - src.minRow + 1;
        const srcW = src.maxCol - src.minCol + 1;

        for (let r = target.minRow; r <= target.maxRow; r++) {
          for (let c = target.minCol; c <= target.maxCol; c++) {
            if (r >= src.minRow && r <= src.maxRow && c >= src.minCol && c <= src.maxCol) continue;
            const offsetR = ((r - src.minRow) % srcH + srcH) % srcH;
            const offsetC = ((c - src.minCol) % srcW + srcW) % srcW;
            const sr = src.minRow + offsetR;
            const sc = src.minCol + offsetC;
            const srcCell = sheet.cells[cellKey(sr, sc)];
            if (!srcCell) continue;
            const raw = srcCell.raw.startsWith('=')
              ? shiftFormula(srcCell.raw, r - sr, c - sc)
              : srcCell.raw;
            cells[cellKey(r, c)] = {
              raw,
              ...(srcCell.style ? { style: { ...srcCell.style } } : {}),
            };
          }
        }
        return { ...sheet, cells };
      });
      setSelection({
        start: { row: target.minRow, col: target.minCol },
        end: { row: target.maxRow, col: target.maxCol },
      });
    },
    [activeSheet, updateActiveSheet],
  );

  // --- Row/Column Insert, Delete, Resize, Sort, Freeze ---
  const handleResizeCol = useCallback(
    (col: number, width: number) => {
      updateActiveSheet((sheet) => ({
        ...sheet,
        colWidths: { ...sheet.colWidths, [col]: width },
      }), false);
    },
    [updateActiveSheet],
  );

  const handleInsertRow = () => {
    const insertAt = selection.start.row;
    updateActiveSheet((sheet) => {
      const cells: Record<string, CellData> = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const ref = parseCellRef(k);
        if (!ref) continue;
        const nr = ref.row >= insertAt ? ref.row + 1 : ref.row;
        cells[cellKey(nr, ref.col)] = v;
      }
      const rowHeights: Record<number, number> = {};
      for (const [rStr, h] of Object.entries(sheet.rowHeights)) {
        const r = Number(rStr);
        rowHeights[r >= insertAt ? r + 1 : r] = h;
      }
      let autoFilter = sheet.autoFilter;
      if (autoFilter) {
        const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
        autoFilter = {
          ...autoFilter,
          range: {
            minRow: insertAt <= minRow ? minRow + 1 : minRow,
            maxRow: insertAt <= maxRow ? maxRow + 1 : maxRow,
            minCol,
            maxCol,
          },
        };
      }
      const merges = shiftMergesOnInsertRow(sheet.merges, insertAt);
      const tables = shiftTablesOnInsertRow(sheet.tables, insertAt);
      return {
        ...sheet,
        rowCount: sheet.rowCount + 1,
        cells,
        rowHeights,
        autoFilter,
        ...(merges ? { merges } : { merges: undefined }),
        ...(tables ? { tables } : { tables: undefined }),
      };
    });
  };

  const handleDeleteRow = () => {
    const delAt = selection.start.row;
    updateActiveSheet((sheet) => {
      const cells: Record<string, CellData> = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const ref = parseCellRef(k);
        if (!ref || ref.row === delAt) continue;
        const nr = ref.row > delAt ? ref.row - 1 : ref.row;
        cells[cellKey(nr, ref.col)] = v;
      }
      const rowHeights: Record<number, number> = {};
      for (const [rStr, h] of Object.entries(sheet.rowHeights)) {
        const r = Number(rStr);
        if (r === delAt) continue;
        rowHeights[r > delAt ? r - 1 : r] = h;
      }
      let autoFilter = sheet.autoFilter;
      if (autoFilter) {
        const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
        if (delAt === minRow) {
          autoFilter = undefined;
        } else {
          const nextMin = delAt < minRow ? minRow - 1 : minRow;
          const nextMax = delAt <= maxRow ? maxRow - 1 : maxRow;
          autoFilter =
            nextMax > nextMin
              ? { ...autoFilter, range: { minRow: nextMin, maxRow: nextMax, minCol, maxCol } }
              : undefined;
        }
      }
      const merges = shiftMergesOnDeleteRow(sheet.merges, delAt);
      const tables = shiftTablesOnDeleteRow(sheet.tables, delAt);
      return {
        ...sheet,
        rowCount: Math.max(10, sheet.rowCount - 1),
        cells,
        rowHeights,
        autoFilter,
        ...(merges ? { merges } : { merges: undefined }),
        ...(tables ? { tables } : { tables: undefined }),
      };
    });
  };

  const handleInsertCol = () => {
    const insertAt = selection.start.col;
    updateActiveSheet((sheet) => {
      const cells: Record<string, CellData> = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const ref = parseCellRef(k);
        if (!ref) continue;
        const nc = ref.col >= insertAt ? ref.col + 1 : ref.col;
        cells[cellKey(ref.row, nc)] = v;
      }
      const colWidths: Record<number, number> = {};
      for (const [cStr, w] of Object.entries(sheet.colWidths)) {
        const c = Number(cStr);
        colWidths[c >= insertAt ? c + 1 : c] = w;
      }
      let autoFilter = sheet.autoFilter;
      if (autoFilter) {
        const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
        const nextColumns: Record<number, string[]> = {};
        for (const [cStr, vals] of Object.entries(autoFilter.columns)) {
          const c = Number(cStr);
          nextColumns[c >= insertAt ? c + 1 : c] = vals;
        }
        autoFilter = {
          range: {
            minRow,
            maxRow,
            minCol: insertAt <= minCol ? minCol + 1 : minCol,
            maxCol: insertAt <= maxCol ? maxCol + 1 : maxCol,
          },
          columns: nextColumns,
        };
      }
      const merges = shiftMergesOnInsertCol(sheet.merges, insertAt);
      const tables = shiftTablesOnInsertCol(sheet.tables, insertAt);
      return {
        ...sheet,
        colCount: sheet.colCount + 1,
        cells,
        colWidths,
        autoFilter,
        ...(merges ? { merges } : { merges: undefined }),
        ...(tables ? { tables } : { tables: undefined }),
      };
    });
  };

  const handleDeleteCol = () => {
    const delAt = selection.start.col;
    updateActiveSheet((sheet) => {
      const cells: Record<string, CellData> = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const ref = parseCellRef(k);
        if (!ref || ref.col === delAt) continue;
        const nc = ref.col > delAt ? ref.col - 1 : ref.col;
        cells[cellKey(ref.row, nc)] = v;
      }
      const colWidths: Record<number, number> = {};
      for (const [cStr, w] of Object.entries(sheet.colWidths)) {
        const c = Number(cStr);
        if (c === delAt) continue;
        colWidths[c > delAt ? c - 1 : c] = w;
      }
      let autoFilter = sheet.autoFilter;
      if (autoFilter) {
        const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
        const nextMin = delAt < minCol ? minCol - 1 : minCol;
        const nextMax = delAt <= maxCol ? maxCol - 1 : maxCol;
        if (nextMax < nextMin) {
          autoFilter = undefined;
        } else {
          const nextColumns: Record<number, string[]> = {};
          for (const [cStr, vals] of Object.entries(autoFilter.columns)) {
            const c = Number(cStr);
            if (c === delAt) continue;
            nextColumns[c > delAt ? c - 1 : c] = vals;
          }
          autoFilter = {
            range: { minRow, maxRow, minCol: nextMin, maxCol: nextMax },
            columns: nextColumns,
          };
        }
      }
      const merges = shiftMergesOnDeleteCol(sheet.merges, delAt);
      const tables = shiftTablesOnDeleteCol(sheet.tables, delAt);
      return {
        ...sheet,
        colCount: Math.max(5, sheet.colCount - 1),
        cells,
        colWidths,
        autoFilter,
        ...(merges ? { merges } : { merges: undefined }),
        ...(tables ? { tables } : { tables: undefined }),
      };
    });
  };

  const handleSortCol = (asc: boolean) => {
    if (!activeSheet) return;
    const sortCol = selection.start.col;
    const startRow = activeSheet.frozenRows > 0 ? activeSheet.frozenRows : 0;

    updateActiveSheet((sheet) => {
      let maxRow = startRow - 1;
      for (const k of Object.keys(sheet.cells)) {
        const ref = parseCellRef(k);
        if (ref && ref.row >= startRow && sheet.cells[k]?.raw !== '') {
          maxRow = Math.max(maxRow, ref.row);
        }
      }
      if (maxRow <= startRow) return sheet;

      const rowIndices: number[] = [];
      for (let r = startRow; r <= maxRow; r++) rowIndices.push(r);

      const snapshot = rowIndices.map((r) => {
        const rowMap: Record<number, CellData> = {};
        for (let c = 0; c < sheet.colCount; c++) {
          const d = sheet.cells[cellKey(r, c)];
          if (d) rowMap[c] = d;
        }
        return { origRow: r, val: evaluated[cellKey(r, sortCol)] ?? null, rowMap };
      });

      snapshot.sort((a, b) => {
        const av = a.val;
        const bv = b.val;
        const aBlank = av === null || av === '';
        const bBlank = bv === null || bv === '';
        if (aBlank && bBlank) return 0;
        if (aBlank) return 1;
        if (bBlank) return -1;
        const aErr = isErrorValue(av);
        const bErr = isErrorValue(bv);
        if (aErr && bErr) return av.error.localeCompare(bv.error);
        if (aErr) return 1;
        if (bErr) return -1;
        if (typeof av === 'number' && typeof bv === 'number') return asc ? av - bv : bv - av;
        const cmp = String(av).localeCompare(String(bv), undefined, { numeric: true, sensitivity: 'base' });
        return asc ? cmp : -cmp;
      });

      const nextCells: Record<string, CellData> = {};
      for (const [k, v] of Object.entries(sheet.cells)) {
        const ref = parseCellRef(k);
        if (ref && (ref.row < startRow || ref.row > maxRow)) {
          nextCells[k] = v;
        }
      }
      snapshot.forEach((item, idx) => {
        const targetRow = startRow + idx;
        for (const [colStr, data] of Object.entries(item.rowMap)) {
          nextCells[cellKey(targetRow, Number(colStr))] = data;
        }
      });

      return { ...sheet, cells: nextCells };
    });
    showToast(`Sorted column ${colIndexToLetter(sortCol)} ${asc ? 'A–Z' : 'Z–A'}`);
  };

  // --- Find & Replace ---
  const handleFindNext = (query: string): boolean => {
    if (!activeSheet || !query) return false;
    const q = query.toLowerCase();
    const curIndex = selection.start.row * activeSheet.colCount + selection.start.col;
    let firstMatch: CellAddress | null = null;

    for (let r = 0; r < activeSheet.rowCount; r++) {
      for (let c = 0; c < activeSheet.colCount; c++) {
        const k = cellKey(r, c);
        const raw = activeSheet.cells[k]?.raw ?? '';
        const disp = formatDisplayValue(evaluated[k] ?? null, activeSheet.cells[k]?.style);
        if (raw.toLowerCase().includes(q) || disp.toLowerCase().includes(q)) {
          if (!firstMatch) firstMatch = { row: r, col: c };
          if (r * activeSheet.colCount + c > curIndex) {
            setSelection({ start: { row: r, col: c }, end: { row: r, col: c } });
            return true;
          }
        }
      }
    }
    if (firstMatch) {
      setSelection({ start: firstMatch, end: firstMatch });
      return true;
    }
    return false;
  };

  const handleReplaceAll = (query: string, replacement: string): number => {
    if (!activeSheet || !query) return 0;
    let count = 0;
    const re = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    updateActiveSheet((sheet) => {
      const cells = { ...sheet.cells };
      for (const [k, cell] of Object.entries(cells)) {
        if (cell.raw.toLowerCase().includes(query.toLowerCase())) {
          cells[k] = { ...cell, raw: cell.raw.replace(re, replacement) };
          count++;
        }
      }
      return { ...sheet, cells };
    });
    return count;
  };

  // --- Global Keyboard Shortcuts (single mounted listener via ref to avoid churn) ---
  const keyDownHandlerRef = useRef<(e: KeyboardEvent) => void>(() => {});
  const pasteHandlerRef = useRef<(e: ClipboardEvent) => void>(() => {});
  {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest?.('[data-split-pane="true"]')) return;
      const inInput =
        target &&
        (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT');

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        if (e.shiftKey) openSaveAsModal();
        else void saveDocument();
        return;
      }

      if (functionDocsState.open || chartsOpen || tableModalState.open) return;

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setModal({ type: 'find-replace' });
        return;
      }

      if ((e.metaKey || e.ctrlKey) && (e.key === '/' || e.code === 'Slash') && !e.altKey) {
        e.preventDefault();
        setShortcutsOpen((prev) => !prev);
        return;
      }

      if (inInput || modal.type !== 'none' || shortcutsOpen || openFilterMenu || editingCell) return;
      if (!activeSheet) return;

      if (e.key === 'Escape' && selectedChartId) {
        e.preventDefault();
        setSelectedChartId(null);
        return;
      }

      const mod = e.metaKey || e.ctrlKey;
      const keyLower = e.key.toLowerCase();

      if (mod && keyLower === 'z') {
        e.preventDefault();
        if (e.shiftKey) handleRedo();
        else handleUndo();
        return;
      }
      if (mod && keyLower === 'y') {
        e.preventDefault();
        handleRedo();
        return;
      }
      if (mod && keyLower === 'b' && !e.shiftKey) {
        e.preventDefault();
        handleToggleStyle('bold');
        return;
      }
      if (mod && keyLower === 'i' && !e.shiftKey) {
        e.preventDefault();
        handleToggleStyle('italic');
        return;
      }
      if (mod && keyLower === 'u' && !e.shiftKey) {
        e.preventDefault();
        handleToggleStyle('underline');
        return;
      }
      if (mod && keyLower === 'c' && !e.shiftKey) {
        e.preventDefault();
        void copySelectionToClipboard(false);
        return;
      }
      if (mod && keyLower === 'x' && !e.shiftKey) {
        e.preventDefault();
        void copySelectionToClipboard(true);
        return;
      }

      // Smart Select All (Ctrl/Cmd + A): first press selects data region, second selects entire sheet
      if (mod && keyLower === 'a' && !e.shiftKey) {
        e.preventDefault();
        const curNorm = normalizeRange(selection);
        const fullSheet: NormalizedRange = {
          minRow: 0,
          maxRow: activeSheet.rowCount - 1,
          minCol: 0,
          maxCol: activeSheet.colCount - 1,
        };
        const region = findCurrentRegion(activeSheet, evaluated, selection.start.row, selection.start.col);
        const sameAsCur =
          region.minRow === curNorm.minRow &&
          region.maxRow === curNorm.maxRow &&
          region.minCol === curNorm.minCol &&
          region.maxCol === curNorm.maxCol;
        const targetRange = sameAsCur ? fullSheet : region;
        setSelection({
          start: { row: targetRange.minRow, col: targetRange.minCol },
          end: { row: targetRange.maxRow, col: targetRange.maxCol },
        });
        return;
      }

      // Select entire column(s) with Ctrl + Space (avoid Cmd+Space on macOS)
      if (e.ctrlKey && !e.metaKey && !e.altKey && (e.code === 'Space' || e.key === ' ')) {
        e.preventDefault();
        const n = normalizeRange(selection);
        setSelection({
          start: { row: 0, col: n.minCol },
          end: { row: activeSheet.rowCount - 1, col: n.maxCol },
        });
        return;
      }

      // Select entire row(s) with Shift + Space
      if (e.shiftKey && !mod && !e.altKey && (e.code === 'Space' || e.key === ' ')) {
        e.preventDefault();
        const n = normalizeRange(selection);
        setSelection({
          start: { row: n.minRow, col: 0 },
          end: { row: n.maxRow, col: activeSheet.colCount - 1 },
        });
        return;
      }

      // Fill Down (Ctrl/Cmd + D)
      if (mod && keyLower === 'd' && !e.shiftKey) {
        e.preventDefault();
        const selNorm = normalizeRange(selection);
        if (selNorm.maxRow > selNorm.minRow) {
          handleFillRange(
            {
              minRow: selNorm.minRow,
              maxRow: selNorm.minRow,
              minCol: selNorm.minCol,
              maxCol: selNorm.maxCol,
            },
            selNorm,
          );
          showToast('Filled down');
        } else if (selNorm.minRow > 0) {
          handleFillRange(
            {
              minRow: selNorm.minRow - 1,
              maxRow: selNorm.minRow - 1,
              minCol: selNorm.minCol,
              maxCol: selNorm.maxCol,
            },
            {
              minRow: selNorm.minRow - 1,
              maxRow: selNorm.minRow,
              minCol: selNorm.minCol,
              maxCol: selNorm.maxCol,
            },
          );
          setSelection({
            start: { row: selNorm.minRow, col: selNorm.minCol },
            end: { row: selNorm.minRow, col: selNorm.maxCol },
          });
          showToast('Filled down');
        }
        return;
      }

      // Fill Right (Ctrl/Cmd + R)
      if (mod && keyLower === 'r' && !e.shiftKey) {
        e.preventDefault();
        const selNorm = normalizeRange(selection);
        if (selNorm.maxCol > selNorm.minCol) {
          handleFillRange(
            {
              minRow: selNorm.minRow,
              maxRow: selNorm.maxRow,
              minCol: selNorm.minCol,
              maxCol: selNorm.minCol,
            },
            selNorm,
          );
          showToast('Filled right');
        } else if (selNorm.minCol > 0) {
          handleFillRange(
            {
              minRow: selNorm.minRow,
              maxRow: selNorm.maxRow,
              minCol: selNorm.minCol - 1,
              maxCol: selNorm.minCol - 1,
            },
            {
              minRow: selNorm.minRow,
              maxRow: selNorm.maxRow,
              minCol: selNorm.minCol - 1,
              maxCol: selNorm.minCol,
            },
          );
          setSelection({
            start: { row: selNorm.minRow, col: selNorm.minCol },
            end: { row: selNorm.maxRow, col: selNorm.minCol },
          });
          showToast('Filled right');
        }
        return;
      }

      // Insert current date (Ctrl/Cmd + ;) or current time (Ctrl/Cmd + Shift + ;)
      if (mod && !e.altKey && (e.code === 'Semicolon' || e.key === ';' || e.key === ':')) {
        e.preventDefault();
        const now = new Date();
        const value = e.shiftKey
          ? `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`
          : `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
        const k = cellKey(selection.start.row, selection.start.col);
        updateActiveSheet((sheet) => ({
          ...sheet,
          cells: {
            ...sheet.cells,
            [k]: { ...(sheet.cells[k] || {}), raw: value },
          },
        }));
        return;
      }

      // Quick number format shortcuts (Ctrl/Cmd + Shift + 1 / 4 / 5)
      if (mod && e.shiftKey && !e.altKey) {
        if (e.code === 'Digit1') {
          e.preventDefault();
          handleSetNumFormat('number');
          return;
        }
        if (e.code === 'Digit4') {
          e.preventDefault();
          handleSetNumFormat('currency');
          return;
        }
        if (e.code === 'Digit5') {
          e.preventDefault();
          handleSetNumFormat('percent');
          return;
        }
      }

      // Switch tabs with Ctrl/Cmd + PageDown / PageUp
      if (mod && (e.key === 'PageDown' || e.key === 'PageUp')) {
        if (doc && doc.workbook.sheets.length > 1) {
          e.preventDefault();
          const sheets = doc.workbook.sheets;
          const idx = sheets.findIndex((s) => s.id === doc.workbook.activeSheetId);
          const nextIdx =
            e.key === 'PageDown'
              ? Math.min(sheets.length - 1, idx + 1)
              : Math.max(0, idx - 1);
          if (nextIdx !== idx) {
            updateWorkbook((wb) => ({ ...wb, activeSheetId: sheets[nextIdx].id }), false);
            setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
          }
        }
        return;
      }

      const { row, col } = selection.start;
      const moveSelection = (nr: number, nc: number, extend: boolean) => {
        setSelectedCols([]);
        const clampedR = Math.max(0, Math.min(activeSheet.rowCount - 1, nr));
        const clampedC = Math.max(0, Math.min(activeSheet.colCount - 1, nc));
        const landMerge = findMergeAt(activeSheet.merges, clampedR, clampedC);
        if (extend) {
          const expanded = expandRangeForMerges(
            normalizeRange({ start: selection.start, end: { row: clampedR, col: clampedC } }),
            activeSheet.merges,
          );
          setSelection({
            start: selection.start,
            end: {
              row: clampedR >= selection.start.row ? expanded.maxRow : expanded.minRow,
              col: clampedC >= selection.start.col ? expanded.maxCol : expanded.minCol,
            },
          });
        } else if (landMerge) {
          setSelection({
            start: { row: landMerge.minRow, col: landMerge.minCol },
            end: { row: landMerge.maxRow, col: landMerge.maxCol },
          });
        } else {
          setSelection({
            start: { row: clampedR, col: clampedC },
            end: { row: clampedR, col: clampedC },
          });
        }
      };

      const arrowDir: Record<string, [-1 | 0 | 1, -1 | 0 | 1]> = {
        ArrowDown: [1, 0],
        ArrowUp: [-1, 0],
        ArrowRight: [0, 1],
        ArrowLeft: [0, -1],
      };

      if (e.key in arrowDir && !e.altKey) {
        e.preventDefault();
        const [dRow, dCol] = arrowDir[e.key];
        const origin = e.shiftKey ? selection.end : selection.start;
        const originMerge = !e.shiftKey
          ? findMergeAt(activeSheet.merges, origin.row, origin.col)
          : undefined;
        const stepRow = originMerge
          ? dRow > 0
            ? originMerge.maxRow
            : dRow < 0
              ? originMerge.minRow
              : origin.row
          : origin.row;
        const stepCol = originMerge
          ? dCol > 0
            ? originMerge.maxCol
            : dCol < 0
              ? originMerge.minCol
              : origin.col
          : origin.col;
        if (mod) {
          const target = findDataEdge(activeSheet, evaluated, stepRow, stepCol, dRow, dCol);
          moveSelection(target.row, target.col, e.shiftKey);
        } else {
          let nextR = stepRow + dRow;
          const nextC = stepCol + dCol;
          if (dRow !== 0 && hiddenRows.size > 0) {
            while (nextR >= 0 && nextR < activeSheet.rowCount && hiddenRows.has(nextR)) {
              nextR += dRow;
            }
            if (nextR < 0 || nextR >= activeSheet.rowCount) {
              nextR = origin.row;
            }
          }
          moveSelection(nextR, nextC, e.shiftKey);
        }
      } else if (e.key === 'Tab') {
        e.preventDefault();
        const originMerge = findMergeAt(activeSheet.merges, row, col);
        const tabCol = originMerge
          ? e.shiftKey
            ? originMerge.minCol - 1
            : originMerge.maxCol + 1
          : col + (e.shiftKey ? -1 : 1);
        moveSelection(row, tabCol, false);
      } else if (e.key === 'Home') {
        e.preventDefault();
        if (mod) {
          moveSelection(0, 0, e.shiftKey);
        } else {
          moveSelection(e.shiftKey ? selection.end.row : row, 0, e.shiftKey);
        }
      } else if (e.key === 'End') {
        e.preventDefault();
        if (mod) {
          const bounds = getPopulatedBounds(activeSheet, evaluated);
          moveSelection(bounds.maxRow, bounds.maxCol, e.shiftKey);
        } else {
          const targetRow = e.shiftKey ? selection.end.row : row;
          let lastCol = -1;
          for (let c = activeSheet.colCount - 1; c >= 0; c--) {
            if (isCellPopulated(activeSheet, evaluated, targetRow, c)) {
              lastCol = c;
              break;
            }
          }
          moveSelection(
            targetRow,
            lastCol >= 0 ? lastCol : activeSheet.colCount - 1,
            e.shiftKey,
          );
        }
      } else if (e.key === 'PageDown') {
        e.preventDefault();
        const origin = e.shiftKey ? selection.end : selection.start;
        moveSelection(origin.row + 15, origin.col, e.shiftKey);
      } else if (e.key === 'PageUp') {
        e.preventDefault();
        const origin = e.shiftKey ? selection.end : selection.start;
        moveSelection(origin.row - 15, origin.col, e.shiftKey);
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault();
        startEdit(selection.start);
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        clearSelectedCells();
      } else if (e.key.length === 1 && !mod && !e.altKey) {
        e.preventDefault();
        startEdit(selection.start, e.key);
      }
    };

    const onPaste = (e: ClipboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest?.('[data-split-pane="true"]')) return;
      if (
        target &&
        (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT')
      ) {
        return;
      }
      if (!activeSheet || editingCell || modal.type !== 'none') return;
      const text = e.clipboardData?.getData('text/plain');
      if (!text) return;
      e.preventDefault();
      pasteTextAtSelection(text);
    };

    keyDownHandlerRef.current = onKeyDown;
    pasteHandlerRef.current = onPaste;
  }

  useEffect(() => {
    const handleKey = (e: KeyboardEvent) => keyDownHandlerRef.current(e);
    const handlePaste = (e: ClipboardEvent) => pasteHandlerRef.current(e);
    window.addEventListener('keydown', handleKey);
    window.addEventListener('paste', handlePaste);
    return () => {
      window.removeEventListener('keydown', handleKey);
      window.removeEventListener('paste', handlePaste);
    };
  }, []);

  // Stable callbacks so React.memo(SpreadsheetGrid) avoids full re-renders on unrelated state updates
  const handleOpenFilterMenu = useCallback((col: number, rect: DOMRect) => {
    setOpenFilterMenu((prev) => (prev?.col === col ? null : { col, rect }));
  }, []);
  const handleGridEditChange = useCallback(
    (val: string) => {
      clearFormulaPickState();
      setEditValue(val);
    },
    [clearFormulaPickState],
  );
  const handleCellInputFocus = useCallback(() => {
    activeEditorRef.current = 'cell';
  }, []);
  const handleCellCaretChange = useCallback((start: number, end: number) => {
    if (activeEditorRef.current === 'cell') {
      formulaCaretRef.current = { start, end };
      setFormulaCaretPos(start);
    }
  }, []);
  const handleFormulaCellPointerDown = useCallback(
    (addr: CellAddress, shiftKey: boolean) =>
      applyFormulaReference(addr, shiftKey ? 'shift' : 'down'),
    [applyFormulaReference],
  );
  const handleFormulaCellPointerDrag = useCallback(
    (addr: CellAddress) => applyFormulaReference(addr, 'drag'),
    [applyFormulaReference],
  );
  const handleFormulaCellPointerEnd = useCallback(() => {
    // Keep picked span active so subsequent Shift+click or operator works naturally
  }, []);
  const handleExpandRows = useCallback(
    () => updateActiveSheet((s) => ({ ...s, rowCount: s.rowCount + 25 })),
    [updateActiveSheet],
  );
  const handleExpandCols = useCallback(
    () => updateActiveSheet((s) => ({ ...s, colCount: s.colCount + 5 })),
    [updateActiveSheet],
  );

  // --- File Explorer Operations ---
  const handleCreateFile = async (parentDir: string, name: string, fileType: 'workbook' | 'csv') => {
    try {
      const fullPath = await createWorkspaceSpreadsheet(backend, localRoot, parentDir, name, fileType);
      await refreshTree();
      await openFile(fullPath);
      showToast(`Created ${baseNameOf(fullPath)}`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Could not create file', 'err');
    }
  };

  const handleCreateFolder = async (parentDir: string, name: string) => {
    try {
      const path = joinPath(parentDir, name);
      await createWorkspaceFolder(backend, localRoot, path);
      await refreshTree();
      showToast(`Created folder “${name}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Could not create folder', 'err');
    }
  };

  const handleMoveEntry = async (entry: WorkspaceEntry, destDir: string) => {
    try {
      const nextPath = await moveWorkspaceEntry(backend, localRoot, entry.path, destDir);
      await refreshTree();
      if (doc) {
        if (doc.path === entry.path) {
          setDoc({ ...doc, path: nextPath, name: baseNameOf(nextPath) });
          await saveLastOpenedPath(backend, nextPath);
        } else if (doc.path.startsWith(`${entry.path}/`)) {
          const updated = `${nextPath}${doc.path.slice(entry.path.length)}`;
          setDoc({ ...doc, path: updated });
          await saveLastOpenedPath(backend, updated);
        }
      }
      if (
        splitFilePathRef.current &&
        (splitFilePathRef.current === entry.path ||
          splitFilePathRef.current.startsWith(`${entry.path}/`))
      ) {
        const updatedSplit =
          splitFilePathRef.current === entry.path
            ? nextPath
            : `${nextPath}${splitFilePathRef.current.slice(entry.path.length)}`;
        splitRenameSeqRef.current += 1;
        setSplitRenameSignal({
          from: entry.path,
          to: nextPath,
          seq: splitRenameSeqRef.current,
        });
        setSplitFilePath(updatedSplit);
      }
      showToast(`Moved “${entry.name}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Move failed', 'err');
    }
  };

  const handleDragMove = async (srcPath: string, destDir: string) => {
    if (parentDirOf(srcPath) === destDir) return;
    try {
      const nextPath = await moveWorkspaceEntry(backend, localRoot, srcPath, destDir);
      await refreshTree();
      if (doc && doc.path === srcPath) {
        setDoc({ ...doc, path: nextPath, name: baseNameOf(nextPath) });
        await saveLastOpenedPath(backend, nextPath);
      } else if (doc && doc.path.startsWith(`${srcPath}/`)) {
        const updated = `${nextPath}${doc.path.slice(srcPath.length)}`;
        setDoc({ ...doc, path: updated });
        await saveLastOpenedPath(backend, updated);
      }
      if (
        splitFilePathRef.current &&
        (splitFilePathRef.current === srcPath ||
          splitFilePathRef.current.startsWith(`${srcPath}/`))
      ) {
        const updatedSplit =
          splitFilePathRef.current === srcPath
            ? nextPath
            : `${nextPath}${splitFilePathRef.current.slice(srcPath.length)}`;
        splitRenameSeqRef.current += 1;
        setSplitRenameSignal({
          from: srcPath,
          to: nextPath,
          seq: splitRenameSeqRef.current,
        });
        setSplitFilePath(updatedSplit);
      }
      showToast(`Moved to ${destDir || 'root folder'}`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Could not move item', 'err');
    }
  };

  const handleRenameEntry = async (entry: WorkspaceEntry, newName: string) => {
    try {
      const nextPath = await moveWorkspaceEntry(backend, localRoot, entry.path, parentDirOf(entry.path), newName);
      await refreshTree();
      if (doc && doc.path === entry.path) {
        setDoc({ ...doc, path: nextPath, name: baseNameOf(nextPath) });
        await saveLastOpenedPath(backend, nextPath);
      } else if (doc && doc.path.startsWith(`${entry.path}/`)) {
        const updated = `${nextPath}${doc.path.slice(entry.path.length)}`;
        setDoc({ ...doc, path: updated });
        await saveLastOpenedPath(backend, updated);
      }
      if (
        splitFilePathRef.current &&
        (splitFilePathRef.current === entry.path ||
          splitFilePathRef.current.startsWith(`${entry.path}/`))
      ) {
        const updatedSplit =
          splitFilePathRef.current === entry.path
            ? nextPath
            : `${nextPath}${splitFilePathRef.current.slice(entry.path.length)}`;
        splitRenameSeqRef.current += 1;
        setSplitRenameSignal({
          from: entry.path,
          to: nextPath,
          seq: splitRenameSeqRef.current,
        });
        setSplitFilePath(updatedSplit);
      }
      showToast(`Renamed to “${newName}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Rename failed', 'err');
    }
  };

  const handleDeleteEntry = async (entry: WorkspaceEntry) => {
    const isCurrentDocAffected =
      doc !== null &&
      (doc.path === entry.path || doc.path.startsWith(`${entry.path}/`));
    const isSplitDocAffected =
      splitFilePathRef.current !== null &&
      (splitFilePathRef.current === entry.path ||
        splitFilePathRef.current.startsWith(`${entry.path}/`));

    // Block any queued or in-flight auto-save from recreating this file/folder
    deletedPathsRef.current.add(entry.path);
    if (isCurrentDocAffected && autoSaveTimerRef.current) {
      window.clearTimeout(autoSaveTimerRef.current);
      autoSaveTimerRef.current = null;
    }

    try {
      await deleteWorkspaceEntry(backend, localRoot, entry.path, entry.type);
      if (isSplitDocAffected) {
        setSplitFilePath(null);
      }
      if (isCurrentDocAffected) {
        setDoc(null);
        setEditingCell(null);
        setHistory([]);
        setFuture([]);
      }
      const list = await refreshTree();
      if (isCurrentDocAffected) {
        const first = findFirstSpreadsheet(list);
        if (first) {
          await openFile(first.path);
        } else {
          await clearLastOpenedPath();
        }
      }
      showToast(`Deleted “${entry.name}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Delete failed', 'err');
    } finally {
      // Release guard after a short delay once any in-flight save promise settles
      window.setTimeout(() => {
        deletedPathsRef.current.delete(entry.path);
      }, 1500);
    }
  };

  // --- CSV Import / Export ---
  const handleCsvFilePicked = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const text = await file.text();
    const delimiter = file.name.toLowerCase().endsWith('.tsv') ? '\t' : ',';
    const rows = parseDelimited(text, delimiter);
    setModal({
      type: 'import-options',
      fileName: file.name,
      rowCount: rows.length,
      content: text,
      delimiter,
    });
  };

  const handleImportCsvChoice = async (
    mode: 'replace-sheet' | 'new-sheet' | 'new-file',
    fileName: string,
    content: string,
    delimiter: string,
  ) => {
    const cleanSheetName = fileName.replace(/\.(csv|tsv)$/i, '') || 'Imported';
    const rows = parseDelimited(content, delimiter);

    if (mode === 'new-file') {
      const targetDir = doc ? parentDirOf(doc.path) : '';
      const targetPath = joinPath(targetDir, fileName);
      await writeWorkspaceFile(backend, localRoot, targetPath, content);
      await refreshTree();
      await openFile(targetPath);
      showToast(`Imported ${fileName}`);
      return;
    }

    if (!doc) {
      const sheet = rowsToSheet(rows, cleanSheetName);
      const wb = createEmptyWorkbook(cleanSheetName);
      wb.sheets = [sheet];
      wb.activeSheetId = sheet.id;
      const targetPath = await createWorkspaceSpreadsheet(backend, localRoot, '', cleanSheetName, 'workbook');
      await writeWorkspaceFile(backend, localRoot, targetPath, JSON.stringify(wb, null, 2));
      await refreshTree();
      await openFile(targetPath);
      return;
    }

    if (mode === 'new-sheet') {
      const sheet = rowsToSheet(rows, cleanSheetName);
      updateWorkbook((wb) => ({
        ...wb,
        sheets: [...wb.sheets, sheet],
        activeSheetId: sheet.id,
      }));
      showToast(`Added tab “${cleanSheetName}”`);
    } else {
      const next = rowsToSheet(rows, activeSheet?.name || cleanSheetName);
      updateActiveSheet((cur) => ({ ...next, id: cur.id, name: cur.name }));
      showToast(`Imported ${rows.length} rows`);
    }
  };

  const handleExportCsv = (useFormulas: boolean) => {
    if (!activeSheet || !doc) return;
    const csv = serializeDelimited(activeSheet, ',', useFormulas);
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const base = activeSheet.name.replace(/[\\/:*?"<>|]/g, '_');
    a.download = `${base}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast(`Exported ${base}.csv`);
  };

  // --- Sheet Tabs ---
  const handleAddSheet = () => {
    if (!doc) return;
    const nextName = `Sheet ${doc.workbook.sheets.length + 1}`;
    const sheet = createEmptySheet(nextName);
    updateWorkbook((wb) => ({
      ...wb,
      sheets: [...wb.sheets, sheet],
      activeSheetId: sheet.id,
    }));
  };

  const handleDeleteSheet = (sheetId: string) => {
    if (!doc || doc.workbook.sheets.length <= 1) return;
    updateWorkbook((wb) => {
      const remaining = wb.sheets.filter((s) => s.id !== sheetId);
      return {
        ...wb,
        sheets: remaining,
        activeSheetId: wb.activeSheetId === sheetId ? remaining[0].id : wb.activeSheetId,
      };
    });
  };

  const handleFinishSheetRename = (sheetId: string) => {
    const trimmed = sheetRenameDraft.trim();
    if (trimmed) {
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => (s.id === sheetId ? { ...s, name: trimmed } : s)),
      }));
    }
    setRenamingSheetId(null);
  };

  const handleAddressJump = (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeSheet) return;
    const ref = parseCellRef(addressDraft);
    if (!ref) {
      setAddressDraft(selectedColsDisplayLabel);
      return;
    }
    const r = Math.min(activeSheet.rowCount - 1, Math.max(0, ref.row));
    const c = Math.min(activeSheet.colCount - 1, Math.max(0, ref.col));
    setSelection({ start: { row: r, col: c }, end: { row: r, col: c } });
  };

  const activeSpillOwner = evalResult.spilledFrom[activeKey];
  const activeSpillError = evalResult.spillErrors[activeKey];
  const activeSpillAnchorRange = evalResult.spillRanges[activeKey];
  const isEditingActiveCell =
    editingCell && editingCell.row === selection.start.row && editingCell.col === selection.start.col;

  const formulaBarValue = isEditingActiveCell
    ? editValue
    : activeCell?.raw ?? (activeSpillOwner ? evalResult.spillRanges[activeSpillOwner]?.formula ?? '' : '');

  const breadcrumbParts = doc ? doc.path.split('/') : [];

  return (
    <div className="flex h-full flex-col bg-white text-slate-900 overflow-hidden">
      {/* Top App Bar */}
      <header className="flex h-12 shrink-0 items-center justify-between gap-3 border-b border-slate-200 bg-white px-3 md:px-4">
        <div className="flex items-center gap-2.5 min-w-0">
          <button
            type="button"
            onClick={() => setSidebarOpen((v) => !v)}
            className="inline-flex h-9 w-9 sm:h-8 sm:w-8 shrink-0 items-center justify-center rounded-lg text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
            aria-label={sidebarOpen ? 'Hide files sidebar' : 'Show files sidebar'}
            title={sidebarOpen ? 'Hide files' : 'Show files'}
          >
            <Menu className="h-4 w-4 md:hidden" />
            {sidebarOpen ? (
              <PanelLeftClose className="hidden h-4 w-4 md:block" />
            ) : (
              <PanelLeftOpen className="hidden h-4 w-4 md:block" />
            )}
          </button>

          <div className="flex items-center gap-2 min-w-0">
            <img
              src="./icon.svg"
              alt=""
              className="h-6 w-6 shrink-0 rounded-md"
              width={24}
              height={24}
            />
            <span className="text-sm font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0">
              FolioSheets
            </span>
          </div>

          {doc && (
            <div className="hidden sm:flex items-center gap-1 min-w-0 text-xs text-slate-500 ml-2 pl-3 border-l border-slate-200">
              {breadcrumbParts.map((part, idx) => (
                <React.Fragment key={`${part}-${idx}`}>
                  {idx > 0 && <ChevronRight className="h-3 w-3 shrink-0 text-slate-300" />}
                  <span
                    className={`truncate ${
                      idx === breadcrumbParts.length - 1
                        ? 'font-medium text-slate-900 max-w-[220px]'
                        : 'text-slate-500 max-w-[120px]'
                    }`}
                  >
                    {part}
                  </span>
                </React.Fragment>
              ))}
              <span className="ml-2 text-[11px] text-slate-400 whitespace-nowrap shrink-0">
                ·{' '}
                {saveState === 'saving'
                  ? 'Saving…'
                  : saveState === 'error'
                    ? 'Save failed'
                    : doc.isDirty
                      ? 'Unsaved'
                      : doc.lastSavedAt
                        ? `Saved ${doc.lastSavedAt}`
                        : 'Saved'}
              </span>
            </div>
          )}
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {doc && (activeTable?.sqlSource || activeSheet?.sqlSource) && (
            <button
              type="button"
              onClick={() => void handleRefreshSqlSheet(activeTable?.sqlSource ? activeTable.id : undefined)}
              disabled={sqlRefreshing}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#0D6E52]/30 bg-[#ECFDF5] px-2.5 py-1.5 text-xs font-medium text-[#065F46] hover:border-[#0D6E52]/60 hover:bg-[#D1FAE5] disabled:opacity-60 whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
              title={`Re-run SQL query on ${(activeTable?.sqlSource ?? activeSheet?.sqlSource)?.fileName} (Last refreshed ${(activeTable?.sqlSource ?? activeSheet?.sqlSource)?.lastRefreshedAt})\n${(activeTable?.sqlSource ?? activeSheet?.sqlSource)?.query}`}
            >
              <RefreshCw className={`h-3.5 w-3.5 ${sqlRefreshing ? 'animate-spin' : ''}`} />
              <span className="hidden sm:inline">{sqlRefreshing ? 'Refreshing…' : 'Refresh SQL'}</span>
            </button>
          )}
          {doc && (
            <button
              type="button"
              onClick={() => setShareModalOpen(true)}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
              title="Create share link"
              aria-label="Share"
            >
              <Share2 className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Share</span>
            </button>
          )}
          {doc && !doc.isPreview && (
            <button
              type="button"
              onClick={() => void saveDocument()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-slate-300 hover:bg-slate-50 whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
              title="Save now (Ctrl+S)"
            >
              {saveState === 'saved' && !doc.isDirty ? (
                <Check className="h-3.5 w-3.5 text-[#0D6E52]" />
              ) : (
                <Save className="h-3.5 w-3.5 text-slate-600" />
              )}
              <span className="hidden sm:inline">Save</span>
            </button>
          )}
          {doc && (
            <button
              type="button"
              onClick={openSaveAsModal}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
              title="Save as another file or format (Ctrl+Shift+S)"
              aria-label="Save as"
            >
              <SaveAll className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Save as</span>
            </button>
          )}
          <button
            type="button"
            onClick={() => setShortcutsOpen(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
            title="Keyboard shortcuts (Ctrl+/)"
            aria-label="Keyboard shortcuts"
          >
            <Keyboard className="h-3.5 w-3.5" />
            <span className="hidden md:inline">Shortcuts</span>
          </button>
          <PWAInstallButton />
        </div>
      </header>

      {/* Main Split Workspace */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        <FileSidebar
          open={sidebarOpen}
          onCloseMobile={() => setSidebarOpen(false)}
          backend={backend}
          rootName={localRoot?.name || 'Local Folder'}
          savedRoots={savedRoots}
          activeRootId={activeRootId}
          entries={entries}
          activeFilePath={doc?.isPreview ? null : doc?.path ?? null}
          secondaryFilePath={splitFilePath}
          secondarySide={splitFilePath ? splitSide : undefined}
          pendingReconnectName={pendingHandle?.name ?? null}
          onReconnect={() => void handleReconnectFolder()}
          onConnectLocalFolder={() => void handleConnectLocalFolder()}
          onSelectSavedRoot={(folder) => void handleSelectSavedRoot(folder)}
          onRemoveSavedRoot={(folder) => void handleRemoveSavedRoot(folder)}
          onSwitchToBrowserWorkspace={() => void handleSwitchToBrowserWorkspace()}
          onRefresh={() => void refreshTree()}
          onOpenFile={(entry) => void openFile(entry.path)}
          onOpenSplit={(entry, side) => void openSplitFile(entry.path, side)}
          onDragFileStart={(entry) => {
            setDraggingSidebarFile(entry);
            setDropHoverSide(null);
          }}
          onDragFileEnd={() => {
            setDraggingSidebarFile(null);
            setDropHoverSide(null);
          }}
          onRequestNewFile={(parentDir) => setModal({ type: 'new-file', parentDir })}
          onRequestNewFolder={(parentDir) => setModal({ type: 'new-folder', parentDir })}
          onRequestMove={(entry) => setModal({ type: 'move', entry })}
          onRequestRename={(entry) => setModal({ type: 'rename', entry })}
          onRequestDelete={(entry) => setModal({ type: 'delete', entry })}
          onCopyLink={(entry) => void handleCopyWorkspaceLink(entry)}
          onDragMove={(src, dest) => void handleDragMove(src, dest)}
        />

        {/* Spreadsheet Viewport (with optional side-by-side Split Screen & drag drop zones) */}
        <div
          ref={splitContainerRef}
          className={`relative flex flex-1 flex-col md:flex-row min-w-0 min-h-0 overflow-hidden bg-white ${
            splitResizing ? 'select-none cursor-col-resize' : ''
          }`}
        >
          {/* Split Pane (Left position) */}
          {splitFilePath && splitSide === 'left' && (
            <>
              <div
                className="flex flex-col min-w-0 min-h-0 flex-1 md:flex-none md:basis-[var(--split-w)] h-1/2 md:h-full"
                style={{ '--split-w': `${splitRatio * 100}%` } as React.CSSProperties}
              >
                <SplitPaneViewer
                  ref={splitPaneRef}
                  filePath={splitFilePath}
                  side="left"
                  backend={backend}
                  localRoot={localRoot}
                  renameSignal={splitRenameSignal}
                  deletedPathsRef={deletedPathsRef}
                  onSwapSides={handleSwapSplitSides}
                  onPromoteToMain={(p, chartId) => void handlePromoteSplitToMain(p, chartId)}
                  onClose={handleCloseSplit}
                  onNotify={showToast}
                />
              </div>
              <div
                role="separator"
                aria-orientation="vertical"
                aria-label="Resize split screen panes"
                title="Drag to resize · Double-click to reset"
                onPointerDown={(e) => {
                  e.preventDefault();
                  setSplitResizing(true);
                }}
                onDoubleClick={() => setSplitRatio(0.5)}
                className={`hidden md:flex w-1.5 shrink-0 cursor-col-resize items-center justify-center transition-colors ${
                  splitResizing ? 'bg-[#0D6E52]/25' : 'hover:bg-[#0D6E52]/15'
                }`}
              >
                <span className="h-8 w-px rounded-full bg-slate-300" />
              </div>
            </>
          )}

          {/* Primary Spreadsheet Editor */}
          <main
            className={`flex flex-1 flex-col min-w-0 min-h-0 overflow-hidden bg-white ${
              splitFilePath ? 'h-1/2 md:h-full' : 'h-full'
            }`}
          >
          {pendingHandle && pendingReconnectLink && (
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46] shrink-0">
              <div className="min-w-0 flex-1">
                <span>Reconnect </span>
                <span className="font-semibold">“{pendingHandle.name}”</span>
                <span> to open </span>
                <span className="font-mono font-medium break-all">
                  {baseNameOf(pendingReconnectLink.path)}
                </span>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => void handleReconnectFolder()}
                  className="rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] whitespace-nowrap cursor-pointer"
                >
                  Reconnect folder
                </button>
                <button
                  type="button"
                  onClick={() => void handleSwitchToBrowserWorkspace()}
                  className="rounded-md border border-emerald-200 bg-white px-2.5 py-1.5 text-xs font-medium text-[#065F46] hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                >
                  Use browser workspace
                </button>
                <button
                  type="button"
                  onClick={() => {
                    pendingLinkTargetRef.current = null;
                    setPendingReconnectLink(null);
                  }}
                  className="rounded-md p-1 text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                  aria-label="Dismiss reconnect prompt"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          )}
          {missingLinkPath && (
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900 shrink-0">
              <div className="min-w-0 flex-1">
                <span>Could not find linked file: </span>
                <span className="font-mono font-medium break-all">{missingLinkPath}</span>
                {!supportsLocalFolderAccess() && (
                  <span className="text-amber-800/90">
                    {' '}· Use a Snapshot link to share across devices.
                  </span>
                )}
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {supportsLocalFolderAccess() && (
                  <button
                    type="button"
                    onClick={() => void handleConnectLocalFolder()}
                    className="rounded-md border border-amber-300 bg-white px-2.5 py-1 text-xs font-medium text-amber-900 hover:bg-amber-100 whitespace-nowrap cursor-pointer"
                  >
                    Connect folder
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setMissingLinkPath(null)}
                  className="rounded-md p-1 text-amber-700 hover:bg-amber-100 cursor-pointer"
                  aria-label="Dismiss missing file notice"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          )}
          {isInitializing ? (
            <div className="flex flex-1 items-center justify-center text-sm text-slate-400">
              Loading workspace…
            </div>
          ) : !doc || !activeSheet ? (
            <div className="flex flex-1 flex-col items-center justify-center p-8 text-center">
              <div className="mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ECFDF5] text-[#0D6E52]">
                <FolderOpen className="h-6 w-6" />
              </div>
              <h2 className="text-lg font-semibold text-slate-900">
                No spreadsheet open
              </h2>
              <p className="mt-1.5 max-w-sm text-sm text-slate-500">
                Create a new workbook or CSV file, or select any spreadsheet from the folder sidebar.
              </p>
              <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
                <button
                  type="button"
                  onClick={() => setModal({ type: 'new-file', parentDir: '' })}
                  className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
                >
                  New spreadsheet
                </button>
                <button
                  type="button"
                  onClick={() => csvInputRef.current?.click()}
                  className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Import CSV
                </button>
                <button
                  type="button"
                  onClick={() => setSqliteOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                >
                  <Database className="h-3.5 w-3.5" />
                  Connect SQLite
                </button>
              </div>
            </div>
          ) : (
            <>
              {/* Formatting Toolbar */}
              <FormatToolbar
                activeStyle={activeStyle}
                canUndo={history.length > 0}
                canRedo={future.length > 0}
                frozenRows={activeSheet.frozenRows}
                onUndo={handleUndo}
                onRedo={handleRedo}
                onToggleStyle={handleToggleStyle}
                onSetAlign={handleSetAlign}
                onSetColor={handleSetColor}
                onSetBg={handleSetBg}
                onSetBorders={handleSetBorders}
                onSetNumFormat={handleSetNumFormat}
                onAdjustDecimals={handleAdjustDecimals}
                onClearFormat={handleClearFormat}
                canMergeCells={canMergeCells}
                isMergedSelection={isMergedSelection}
                onToggleMerge={handleToggleMerge}
                onSortCol={handleSortCol}
                onInsertRow={handleInsertRow}
                onDeleteRow={handleDeleteRow}
                onInsertCol={handleInsertCol}
                onDeleteCol={handleDeleteCol}
                onToggleFreeze={() =>
                  updateActiveSheet((s) => ({ ...s, frozenRows: s.frozenRows > 0 ? 0 : 1 }))
                }
                filterActive={Boolean(activeAutoFilter)}
                filterCount={filterColCount}
                onToggleFilter={handleToggleFilter}
                activeTableName={activeTable?.name ?? null}
                tableCount={workbookTableCount}
                onOpenTables={() =>
                  setTableModalState({
                    open: true,
                    mode: activeTable ? 'add-row' : 'create',
                    tableId: activeTable?.id ?? null,
                  })
                }
                onOpenFind={() => setModal({ type: 'find-replace' })}
                chartCount={activeSheet.charts?.length ?? 0}
                onOpenCharts={() => {
                  setEditingChartId(selectedChartId);
                  setChartsOpen(true);
                }}
                onOpenFunctionDocs={() => setFunctionDocsState({ open: true, fnName: null })}
                onOpenSqlite={() => setSqliteOpen(true)}
                onImportCsv={() => csvInputRef.current?.click()}
                onExportCsv={() => setModal({ type: 'export-csv' })}
              />

              {/* Shared Snapshot Preview Banner */}
              {doc.isPreview && (
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-emerald-200 bg-[#ECFDF5] px-3 py-2 text-xs text-[#065F46] shrink-0">
                  <div className="min-w-0 flex items-center gap-1.5">
                    <span className="font-semibold shrink-0">Viewing shared snapshot</span>
                    <span aria-hidden="true" className="text-emerald-400">·</span>
                    <span className="truncate font-mono">{doc.name}</span>
                    {doc.isDirty && (
                      <>
                        <span aria-hidden="true" className="text-emerald-400">·</span>
                        <span className="shrink-0 text-emerald-700">Edited</span>
                      </>
                    )}
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    {confirmDiscardPreview ? (
                      <>
                        <span className="text-[11px] font-medium text-red-700">Discard edits?</span>
                        <button
                          type="button"
                          onClick={() => void handleClosePreview()}
                          className="rounded-md border border-red-200 bg-white px-2.5 py-1 text-xs font-medium text-red-700 hover:bg-red-50 whitespace-nowrap cursor-pointer"
                        >
                          Discard
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmDiscardPreview(false)}
                          className="rounded-md px-2 py-1 text-xs font-medium text-[#065F46] hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                        >
                          Keep
                        </button>
                      </>
                    ) : (
                      <>
                        <button
                          type="button"
                          onClick={() => void handleSavePreviewCopy()}
                          className="rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] whitespace-nowrap cursor-pointer"
                        >
                          Save a Copy
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            if (doc.isDirty) setConfirmDiscardPreview(true);
                            else void handleClosePreview();
                          }}
                          className="rounded-md border border-emerald-200 bg-white px-2.5 py-1.5 text-xs font-medium text-[#065F46] hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                        >
                          Close preview
                        </button>
                      </>
                    )}
                  </div>
                </div>
              )}

              {/* Formula Bar */}
              <div className="relative flex h-11 sm:h-9 shrink-0 items-center border-b border-slate-200 bg-white">
                <form onSubmit={handleAddressJump} className="shrink-0">
                  <input
                    value={addressDraft}
                    onChange={(e) => setAddressDraft(e.target.value.toUpperCase())}
                    onBlur={() => setAddressDraft(selectedColsDisplayLabel)}
                    className="h-11 sm:h-9 w-16 sm:w-20 border-r border-slate-200 px-1.5 sm:px-2 text-center font-mono text-[16px] sm:text-xs font-semibold text-slate-800 focus:bg-slate-50 focus:outline-none"
                    aria-label="Cell reference"
                    title="Active cell or range (type e.g. D12 and press Enter)"
                  />
                </form>

                <button
                  type="button"
                  onClick={() => setShowFnMenu((v) => !v)}
                  className="flex h-11 w-10 sm:h-9 sm:w-9 shrink-0 items-center justify-center border-r border-slate-200 text-slate-500 hover:bg-slate-50 hover:text-[#0D6E52] cursor-pointer"
                  title="Insert formula function"
                  aria-label="Insert formula function"
                >
                  <FunctionSquare className="h-4 w-4" />
                </button>

                <input
                  ref={formulaBarRef}
                  value={formulaBarValue}
                  enterKeyHint="done"
                  onFocus={() => {
                    activeEditorRef.current = 'bar';
                    if (!editingCell) {
                      const k = cellKey(selection.start.row, selection.start.col);
                      const raw = activeSheet.cells[k]?.raw ?? '';
                      clearFormulaPickState();
                      formulaCaretRef.current = { start: raw.length, end: raw.length };
                      setFormulaCaretPos(raw.length);
                      setEditingCell(selection.start);
                      setEditValue(raw);
                    }
                  }}
                  onChange={(e) => {
                    activeEditorRef.current = 'bar';
                    clearFormulaPickState();
                    if (!editingCell) {
                      setEditingCell(selection.start);
                    }
                    const nextPos = e.target.selectionStart ?? e.target.value.length;
                    setEditValue(e.target.value);
                    setFormulaCaretPos(nextPos);
                    formulaCaretRef.current = {
                      start: nextPos,
                      end: e.target.selectionEnd ?? e.target.value.length,
                    };
                  }}
                  onSelect={(e) => {
                    const el = e.currentTarget;
                    if (activeEditorRef.current === 'bar') {
                      const nextPos = el.selectionStart ?? el.value.length;
                      setFormulaCaretPos(nextPos);
                      formulaCaretRef.current = {
                        start: nextPos,
                        end: el.selectionEnd ?? el.value.length,
                      };
                    }
                  }}
                  onKeyDown={(e) => {
                    if (handleFormulaEditorKeyDown(e)) return;
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      commitEdit('down');
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      cancelEdit();
                      (e.target as HTMLInputElement).blur();
                    }
                  }}
                  placeholder="Enter value or formula (e.g. =SUM(C2:C8))"
                  className={`h-full flex-1 min-w-0 px-2.5 sm:px-3 font-mono text-[16px] sm:text-xs placeholder:font-sans placeholder:text-slate-400 focus:outline-none ${
                    !isEditingActiveCell && activeSpillOwner ? 'text-slate-400 italic' : 'text-slate-900'
                  }`}
                  aria-label="Formula bar"
                />

                {formulaBarValue.startsWith('=') && (
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onTouchStart={(e) => e.stopPropagation()}
                    onClick={() => {
                      if (!editingCell) {
                        const k = cellKey(selection.start.row, selection.start.col);
                        const raw = activeSheet.cells[k]?.raw ?? '';
                        if (raw.startsWith('=')) {
                          activeEditorRef.current = 'bar';
                          setEditingCell(selection.start);
                          setEditValue(raw);
                          setFormulaHelperOpen(true);
                          scheduleCaret(raw.length, 'bar');
                        }
                        return;
                      }
                      setFormulaHelperOpen((v) => !v);
                    }}
                    className={`mr-1 inline-flex h-9 w-9 sm:h-6 sm:w-6 shrink-0 items-center justify-center rounded-md transition-colors cursor-pointer ${
                      formulaHelperOpen
                        ? 'bg-[#ECFDF5] text-[#0D6E52]'
                        : 'text-slate-400 hover:bg-slate-100 hover:text-slate-700'
                    }`}
                    title={formulaHelperOpen ? 'Hide formula helper' : 'Show formula helper'}
                    aria-label={formulaHelperOpen ? 'Hide formula helper' : 'Show formula helper'}
                  >
                    <HelpCircle className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
                  </button>
                )}

                {editingCell && (
                  <div className="flex shrink-0 items-center gap-0.5 pr-1 sm:pr-1.5">
                    <button
                      type="button"
                      onMouseDown={(e) => e.preventDefault()}
                      onTouchStart={(e) => e.stopPropagation()}
                      onClick={() => {
                        cancelEdit();
                        formulaBarRef.current?.blur();
                      }}
                      className="inline-flex h-9 w-9 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                      title="Cancel edit (Esc)"
                      aria-label="Cancel edit"
                    >
                      <X className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
                    </button>
                    <button
                      type="button"
                      onMouseDown={(e) => e.preventDefault()}
                      onTouchStart={(e) => e.stopPropagation()}
                      onClick={() => {
                        commitEdit('down');
                        formulaBarRef.current?.blur();
                      }}
                      className="inline-flex h-9 w-9 sm:h-6 sm:w-6 items-center justify-center rounded-md bg-[#0D6E52] text-white hover:bg-[#0A5842] cursor-pointer"
                      title="Confirm edit (Enter)"
                      aria-label="Confirm edit"
                    >
                      <Check className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
                    </button>
                  </div>
                )}

                {!isEditingActiveCell && activeSpillError && (
                  <span
                    className="hidden sm:inline-block shrink-0 pr-3 text-[11px] font-medium text-red-600 whitespace-nowrap max-w-[260px] truncate"
                    title={activeSpillError}
                  >
                    {activeSpillError}
                  </span>
                )}

                {!isEditingActiveCell && activeSpillOwner && (
                  <button
                    type="button"
                    onClick={() => {
                      const ref = parseCellRef(activeSpillOwner);
                      if (ref) {
                        setSelection({ start: { row: ref.row, col: ref.col }, end: { row: ref.row, col: ref.col } });
                      }
                    }}
                    className="hidden sm:inline-flex shrink-0 items-center gap-1 pr-3 text-[11px] font-medium text-[#0284C7] hover:underline whitespace-nowrap cursor-pointer"
                    title={`Select anchor cell ${activeSpillOwner} to edit formula`}
                  >
                    Spilled from {activeSpillOwner}
                  </button>
                )}

                {!isEditingActiveCell && activeSpillAnchorRange && (
                  <span className="hidden md:inline-block shrink-0 pr-3 text-[11px] text-[#0284C7] font-mono tabular-nums whitespace-nowrap">
                    Spills {formatRangeLabel({
                      start: { row: activeSpillAnchorRange.minRow, col: activeSpillAnchorRange.minCol },
                      end: { row: activeSpillAnchorRange.maxRow, col: activeSpillAnchorRange.maxCol },
                    })}
                  </span>
                )}

                {doc.fileType === 'csv' && !activeSpillOwner && !activeSpillError && !activeSpillAnchorRange && (
                  <span className="hidden lg:inline-block shrink-0 pr-3 text-[11px] text-slate-400 whitespace-nowrap">
                    CSV mode · Save as .lgrid.json to keep formatting
                  </span>
                )}

                {showFnMenu && (
                  <div
                    ref={fnMenuRef}
                    onTouchStart={(e) => e.stopPropagation()}
                    className="absolute left-2 sm:left-20 top-11 sm:top-9 z-40 max-h-[50vh] sm:max-h-72 w-72 max-w-[calc(100vw-16px)] overflow-y-auto rounded-lg border border-slate-200 bg-white py-1 shadow-xl"
                  >
                    <div className="px-3 py-1.5 text-[11px] font-semibold text-slate-500 border-b border-slate-100">
                      Insert function
                    </div>
                    {FORMULA_CATALOG.map((fn) => (
                      <div
                        key={fn.name}
                        className="flex w-full items-center gap-1 pr-2 hover:bg-[#ECFDF5]"
                      >
                        <button
                          type="button"
                          onClick={() => {
                            setShowFnMenu(false);
                            startEdit(selection.start, `=${fn.signature}`);
                          }}
                          className="flex min-w-0 flex-1 flex-col py-2.5 sm:py-1.5 pl-3 pr-1 text-left cursor-pointer"
                        >
                          <span className="font-mono text-xs font-semibold text-[#065F46] truncate">
                            ={fn.signature}
                          </span>
                          <span className="text-[11px] text-slate-500 truncate">{fn.desc}</span>
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setShowFnMenu(false);
                            setFunctionDocsState({ open: true, fnName: fn.name });
                          }}
                          className="shrink-0 inline-flex h-7 w-7 sm:h-6 sm:w-6 items-center justify-center rounded-md text-slate-400 hover:bg-white hover:text-[#0D6E52] transition-colors cursor-pointer"
                          title={`Open ${fn.name} documentation`}
                          aria-label={`Open ${fn.name} documentation`}
                        >
                          <BookOpen className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    ))}
                  </div>
                )}

                {isFormulaHelperVisible && (
                  <FormulaHelperPopup
                    analysis={helperAnalysis}
                    activeIndex={helperActiveIndex}
                    onHoverIndex={setHelperActiveIndex}
                    onSelectItem={handleAcceptFormulaSuggestion}
                    onOpenDocs={(fnName) => setFunctionDocsState({ open: true, fnName })}
                    onClose={() => setFormulaHelperOpen(false)}
                  />
                )}
              </div>

              {/* Slim Contextual Table Bar when active cell is inside a structured table */}
              {activeTable && (() => {
                const tBounds = getTableDataBounds(activeTable);
                const tDataRows = tBounds.hasDataRows ? tBounds.maxRow - tBounds.minRow + 1 : 0;
                const tFields = getTableColumnFields(activeTable, activeSheet, evaluated);
                return (
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/95 px-3 py-1 text-[11px] text-slate-700 shrink-0">
                    <div className="flex items-center gap-2 min-w-0">
                      <Table2 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                      <button
                        type="button"
                        onClick={() =>
                          setTableModalState({
                            open: true,
                            mode: 'manage',
                            tableId: activeTable.id,
                          })
                        }
                        className="font-mono font-semibold text-slate-900 hover:text-[#0D6E52] hover:underline truncate cursor-pointer"
                        title="Click to rename or edit table settings"
                      >
                        {activeTable.name}
                      </button>
                      <span className="font-mono text-slate-400 tabular-nums shrink-0">
                        {formatRangeA1(activeTable.range)}
                      </span>
                      <span aria-hidden="true" className="text-slate-300 hidden sm:inline">·</span>
                      <span className="text-slate-500 tabular-nums hidden sm:inline shrink-0">
                        {tFields.length} fields · {tDataRows} rows
                      </span>
                    </div>

                    <div className="flex items-center gap-1.5 shrink-0 overflow-x-auto">
                      {/* Quick style swatches */}
                      <div className="hidden md:flex items-center gap-1 mr-1 pr-2 border-r border-slate-200">
                        {TABLE_THEME_LIST.map((theme) => (
                          <button
                            key={theme.id}
                            type="button"
                            onClick={() =>
                              handleUpdateTable(activeSheet.id, activeTable.id, {
                                style: theme.id,
                              })
                            }
                            title={`${theme.label} table style`}
                            aria-label={`${theme.label} table style`}
                            className={`h-3.5 w-3.5 rounded-sm border transition-transform cursor-pointer ${
                              (activeTable.style ?? 'emerald') === theme.id
                                ? 'border-slate-900 scale-110 ring-1 ring-slate-900/20'
                                : 'border-black/15 hover:scale-110'
                            }`}
                            style={{ backgroundColor: theme.headerBg }}
                          />
                        ))}
                      </div>
                      {activeTable.sqlSource && (
                        <button
                          type="button"
                          onClick={() => void handleRefreshSqlSheet(activeTable.id)}
                          disabled={sqlRefreshing}
                          className="inline-flex items-center gap-1 rounded px-2 py-0.5 font-medium text-[#065F46] bg-[#ECFDF5] hover:bg-[#D1FAE5] disabled:opacity-50 transition-colors whitespace-nowrap cursor-pointer"
                          title={`Refresh table from ${activeTable.sqlSource.fileName} (last refreshed ${activeTable.sqlSource.lastRefreshedAt})`}
                        >
                          <RefreshCw className={`h-3 w-3 ${sqlRefreshing ? 'animate-spin' : ''}`} />
                          {sqlRefreshing ? 'Refreshing…' : 'Refresh'}
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => handleAddTableRow(activeTable.id)}
                        className="inline-flex items-center gap-1 rounded px-2 py-0.5 font-medium text-[#0D6E52] hover:bg-[#D1FAE5] transition-colors whitespace-nowrap cursor-pointer"
                        title="Append a new data row to this table"
                      >
                        <Plus className="h-3 w-3" />
                        Add row
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          handleUpdateTable(activeSheet.id, activeTable.id, {
                            showTotalsRow: !activeTable.showTotalsRow,
                          })
                        }
                        className={`rounded px-2 py-0.5 font-medium transition-colors whitespace-nowrap cursor-pointer ${
                          activeTable.showTotalsRow
                            ? 'bg-[#D1FAE5] text-[#065F46]'
                            : 'text-slate-600 hover:bg-slate-200/70'
                        }`}
                      >
                        Totals
                      </button>
                      <button
                        type="button"
                        onClick={() => handleToggleTableFilter(activeTable)}
                        className="rounded px-2 py-0.5 font-medium text-slate-600 hover:bg-slate-200/70 transition-colors whitespace-nowrap cursor-pointer"
                      >
                        Filter
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setTableModalState({
                            open: true,
                            mode: 'manage',
                            tableId: activeTable.id,
                          })
                        }
                        className="rounded px-2 py-0.5 font-medium text-slate-600 hover:bg-slate-200/70 transition-colors whitespace-nowrap cursor-pointer"
                      >
                        Settings
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          handleConvertTableToRange(activeSheet.id, activeTable.id)
                        }
                        className="hidden sm:inline-block rounded px-2 py-0.5 font-medium text-slate-500 hover:bg-red-50 hover:text-red-600 transition-colors whitespace-nowrap cursor-pointer"
                      >
                        Convert to range
                      </button>
                    </div>
                  </div>
                );
              })()}

              {/* Slim Active Filter Status Bar */}
              {activeAutoFilter && (() => {
                const afRange = activeAutoFilter.range;
                const afLabel = formatRangeLabel({
                  start: { row: afRange.minRow, col: afRange.minCol },
                  end: { row: afRange.maxRow, col: afRange.maxCol },
                });
                const totalDataRows = Math.max(
                  0,
                  Math.min(afRange.maxRow, activeSheet.rowCount - 1) - afRange.minRow,
                );
                const visibleDataRows = Math.max(0, totalDataRows - hiddenRows.size);
                return (
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b border-emerald-200/80 bg-[#ECFDF5]/80 px-3 py-1 text-[11px] text-[#065F46] shrink-0">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <Filter className="h-3 w-3 shrink-0 text-[#0D6E52]" />
                      <span className="font-medium">
                        Filtering <span className="font-mono">{afLabel}</span>
                      </span>
                      {filterColCount > 0 && (
                        <>
                          <span aria-hidden="true" className="text-emerald-400">·</span>
                          <span className="tabular-nums">
                            Showing {visibleDataRows} of {totalDataRows} rows
                          </span>
                        </>
                      )}
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      {filterColCount > 0 && (
                        <button
                          type="button"
                          onClick={handleClearAllFilters}
                          className="rounded px-2 py-0.5 font-medium text-[#0D6E52] hover:bg-[#D1FAE5] transition-colors cursor-pointer"
                        >
                          Clear filters
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={handleToggleFilter}
                        className="rounded px-2 py-0.5 font-medium text-slate-600 hover:bg-white/80 hover:text-slate-900 transition-colors cursor-pointer"
                      >
                        Turn off
                      </button>
                    </div>
                  </div>
                );
              })()}

              {/* Active Grid */}
              <SpreadsheetGrid
                sheet={activeSheet}
                evaluated={evaluated}
                spilledFrom={evalResult.spilledFrom}
                spillRanges={evalResult.spillRanges}
                spillErrors={evalResult.spillErrors}
                selection={selection}
                selectedCols={selectedCols}
                editingCell={editingCell}
                editValue={editValue}
                pendingCaret={pendingCaret}
                autoFilter={activeAutoFilter}
                hiddenRows={hiddenRows}
                onOpenFilterMenu={handleOpenFilterMenu}
                onSelect={handleGridSelect}
                onSelectColumns={handleSelectColumns}
                onStartEdit={startEdit}
                onEditChange={handleGridEditChange}
                onCellInputFocus={handleCellInputFocus}
                onCellCaretChange={handleCellCaretChange}
                onFormulaCellPointerDown={handleFormulaCellPointerDown}
                onFormulaCellPointerDrag={handleFormulaCellPointerDrag}
                onFormulaCellPointerEnd={handleFormulaCellPointerEnd}
                onCommitEdit={commitEdit}
                onCancelEdit={cancelEdit}
                onEditKeyDown={handleFormulaEditorKeyDown}
                onResizeCol={handleResizeCol}
                onFillRange={handleFillRange}
                onRequestExpandRows={handleExpandRows}
                onRequestExpandCols={handleExpandCols}
                selectedChartId={selectedChartId}
                selectedChartRange={selectedChartRange}
                onSelectChart={handleSelectChart}
                onEditChart={handleEditChart}
                onDuplicateChart={handleDuplicateChart}
                onDeleteChart={handleDeleteChart}
                onCommitChartLayout={handleCommitChartLayout}
              />

              {/* Mobile Formula Quick-Key Strip (visible while editing on narrow screens) */}
              {editingCell && (
                <div className="sm:hidden flex shrink-0 items-center gap-1 overflow-x-auto no-scrollbar border-t border-slate-200 bg-slate-50 px-2 py-1.5">
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      cancelEdit();
                      formulaBarRef.current?.blur();
                    }}
                    className="inline-flex h-8 shrink-0 items-center rounded-md border border-slate-200 bg-white px-2.5 text-xs font-semibold text-red-600 active:bg-red-50 cursor-pointer"
                  >
                    Esc
                  </button>
                  {['=', '+', '-', '*', '/', '(', ')', ',', ':', '"', '#', '$'].map((sym) => (
                    <button
                      key={sym}
                      type="button"
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => insertAtFormulaCaret(sym)}
                      className="inline-flex h-8 min-w-[34px] shrink-0 items-center justify-center rounded-md border border-slate-200 bg-white px-2 font-mono text-sm font-semibold text-slate-800 active:bg-emerald-50 active:border-[#0D6E52] cursor-pointer"
                    >
                      {sym}
                    </button>
                  ))}
                  <button
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      commitEdit('down');
                      formulaBarRef.current?.blur();
                    }}
                    className="inline-flex h-8 shrink-0 items-center rounded-md bg-[#0D6E52] px-3 text-xs font-semibold text-white active:bg-[#0A5842] cursor-pointer"
                  >
                    Done
                  </button>
                </div>
              )}

              {/* Mobile Cell / Selection Action Bar */}
              {!editingCell && (() => {
                const selNorm = normalizeRange(selection);
                const isMultiRow = selNorm.maxRow > selNorm.minRow;
                const isMultiCol = selNorm.maxCol > selNorm.minCol;
                const isSingle = !isMultiRow && !isMultiCol;
                const curRaw = isSingle
                  ? activeSheet.cells[cellKey(selNorm.minRow, selNorm.minCol)]?.raw ?? ''
                  : '';
                const aboveRaw =
                  isSingle && selNorm.minRow > 0
                    ? activeSheet.cells[cellKey(selNorm.minRow - 1, selNorm.minCol)]?.raw ?? ''
                    : '';

                const handleSmartFill = () => {
                  if (isMultiRow) {
                    handleFillRange(
                      {
                        minRow: selNorm.minRow,
                        maxRow: selNorm.minRow,
                        minCol: selNorm.minCol,
                        maxCol: selNorm.maxCol,
                      },
                      selNorm,
                    );
                    showToast('Filled down');
                  } else if (isMultiCol) {
                    handleFillRange(
                      {
                        minRow: selNorm.minRow,
                        maxRow: selNorm.maxRow,
                        minCol: selNorm.minCol,
                        maxCol: selNorm.minCol,
                      },
                      selNorm,
                    );
                    showToast('Filled right');
                  } else if (curRaw !== '' && selNorm.minRow + 1 < activeSheet.rowCount) {
                    handleFillRange(selNorm, {
                      minRow: selNorm.minRow,
                      maxRow: selNorm.minRow + 1,
                      minCol: selNorm.minCol,
                      maxCol: selNorm.minCol,
                    });
                    showToast('Filled down');
                  } else if (curRaw === '' && aboveRaw !== '') {
                    handleFillRange(
                      {
                        minRow: selNorm.minRow - 1,
                        maxRow: selNorm.minRow - 1,
                        minCol: selNorm.minCol,
                        maxCol: selNorm.minCol,
                      },
                      {
                        minRow: selNorm.minRow - 1,
                        maxRow: selNorm.minRow,
                        minCol: selNorm.minCol,
                        maxCol: selNorm.minCol,
                      },
                    );
                    showToast('Filled from above');
                  } else {
                    showToast('Select a cell with content or a range to fill');
                  }
                };

                const fillTitle = isMultiRow
                  ? 'Fill first row down across selection'
                  : isMultiCol
                    ? 'Fill first column right across selection'
                    : curRaw !== ''
                      ? 'Fill down into next row'
                      : 'Fill down from cell above';

                return (
                  <div className="md:hidden flex shrink-0 items-center justify-between gap-2 border-t border-emerald-200/80 bg-[#ECFDF5] px-2.5 py-1.5">
                    <div className="flex items-center gap-2 min-w-0 text-[11px] font-mono tabular-nums text-[#065F46] overflow-x-auto no-scrollbar">
                      <span className="font-semibold shrink-0">{selectedColsDisplayLabel}</span>
                      {!isSingle && selectionStats && selectionStats.numericCount > 0 ? (
                        <span className="shrink-0">
                          Sum {selectionStats.sum.toLocaleString(undefined, { maximumFractionDigits: 2 })}
                        </span>
                      ) : !isSingle && selectionStats && selectionStats.count > 1 ? (
                        <span className="shrink-0">{selectionStats.count} cells</span>
                      ) : null}
                    </div>
                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        onClick={() => void copySelectionToClipboard(false)}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-emerald-200 bg-white text-slate-700 active:bg-emerald-100 cursor-pointer"
                        title="Copy"
                        aria-label="Copy"
                      >
                        <Copy className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => void copySelectionToClipboard(true)}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-emerald-200 bg-white text-slate-700 active:bg-emerald-100 cursor-pointer"
                        title="Cut"
                        aria-label="Cut"
                      >
                        <Scissors className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={() => void pasteFromClipboard()}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-emerald-200 bg-white text-slate-700 active:bg-emerald-100 cursor-pointer"
                        title="Paste"
                        aria-label="Paste"
                      >
                        <ClipboardPaste className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={handleSmartFill}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-emerald-200 bg-white text-[#065F46] active:bg-emerald-100 cursor-pointer"
                        title={fillTitle}
                        aria-label={fillTitle}
                      >
                        <ArrowDownToLine className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={clearSelectedCells}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-red-200 bg-white text-red-600 active:bg-red-50 cursor-pointer"
                        title="Clear"
                        aria-label="Clear"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  </div>
                );
              })()}

              {/* Bottom Sheet Tabs & Selection Summary Bar */}
              <footer className="flex h-auto min-h-[44px] sm:min-h-0 sm:h-9 shrink-0 items-center justify-between border-t border-slate-200 bg-slate-50 px-2 py-1 sm:py-0 pb-[max(0.25rem,env(safe-area-inset-bottom))] sm:pb-0 gap-2">
                <div className="flex items-center gap-1 overflow-x-auto no-scrollbar min-w-0">
                  <button
                    type="button"
                    onClick={handleAddSheet}
                    className="inline-flex h-8 w-8 sm:h-6 sm:w-6 shrink-0 items-center justify-center rounded-md text-slate-600 hover:bg-slate-200 hover:text-slate-900 cursor-pointer"
                    title="Add sheet"
                    aria-label="Add sheet"
                  >
                    <Plus className="h-4 w-4 sm:h-3.5 sm:w-3.5" />
                  </button>

                  {doc.workbook.sheets.map((s) => {
                    const active = s.id === activeSheet.id;
                    const renaming = renamingSheetId === s.id;
                    return (
                      <div
                        key={s.id}
                        className={`group flex items-center gap-1 rounded-md px-2.5 h-8 sm:h-7 text-xs shrink-0 transition-colors ${
                          active
                            ? 'bg-white text-[#065F46] font-semibold shadow-[0_1px_2px_rgba(0,0,0,0.06)] border border-slate-200'
                            : 'text-slate-600 hover:bg-slate-200/70'
                        }`}
                      >
                        {renaming ? (
                          <input
                            autoFocus
                            value={sheetRenameDraft}
                            onChange={(e) => setSheetRenameDraft(e.target.value)}
                            onBlur={() => handleFinishSheetRename(s.id)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') handleFinishSheetRename(s.id);
                              if (e.key === 'Escape') setRenamingSheetId(null);
                            }}
                            className="w-24 bg-transparent text-xs font-medium text-slate-900 focus:outline-none"
                          />
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              if (editingCell) commitEdit('stay');
                              updateWorkbook((wb) => ({ ...wb, activeSheetId: s.id }), false);
                              setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
                            }}
                            onDoubleClick={() => {
                              setRenamingSheetId(s.id);
                              setSheetRenameDraft(s.name);
                            }}
                            className="whitespace-nowrap cursor-pointer"
                            title="Double-click to rename sheet"
                          >
                            {s.name}
                          </button>
                        )}
                        {active && doc.workbook.sheets.length > 1 && !renaming && (
                          <button
                            type="button"
                            onClick={() => handleDeleteSheet(s.id)}
                            className="rounded p-0.5 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                            title="Delete sheet"
                            aria-label={`Delete ${s.name}`}
                          >
                            <Trash2 className="h-3 w-3" />
                          </button>
                        )}
                      </div>
                    );
                  })}
                </div>

                {/* Live Selection Numeric Summary */}
                {selectionStats && selectionStats.count > 1 && (
                  <div className="hidden sm:flex items-center gap-3 shrink-0 pr-2 text-[11px] text-slate-600 font-mono tabular-nums whitespace-nowrap">
                    <span>Count: {selectionStats.count}</span>
                    {selectionStats.numericCount > 0 && (
                      <>
                        <span aria-hidden="true" className="text-slate-300">·</span>
                        <span>
                          Avg: {Math.round(selectionStats.avg * 100) / 100}
                        </span>
                        <span aria-hidden="true" className="text-slate-300">·</span>
                        <span className="font-semibold text-slate-900">
                          Sum: {selectionStats.sum.toLocaleString(undefined, { maximumFractionDigits: 4 })}
                        </span>
                      </>
                    )}
                  </div>
                )}
              </footer>
            </>
          )}
        </main>

          {/* Split Pane (Right position) */}
          {splitFilePath && splitSide === 'right' && (
            <>
              <div
                role="separator"
                aria-orientation="vertical"
                aria-label="Resize split screen panes"
                title="Drag to resize · Double-click to reset"
                onPointerDown={(e) => {
                  e.preventDefault();
                  setSplitResizing(true);
                }}
                onDoubleClick={() => setSplitRatio(0.5)}
                className={`hidden md:flex w-1.5 shrink-0 cursor-col-resize items-center justify-center transition-colors ${
                  splitResizing ? 'bg-[#0D6E52]/25' : 'hover:bg-[#0D6E52]/15'
                }`}
              >
                <span className="h-8 w-px rounded-full bg-slate-300" />
              </div>
              <div
                className="flex flex-col min-w-0 min-h-0 flex-1 md:flex-none md:basis-[var(--split-w)] h-1/2 md:h-full"
                style={{ '--split-w': `${(1 - splitRatio) * 100}%` } as React.CSSProperties}
              >
                <SplitPaneViewer
                  ref={splitPaneRef}
                  filePath={splitFilePath}
                  side="right"
                  backend={backend}
                  localRoot={localRoot}
                  renameSignal={splitRenameSignal}
                  deletedPathsRef={deletedPathsRef}
                  onSwapSides={handleSwapSplitSides}
                  onPromoteToMain={(p, chartId) => void handlePromoteSplitToMain(p, chartId)}
                  onClose={handleCloseSplit}
                  onNotify={showToast}
                />
              </div>
            </>
          )}

          {/* Drag-from-sidebar Split Screen Drop Overlay */}
          {draggingSidebarFile && (
            <div
              onDragOver={(e) => {
                e.preventDefault();
                e.dataTransfer.dropEffect = 'copy';
              }}
              onDrop={(e) => {
                e.preventDefault();
                e.stopPropagation();
                const rect = e.currentTarget.getBoundingClientRect();
                const side: 'left' | 'right' =
                  e.clientX - rect.left < rect.width / 2 ? 'left' : 'right';
                const droppedPath =
                  e.dataTransfer.getData('text/ledgergrid-path') || draggingSidebarFile.path;
                setDraggingSidebarFile(null);
                setDropHoverSide(null);
                if (droppedPath) void openSplitFile(droppedPath, side);
              }}
              className="pointer-events-auto absolute inset-0 z-40 grid grid-cols-2 gap-3 bg-white/65 p-3 backdrop-blur-[1px]"
            >
              <div
                onDragEnter={(e) => {
                  e.preventDefault();
                  setDropHoverSide('left');
                }}
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  e.dataTransfer.dropEffect = 'copy';
                  if (dropHoverSide !== 'left') setDropHoverSide('left');
                }}
                onDragLeave={(e) => {
                  if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                    setDropHoverSide((prev) => (prev === 'left' ? null : prev));
                  }
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  const droppedPath =
                    e.dataTransfer.getData('text/ledgergrid-path') || draggingSidebarFile.path;
                  setDraggingSidebarFile(null);
                  setDropHoverSide(null);
                  if (droppedPath) void openSplitFile(droppedPath, 'left');
                }}
                className={`flex flex-col items-center justify-center gap-2 rounded-xl border-2 border-dashed transition-colors ${
                  dropHoverSide === 'left'
                    ? 'border-[#0D6E52] bg-[#ECFDF5]/95 text-[#065F46]'
                    : 'border-slate-300 bg-white/85 text-slate-600'
                }`}
              >
                <PanelLeft className="pointer-events-none h-7 w-7" />
                <span className="pointer-events-none text-sm font-semibold">Split left</span>
                <span className="pointer-events-none max-w-[80%] truncate text-xs opacity-75">
                  {draggingSidebarFile.name}
                </span>
              </div>

              <div
                onDragEnter={(e) => {
                  e.preventDefault();
                  setDropHoverSide('right');
                }}
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  e.dataTransfer.dropEffect = 'copy';
                  if (dropHoverSide !== 'right') setDropHoverSide('right');
                }}
                onDragLeave={(e) => {
                  if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                    setDropHoverSide((prev) => (prev === 'right' ? null : prev));
                  }
                }}
                onDrop={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  const droppedPath =
                    e.dataTransfer.getData('text/ledgergrid-path') || draggingSidebarFile.path;
                  setDraggingSidebarFile(null);
                  setDropHoverSide(null);
                  if (droppedPath) void openSplitFile(droppedPath, 'right');
                }}
                className={`flex flex-col items-center justify-center gap-2 rounded-xl border-2 border-dashed transition-colors ${
                  dropHoverSide === 'right'
                    ? 'border-[#0D6E52] bg-[#ECFDF5]/95 text-[#065F46]'
                    : 'border-slate-300 bg-white/85 text-slate-600'
                }`}
              >
                <PanelRight className="pointer-events-none h-7 w-7" />
                <span className="pointer-events-none text-sm font-semibold">Split right</span>
                <span className="pointer-events-none max-w-[80%] truncate text-xs opacity-75">
                  {draggingSidebarFile.name}
                </span>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Hidden CSV/TSV Import File Picker */}
      <input
        ref={csvInputRef}
        type="file"
        accept=".csv,.tsv,text/csv,text/tab-separated-values"
        onChange={(e) => void handleCsvFilePicked(e)}
        className="hidden"
      />

      {/* Hidden SQLite File Picker for Refreshing Standalone DB Tabs */}
      <input
        ref={sqlRefreshInputRef}
        type="file"
        accept=".db,.sqlite,.sqlite3,.s3db,application/x-sqlite3,application/vnd.sqlite3"
        onChange={(e) => void handleSqlRefreshFilePicked(e)}
        className="hidden"
      />

      {/* Modals */}
      <WorkspaceModals
        modal={modal}
        entries={entries}
        onClose={() => setModal({ type: 'none' })}
        onCreateFile={(dir, name, type) => void handleCreateFile(dir, name, type)}
        onCreateFolder={(dir, name) => void handleCreateFolder(dir, name)}
        onMoveEntry={(entry, dir) => void handleMoveEntry(entry, dir)}
        onRenameEntry={(entry, name) => void handleRenameEntry(entry, name)}
        onDeleteEntry={(entry) => void handleDeleteEntry(entry)}
        onExportCsv={handleExportCsv}
        onSaveAs={(opts) => void handleSaveAs(opts)}
        onFindNext={handleFindNext}
        onReplaceAll={handleReplaceAll}
        onImportCsvChoice={(mode, fileName, content, delimiter) =>
          void handleImportCsvChoice(mode, fileName, content, delimiter)
        }
      />

      {/* Lazy-loaded Modals (code-split to keep initial bundle lean) */}
      <Suspense fallback={null}>
        {sqliteOpen && (
          <SqliteExplorerModal
            open={sqliteOpen}
            session={sqliteSession}
            tables={sqliteTables}
            workspaceDbFiles={workspaceDbFiles}
            hasActiveSheet={!!activeSheet}
            loading={sqliteLoading}
            errorMessage={sqliteError}
            isDirty={sqliteDirty}
            workspaceLabel={backend === 'local' && localRoot ? localRoot.name : 'Browser Workspace'}
            onClose={() => setSqliteOpen(false)}
            onPickLocalDbFile={(file) => void handlePickLocalDbFile(file)}
            onOpenWorkspaceDb={(entry) => void openFile(entry.path)}
            onCreateNewDb={handleCreateSqliteDb}
            onDownloadDb={handleDownloadSqliteDb}
            onDatabaseChanged={handlePersistSqliteChanges}
            onDisconnect={handleDisconnectSqlite}
            onInsertResult={(result, tabName, mode, query, options) => {
              const createAsTable = options?.createAsTable ?? true;
              const rawTableLabel = options?.tableName?.trim() || tabName;
              const excludeSheetId = mode === 'replace-sheet' ? activeSheet?.id : undefined;
              const resolvedTableName = createAsTable
                ? suggestTableNameFromLabel(rawTableLabel, doc?.workbook, excludeSheetId)
                : undefined;

              const sqlSource: SheetSqlSource | undefined = sqliteSession
                ? {
                    query,
                    fileName: sqliteSession.fileName,
                    sourcePath: sqliteSession.sourcePath,
                    lastRefreshedAt: new Date().toLocaleTimeString([], {
                      hour: '2-digit',
                      minute: '2-digit',
                    }),
                  }
                : undefined;
              const built = buildSheetFromQueryResult(
                result,
                tabName,
                sqlSource,
                resolvedTableName,
                createAsTable,
              );

              if (!doc) {
                void (async () => {
                  try {
                    const wb = createEmptyWorkbook(tabName);
                    wb.sheets = [built];
                    wb.activeSheetId = built.id;
                    const targetPath = await createWorkspaceSpreadsheet(
                      backend,
                      localRoot,
                      '',
                      tabName,
                      'workbook',
                    );
                    await writeWorkspaceFile(
                      backend,
                      localRoot,
                      targetPath,
                      JSON.stringify(wb, null, 2),
                    );
                    await refreshTree();
                    await openFile(targetPath);
                    showToast(
                      resolvedTableName
                        ? `Created table “${resolvedTableName}” (${result.rowCount} rows)`
                        : `Inserted ${result.rowCount} rows into “${tabName}”`,
                    );
                  } catch (err) {
                    showToast(
                      err instanceof Error ? err.message : 'Failed to create workbook from query',
                      'err',
                    );
                  }
                })();
                return;
              }

              if (mode === 'new-sheet') {
                updateWorkbook((wb) => ({
                  ...wb,
                  sheets: [...wb.sheets, built],
                  activeSheetId: built.id,
                }));
                setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
                showToast(
                  resolvedTableName
                    ? `Created table “${resolvedTableName}” on tab “${tabName}” (${result.rowCount} rows)`
                    : `Added tab “${tabName}” (${result.rowCount} rows)`,
                );
              } else {
                updateActiveSheet((cur) => ({ ...built, id: cur.id, name: cur.name }));
                setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
                showToast(
                  resolvedTableName
                    ? `Created table “${resolvedTableName}” on “${activeSheet?.name || tabName}” (${result.rowCount} rows)`
                    : `Inserted ${result.rowCount} rows into “${activeSheet?.name || tabName}”`,
                );
              }
            }}
          />
        )}

        {shareModalOpen && (
          <ShareModal
            open={shareModalOpen}
            doc={doc}
            selection={selection}
            onClose={() => setShareModalOpen(false)}
            onToast={showToast}
            onOpenExportCsv={() => setModal({ type: 'export-csv' })}
          />
        )}

        {shortcutsOpen && (
          <KeyboardShortcutsModal
            open={shortcutsOpen}
            onClose={() => setShortcutsOpen(false)}
          />
        )}

        {functionDocsState.open && (
          <FunctionDocsModal
            open={functionDocsState.open}
            initialFunctionName={functionDocsState.fnName}
            isEditing={Boolean(editingCell)}
            onInsertExample={(example) => startEdit(selection.start, example)}
            onClose={() => setFunctionDocsState((prev) => ({ ...prev, open: false }))}
          />
        )}

        {chartsOpen && activeSheet && (
          <ChartsModal
            open={chartsOpen}
            sheet={activeSheet}
            evaluated={evaluated}
            defaultRange={(() => {
              const selNorm = normalizeRange(selection);
              if (selNorm.maxRow > selNorm.minRow || selNorm.maxCol > selNorm.minCol) {
                return selNorm;
              }
              return findCurrentRegion(activeSheet, evaluated, selNorm.minRow, selNorm.minCol);
            })()}
            initialChartId={editingChartId}
            onSaveChart={handleSaveChart}
            onDeleteChart={handleDeleteChart}
            onClose={() => {
              setChartsOpen(false);
              setEditingChartId(null);
            }}
          />
        )}
        {tableModalState.open && activeSheet && doc && (
          <TableModal
            open={tableModalState.open}
            initialMode={tableModalState.mode}
            initialTableId={tableModalState.tableId}
            workbook={doc.workbook}
            activeSheet={activeSheet}
            activeEvaluated={evaluated}
            selection={normalizeRange(selection)}
            onClose={() => setTableModalState((prev) => ({ ...prev, open: false }))}
            onCreateTable={handleCreateTable}
            onAddTableRow={handleAddTableRowWithValues}
            onAddTableField={handleAddTableField}
            onUpdateTable={handleUpdateTable}
            onConvertToRange={handleConvertTableToRange}
            onJumpToTable={handleJumpToTable}
            onCopyText={handleCopyTableText}
          />
        )}
      </Suspense>

      {/* Range Filter Column Popover */}
      {openFilterMenu && activeSheet && activeAutoFilter && (
        <FilterPopover
          key={openFilterMenu.col}
          colLabel={colIndexToLetter(openFilterMenu.col)}
          headerText={getCellFilterValue(
            activeSheet,
            evaluated,
            activeAutoFilter.range.minRow,
            openFilterMenu.col,
          )}
          anchorRect={openFilterMenu.rect}
          options={filterMenuOptions}
          selectedValues={activeAutoFilter.columns[openFilterMenu.col]}
          onApply={(values) => handleApplyColumnFilter(openFilterMenu.col, values)}
          onSort={(asc) => handleSortFilteredRange(openFilterMenu.col, asc)}
          onClose={() => setOpenFilterMenu(null)}
        />
      )}

      {/* Offline Banner */}
      <OfflineIndicator />

      {/* Toast Feedback */}
      {toast && (
        <div
          className={`fixed bottom-12 left-1/2 -translate-x-1/2 z-50 flex items-center gap-2 rounded-lg px-3.5 py-2 text-xs font-medium shadow-lg ${
            toast.tone === 'err' ? 'bg-red-700 text-white' : 'bg-slate-900 text-white'
          }`}
        >
          <span>{toast.text}</span>
          <button
            type="button"
            onClick={() => setToast(null)}
            className="opacity-70 hover:opacity-100 cursor-pointer"
            aria-label="Dismiss"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}
    </div>
  );
}

function buildSheetFromQueryResult(
  result: SqliteQueryResult,
  tabName: string,
  sqlSource?: SheetSqlSource,
  tableName?: string,
  createAsTable = true,
): SheetData {
  const allRows = [result.columns, ...result.rows];
  const built = rowsToSheet(allRows, tabName);

  // Auto-size columns from content
  const colWidths: Record<number, number> = {};
  result.columns.forEach((col, c) => {
    const key = cellKey(0, c);
    built.cells[key] = createAsTable
      ? { raw: col }
      : {
          raw: col,
          style: {
            bold: true,
            bg: '#ECFDF5',
            color: '#065F46',
            borders: { bottom: '#0D6E52' },
          },
        };
    let maxLen = col.length;
    const sampleLimit = Math.min(result.rows.length, 40);
    for (let r = 0; r < sampleLimit; r++) {
      maxLen = Math.max(maxLen, (result.rows[r][c] || '').length);
    }
    colWidths[c] = Math.min(260, Math.max(100, Math.round(maxLen * 8 + 24)));
  });
  built.colWidths = colWidths;
  built.frozenRows = 1;

  if (createAsTable && result.columns.length > 0) {
    const tblId = createTableId();
    const effectiveName = tableName || suggestTableNameFromLabel(tabName);
    const linkedSource: SheetSqlSource | undefined = sqlSource
      ? { ...sqlSource, tableId: tblId, tableName: effectiveName }
      : undefined;
    const tableRange: NormalizedRange = {
      minRow: 0,
      maxRow: Math.max(1, result.rows.length),
      minCol: 0,
      maxCol: result.columns.length - 1,
    };
    const table: SheetTable = {
      id: tblId,
      name: effectiveName,
      range: tableRange,
      hasHeaders: true,
      bandedRows: true,
      showTotalsRow: false,
      style: 'emerald',
      ...(linkedSource ? { sqlSource: linkedSource } : {}),
    };
    built.tables = [table];
    if (linkedSource) {
      built.sqlSource = linkedSource;
    }
  } else if (sqlSource) {
    built.sqlSource = sqlSource;
  }

  return built;
}

function findEntryByPath(items: WorkspaceEntry[], targetPath: string): WorkspaceEntry | null {
  const normalized = targetPath.replace(/^\/+/, '');
  for (const item of items) {
    if (item.path === normalized) return item;
    if (item.type === 'directory' && item.children) {
      const nested = findEntryByPath(item.children, normalized);
      if (nested) return nested;
    }
  }
  return null;
}

function findFirstSpreadsheet(items: WorkspaceEntry[]): WorkspaceEntry | null {
  for (const item of items) {
    if (item.type === 'file' && (item.kind === 'workbook' || item.kind === 'csv' || item.kind === 'tsv')) {
      return item;
    }
  }
  for (const item of items) {
    if (item.type === 'directory' && item.children) {
      const nested = findFirstSpreadsheet(item.children);
      if (nested) return nested;
    }
  }
  return null;
}

function findAllSqliteFiles(items: WorkspaceEntry[]): WorkspaceEntry[] {
  const out: WorkspaceEntry[] = [];
  for (const item of items) {
    if (item.type === 'file' && item.kind === 'sqlite') {
      out.push(item);
    } else if (item.type === 'directory' && item.children) {
      out.push(...findAllSqliteFiles(item.children));
    }
  }
  return out;
}
