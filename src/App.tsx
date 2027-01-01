import {
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowLeftRight,
  ArrowUpZA,
  BarChart3,
  BookOpen,
  Calendar,
  Check,
  ChevronDown,
  ChevronDownSquare,
  ChevronRight,
  ClipboardPaste,
  Code2,
  Columns3,
  Copy,
  Database,
  Eraser,
  FileCode2,
  FileSpreadsheet,
  FileText,
  Filter,
  FolderOpen,
  FunctionSquare,
  HelpCircle,
  LayoutDashboard,
  Link2,
  ListPlus,
  Lock,
  Maximize2,
  Menu,
  Merge,
  MessageSquare,
  MessageSquarePlus,
  Moon,
  PanelLeft,
  PanelLeftClose,
  PanelLeftOpen,
  PanelRight,
  Pencil,
  Pin,
  Plus,
  RefreshCw,
  RemoveFormatting,
  RotateCcw,
  Rows3,
  Save,
  SaveAll,
  Scissors,
  Share2,
  Shield,
  Split,
  Sun,
  Table2,
  TableProperties,
  Tag,
  Trash2,
  Unlink2,
  X,
} from 'lucide-react';
import React, { Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CellCommentPopover, CommentHoverCard } from './components/CellCommentPopover';
import { CellDropdownPopover } from './components/CellDropdownPopover';
import { ContextMenu, type ContextMenuItem } from './components/ContextMenu';
import { createDefaultDashboardTextBox } from './components/DashboardTextBoxCard';
import { clampTextBoxLayout } from './components/FloatingTextBoxesLayer';
import {
  ProtectionModal,
  UnlockProtectionModal,
  type ProtectionModalInitialRequest,
} from './components/ProtectionModal';
import type { DropdownFromRangeCommitPayload } from './components/DropdownFromRangeModal';
import { FileSidebar } from './components/FileSidebar';
import { FilterPopover } from './components/FilterPopover';
import {
  TableColumnFormatPopover,
  getTableFormatMeta,
} from './components/TableColumnFormatPopover';
import {
  countOpenWorkbookComments,
  createCommentId,
  loadSavedCommentAuthor,
  saveCommentAuthor,
  shiftCommentsOnDeleteCols,
  shiftCommentsOnDeleteRows,
  shiftCommentsOnInsertCol,
  shiftCommentsOnInsertRow,
} from './spreadsheet/commentUtils';
import {
  formatCellRefWithLocks,
  shiftConditionalFormatsOnDeleteCol,
  shiftConditionalFormatsOnDeleteRow,
  shiftConditionalFormatsOnInsertCol,
  shiftConditionalFormatsOnInsertRow,
} from './spreadsheet/conditionalFormatUtils';
import {
  type DistinctValuesExtraction,
  computeDropdownUsageCounts,
  createDefaultDropdown,
  createDropdownId,
  createDropdownOptionId,
  extractDistinctValuesFromRanges,
  findDropdownById,
  getDropdownColorPreset,
  pickNextDropdownColor,
} from './spreadsheet/dropdownUtils';
import { FloatingRangePickerBar } from './components/FloatingRangePickerBar';
import { FormatToolbar } from './components/FormatToolbar';
import { FormulaHelperPopup } from './components/FormulaHelperPopup';
import { HomePage } from './components/HomePage';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallButton';
import { SpreadsheetGrid } from './components/SpreadsheetGrid';
import { type SplitPaneHandle, SplitPaneViewer } from './components/SplitPaneViewer';
import { type ModalState, WorkspaceModals } from './components/WorkspaceModals';
import { isTemporalFormat } from './spreadsheet/dateFunctions';
import { resolveCellLink, sanitizeCellLinkUrl } from './spreadsheet/linkUtils';
import {
  type FormulaAutocompleteItem,
  type NamedFunctionHintInfo,
  type NamedRangeHintInfo,
  analyzeFormulaAtCaret,
} from './spreadsheet/formulaDocs';
import {
  createNamedFunctionId,
  normalizeFunctionBody,
  renameNamedFunctionInFormula,
} from './spreadsheet/namedFunctionUtils';
import {
  createNamedRangeId,
  findNamedRangeByName,
  renameNamedRangeInFormula,
  shiftNamedRangesOnDeleteCol,
  shiftNamedRangesOnDeleteRow,
  shiftNamedRangesOnInsertCol,
  shiftNamedRangesOnInsertRow,
} from './spreadsheet/namedRangeUtils';
import {
  type ConditionalFormatDraftSnapshot,
  type NamedRangeDraftSnapshot,
  type PivotModalDraftSnapshot,
  type RangePickDraftSnapshot,
  type RangePickKind,
  type RangePickSession,
  type SheetChartDraftSnapshot,
  formatSheetRefPrefix,
  normalizePickedRange,
} from './spreadsheet/rangePicker';

function lazyWithRetry<T extends React.ComponentType<any>>(
  factory: () => Promise<{ default: T }>,
  cacheKey: string,
): React.LazyExoticComponent<T> {
  return React.lazy(async () => {
    try {
      const mod = await factory();
      try {
        window.sessionStorage.removeItem(`fs-lazy-retry:${cacheKey}`);
      } catch {
        // Ignore storage errors
      }
      return mod;
    } catch (err) {
      // Wait briefly and retry once for transient network / dev-server glitches
      await new Promise((resolve) => setTimeout(resolve, 250));
      try {
        return await factory();
      } catch {
        // If still failing (e.g. stale module hash after update), reload once safely
        try {
          const flag = `fs-lazy-retry:${cacheKey}`;
          if (!window.sessionStorage.getItem(flag)) {
            window.sessionStorage.setItem(flag, '1');
            window.location.reload();
          }
        } catch {
          // Ignore storage errors
        }
        throw err;
      }
    }
  });
}

const ChartsModal = lazyWithRetry(
  () => import('./components/ChartsModal').then((m) => ({ default: m.ChartsModal })),
  'ChartsModal',
);
const CustomFormModal = lazyWithRetry(
  () => import('./components/CustomFormModal').then((m) => ({ default: m.CustomFormModal })),
  'CustomFormModal',
);
const DataEntryModal = lazyWithRetry(
  () => import('./components/DataEntryModal').then((m) => ({ default: m.DataEntryModal })),
  'DataEntryModal',
);
const FunctionDocsModal = lazyWithRetry(
  () => import('./components/FunctionDocsModal').then((m) => ({ default: m.FunctionDocsModal })),
  'FunctionDocsModal',
);
const ShareModal = lazyWithRetry(
  () => import('./components/ShareModal').then((m) => ({ default: m.ShareModal })),
  'ShareModal',
);
const SqliteExplorerModal = lazyWithRetry(
  () => import('./components/SqliteExplorerModal').then((m) => ({ default: m.SqliteExplorerModal })),
  'SqliteExplorerModal',
);
const SqlNewColumnsModal = lazyWithRetry(
  () => import('./components/SqlNewColumnsModal').then((m) => ({ default: m.SqlNewColumnsModal })),
  'SqlNewColumnsModal',
);
const SqlQueryInspectorModal = lazyWithRetry(
  () =>
    import('./components/SqlQueryInspectorModal').then((m) => ({
      default: m.SqlQueryInspectorModal,
    })),
  'SqlQueryInspectorModal',
);
const SqlIdeWorkspace = lazyWithRetry(
  () =>
    import('./components/SqlIdeWorkspace').then((m) => ({
      default: m.SqlIdeWorkspace,
    })),
  'SqlIdeWorkspace',
);
const SplitSqlPane = lazyWithRetry(
  () =>
    import('./components/SplitSqlPane').then((m) => ({
      default: m.SplitSqlPane,
    })),
  'SplitSqlPane',
);
const SqlFileLinkModal = lazyWithRetry(
  () =>
    import('./components/SqlFileLinkModal').then((m) => ({
      default: m.SqlFileLinkModal,
    })),
  'SqlFileLinkModal',
);
const TableModal = lazyWithRetry(
  () => import('./components/TableModal').then((m) => ({ default: m.TableModal })),
  'TableModal',
);
const PivotTableModal = lazyWithRetry(
  () => import('./components/PivotTableModal').then((m) => ({ default: m.PivotTableModal })),
  'PivotTableModal',
);
const PivotEditorDrawer = lazyWithRetry(
  () => import('./components/PivotEditorDrawer').then((m) => ({ default: m.PivotEditorDrawer })),
  'PivotEditorDrawer',
);
const DashboardView = lazyWithRetry(
  () => import('./components/DashboardView').then((m) => ({ default: m.DashboardView })),
  'DashboardView',
);
const SendToSqliteModal = lazyWithRetry(
  () => import('./components/SendToSqliteModal').then((m) => ({ default: m.SendToSqliteModal })),
  'SendToSqliteModal',
);
const CommentsPanel = lazyWithRetry(
  () => import('./components/CommentsPanel').then((m) => ({ default: m.CommentsPanel })),
  'CommentsPanel',
);
const DropdownManagerBar = lazyWithRetry(
  () => import('./components/DropdownManagerBar').then((m) => ({ default: m.DropdownManagerBar })),
  'DropdownManagerBar',
);
const DropdownFromRangeModal = lazyWithRetry(
  () =>
    import('./components/DropdownFromRangeModal').then((m) => ({
      default: m.DropdownFromRangeModal,
    })),
  'DropdownFromRangeModal',
);
const NameManagerModal = lazyWithRetry(
  () => import('./components/NameManagerModal').then((m) => ({ default: m.NameManagerModal })),
  'NameManagerModal',
);
const ConditionalFormatModal = lazyWithRetry(
  () =>
    import('./components/ConditionalFormatModal').then((m) => ({
      default: m.ConditionalFormatModal,
    })),
  'ConditionalFormatModal',
);
const LinkModal = lazyWithRetry(
  () => import('./components/LinkModal').then((m) => ({ default: m.LinkModal })),
  'LinkModal',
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
  DEFAULT_COL_WIDTH,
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
  adjustFormulaForDelete,
  adjustFormulaForInsert,
  shiftFormula,
} from './spreadsheet/formulaEngine';
import type {
  BorderPreset,
  CellAddress,
  CellBorders,
  CellCommentThread,
  CellData,
  CellDropdown,
  CellStyle,
  ChartLayout,
  DashboardConfig,
  DashboardWidgetRef,
  HorizontalAlign,
  EvalValue,
  NamedFunction,
  NamedFunctionParam,
  NamedRange,
  CustomDataEntryForm,
  DashboardTextBox,
  NormalizedRange,
  NumberFormatType,
  OpenDocument,
  PivotSource,
  ProtectionRule,
  SelectionRange,
  SheetChart,
  SheetData,
  SheetPivotTable,
  SheetSqlSource,
  SheetTable,
  SheetTextBox,
  StorageBackend,
  TableCalculatedField,
  TableMetric,
  TableStyleId,
  WorkbookData,
  WorkspaceEntry,
} from './spreadsheet/types';
import { buildCustomFormSubmissionPayloads } from './spreadsheet/customFormUtils';
import {
  countActiveProtections,
  findActiveCellProtection,
  findActiveRangeProtection,
  findActiveSheetProtection,
  findActiveWorkbookProtection,
  findExactRangeProtection,
  findSheetOnlyProtection,
  formatProtectionTargetLabel,
  isSheetTabProtected,
} from './spreadsheet/protectionUtils';
import {
  NEW_SHEET_DEST_ID,
  checkPivotDestinationOverlap,
  clearPivotFromSheet,
  clonePivotTable,
  createPivotId,
  findPivotAt,
  getPivotBounds,
  pivotResultToMatrix,
  shiftPivotsOnDeleteCol,
  shiftPivotsOnDeleteRow,
  shiftPivotsOnInsertCol,
  shiftPivotsOnInsertRow,
  syncAllPivotsInWorkbook,
  syncTableMetricReferences,
  type PivotComputationResult,
} from './spreadsheet/pivotTableUtils';
import { moveSheetRange } from './spreadsheet/moveRangeUtils';
import {
  TABLE_THEME_LIST,
  applyColumnDropdownsForRows,
  applyColumnFormatsForRows,
  buildDefaultTotalFormula,
  buildWorkbookTableAutocompleteList,
  cleanCalculatedFieldsMap,
  cleanColumnDropdownsMap,
  cleanColumnFormatsMap,
  createTableId,
  extendTablesForBottomRange,
  fillCalculatedFieldsForRows,
  findCalculatedFieldTemplate,
  findOverlappingTable,
  findTableAt,
  formatRangeA1,
  formatThisRowRangeRef,
  formatThisRowRef,
  getTableColumnDropdown,
  getTableColumnFields,
  getTableColumnFormat,
  getTableDataBounds,
  isTableColumnCalculated,
  renameTableInFormula,
  shiftTablesOnDeleteCol,
  shiftTablesOnDeleteRow,
  shiftTablesOnInsertCol,
  shiftTablesOnInsertRow,
  suggestTableNameFromLabel,
} from './spreadsheet/tableUtils';
import {
  cloneChartForSheetCopy,
  collectChartReferencedSheetIds,
  computeDefaultChartLayout,
  duplicateChart,
  getNextChartZIndex,
  shiftChartsOnDelete,
  shiftChartsOnInsert,
  shiftDashboardChartsOnDelete,
  shiftDashboardChartsOnInsert,
} from './spreadsheet/chartUtils';
import {
  applyReplaceAll,
  applyReplaceSingle,
  findAllMatches,
  type FindMatchItem,
  type FindReplaceOptions,
} from './spreadsheet/findReplace';
import {
  deriveSqlDumpFileName,
  findDuplicateQueryColumns,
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
  createWorkspaceSqlFile,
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
  rebindSavedRootFolder,
  removeSavedRootFolder,
  requestDirPermission,
  requestPersistentStorage,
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
  const [gridZoom, setGridZoom] = useState<number>(() => {
    if (typeof window === 'undefined') return 100;
    try {
      const saved = Number(window.localStorage.getItem('foliosheets-grid-zoom'));
      if (Number.isFinite(saved) && saved >= 50 && saved <= 200) return Math.round(saved);
    } catch {
      // ignore storage errors
    }
    return 100;
  });
  const [showFormulaBar, setShowFormulaBar] = useState<boolean>(() => {
    if (typeof window === 'undefined') return true;
    try {
      return window.localStorage.getItem('foliosheets-show-formula-bar') !== 'false';
    } catch {
      return true;
    }
  });
  const [isInitializing, setIsInitializing] = useState(true);
  const [showHome, setShowHome] = useState(true);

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
  const [selectedRows, setSelectedRows] = useState<number[]>([]);
  const [editingCell, setEditingCell] = useState<CellAddress | null>(null);
  const [editValue, setEditValue] = useState('');
  const [addressDraft, setAddressDraft] = useState('A1');
  const [showFnMenu, setShowFnMenu] = useState(false);

  // Sheet Tab Renaming & Reordering
  const [renamingSheetId, setRenamingSheetId] = useState<string | null>(null);
  const [sheetRenameDraft, setSheetRenameDraft] = useState('');
  const [draggingSheetId, setDraggingSheetId] = useState<string | null>(null);
  const [sheetDropTarget, setSheetDropTarget] = useState<{
    sheetId: string;
    side: 'before' | 'after';
  } | null>(null);
  const sheetTabsBarRef = useRef<HTMLDivElement>(null);
  const sheetTouchDragRef = useRef<{
    sheetId: string;
    startX: number;
    startY: number;
    active: boolean;
    timer: number | null;
    target: { sheetId: string; side: 'before' | 'after' } | null;
  } | null>(null);

  // Theme
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    try {
      return localStorage.getItem('foliosheets-theme') === 'dark';
    } catch {
      return false;
    }
  });

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
    try {
      localStorage.setItem('foliosheets-theme', darkMode ? 'dark' : 'light');
    } catch {
      // Storage unavailable
    }
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', darkMode ? '#0F172A' : '#0D6E52');
  }, [darkMode]);

  // Modals & Toast
  const [modal, setModal] = useState<ModalState>({ type: 'none' });
  const [shareModalOpen, setShareModalOpen] = useState(false);
  const [chartsOpen, setChartsOpen] = useState(false);
  const [dataEntryOpen, setDataEntryOpen] = useState(false);
  const [customFormModalState, setCustomFormModalState] = useState<{
    open: boolean;
    formId: string | null;
    view: 'list' | 'fill' | 'create';
  }>({ open: false, formId: null, view: 'list' });
  const [tableModalState, setTableModalState] = useState<{
    open: boolean;
    mode: 'create' | 'add-row' | 'add-field' | 'manage';
    tableId?: string | null;
  }>({ open: false, mode: 'create', tableId: null });
  const [pivotModalState, setPivotModalState] = useState<{
    open: boolean;
    mode: 'create' | 'change-source' | 'move' | 'copy';
    defaultTableId?: string | null;
    editingPivot?: SheetPivotTable | null;
    editingPivotSheetId?: string | null;
  }>({ open: false, mode: 'create', defaultTableId: null, editingPivot: null, editingPivotSheetId: null });
  const [pivotEditorId, setPivotEditorId] = useState<string | null>(null);
  const [sendToSqliteState, setSendToSqliteState] = useState<{
    open: boolean;
    sourceKind: 'table' | 'range';
    tableId?: string | null;
    range?: NormalizedRange | null;
    tableSelectionOnly?: boolean;
  }>({ open: false, sourceKind: 'range', tableId: null, range: null, tableSelectionOnly: false });
  const [contextMenu, setContextMenu] = useState<{
    x: number;
    y: number;
    target:
      | { kind: 'cell'; row: number; col: number }
      | { kind: 'col-header'; col: number }
      | { kind: 'row-header'; row: number }
      | { kind: 'corner' }
      | { kind: 'sheet-tab'; sheetId: string }
      | { kind: 'chart'; chartId: string }
      | { kind: 'textbox'; textBoxId: string };
  } | null>(null);
  const [selectedChartId, setSelectedChartId] = useState<string | null>(null);
  const [editingChartId, setEditingChartId] = useState<string | null>(null);
  const [selectedTextBoxId, setSelectedTextBoxId] = useState<string | null>(null);
  const [editingTextBoxId, setEditingTextBoxId] = useState<string | null>(null);
  const [textBoxClipboard, setTextBoxClipboard] = useState<{
    sourceSheetId: string;
    item: SheetTextBox;
  } | null>(null);
  const textBoxClipboardRef = useRef<{ sourceSheetId: string; item: SheetTextBox } | null>(null);
  textBoxClipboardRef.current = textBoxClipboard;
  const [protectionModalState, setProtectionModalState] = useState<{
    open: boolean;
    initialRequest: ProtectionModalInitialRequest | null;
  }>({ open: false, initialRequest: null });
  const [unlockPrompt, setUnlockPrompt] = useState<{
    rule: ProtectionRule;
    actionLabel: string;
  } | null>(null);
  const [rangePickSession, setRangePickSession] = useState<RangePickSession | null>(null);
  const [pendingSheetChartDraft, setPendingSheetChartDraft] =
    useState<SheetChartDraftSnapshot | null>(null);
  const [pendingPivotDraft, setPendingPivotDraft] =
    useState<PivotModalDraftSnapshot | null>(null);
  const [pendingDashRestore, setPendingDashRestore] = useState<{
    sheetId: string;
    snapshot: RangePickDraftSnapshot;
  } | null>(null);
  const [editSelectAllSeq, setEditSelectAllSeq] = useState(0);
  const [dropdownManagerOpen, setDropdownManagerOpen] = useState(false);
  const [nameManagerOpen, setNameManagerOpen] = useState(false);
  const [nameManagerCreateSeed, setNameManagerCreateSeed] = useState<{
    sheetId: string;
    range: NormalizedRange;
    suggestedName?: string;
  } | null>(null);
  const [pendingNameManagerDraft, setPendingNameManagerDraft] =
    useState<NamedRangeDraftSnapshot | null>(null);
  const [conditionalFormatOpen, setConditionalFormatOpen] = useState(false);
  const [pendingConditionalDraft, setPendingConditionalDraft] =
    useState<ConditionalFormatDraftSnapshot | null>(null);
  const [linkModalState, setLinkModalState] = useState<{
    open: boolean;
    addr: CellAddress | null;
    sheetId: string | null;
  }>({ open: false, addr: null, sheetId: null });
  const [commentsPanelOpen, setCommentsPanelOpen] = useState(false);
  const [commentAuthor, setCommentAuthor] = useState<string>(() => loadSavedCommentAuthor());
  const [activeCommentTarget, setActiveCommentTarget] = useState<{
    sheetId: string;
    row: number;
    col: number;
    rect: DOMRect;
  } | null>(null);
  const [hoverCommentTarget, setHoverCommentTarget] = useState<{
    sheetId: string;
    row: number;
    col: number;
    rect: DOMRect;
  } | null>(null);
  const activeCommentTargetRef = useRef(activeCommentTarget);
  activeCommentTargetRef.current = activeCommentTarget;
  const hoverCommentShowTimerRef = useRef<number | null>(null);
  const hoverCommentHideTimerRef = useRef<number | null>(null);
  const commentJumpTimersRef = useRef<number[]>([]);
  const [dropdownFromRangeState, setDropdownFromRangeState] = useState<{
    open: boolean;
    mode: 'create' | 'add';
    targetDropdownId: string | null;
    ranges: NormalizedRange[];
    extraction: DistinctValuesExtraction | null;
  }>({
    open: false,
    mode: 'create',
    targetDropdownId: null,
    ranges: [],
    extraction: null,
  });
  const [dropdownAnchorRect, setDropdownAnchorRect] = useState<DOMRect | null>(null);
  const [activeDropdownId, setActiveDropdownId] = useState<string | null>(null);
  const [dismissedCsvDropdownNoticePath, setDismissedCsvDropdownNoticePath] = useState<string | null>(
    null,
  );
  const [cellDropdownPopover, setCellDropdownPopover] = useState<{
    row: number;
    col: number;
    dropdownId: string;
    rect: DOMRect;
  } | null>(null);
  const [functionDocsState, setFunctionDocsState] = useState<{
    open: boolean;
    tab: 'features' | 'functions' | 'shortcuts';
    fnName: string | null;
  }>({ open: false, tab: 'functions', fnName: null });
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
  const [sqlMenuOpen, setSqlMenuOpen] = useState(false);
  const [sqlInspectorState, setSqlInspectorState] = useState<{
    sheetId: string;
    tableId: string | null;
    targetLabel: string;
    source: SheetSqlSource;
  } | null>(null);
  const [editingSqlTarget, setEditingSqlTarget] = useState<{
    sheetId: string;
    tableId: string | null;
    targetLabel: string;
    source: SheetSqlSource;
  } | null>(null);
  const sqlMenuRef = useRef<HTMLDivElement>(null);
  const [pendingSqlNewColumns, setPendingSqlNewColumns] = useState<{
    sheetId: string;
    tableId: string;
    tableName: string;
    sourceFileName: string;
    result: SqliteQueryResult;
    nextSource: SheetSqlSource;
    matchedCount: number;
    preservedManualCount: number;
    newColumns: Array<{ qIdx: number; name: string }>;
    overlappingTableName: string | null;
  } | null>(null);
  const sqliteSessionRef = useRef<SqliteSession | null>(null);
  sqliteSessionRef.current = sqliteSession;

  const [activeSqlDoc, setActiveSqlDoc] = useState<{
    path: string;
    name: string;
    content: string;
    isDirty: boolean;
    saving: boolean;
    backend: StorageBackend;
  } | null>(null);
  const activeSqlDocRef = useRef(activeSqlDoc);
  activeSqlDocRef.current = activeSqlDoc;

  const [sqlFileModalState, setSqlFileModalState] = useState<{
    open: boolean;
    mode: 'insert' | 'link';
    sheetId?: string;
    tableId?: string | null;
    targetLabel?: string;
    initialSqlFilePath?: string | null;
    initialDbSourcePath?: string | null;
    initialDbFileName?: string | null;
  } | null>(null);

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
  const saveDocumentRef = useRef<((targetDoc?: OpenDocument) => Promise<void>) | null>(null);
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
    focus?: CellAddress;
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
  const [openTableFormatMenu, setOpenTableFormatMenu] = useState<{
    tableId: string;
    col: number;
    rect: DOMRect;
  } | null>(null);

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
  const activeSheetRef = useRef(activeSheet);
  activeSheetRef.current = activeSheet;

  // Only re-evaluate formulas when formula-relevant fields change (not on colWidths, rowHeights, charts, filters, or dirty/save state)
  const evalCacheRef = useRef<{
    activeSheetId: string;
    namedRanges: WorkbookData['namedRanges'];
    namedFunctions: WorkbookData['namedFunctions'];
    deps: Array<{
      id: string;
      name: string;
      rowCount: number;
      colCount: number;
      cells: SheetData['cells'];
      tables: SheetData['tables'];
    }>;
    result: ReturnType<typeof evaluateSheetWithSpills>;
  } | null>(null);

  const evalResult = useMemo(() => {
    if (!activeSheet) {
      evalCacheRef.current = null;
      return {
        values: {},
        spilledFrom: {},
        spillRanges: {},
        spillErrors: {},
      };
    }
    const sheets = doc?.workbook.sheets ?? [activeSheet];
    const prev = evalCacheRef.current;
    if (
      prev &&
      prev.activeSheetId === activeSheet.id &&
      prev.namedRanges === doc?.workbook.namedRanges &&
      prev.namedFunctions === doc?.workbook.namedFunctions &&
      prev.deps.length === sheets.length &&
      sheets.every(
        (s, i) =>
          prev.deps[i].id === s.id &&
          prev.deps[i].name === s.name &&
          prev.deps[i].rowCount === s.rowCount &&
          prev.deps[i].colCount === s.colCount &&
          prev.deps[i].cells === s.cells &&
          prev.deps[i].tables === s.tables,
      )
    ) {
      return prev.result;
    }
    const result = evaluateSheetWithSpills(activeSheet, doc?.workbook);
    evalCacheRef.current = {
      activeSheetId: activeSheet.id,
      namedRanges: doc?.workbook.namedRanges,
      namedFunctions: doc?.workbook.namedFunctions,
      deps: sheets.map((s) => ({
        id: s.id,
        name: s.name,
        rowCount: s.rowCount,
        colCount: s.colCount,
        cells: s.cells,
        tables: s.tables,
      })),
      result,
    };
    return result;
  }, [activeSheet, doc?.workbook]);
  const evaluated = evalResult.values;

  // Eval cache for cross-sheet worksheet charts (only re-evaluates external sheets when formula inputs change)
  const chartEvalCacheRef = useRef<{
    namedRanges: WorkbookData['namedRanges'];
    namedFunctions: WorkbookData['namedFunctions'];
    deps: Array<{
      id: string;
      name: string;
      rowCount: number;
      colCount: number;
      cells: SheetData['cells'];
      tables: SheetData['tables'];
    }>;
    cache: Map<string, Record<string, EvalValue>>;
    activeSheetId: string;
    activeEvaluated: Record<string, EvalValue>;
    neededKey: string;
  } | null>(null);

  const chartEvalCache = useMemo(() => {
    const empty = new Map<string, Record<string, EvalValue>>();
    if (!activeSheet) {
      chartEvalCacheRef.current = null;
      return empty;
    }
    const sheets = doc?.workbook.sheets ?? [activeSheet];
    const neededIds = new Set<string>();
    if (chartsOpen || nameManagerOpen) {
      for (const s of sheets) {
        if (!s.dashboard && s.id !== activeSheet.id) neededIds.add(s.id);
      }
    } else if (activeSheet.charts?.length) {
      for (const c of activeSheet.charts) {
        for (const sid of collectChartReferencedSheetIds(c, doc?.workbook, activeSheet.id)) {
          neededIds.add(sid);
        }
      }
    }
    if (activeSheet.conditionalFormats?.length) {
      for (const rule of activeSheet.conditionalFormats) {
        if (!rule.enabled || rule.kind !== 'compare-cell') continue;
        if (rule.refNamedRange) {
          const named = findNamedRangeByName(rule.refNamedRange, doc?.workbook);
          if (named && named.sheetId !== activeSheet.id) neededIds.add(named.sheetId);
        } else if (rule.refSheetId && rule.refSheetId !== activeSheet.id) {
          neededIds.add(rule.refSheetId);
        }
      }
    }
    const neededKey = Array.from(neededIds).sort().join('|');
    const prev = chartEvalCacheRef.current;
    const dataUnchanged =
      prev !== null &&
      prev.namedRanges === doc?.workbook.namedRanges &&
      prev.namedFunctions === doc?.workbook.namedFunctions &&
      prev.deps.length === sheets.length &&
      sheets.every(
        (s, i) =>
          prev.deps[i].id === s.id &&
          prev.deps[i].name === s.name &&
          prev.deps[i].rowCount === s.rowCount &&
          prev.deps[i].colCount === s.colCount &&
          prev.deps[i].cells === s.cells &&
          prev.deps[i].tables === s.tables,
      );

    if (
      dataUnchanged &&
      prev &&
      prev.activeSheetId === activeSheet.id &&
      prev.activeEvaluated === evaluated &&
      prev.neededKey === neededKey
    ) {
      return prev.cache;
    }

    const nextCache = dataUnchanged && prev
      ? new Map(prev.cache)
      : new Map<string, Record<string, EvalValue>>();
    nextCache.set(activeSheet.id, evaluated);

    if (neededIds.size > 0 && doc?.workbook) {
      for (const s of sheets) {
        if (neededIds.has(s.id) && !nextCache.has(s.id)) {
          nextCache.set(s.id, evaluateSheetWithSpills(s, doc.workbook).values);
        }
      }
    }

    chartEvalCacheRef.current = {
      namedRanges: doc?.workbook.namedRanges,
      namedFunctions: doc?.workbook.namedFunctions,
      deps: sheets.map((s) => ({
        id: s.id,
        name: s.name,
        rowCount: s.rowCount,
        colCount: s.colCount,
        cells: s.cells,
        tables: s.tables,
      })),
      cache: nextCache,
      activeSheetId: activeSheet.id,
      activeEvaluated: evaluated,
      neededKey,
    };
    return nextCache;
  }, [activeSheet, evaluated, doc?.workbook, chartsOpen, nameManagerOpen]);

  const workbookTableCount = useMemo(
    () => (doc?.workbook.sheets ?? []).reduce((sum, s) => sum + (s.tables?.length ?? 0), 0),
    [doc?.workbook.sheets],
  );
  const workbookPivotCount = useMemo(
    () => (doc?.workbook.sheets ?? []).reduce((sum, s) => sum + (s.pivots?.length ?? 0), 0),
    [doc?.workbook.sheets],
  );
  const selectedCellPivot: SheetPivotTable | null = useMemo(
    () =>
      activeSheet
        ? findPivotAt(activeSheet.pivots, selection.start.row, selection.start.col) ?? null
        : null,
    [activeSheet, selection.start.row, selection.start.col],
  );
  const editorPivotLocation = useMemo(() => {
    if (!pivotEditorId || !doc) return null;
    for (const s of doc.workbook.sheets) {
      const p = s.pivots?.find((item) => item.id === pivotEditorId);
      if (p) return { pivot: p, sheet: s };
    }
    return null;
  }, [pivotEditorId, doc]);
  const selectedCellPivotRef = useRef<SheetPivotTable | null>(null);
  selectedCellPivotRef.current = selectedCellPivot;
  const rangePickSessionRef = useRef<RangePickSession | null>(null);
  rangePickSessionRef.current = rangePickSession;
  useEffect(() => {
    if (rangePickSessionRef.current) return;
    const targetPivot = selectedCellPivotRef.current;
    if (!targetPivot) return;
    setPivotEditorId((prev) =>
      prev !== null && prev !== targetPivot.id ? targetPivot.id : prev,
    );
  }, [selection.start.row, selection.start.col, activeSheet?.id]);
  const selectedPivotRange: NormalizedRange | null = useMemo(() => {
    if (selectedCellPivot) return getPivotBounds(selectedCellPivot);
    if (editorPivotLocation && activeSheet && editorPivotLocation.sheet.id === activeSheet.id) {
      return getPivotBounds(editorPivotLocation.pivot);
    }
    return null;
  }, [selectedCellPivot, editorPivotLocation, activeSheet]);
  const tableHintsCacheRef = useRef<{
    evalRef: typeof evaluated;
    deps: Array<{ id: string; name: string; cells: SheetData['cells']; tables: SheetData['tables'] }>;
    hints: ReturnType<typeof buildWorkbookTableAutocompleteList>;
  } | null>(null);
  const workbookTableHints = useMemo(() => {
    const sheets = doc?.workbook.sheets ?? [];
    const prev = tableHintsCacheRef.current;
    if (
      prev &&
      prev.evalRef === evaluated &&
      prev.deps.length === sheets.length &&
      sheets.every(
        (s, i) =>
          prev.deps[i].id === s.id &&
          prev.deps[i].name === s.name &&
          prev.deps[i].cells === s.cells &&
          prev.deps[i].tables === s.tables,
      )
    ) {
      return prev.hints;
    }
    const hints = buildWorkbookTableAutocompleteList(doc?.workbook, activeSheet, evaluated);
    tableHintsCacheRef.current = {
      evalRef: evaluated,
      deps: sheets.map((s) => ({ id: s.id, name: s.name, cells: s.cells, tables: s.tables })),
      hints,
    };
    return hints;
  }, [doc?.workbook, activeSheet, evaluated]);
  const workbookNamedRanges = doc?.workbook.namedRanges ?? [];
  const namedRangeHints = useMemo<NamedRangeHintInfo[]>(() => {
    if (!doc || workbookNamedRanges.length === 0) return [];
    const sheetNameById = new Map(doc.workbook.sheets.map((s) => [s.id, s.name]));
    return workbookNamedRanges.map((nr) => ({
      name: nr.name,
      sheetName: sheetNameById.get(nr.sheetId) ?? 'Sheet',
      rangeLabel: formatRangeA1(nr.range),
      ...(nr.comment ? { comment: nr.comment } : {}),
    }));
  }, [doc?.workbook.sheets, workbookNamedRanges]);
  const workbookNamedFunctions = doc?.workbook.namedFunctions ?? [];
  const namedFunctionHints = useMemo<NamedFunctionHintInfo[]>(() => {
    if (workbookNamedFunctions.length === 0) return [];
    return workbookNamedFunctions.map((nf) => ({
      name: nf.name,
      params: nf.params.map((p) => ({
        name: p.name,
        ...(p.optional ? { optional: true } : {}),
        ...(p.description ? { description: p.description } : {}),
      })),
      body: nf.body,
      ...(nf.description ? { description: nf.description } : {}),
    }));
  }, [workbookNamedFunctions]);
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
  const activeCellLinkInfo = useMemo(() => {
    if (!activeSheet || activeSheet.dashboard || !activeCell) return null;
    const display = formatDisplayValue(evaluated[activeKey], activeCell.style);
    return resolveCellLink(
      activeCell,
      display,
      activeSheet,
      evaluated,
      doc?.workbook,
      chartEvalCache,
    );
  }, [activeSheet, activeCell, activeKey, evaluated, doc?.workbook, chartEvalCache]);

  const selectionStats = useMemo(() => {
    if (!activeSheet) return null;
    return getSelectionStats(activeSheet, evaluated, selection);
  }, [activeSheet, evaluated, selection]);

  const activeAutoFilter = activeSheet?.autoFilter;
  const filterColCount = getActiveFilterColumnCount(activeAutoFilter);
  const activeFilterRangeLabel = useMemo(
    () =>
      activeAutoFilter
        ? formatRangeLabel({
            start: {
              row: activeAutoFilter.range.minRow,
              col: activeAutoFilter.range.minCol,
            },
            end: {
              row: activeAutoFilter.range.maxRow,
              col: activeAutoFilter.range.maxCol,
            },
          })
        : null,
    [activeAutoFilter],
  );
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
    if (selectedRows.length > 0) {
      const sorted = Array.from(new Set(selectedRows)).sort((a, b) => a - b);
      const parts: string[] = [];
      let start = sorted[0];
      let end = sorted[0];
      for (let i = 1; i < sorted.length; i++) {
        if (sorted[i] === end + 1) {
          end = sorted[i];
        } else {
          parts.push(start === end ? `${start + 1}` : `${start + 1}:${end + 1}`);
          start = sorted[i];
          end = sorted[i];
        }
      }
      parts.push(start === end ? `${start + 1}` : `${start + 1}:${end + 1}`);
      return parts.join(', ');
    }
    if (activeSheet) {
      const n = normalizeRange(selection);
      if (n.minRow === 0 && n.maxRow === activeSheet.rowCount - 1) {
        return n.minCol === n.maxCol
          ? colIndexToLetter(n.minCol)
          : `${colIndexToLetter(n.minCol)}:${colIndexToLetter(n.maxCol)}`;
      }
      if (n.minCol === 0 && n.maxCol === activeSheet.colCount - 1) {
        return n.minRow === n.maxRow
          ? `${n.minRow + 1}`
          : `${n.minRow + 1}:${n.maxRow + 1}`;
      }
    }
    return formatRangeLabel(selection);
  }, [selectedCols, selectedRows, selection, activeSheet]);

  useEffect(() => {
    setOpenFilterMenu(null);
    setOpenTableFormatMenu(null);
    setCellDropdownPopover(null);
    setSelectedCols([]);
    setSelectedRows([]);
  }, [doc?.path, doc?.workbook.activeSheetId]);

  useEffect(() => {
    setDropdownManagerOpen(false);
    setActiveDropdownId(null);
    setDropdownAnchorRect(null);
  }, [doc?.path]);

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
  const workspaceSqlFiles = useMemo(() => findAllSqlFiles(entries), [entries]);

  const openSqliteFromBytes = useCallback(
    async (
      bytes: ArrayBuffer,
      fileName: string,
      sourcePath: string | null,
      showModal = true,
    ) => {
      if (showModal) setSqliteOpen(true);
      setSqliteLoading(true);
      setSqliteError(null);
      try {
        const nextSession = await SqliteSession.open(bytes, fileName, sourcePath);
        const tables = nextSession.listTables();
        sqliteSessionRef.current?.close();
        setSqliteSession(nextSession);
        setSqliteTables(tables);
        setSqliteDirty(false);
        if (!showModal) {
          showToast(`Connected database “${fileName}”`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Could not open SQLite database file.';
        setSqliteError(msg);
        if (!showModal) showToast(msg, 'err');
      } finally {
        setSqliteLoading(false);
      }
    },
    [showToast],
  );

  const handleSelectWorkspaceDbForIde = useCallback(
    async (entry: WorkspaceEntry) => {
      try {
        const bytes = await readWorkspaceFileBinary(backend, localRoot, entry.path);
        await openSqliteFromBytes(bytes, entry.name, entry.path, false);
      } catch (err) {
        showToast(err instanceof Error ? err.message : `Could not open ${entry.name}`, 'err');
      }
    },
    [backend, localRoot, openSqliteFromBytes, showToast],
  );

  const handlePickLocalDbFileForIde = useCallback(
    async (file: File) => {
      const buf = await file.arrayBuffer();
      await openSqliteFromBytes(buf, file.name, null, false);
    },
    [openSqliteFromBytes],
  );

  const handleSaveSqlDoc = useCallback(
    async (target?: { path: string; name: string; content: string; backend: StorageBackend }) => {
      const sqlDoc = target ?? activeSqlDocRef.current;
      if (!sqlDoc) return;
      for (const deleted of deletedPathsRef.current) {
        if (sqlDoc.path === deleted || sqlDoc.path.startsWith(`${deleted}/`)) return;
      }
      setActiveSqlDoc((prev) =>
        prev && prev.path === sqlDoc.path ? { ...prev, saving: true } : prev,
      );
      try {
        await writeWorkspaceFile(sqlDoc.backend, localRoot, sqlDoc.path, sqlDoc.content);
        setActiveSqlDoc((prev) =>
          prev && prev.path === sqlDoc.path
            ? { ...prev, isDirty: false, saving: false }
            : prev,
        );
        if (!target) showToast(`Saved ${sqlDoc.name}`);
      } catch (err) {
        setActiveSqlDoc((prev) =>
          prev && prev.path === sqlDoc.path ? { ...prev, saving: false } : prev,
        );
        showToast(err instanceof Error ? err.message : `Could not save ${sqlDoc.name}`, 'err');
      }
    },
    [localRoot, showToast],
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

  const handleDownloadSqliteSqlDump = useCallback(
    (mode: 'full' | 'schema') => {
      const active = sqliteSessionRef.current;
      if (!active) return;
      try {
        const includeData = mode === 'full';
        const sql = active.exportSqlDump({ includeData });
        const fileName = deriveSqlDumpFileName(active.fileName, includeData);
        const blob = new Blob([sql], { type: 'application/sql;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
        showToast(
          includeData
            ? `Downloaded full SQL dump: ${fileName}`
            : `Downloaded SQL structure: ${fileName}`,
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Failed to export SQL dump.';
        setSqliteError(msg);
        showToast(msg, 'err');
      }
    },
    [showToast],
  );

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
        if (kind === 'sql') {
          const prevSql = activeSqlDocRef.current;
          if (prevSql && prevSql.isDirty && prevSql.path !== entryPath) {
            await handleSaveSqlDoc(prevSql);
          }
          const prevDoc = docRef.current;
          if (prevDoc && prevDoc.isDirty && !prevDoc.isPreview) {
            await saveDocumentRef.current?.(prevDoc);
          }
          const content = await readWorkspaceFile(useBackend, handle, entryPath);
          setEditingCell(null);
          setOpenFilterMenu(null);
          setOpenTableFormatMenu(null);
          setCellDropdownPopover(null);
          setSqliteOpen(false);
          setShowHome(false);
          setActiveSqlDoc({
            path: entryPath,
            name,
            content,
            isDirty: false,
            saving: false,
            backend: useBackend,
          });
          // Avoid two independent editors targeting the exact same .sql file path
          if (splitFilePathRef.current === entryPath) {
            setSplitFilePath(null);
          }
          return;
        }
        if (kind === 'text') {
          showToast('Only .lgrid.json, .csv, .tsv, .sql, and SQLite .db files can be opened', 'err');
          return;
        }
        if (autoSaveTimerRef.current !== null) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
        const prevSql = activeSqlDocRef.current;
        if (prevSql && prevSql.isDirty) {
          await handleSaveSqlDoc(prevSql);
        }
        const prevDoc = docRef.current;
        if (prevDoc && prevDoc.isDirty && !prevDoc.isPreview) {
          await saveDocumentRef.current?.(prevDoc);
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

        setActiveSqlDoc(null);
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
        setOpenFilterMenu(null);
        setOpenTableFormatMenu(null);
        setCellDropdownPopover(null);
        setActiveCommentTarget(null);
        setHoverCommentTarget(null);
        setDropdownManagerOpen(false);
        setActiveDropdownId(null);
        setDropdownAnchorRect(null);
        setConfirmDiscardPreview(false);
        setMissingLinkPath(null);
        setSelection(nextSelection);
        setSaveState('saved');
        await saveLastOpenedPath(useBackend, entryPath);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not open file', 'err');
      }
    },
    [backend, localRoot, showToast, openSqliteFromBytes, handleSaveSqlDoc],
  );

  const openSplitFile = useCallback(
    async (entryPath: string, side: 'left' | 'right') => {
      const name = baseNameOf(entryPath);
      const kind = classifyFileKind(name);
      if (kind !== 'workbook' && kind !== 'csv' && kind !== 'tsv' && kind !== 'sql') {
        showToast('Only .lgrid.json, .csv, .tsv, and .sql files can open in split screen', 'err');
        return;
      }
      const isMainSql =
        activeSqlDocRef.current !== null && activeSqlDocRef.current.path === entryPath;
      const isMainWorkbook =
        activeSqlDocRef.current === null && doc && !doc.isPreview && doc.path === entryPath;
      if (isMainSql || isMainWorkbook) {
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
    const run = async () => {
      await splitPaneRef.current?.flushSave();
      setSplitSide((prev) => (prev === 'left' ? 'right' : 'left'));
      setSplitRatio((prev) => Math.max(0.25, Math.min(0.75, 1 - prev)));
    };
    void run();
  }, []);

  const handleCloseSplit = useCallback(() => {
    const run = async () => {
      const ref = splitPaneRef.current;
      if (ref) {
        await Promise.race([
          ref.flushSave().catch(() => {}),
          new Promise<void>((resolve) => {
            window.setTimeout(resolve, 1200);
          }),
        ]);
      }
      setSplitFilePath(null);
    };
    void run();
  }, []);

  const handlePromoteSplitToMain = useCallback(
    async (entryPath: string, chartId?: string) => {
      const ref = splitPaneRef.current;
      if (ref) {
        await Promise.race([
          ref.flushSave().catch(() => {}),
          new Promise<void>((resolve) => {
            window.setTimeout(resolve, 1200);
          }),
        ]);
      }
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

  const handleClosePrimarySplitPane = useCallback(() => {
    const targetSplit = splitFilePathRef.current;
    if (!targetSplit) return;
    const run = async () => {
      if (activeSqlDocRef.current?.isDirty) {
        await Promise.race([
          handleSaveSqlDoc(activeSqlDocRef.current).catch(() => {}),
          new Promise<void>((resolve) => {
            window.setTimeout(resolve, 1200);
          }),
        ]);
      } else if (docRef.current?.isDirty && !docRef.current.isPreview && saveDocumentRef.current) {
        await Promise.race([
          saveDocumentRef.current(docRef.current).catch(() => {}),
          new Promise<void>((resolve) => {
            window.setTimeout(resolve, 1200);
          }),
        ]);
      }
      await handlePromoteSplitToMain(targetSplit);
    };
    void run();
  }, [handlePromoteSplitToMain, handleSaveSqlDoc]);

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
  saveDocumentRef.current = saveDocument;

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
      autoSaveTimerRef.current = null;
      void saveDocument(doc);
    }, 650);
    return () => {
      if (autoSaveTimerRef.current) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
    };
  }, [doc, saveDocument]);

  // Flush pending dirty document immediately when the tab is hidden or closing
  useEffect(() => {
    const flushOnExit = () => {
      const sqlDoc = activeSqlDocRef.current;
      if (sqlDoc && sqlDoc.isDirty) {
        void handleSaveSqlDoc(sqlDoc);
      }
      const current = docRef.current;
      if (!current || !current.isDirty || current.isPreview) return;
      if (autoSaveTimerRef.current !== null) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      void saveDocumentRef.current?.(current);
    };
    const handleVisibilityChange = () => {
      if (document.visibilityState === 'hidden') flushOnExit();
    };
    window.addEventListener('pagehide', flushOnExit);
    document.addEventListener('visibilitychange', handleVisibilityChange);
    return () => {
      window.removeEventListener('pagehide', flushOnExit);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
    };
  }, [handleSaveSqlDoc]);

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
        const [initialActiveRootId, legacySavedHandle, lastOpened] = await Promise.all([
          getActiveRootFolderId(),
          getSavedRootHandle(),
          getLastOpenedPath(),
        ]);
        const matchedActiveRoot = initialActiveRootId
          ? initialRoots.find((r) => r.id === initialActiveRootId) ?? null
          : null;
        const savedHandle = matchedActiveRoot?.handle ?? legacySavedHandle ?? null;
        const isMobileSession =
          typeof window !== 'undefined' &&
          (window.matchMedia('(max-width: 767px)').matches ||
            window.matchMedia('(pointer: coarse)').matches ||
            /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent));
        const skipAutoReopenLocalRoot = isMobileSession && !initialTarget;
        if (active) {
          setSavedRoots(initialRoots);
          setActiveRootId(skipAutoReopenLocalRoot ? null : initialActiveRootId);
        }
        if (initialRoots.length > 0 && supportsLocalFolderAccess()) {
          void requestPersistentStorage();
        }
        let activePendingHandle: FileSystemDirectoryHandle | null = null;

        if (savedHandle && !skipAutoReopenLocalRoot) {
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
              let list: WorkspaceEntry[] = [];
              let localReadable = false;
              try {
                list = await listWorkspaceTree('local', savedHandle);
                localReadable = true;
              } catch {
                // Folder may have been moved/deleted/unmounted — fall back to Browser Workspace
                // while keeping the saved folder listed so user can re-link or remove it.
                if (active) {
                  setLocalRoot(null);
                  setBackend('browser');
                  setPendingHandle(null);
                  showToast(
                    `Could not access “${savedHandle.name}” — it may have been moved or disconnected.`,
                    'err',
                  );
                }
              }
              if (localReadable && active) {
                setEntries(list);
                if (initialTarget) {
                  const handled = await applyShareTarget(
                    initialTarget,
                    'local',
                    savedHandle,
                    list,
                    false,
                  );
                  if (handled) {
                    setShowHome(false);
                    return;
                  }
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
              }
            } else if (perm === 'denied') {
              await clearSavedRootHandle();
              if (active) setActiveRootId(null);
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
          if (handled) {
            setShowHome(false);
            return;
          }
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
    if (activeSqlDocRef.current?.isDirty) {
      await handleSaveSqlDoc(activeSqlDocRef.current);
    }
    if (activeSqlDocRef.current) {
      setActiveSqlDoc(null);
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
    setOpenTableFormatMenu(null);
    setCellDropdownPopover(null);
    setDropdownManagerOpen(false);
    setActiveDropdownId(null);
    setDropdownAnchorRect(null);
    setHistory([]);
    setFuture([]);
  };

  const handleConnectLocalFolder = async (): Promise<boolean> => {
    let handle: FileSystemDirectoryHandle;
    try {
      handle = await pickLocalRootDirectory();
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') return false;
      if (err instanceof Error && err.name === 'SecurityError') {
        showToast(
          'Local folder picker is blocked in this embedded frame. Open FolioSheets in its own Chrome tab.',
          'err',
        );
        return false;
      }
      showToast('Could not open local folder. Check browser permissions.', 'err');
      return false;
    }

    let persisted = true;
    let activeId = `root-session-${Date.now().toString(36)}`;
    let nextFolders = savedRoots;
    let isExisting = false;

    try {
      const result = await upsertSavedRootFolder(handle);
      if (result.status === 'limit-reached') {
        setSavedRoots(result.folders);
        showToast(
          `Maximum ${MAX_SAVED_ROOT_FOLDERS} root folders saved — remove one to add another`,
          'err',
        );
        return false;
      }
      nextFolders = result.folders;
      activeId = result.active.id;
      isExisting = result.isExisting;
      void requestPersistentStorage();
    } catch {
      persisted = false;
      const sessionEntry: SavedRootFolder = {
        id: activeId,
        name: handle.name || 'Local Folder',
        handle,
        lastUsedAt: Date.now(),
      };
      nextFolders = [...savedRoots.filter((f) => f.id !== activeId), sessionEntry].slice(
        0,
        MAX_SAVED_ROOT_FOLDERS,
      );
    }

    try {
      await flushBeforeRootSwitch();
      setSavedRoots(nextFolders);
      setActiveRootId(activeId);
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
          showToast(
            persisted
              ? `Connected to “${handle.name}” and opened ${found.name}`
              : `Opened “${handle.name}” for this session (browser storage blocked saving it)`,
            persisted ? 'ok' : 'err',
          );
          return true;
        }
      }
      const first = findFirstSpreadsheet(list);
      if (first) {
        await openFile(first.path, 'local', handle);
      } else {
        setDoc(null);
      }
      if (!persisted) {
        showToast(
          `Connected “${handle.name}” for this session only — browser storage blocked saving root folders.`,
          'err',
        );
      } else {
        showToast(
          isExisting
            ? `Switched to “${handle.name}”`
            : `Saved & connected “${handle.name}” (${nextFolders.length}/${MAX_SAVED_ROOT_FOLDERS})`,
        );
      }
      return true;
    } catch (err) {
      showToast(
        err instanceof Error ? err.message : `Could not read “${handle.name}”.`,
        'err',
      );
      return false;
    }
  };

  const handleSelectSavedRoot = async (folder: SavedRootFolder): Promise<boolean> => {
    if (backend === 'local' && activeRootId === folder.id && folder.handle) return true;

    let activeHandle = folder.handle;
    let reboundFolders: SavedRootFolder[] | null = null;

    // If this saved folder's handle was lost/evicted on this machine, let the user re-link it in place
    if (!activeHandle) {
      try {
        const picked = await pickLocalRootDirectory();
        const rebound = await rebindSavedRootFolder(folder.id, picked);
        activeHandle = picked;
        reboundFolders = rebound.folders;
        void requestPersistentStorage();
      } catch (err) {
        if (err instanceof Error && err.name === 'AbortError') return false;
        showToast(
          err instanceof Error && err.name === 'SecurityError'
            ? 'Local folder picker is blocked in this embedded frame. Open FolioSheets in its own Chrome tab.'
            : `Could not re-link “${folder.name}” — remove it and add again.`,
          'err',
        );
        return false;
      }
    }

    try {
      // Call requestPermission directly inside the click gesture so Chromium/Android
      // does not expire transient user activation before showing a prompt (if already
      // granted, Chromium resolves 'granted' immediately with no dialog).
      const perm = await requestDirPermission(activeHandle);
      if (perm !== 'granted') {
        showToast(
          `Access needed for “${folder.name}” — remove and re-add it if access was revoked`,
          'err',
        );
        return false;
      }
      // Verify the folder still exists & is readable before committing the switch
      const list = await listWorkspaceTree('local', activeHandle);
      await flushBeforeRootSwitch();
      let updated = reboundFolders ?? savedRoots;
      try {
        updated = await setActiveRootFolder({ ...folder, handle: activeHandle });
      } catch {
        // Keep session working even if updating metadata failed
      }
      setSavedRoots(updated);
      setActiveRootId(folder.id);
      setLocalRoot(activeHandle);
      setPendingHandle(null);
      pendingLinkTargetRef.current = null;
      setPendingReconnectLink(null);
      setBackend('local');
      setEntries(list);
      const first = findFirstSpreadsheet(list);
      if (first) {
        await openFile(first.path, 'local', activeHandle);
      } else {
        setDoc(null);
      }
      showToast(
        reboundFolders
          ? `Re-linked & switched to “${activeHandle.name}”`
          : `Switched to “${folder.name}”`,
      );
      return true;
    } catch (err) {
      const isMissing = err instanceof Error && err.name === 'NotFoundError';
      showToast(
        isMissing
          ? `“${folder.name}” could not be found — it may have been moved or disconnected.`
          : err instanceof Error
            ? err.message
            : `Could not open “${folder.name}”`,
        'err',
      );
      return false;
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

  const handleReconnectFolder = async (): Promise<boolean> => {
    if (!pendingHandle) return false;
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
          return true;
        }
        setMissingLinkPath(pendingTarget.path);
      }
      const last = await getLastOpenedPath();
      if (last && last.backend === 'local') {
        try {
          await openFile(last.path, 'local', handle);
        } catch {
          const first = findFirstSpreadsheet(list);
          if (first) await openFile(first.path, 'local', handle);
        }
      } else {
        const first = findFirstSpreadsheet(list);
        if (first) await openFile(first.path, 'local', handle);
      }
      void requestPersistentStorage();
      showToast(`Reconnected “${handle.name}”`);
      return true;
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
      return false;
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
        const rawNext = updater(prev.workbook);
        const nextWb = pushHistory ? syncAllPivotsInWorkbook(rawNext) : rawNext;
        return { ...prev, workbook: nextWb, isDirty: true };
      });
    },
    [],
  );

  // Hydrate any legacy/unmaterialized pivot tables once on load
  useEffect(() => {
    if (!doc) return;
    const needsHydration = doc.workbook.sheets.some((s) =>
      s.pivots?.some((p) => !p.lastBounds),
    );
    if (!needsHydration) return;
    setDoc((prev) => {
      if (!prev) return prev;
      const synced = syncAllPivotsInWorkbook(prev.workbook);
      if (synced === prev.workbook) return prev;
      return { ...prev, workbook: synced };
    });
  }, [doc]);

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
        calculatedFields?: Record<number, TableCalculatedField>;
        metrics?: TableMetric[];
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

          // Sync tableAggregate.tableName on worksheet charts and dashboard inline charts on rename
          let nextCharts = s.charts;
          let chartsChanged = false;
          if (isRename && s.charts?.length) {
            const mapped = s.charts.map((c) => {
              if (c.tableAggregate?.tableId === tableId && c.tableAggregate.tableName !== nextName) {
                chartsChanged = true;
                return { ...c, tableAggregate: { ...c.tableAggregate, tableName: nextName } };
              }
              return c;
            });
            if (chartsChanged) nextCharts = mapped;
          }

          let nextDashboard = s.dashboard;
          let dashboardChanged = false;
          if (isRename && s.dashboard) {
            const syncSlots = (slots: NonNullable<SheetData['dashboard']>['slots']) => {
              let changed = false;
              const next = slots.map((slot) => {
                if (
                  slot &&
                  slot.kind === 'inline-chart' &&
                  slot.chart.tableAggregate?.tableId === tableId &&
                  slot.chart.tableAggregate.tableName !== nextName
                ) {
                  changed = true;
                  return {
                    ...slot,
                    chart: {
                      ...slot.chart,
                      tableAggregate: { ...slot.chart.tableAggregate, tableName: nextName },
                    },
                  };
                }
                return slot;
              });
              return changed ? next : slots;
            };
            const syncedTopSlots = syncSlots(s.dashboard.slots);
            let insightsChanged = false;
            const syncedInsights = s.dashboard.insights?.map((ins) => {
              const insSlots = syncSlots(ins.slots);
              if (insSlots !== ins.slots) {
                insightsChanged = true;
                return { ...ins, slots: insSlots };
              }
              return ins;
            });
            if (syncedTopSlots !== s.dashboard.slots || insightsChanged) {
              dashboardChanged = true;
              nextDashboard = {
                ...s.dashboard,
                slots: syncedTopSlots,
                ...(insightsChanged && syncedInsights ? { insights: syncedInsights } : {}),
              };
            }
          }

          if (s.id !== sheetId) {
            if (!cellsCopied && !chartsChanged && !dashboardChanged) return s;
            return {
              ...s,
              ...(cellsCopied ? { cells } : {}),
              ...(chartsChanged ? { charts: nextCharts } : {}),
              ...(dashboardChanged ? { dashboard: nextDashboard } : {}),
            };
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

          let nextCalculatedFields: Record<number, TableCalculatedField> | undefined;
          if (updates.calculatedFields !== undefined) {
            nextCalculatedFields = cleanCalculatedFieldsMap(updates.calculatedFields);
          } else {
            nextCalculatedFields = existing.calculatedFields;
          }
          // Rebase calculated field offsets if table range shifted minCol or shrank maxCol
          if (nextCalculatedFields && updates.range) {
            const colDelta = existing.range.minCol - nextRange.minCol;
            const maxOffset = nextRange.maxCol - nextRange.minCol;
            if (colDelta !== 0 || nextRange.maxCol < existing.range.maxCol) {
              const rebased: Record<number, TableCalculatedField> = {};
              for (const [k, v] of Object.entries(nextCalculatedFields)) {
                const nextOff = Number(k) + colDelta;
                if (nextOff >= 0 && nextOff <= maxOffset) {
                  rebased[nextOff] = v;
                }
              }
              nextCalculatedFields = cleanCalculatedFieldsMap(rebased);
            }
          }
          let nextColumnFormats = existing.columnFormats;
          if (nextColumnFormats && updates.range) {
            const colDelta = existing.range.minCol - nextRange.minCol;
            const maxOffset = nextRange.maxCol - nextRange.minCol;
            if (colDelta !== 0 || nextRange.maxCol < existing.range.maxCol) {
              const rebased: Record<number, NumberFormatType> = {};
              for (const [k, v] of Object.entries(nextColumnFormats)) {
                const nextOff = Number(k) + colDelta;
                if (nextOff >= 0 && nextOff <= maxOffset) {
                  rebased[nextOff] = v;
                }
              }
              nextColumnFormats = cleanColumnFormatsMap(rebased);
            }
          }
          let nextColumnDropdowns = existing.columnDropdowns;
          if (nextColumnDropdowns && updates.range) {
            const colDelta = existing.range.minCol - nextRange.minCol;
            const maxOffset = nextRange.maxCol - nextRange.minCol;
            if (colDelta !== 0 || nextRange.maxCol < existing.range.maxCol) {
              const rebased: Record<number, string> = {};
              for (const [k, v] of Object.entries(nextColumnDropdowns)) {
                const nextOff = Number(k) + colDelta;
                if (nextOff >= 0 && nextOff <= maxOffset) {
                  rebased[nextOff] = v;
                }
              }
              nextColumnDropdowns = cleanColumnDropdownsMap(rebased);
            }
          }
          const {
            calculatedFields: _oldCalc,
            columnFormats: _oldFmt,
            columnDropdowns: _oldDd,
            metrics: _oldMetrics,
            ...existingBase
          } = existing;

          const nextMetrics =
            updates.metrics !== undefined ? updates.metrics : existing.metrics;

          const updatedTable: SheetTable = {
            ...existingBase,
            name: nextName,
            range: nextRange,
            bandedRows:
              updates.bandedRows !== undefined ? updates.bandedRows : existing.bandedRows,
            showTotalsRow: wantTotals,
            style: updates.style !== undefined ? updates.style : existing.style,
            ...(existing.sqlSource
              ? { sqlSource: { ...existing.sqlSource, tableId: existing.id, tableName: nextName } }
              : {}),
            ...(nextCalculatedFields ? { calculatedFields: nextCalculatedFields } : {}),
            ...(nextColumnFormats ? { columnFormats: nextColumnFormats } : {}),
            ...(nextColumnDropdowns ? { columnDropdowns: nextColumnDropdowns } : {}),
            ...(nextMetrics && nextMetrics.length > 0 ? { metrics: nextMetrics } : {}),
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
            ...(chartsChanged ? { charts: nextCharts } : {}),
            ...(dashboardChanged ? { dashboard: nextDashboard } : {}),
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        });
        const nextWb: WorkbookData = { ...wb, sheets };
        return updates.metrics !== undefined
          ? syncTableMetricReferences(nextWb, tableId, updates.metrics)
          : nextWb;
      });

      if (isRename) {
        showToast(`Renamed table "${oldName}" to "${nextName}" and updated formulas`);
      } else {
        showToast(`Updated table "${nextName}"`);
      }
    },
    [activeSheet?.id, doc, evaluated, showToast, updateWorkbook],
  );

  const handleSaveTableMetric = useCallback(
    (sheetId: string, tableId: string, metric: TableMetric) => {
      if (!doc) return;
      const protRule = findActiveSheetProtection(doc.workbook, sheetId);
      if (protRule) {
        setUnlockPrompt({ rule: protRule, actionLabel: 'save a metric on' });
        return;
      }
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const existingTable = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !existingTable) return;

      const prevMetrics = existingTable.metrics ?? [];
      const isUpdate = prevMetrics.some((m) => m.id === metric.id);
      const nextMetrics = isUpdate
        ? prevMetrics.map((m) => (m.id === metric.id ? metric : m))
        : [...prevMetrics, metric];

      updateWorkbook((wb) => {
        const sheets = wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          return {
            ...s,
            tables: (s.tables ?? []).map((t) =>
              t.id === tableId ? { ...t, metrics: nextMetrics } : t,
            ),
          };
        });
        return syncTableMetricReferences({ ...wb, sheets }, tableId, nextMetrics);
      });

      showToast(
        isUpdate
          ? `Updated saved metric "${metric.name}" on "${existingTable.name}"`
          : `Saved metric "${metric.name}" on "${existingTable.name}"`,
      );
    },
    [doc, showToast, updateWorkbook],
  );

  const handleApplyCalculatedFieldFormula = useCallback(
    (sheetId: string, tableId: string, col: number, formula: string, baseRow?: number) => {
      if (!doc) return;
      const trimmed = formula.trim();
      if (!trimmed.startsWith('=')) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const target = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !target) return;

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const liveTable = s.tables?.find((t) => t.id === tableId);
          if (!liveTable || col < liveTable.range.minCol || col > liveTable.range.maxCol) return s;

          const bounds = getTableDataBounds(liveTable);
          const effectiveBaseRow = baseRow ?? (bounds.hasDataRows ? bounds.minRow : liveTable.range.minRow + 1);
          const colOffset = col - liveTable.range.minCol;
          const cells: Record<string, CellData> = { ...s.cells };

          if (bounds.hasDataRows) {
            for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
              const dRow = r - effectiveBaseRow;
              const shifted = dRow === 0 ? trimmed : shiftFormula(trimmed, dRow, 0);
              const k = cellKey(r, col);
              cells[k] = cells[k] ? { ...cells[k], raw: shifted } : { raw: shifted };
            }
          }

          const nextCalculatedFields = cleanCalculatedFieldsMap({
            ...(liveTable.calculatedFields ?? {}),
            [colOffset]: { formula: trimmed, baseRow: effectiveBaseRow },
          });

          return {
            ...s,
            cells,
            tables: (s.tables ?? []).map((t) =>
              t.id === tableId
                ? {
                    ...t,
                    ...(nextCalculatedFields ? { calculatedFields: nextCalculatedFields } : {}),
                  }
                : t,
            ),
          };
        }),
      }));

      showToast(`Applied formula down "${target.name}"`);
    },
    [doc, showToast, updateWorkbook],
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
        fillCalculatedFieldsForRows(target, insertAt, insertAt, cells, shiftFormula, false);
        applyColumnFormatsForRows(target, insertAt, insertAt, cells, { force: false });
        const validDropdownIds = new Set((doc?.workbook.dropdowns ?? []).map((d) => d.id));
        if (validDropdownIds.size > 0 && target.columnDropdowns) {
          applyColumnDropdownsForRows(target, insertAt, insertAt, cells, {
            force: false,
            validDropdownIds,
          });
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
    [activeSheet, doc?.workbook.dropdowns, showToast, updateActiveSheet],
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

          // Carry down formulas for any calculated fields into the newly added/populated row
          fillCalculatedFieldsForRows(liveTable, insertAt, insertAt, cells, shiftFormula, false);
          applyColumnFormatsForRows(liveTable, insertAt, insertAt, cells, { force: false });
          const validDropdownIds = new Set((wb.dropdowns ?? []).map((d) => d.id));
          if (validDropdownIds.size > 0 && liveTable.columnDropdowns) {
            applyColumnDropdownsForRows(liveTable, insertAt, insertAt, cells, {
              force: false,
              validDropdownIds,
            });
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
    (
      sheetId: string,
      tableId: string,
      fieldName: string,
      defaultValue?: string,
      opts?: { isCalculated?: boolean; formula?: string },
    ) => {
      if (!doc) return;
      const cleanName = fieldName.trim();
      if (!cleanName) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const target = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !target) return;

      const defaultTrim = defaultValue?.trim() ?? '';
      const isCalculated = Boolean(opts?.isCalculated);
      const calcFormulaTrim = opts?.formula?.trim() ?? '';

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

          const bounds = getTableDataBounds(liveTable);
          if (isCalculated) {
            const newOffset = newCol - liveTable.range.minCol;
            const baseRow = bounds.hasDataRows ? bounds.minRow : liveTable.range.minRow + 1;
            const nextCalcMap = cleanCalculatedFieldsMap({
              ...(liveTable.calculatedFields ?? {}),
              [newOffset]: calcFormulaTrim.startsWith('=')
                ? { formula: calcFormulaTrim, baseRow }
                : {},
            });
            tables = tables.map((t) =>
              t.id === tableId
                ? { ...t, ...(nextCalcMap ? { calculatedFields: nextCalcMap } : {}) }
                : t,
            );
            if (calcFormulaTrim.startsWith('=') && bounds.hasDataRows) {
              for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
                const dRow = r - baseRow;
                cells[cellKey(r, newCol)] = {
                  raw: dRow === 0 ? calcFormulaTrim : shiftFormula(calcFormulaTrim, dRow, 0),
                };
              }
            }
          } else if (defaultTrim && bounds.hasDataRows) {
            // Optionally populate default value in existing data rows
            for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
              cells[cellKey(r, newCol)] = { raw: defaultTrim };
            }
          }

          // If totals row is active and default value looks numeric, seed a SUM formula
          if (liveTable.showTotalsRow && !isCalculated && defaultTrim) {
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
            Math.max(
              110,
              Math.max(cleanName.length, isCalculated ? calcFormulaTrim.length : defaultTrim.length) * 9 + 32,
            ),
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

      showToast(
        isCalculated
          ? `Added calculated field "${cleanName}" to "${target.name}"`
          : `Added field "${cleanName}" to "${target.name}"`,
      );
    },
    [doc, showToast, updateWorkbook],
  );

  const handleQuickAddTableColumn = useCallback(
    (tableId: string) => {
      if (!activeSheet) return;
      const target = activeSheet.tables?.find((t) => t.id === tableId);
      if (!target) return;
      const existingFields = getTableColumnFields(target, activeSheet, evaluated);
      const usedLower = new Set(existingFields.map((f) => f.key));
      let idx = existingFields.length + 1;
      let fieldName = `Column ${idx}`;
      while (usedLower.has(fieldName.toLowerCase())) {
        idx++;
        fieldName = `Column ${idx}`;
      }
      const headerRow = target.range.minRow;
      const newCol = target.range.maxCol + 1;
      handleAddTableField(activeSheet.id, tableId, fieldName);
      setSelectedCols([]);
      setSelectedRows([]);
      setSelection({
        start: { row: headerRow, col: newCol },
        end: { row: headerRow, col: newCol },
      });
      setEditSelectAllSeq((seq) => seq + 1);
      setEditingCell({ row: headerRow, col: newCol });
      setEditValue(fieldName);
    },
    [activeSheet, evaluated, handleAddTableField],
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

  const handleToggleTableHeaderCalculatedField = useCallback(
    (tableId: string, col: number, enable: boolean) => {
      if (!activeSheet) return;
      const table = activeSheet.tables?.find((t) => t.id === tableId);
      if (!table) return;
      const offset = col - table.range.minCol;
      if (offset < 0 || col > table.range.maxCol) return;

      const fields = getTableColumnFields(table, activeSheet);
      const fieldName = fields.find((f) => f.col === col)?.name ?? colIndexToLetter(col);

      if (enable) {
        const detected = findCalculatedFieldTemplate(table, col, activeSheet.cells);
        const entry: TableCalculatedField = detected
          ? { formula: detected.formula, baseRow: detected.baseRow }
          : {};
        updateActiveSheet((s) => {
          const currentTable = s.tables?.find((t) => t.id === tableId);
          if (!currentTable) return s;
          const nextCalc = cleanCalculatedFieldsMap({
            ...(currentTable.calculatedFields ?? {}),
            [offset]: entry,
          });
          const { calculatedFields: _old, ...rest } = currentTable;
          const updatedTable: SheetTable = {
            ...rest,
            ...(nextCalc ? { calculatedFields: nextCalc } : {}),
          };
          const cells = { ...s.cells };
          if (detected) {
            const bounds = getTableDataBounds(updatedTable);
            if (bounds.hasDataRows) {
              fillCalculatedFieldsForRows(
                updatedTable,
                bounds.minRow,
                bounds.maxRow,
                cells,
                shiftFormula,
                false,
              );
            }
          }
          return {
            ...s,
            cells,
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        });
        showToast(
          detected
            ? `Converted "${fieldName}" to calculated field (${detected.formula})`
            : `Converted "${fieldName}" to calculated field — enter a formula in the first row to carry it down`,
        );
      } else {
        updateActiveSheet((s) => {
          const currentTable = s.tables?.find((t) => t.id === tableId);
          if (!currentTable?.calculatedFields) return s;
          const nextMap = { ...currentTable.calculatedFields };
          delete nextMap[offset];
          const cleaned = cleanCalculatedFieldsMap(nextMap);
          const { calculatedFields: _old, ...rest } = currentTable;
          const updatedTable: SheetTable = {
            ...rest,
            ...(cleaned ? { calculatedFields: cleaned } : {}),
          };
          return {
            ...s,
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        });
        showToast(`Converted "${fieldName}" back to a standard field`);
      }
    },
    [activeSheet, updateActiveSheet, showToast],
  );

  const handleSetTableColumnFormat = useCallback(
    (tableId: string, col: number, numFormat: NumberFormatType) => {
      if (!activeSheet) return;
      const table = activeSheet.tables?.find((t) => t.id === tableId);
      if (!table) return;
      const offset = col - table.range.minCol;
      if (offset < 0 || col > table.range.maxCol) return;

      const fields = getTableColumnFields(table, activeSheet);
      const fieldName = fields.find((f) => f.col === col)?.name ?? colIndexToLetter(col);
      const formatLabel = getTableFormatMeta(numFormat).label;

      updateActiveSheet((s) => {
        const currentTable = s.tables?.find((t) => t.id === tableId);
        if (!currentTable) return s;

        const nextFormatsMap: Record<number, NumberFormatType> = {
          ...(currentTable.columnFormats ?? {}),
        };
        if (numFormat === 'auto') {
          delete nextFormatsMap[offset];
        } else {
          nextFormatsMap[offset] = numFormat;
        }
        const cleanedFormats = cleanColumnFormatsMap(nextFormatsMap);
        const { columnFormats: _oldFmt, ...restTable } = currentTable;
        const updatedTable: SheetTable = {
          ...restTable,
          ...(cleanedFormats ? { columnFormats: cleanedFormats } : {}),
        };

        const cells = { ...s.cells };
        const bounds = getTableDataBounds(updatedTable);
        if (bounds.hasDataRows) {
          applyColumnFormatsForRows(updatedTable, bounds.minRow, bounds.maxRow, cells, {
            onlyCols: [col],
            explicitFormat: numFormat,
            force: true,
          });
        }

        let nextColWidths = s.colWidths;
        if (numFormat === 'datetime' || numFormat === 'timestamp' || numFormat === 'date') {
          const minW = numFormat === 'date' ? 116 : 156;
          const curW = s.colWidths[col] ?? DEFAULT_COL_WIDTH;
          if (curW < minW) {
            nextColWidths = { ...s.colWidths, [col]: minW };
          }
        }

        return {
          ...s,
          cells,
          colWidths: nextColWidths,
          tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
        };
      });

      showToast(
        numFormat === 'auto'
          ? `Reset "${fieldName}" column format to Auto`
          : `Formatted "${fieldName}" column as ${formatLabel}`,
      );
    },
    [activeSheet, updateActiveSheet, showToast],
  );

  const handleSetTableColumnDropdown = useCallback(
    (sheetId: string, tableId: string, col: number, dropdownId: string | null) => {
      if (!doc) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const table = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !table) return;
      const offset = col - table.range.minCol;
      if (offset < 0 || col > table.range.maxCol) return;

      const ddObj = dropdownId
        ? findDropdownById(doc.workbook.dropdowns, dropdownId)
        : undefined;
      if (dropdownId && !ddObj) return;

      const fields = getTableColumnFields(table, targetSheet);
      const fieldName = fields.find((f) => f.col === col)?.name ?? colIndexToLetter(col);

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const currentTable = s.tables?.find((t) => t.id === tableId);
          if (!currentTable) return s;

          const nextDropdownsMap: Record<number, string> = {
            ...(currentTable.columnDropdowns ?? {}),
          };
          if (!dropdownId) {
            delete nextDropdownsMap[offset];
          } else {
            nextDropdownsMap[offset] = dropdownId;
          }
          const cleanedDropdowns = cleanColumnDropdownsMap(nextDropdownsMap);
          const { columnDropdowns: _oldDd, ...restTable } = currentTable;
          const updatedTable: SheetTable = {
            ...restTable,
            ...(cleanedDropdowns ? { columnDropdowns: cleanedDropdowns } : {}),
          };

          const cells = { ...s.cells };
          const bounds = getTableDataBounds(updatedTable);
          if (bounds.hasDataRows) {
            applyColumnDropdownsForRows(updatedTable, bounds.minRow, bounds.maxRow, cells, {
              onlyCols: [col],
              explicitDropdownId: dropdownId,
              force: true,
            });
          }

          return {
            ...s,
            cells,
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        }),
      }));

      showToast(
        ddObj
          ? `Set “${fieldName}” to use “${ddObj.name}” dropdown`
          : `Removed dropdown field from “${fieldName}”`,
      );
    },
    [doc, updateWorkbook, showToast],
  );

  const handleCreateTableColumnDropdown = useCallback(
    (
      sheetId: string,
      tableId: string,
      col: number,
      rawName: string,
      rawOptions: string[],
    ): string | null => {
      if (!doc) return null;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === sheetId);
      const table = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !table) return null;
      const offset = col - table.range.minCol;
      if (offset < 0 || col > table.range.maxCol) return null;

      const fields = getTableColumnFields(table, targetSheet);
      const fieldName = fields.find((f) => f.col === col)?.name ?? colIndexToLetter(col);
      const existingNames = new Set(
        (doc.workbook.dropdowns ?? []).map((d) => d.name.trim().toLowerCase()),
      );
      let name = rawName.trim() || fieldName || 'Dropdown';
      if (existingNames.has(name.toLowerCase())) {
        let suffix = 2;
        while (existingNames.has(`${name} ${suffix}`.toLowerCase())) suffix++;
        name = `${name} ${suffix}`;
      }

      const seenOpts = new Set<string>();
      const cleanedOptionLabels: string[] = [];
      for (const opt of rawOptions) {
        const label = opt.trim();
        if (!label) continue;
        const lower = label.toLowerCase();
        if (seenOpts.has(lower)) continue;
        seenOpts.add(lower);
        cleanedOptionLabels.push(label);
      }

      const created: CellDropdown = {
        id: createDropdownId(),
        name,
        options:
          cleanedOptionLabels.length > 0
            ? cleanedOptionLabels.map((label, i) => ({
                id: createDropdownOptionId(),
                label,
                color: pickNextDropdownColor(i),
              }))
            : [
                { id: createDropdownOptionId(), label: 'Option 1', color: 'emerald' },
                { id: createDropdownOptionId(), label: 'Option 2', color: 'sky' },
                { id: createDropdownOptionId(), label: 'Option 3', color: 'amber' },
              ],
      };

      updateWorkbook((wb) => ({
        ...wb,
        dropdowns: [...(wb.dropdowns ?? []), created],
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const currentTable = s.tables?.find((t) => t.id === tableId);
          if (!currentTable) return s;

          const nextDropdownsMap: Record<number, string> = {
            ...(currentTable.columnDropdowns ?? {}),
            [offset]: created.id,
          };
          const cleanedDropdowns = cleanColumnDropdownsMap(nextDropdownsMap);
          const { columnDropdowns: _oldDd, ...restTable } = currentTable;
          const updatedTable: SheetTable = {
            ...restTable,
            ...(cleanedDropdowns ? { columnDropdowns: cleanedDropdowns } : {}),
          };

          const cells = { ...s.cells };
          const bounds = getTableDataBounds(updatedTable);
          if (bounds.hasDataRows) {
            applyColumnDropdownsForRows(updatedTable, bounds.minRow, bounds.maxRow, cells, {
              onlyCols: [col],
              explicitDropdownId: created.id,
              force: true,
            });
          }

          return {
            ...s,
            cells,
            tables: (s.tables ?? []).map((t) => (t.id === tableId ? updatedTable : t)),
          };
        }),
      }));

      const isDelimitedFile = doc.fileType === 'csv' || doc.fileType === 'tsv';
      if (isDelimitedFile) {
        setDismissedCsvDropdownNoticePath((prev) => (prev === doc.path ? null : prev));
      }
      showToast(
        isDelimitedFile
          ? `Created “${created.name}” — save as a workbook to keep dropdowns`
          : `Created “${created.name}” dropdown for “${fieldName}”`,
      );
      return created.id;
    },
    [doc, updateWorkbook, showToast],
  );

  const handleCreateDropdownForTableField = useCallback(
    (tableId: string, col: number) => {
      if (!activeSheet) return;
      const table = activeSheet.tables?.find((t) => t.id === tableId);
      if (!table) return;
      const headerRaw = table.hasHeaders
        ? (activeSheet.cells[cellKey(table.range.minRow, col)]?.raw?.trim() ?? '')
        : '';
      const fieldName = headerRaw || colIndexToLetter(col);
      const createdId = handleCreateTableColumnDropdown(
        activeSheet.id,
        tableId,
        col,
        fieldName,
        [],
      );
      setOpenTableFormatMenu(null);
      if (createdId) {
        const btnRect = document
          .querySelector('[data-dropdown-manager-btn="true"]')
          ?.getBoundingClientRect();
        if (btnRect) setDropdownAnchorRect(btnRect);
        setActiveDropdownId(createdId);
        setDropdownManagerOpen(true);
      }
    },
    [activeSheet, handleCreateTableColumnDropdown],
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
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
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
    if (!found || found.dataMode === 'series' || found.dataMode === 'table-aggregate') return null;
    // Only highlight on the grid when the chart's source sheet is the currently active sheet
    const resolvedSourceId = found.sourceSheetId ?? activeSheet.id;
    return resolvedSourceId === activeSheet.id ? found.range : null;
  }, [selectedChartId, activeSheet?.charts, activeSheet?.id]);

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

  // --- Floating Text Boxes ---
  const createTextBoxId = () =>
    `tb-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;

  const deepCloneTextBox = (item: SheetTextBox, idOverride?: string, layoutOverride?: ChartLayout): SheetTextBox => {
    const cloned = JSON.parse(JSON.stringify(item)) as SheetTextBox;
    return {
      ...cloned,
      id: idOverride ?? createTextBoxId(),
      layout: layoutOverride ? clampTextBoxLayout(layoutOverride) : clampTextBoxLayout(cloned.layout),
    };
  };

  const handleSelectTextBox = useCallback((id: string | null) => {
    setSelectedTextBoxId(id);
    if (id !== null) {
      setSelectedChartId(null);
      setEditingTextBoxId((prev) => (prev && prev !== id ? null : prev));
    } else {
      setEditingTextBoxId(null);
    }
  }, []);

  const handleStartEditTextBox = useCallback((id: string) => {
    setSelectedChartId(null);
    setSelectedTextBoxId(id);
    setEditingTextBoxId(id);
  }, []);

  const handleStopEditTextBox = useCallback(() => {
    setEditingTextBoxId(null);
  }, []);

  const protWorkbookRef = useRef<WorkbookData | null>(null);
  protWorkbookRef.current = doc?.workbook ?? null;
  const protSheetRef = useRef<SheetData | null>(null);
  protSheetRef.current = activeSheet ?? null;

  const guardWorkbookEdit = useCallback((actionLabel: string): boolean => {
    const rule = findActiveWorkbookProtection(protWorkbookRef.current);
    if (rule) {
      setUnlockPrompt({ rule, actionLabel });
      return false;
    }
    return true;
  }, []);

  const guardSheetEdit = useCallback((sheetId: string, actionLabel: string): boolean => {
    const rule = findActiveSheetProtection(protWorkbookRef.current, sheetId);
    if (rule) {
      setUnlockPrompt({ rule, actionLabel });
      return false;
    }
    return true;
  }, []);

  const guardCellEdit = useCallback((range: NormalizedRange, actionLabel: string): boolean => {
    const curSheet = protSheetRef.current;
    if (!curSheet) return false;
    const rule = findActiveRangeProtection(protWorkbookRef.current, curSheet.id, range);
    if (rule) {
      setUnlockPrompt({ rule, actionLabel });
      return false;
    }
    return true;
  }, []);

  const handleSaveProtections = useCallback(
    (next: ProtectionRule[]) => {
      updateWorkbook((wb) => {
        if (next.length === 0) {
          const copy: WorkbookData = { ...wb };
          delete copy.protections;
          return copy;
        }
        return { ...wb, protections: next };
      });
    },
    [updateWorkbook],
  );

  const handleUnlockFromPrompt = useCallback(
    (ruleId: string) => {
      const targetRule = doc?.workbook.protections?.find((r) => r.id === ruleId);
      updateWorkbook((wb) => ({
        ...wb,
        protections: (wb.protections ?? []).map((r) =>
          r.id === ruleId ? { ...r, enabled: false, updatedAt: new Date().toISOString() } : r,
        ),
      }));
      setUnlockPrompt(null);
      if (targetRule && doc) {
        showToast(`Unlocked ${formatProtectionTargetLabel(targetRule, doc.workbook.sheets)}`);
      } else {
        showToast('Unlocked protection');
      }
    },
    [doc, updateWorkbook, showToast],
  );

  const handleOpenProtectionManager = useCallback(
    (req: ProtectionModalInitialRequest = { mode: 'list' }) => {
      setProtectionModalState({ open: true, initialRequest: req });
    },
    [],
  );

  const handleAddTextBox = useCallback(() => {
    if (!activeSheet || activeSheet.dashboard) return;
    if (!guardSheetEdit(activeSheet.id, 'add a text box on')) return;
    const existing = activeSheet.textBoxes ?? [];
    const maxZ = existing.reduce((m, t) => Math.max(m, t.layout.zIndex ?? 12), 12);
    const offset = (existing.length % 6) * 24;
    const sel = normalizeRange(selection);
    const approxX = Math.max(56, Math.min(480, 56 + sel.minCol * 96 + offset));
    const approxY = Math.max(48, Math.min(420, 48 + sel.minRow * 24 + offset));
    const newItem: SheetTextBox = {
      id: createTextBoxId(),
      textBox: { ...createDefaultDashboardTextBox(), title: 'Text Box' },
      layout: clampTextBoxLayout({ x: approxX, y: approxY, width: 320, height: 180, zIndex: maxZ + 1 }),
    };
    updateActiveSheet((s) => ({
      ...s,
      textBoxes: [...(s.textBoxes ?? []), newItem],
    }));
    setSelectedChartId(null);
    setSelectedTextBoxId(newItem.id);
    setEditingTextBoxId(newItem.id);
    showToast('Added floating text box');
  }, [activeSheet, selection, updateActiveSheet, showToast, guardSheetEdit]);

  const handleUpdateTextBox = useCallback(
    (id: string, next: DashboardTextBox) => {
      if (activeSheet && !guardSheetEdit(activeSheet.id, 'edit text boxes on')) return;
      updateActiveSheet((s) => {
        const existing = s.textBoxes ?? [];
        if (!existing.some((t) => t.id === id)) return s;
        return {
          ...s,
          textBoxes: existing.map((t) => (t.id === id ? { ...t, textBox: next } : t)),
        };
      });
    },
    [activeSheet, guardSheetEdit, updateActiveSheet],
  );

  const handleCommitTextBoxLayout = useCallback(
    (id: string, layout: ChartLayout) => {
      if (activeSheet && !guardSheetEdit(activeSheet.id, 'move or resize text boxes on')) return;
      const clamped = clampTextBoxLayout(layout);
      updateActiveSheet((s) => {
        const existing = s.textBoxes ?? [];
        if (!existing.some((t) => t.id === id)) return s;
        return {
          ...s,
          textBoxes: existing.map((t) => (t.id === id ? { ...t, layout: clamped } : t)),
        };
      });
    },
    [activeSheet, guardSheetEdit, updateActiveSheet],
  );

  const handleCopyTextBox = useCallback(
    (id: string) => {
      if (!activeSheet?.textBoxes) return;
      const source = activeSheet.textBoxes.find((t) => t.id === id);
      if (!source) return;
      const cloned = deepCloneTextBox(source, source.id);
      const payload = { sourceSheetId: activeSheet.id, item: cloned };
      textBoxClipboardRef.current = payload;
      setTextBoxClipboard(payload);
      const plain = source.textBox.text || source.textBox.title || 'Text Box';
      if (navigator.clipboard?.writeText) {
        void navigator.clipboard.writeText(plain).catch(() => {});
      }
      showToast('Copied text box — paste on any sheet with Ctrl/⌘+V');
    },
    [activeSheet, showToast],
  );

  const handlePasteTextBox = useCallback(() => {
    const clip = textBoxClipboardRef.current;
    if (!clip || !activeSheet || activeSheet.dashboard) return;
    if (!guardSheetEdit(activeSheet.id, 'paste text boxes onto')) return;
    let pastedId: string | null = null;
    const isSameSheet = clip.sourceSheetId === activeSheet.id;
    updateActiveSheet((s) => {
      const existing = s.textBoxes ?? [];
      const maxZ = existing.reduce((m, t) => Math.max(m, t.layout.zIndex ?? 12), 12);
      let nextX = clip.item.layout.x + (isSameSheet ? 28 : 0);
      let nextY = clip.item.layout.y + (isSameSheet ? 28 : 0);
      // Avoid stacking directly on top of an existing text box
      while (existing.some((t) => Math.abs(t.layout.x - nextX) < 10 && Math.abs(t.layout.y - nextY) < 10)) {
        nextX += 24;
        nextY += 24;
      }
      const pasted = deepCloneTextBox(clip.item, createTextBoxId(), {
        ...clip.item.layout,
        x: nextX,
        y: nextY,
        zIndex: maxZ + 1,
      });
      pastedId = pasted.id;
      return { ...s, textBoxes: [...existing, pasted] };
    });
    if (pastedId) {
      setSelectedChartId(null);
      setSelectedTextBoxId(pastedId);
      setEditingTextBoxId(null);
      showToast('Pasted text box');
    }
  }, [activeSheet, updateActiveSheet, showToast]);

  const handleDuplicateTextBox = useCallback(
    (id: string) => {
      let clonedId: string | null = null;
      updateActiveSheet((s) => {
        const existing = s.textBoxes ?? [];
        const source = existing.find((t) => t.id === id);
        if (!source) return s;
        const maxZ = existing.reduce((m, t) => Math.max(m, t.layout.zIndex ?? 12), 12);
        const cloned = deepCloneTextBox(source, createTextBoxId(), {
          ...source.layout,
          x: source.layout.x + 28,
          y: source.layout.y + 28,
          zIndex: maxZ + 1,
        });
        clonedId = cloned.id;
        return { ...s, textBoxes: [...existing, cloned] };
      });
      if (clonedId) {
        setSelectedChartId(null);
        setSelectedTextBoxId(clonedId);
        setEditingTextBoxId(null);
        showToast('Duplicated text box');
      }
    },
    [updateActiveSheet, showToast],
  );

  const handleDeleteTextBox = useCallback(
    (id: string) => {
      if (activeSheet && !guardSheetEdit(activeSheet.id, 'delete text boxes on')) return;
      updateActiveSheet((s) => {
        const existing = s.textBoxes ?? [];
        if (!existing.some((t) => t.id === id)) return s;
        const next = existing.filter((t) => t.id !== id);
        return { ...s, textBoxes: next.length > 0 ? next : undefined };
      });
      setSelectedTextBoxId((prev) => (prev === id ? null : prev));
      setEditingTextBoxId((prev) => (prev === id ? null : prev));
      showToast('Deleted text box');
    },
    [updateActiveSheet, showToast],
  );

  const handleTextBoxContextMenu = useCallback((e: React.MouseEvent, textBoxId: string) => {
    setSelectedChartId(null);
    setSelectedTextBoxId(textBoxId);
    setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'textbox', textBoxId } });
  }, []);

  // --- Merge / Unmerge Cells ---
  const mergesRef = useRef<NormalizedRange[] | undefined>(activeSheet?.merges);
  mergesRef.current = activeSheet?.merges;

  const handleGridSelect = useCallback((range: SelectionRange) => {
    setSelectedCols((prev) => (prev.length === 0 ? prev : []));
    setSelectedRows((prev) => (prev.length === 0 ? prev : []));
    const merges = mergesRef.current;
    let next: SelectionRange = range;
    if (merges && merges.length > 0) {
      const rawNorm = normalizeRange(range);
      const expanded = expandRangeForMerges(rawNorm, merges);
      if (
        expanded.minRow !== rawNorm.minRow ||
        expanded.maxRow !== rawNorm.maxRow ||
        expanded.minCol !== rawNorm.minCol ||
        expanded.maxCol !== rawNorm.maxCol
      ) {
        next = {
          start: { row: expanded.minRow, col: expanded.minCol },
          end: { row: expanded.maxRow, col: expanded.maxCol },
        };
      }
    }
    setSelection((prev) =>
      prev.start.row === next.start.row &&
      prev.start.col === next.start.col &&
      prev.end.row === next.end.row &&
      prev.end.col === next.end.col
        ? prev
        : next,
    );
  }, []);

  const handleSelectColumns = useCallback(
    (cols: number[], anchorCol: number) => {
      if (!activeSheet) return;
      setSelectedRows((prev) => (prev.length === 0 ? prev : []));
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

  const handleSelectRows = useCallback(
    (rows: number[], anchorRow: number) => {
      if (!activeSheet) return;
      setSelectedCols((prev) => (prev.length === 0 ? prev : []));
      const unique = Array.from(new Set(rows))
        .filter((r) => r >= 0 && r < activeSheet.rowCount)
        .sort((a, b) => a - b);
      if (unique.length === 0) return;
      // Normalize single contiguous run into regular selection so Shift/drag continues smoothly
      const isContiguous = unique.every((row, idx) => idx === 0 || row === unique[idx - 1] + 1);
      if (isContiguous && unique.length === 1) {
        setSelectedRows([]);
        setSelection({
          start: { row: unique[0], col: 0 },
          end: { row: unique[0], col: activeSheet.colCount - 1 },
        });
        return;
      }
      if (isContiguous) {
        setSelectedRows([]);
        setSelection({
          start: { row: unique[0], col: 0 },
          end: { row: unique[unique.length - 1], col: activeSheet.colCount - 1 },
        });
        return;
      }
      setSelectedRows(unique);
      setSelection({
        start: { row: anchorRow, col: 0 },
        end: { row: anchorRow, col: activeSheet.colCount - 1 },
      });
    },
    [activeSheet],
  );

  const mergeSelectionState = useMemo(() => {
    const norm = normalizeRange(selection);
    const isMulti = norm.maxRow > norm.minRow || norm.maxCol > norm.minCol;
    const overlapping = findOverlappingMerges(activeSheet?.merges, norm);
    const hasDisjointMulti = selectedCols.length > 0 || selectedRows.length > 0;
    return {
      isMergedSelection: !hasDisjointMulti && overlapping.length > 0,
      canMergeCells: !hasDisjointMulti && isMulti && overlapping.length === 0,
    };
  }, [activeSheet?.merges, selection, selectedCols.length, selectedRows.length]);

  const { isMergedSelection, canMergeCells } = mergeSelectionState;

  const handleToggleMerge = useCallback(() => {
    if (!activeSheet) return;
    const norm = normalizeRange(selection);
    if (!guardCellEdit(norm, 'merge or unmerge cells in')) return;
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

  const commitSqlTableRefresh = useCallback(
    (
      targetSheetId: string,
      tableId: string,
      result: SqliteQueryResult,
      nextSource: SheetSqlSource,
      selectedNewQIndices: number[],
      options?: { silent?: boolean },
    ): boolean => {
      const targetSheet = docRef.current?.workbook.sheets.find((s) => s.id === targetSheetId);
      const linkedTable = targetSheet?.tables?.find((t) => t.id === tableId);
      if (!targetSheet || !linkedTable) return false;

      const oldRange = linkedTable.range;
      const oldMinRow = oldRange.minRow;
      const oldMinCol = oldRange.minCol;
      const oldMaxCol = oldRange.maxCol;
      const hasTotals = Boolean(linkedTable.showTotalsRow);
      const oldDataMinRow = linkedTable.hasHeaders ? oldMinRow + 1 : oldMinRow;
      const oldDataMaxRow = hasTotals
        ? Math.max(oldDataMinRow - 1, oldRange.maxRow - 1)
        : oldRange.maxRow;

      // Match query columns to existing table columns by field name (case-insensitive)
      const existingFields = getTableColumnFields(linkedTable, targetSheet);
      const existingByKey = new Map<string, (typeof existingFields)[number]>();
      for (const f of existingFields) {
        if (!existingByKey.has(f.key)) existingByKey.set(f.key, f);
      }

      const matchedColSet = new Set<number>();
      const matchedPairs: Array<{ qIdx: number; col: number; name: string }> = [];
      const unmatchedQueryCols: Array<{ qIdx: number; name: string }> = [];

      result.columns.forEach((colName, qIdx) => {
        if (!linkedTable.hasHeaders) {
          const existing = existingFields[qIdx];
          if (existing && !matchedColSet.has(existing.col)) {
            matchedColSet.add(existing.col);
            matchedPairs.push({ qIdx, col: existing.col, name: colName });
          } else {
            unmatchedQueryCols.push({ qIdx, name: colName });
          }
          return;
        }
        const cleanName = colName?.trim() || `Column ${qIdx + 1}`;
        const key = cleanName.toLowerCase();
        const existing = existingByKey.get(key);
        if (existing && !matchedColSet.has(existing.col)) {
          matchedColSet.add(existing.col);
          matchedPairs.push({ qIdx, col: existing.col, name: colName });
        } else {
          unmatchedQueryCols.push({ qIdx, name: colName });
        }
      });

      const selectedSet = new Set(selectedNewQIndices);
      const colsToAdd = unmatchedQueryCols.filter((c) => selectedSet.has(c.qIdx));

      const dataRowCount = result.rows.length;
      // Keep at least 1 data row slot inside the table so structure stays valid even for empty results
      const newDataMaxRow = oldMinRow + Math.max(1, dataRowCount);
      const newMaxRow = hasTotals ? newDataMaxRow + 1 : newDataMaxRow;
      const newMaxCol = oldMaxCol + colsToAdd.length;
      const newRange: NormalizedRange = {
        minRow: oldMinRow,
        maxRow: newMaxRow,
        minCol: oldMinCol,
        maxCol: newMaxCol,
      };

      if (colsToAdd.length > 0) {
        const overlap = findOverlappingTable(targetSheet.tables, newRange, linkedTable.id);
        if (overlap) {
          showToast(
            `Cannot expand "${linkedTable.name}" rightwards — would overlap "${overlap.name}".`,
            'err',
          );
          return false;
        }
      }

      const updatedTableSource: SheetSqlSource = {
        ...nextSource,
        tableId: linkedTable.id,
        tableName: linkedTable.name,
      };

      const manualColCount = existingFields.filter((f) => !matchedColSet.has(f.col)).length;
      let refreshedColCount = 0;

      // Track columns whose widths should be auto-fitted
      const colsToAutoSize: Array<{ col: number; header: string; qIdx: number }> = [];

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== targetSheetId) return s;
          const cells = { ...s.cells };

          // Snapshot & clear old totals row so it never mixes with data rows when resizing
          const oldTotalsCellsByCol = new Map<number, CellData>();
          if (hasTotals) {
            for (let c = oldMinCol; c <= oldMaxCol; c++) {
              const tKey = cellKey(oldRange.maxRow, c);
              if (cells[tKey]) {
                oldTotalsCellsByCol.set(c, cells[tKey]);
                delete cells[tKey];
              }
            }
          }

          // 1) Refresh only matched non-calculated columns (keep manual columns untouched)
          for (const pair of matchedPairs) {
            if (isTableColumnCalculated(linkedTable, pair.col)) continue;
            refreshedColCount += 1;

            // Preserve header style & existing header casing
            const headerKey = cellKey(oldMinRow, pair.col);
            const prevHeader = cells[headerKey];
            cells[headerKey] = prevHeader
              ? { ...prevHeader, raw: prevHeader.raw || pair.name }
              : { raw: pair.name };

            // Capture existing per-row styles before clearing old data cells
            const rowStyles = new Map<number, CellStyle>();
            const clearEndRow = Math.max(oldDataMaxRow, newDataMaxRow);
            for (let r = oldDataMinRow; r <= clearEndRow; r++) {
              const k = cellKey(r, pair.col);
              const existingCell = cells[k];
              if (existingCell?.style) rowStyles.set(r, existingCell.style);
              if (r <= oldDataMaxRow) delete cells[k];
            }

            // Write fresh query values for this matched column
            result.rows.forEach((rowVals, rOffset) => {
              const targetR = oldMinRow + 1 + rOffset;
              const val = rowVals[pair.qIdx];
              const prevStyle = rowStyles.get(targetR);
              if (val !== '') {
                cells[cellKey(targetR, pair.col)] = prevStyle
                  ? { raw: val, style: prevStyle }
                  : { raw: val };
              } else if (prevStyle) {
                cells[cellKey(targetR, pair.col)] = { raw: '', style: prevStyle };
              }
            });

            colsToAutoSize.push({ col: pair.col, header: pair.name, qIdx: pair.qIdx });
          }

          // 2) Append user-approved new query columns to the right of the table
          colsToAdd.forEach((colDef, addIdx) => {
            const cIdx = oldMaxCol + 1 + addIdx;
            cells[cellKey(oldMinRow, cIdx)] = { raw: colDef.name };
            result.rows.forEach((rowVals, rOffset) => {
              const val = rowVals[colDef.qIdx];
              if (val !== '') {
                cells[cellKey(oldMinRow + 1 + rOffset, cIdx)] = { raw: val };
              }
            });
            colsToAutoSize.push({ col: cIdx, header: colDef.name, qIdx: colDef.qIdx });
          });

          // 3) Clear stale derived cells in calculated columns if the table shrank vertically
          if (newDataMaxRow < oldDataMaxRow) {
            for (let c = oldMinCol; c <= oldMaxCol; c++) {
              if (!isTableColumnCalculated(linkedTable, c)) continue;
              for (let r = newDataMaxRow + 1; r <= oldDataMaxRow; r++) {
                delete cells[cellKey(r, c)];
              }
            }
          }

          // Ensure sheet dimensions comfortably fit refreshed rows & added columns
          const nextRowCount = Math.max(s.rowCount, newMaxRow + 10);
          const nextColCount = Math.max(s.colCount, newMaxCol + 5);

          // Auto-size refreshed and newly added columns (preserving wider custom widths)
          const nextColWidths = { ...s.colWidths };
          for (const item of colsToAutoSize) {
            let maxLen = item.header.length;
            const sampleLimit = Math.min(result.rows.length, 40);
            for (let r = 0; r < sampleLimit; r++) {
              maxLen = Math.max(maxLen, (result.rows[r][item.qIdx] || '').length);
            }
            const ideal = Math.min(260, Math.max(100, Math.round(maxLen * 8 + 24)));
            nextColWidths[item.col] = Math.max(nextColWidths[item.col] ?? 0, ideal);
          }

          const updatedTable: SheetTable = {
            ...linkedTable,
            range: newRange,
            hasHeaders: true,
            sqlSource: updatedTableSource,
          };

          // 4) Carry calculated-field formulas down onto any new/empty data rows
          if (dataRowCount > 0) {
            fillCalculatedFieldsForRows(
              updatedTable,
              oldMinRow + 1,
              newDataMaxRow,
              cells,
              shiftFormula,
              false,
            );
          }

          // 5) Restore or rebuild Totals row at the updated bottom edge
          if (hasTotals) {
            const tempSheet: SheetData = {
              ...s,
              cells,
              rowCount: nextRowCount,
              colCount: nextColCount,
            };
            const fields = getTableColumnFields(updatedTable, tempSheet);
            fields.forEach((field, offset) => {
              const isManualOrCalc =
                !matchedColSet.has(field.col) ||
                isTableColumnCalculated(updatedTable, field.col);
              const prevTotal = isManualOrCalc ? oldTotalsCellsByCol.get(field.col) : undefined;
              if (prevTotal) {
                cells[cellKey(newMaxRow, field.col)] = prevTotal;
              } else {
                const formula = buildDefaultTotalFormula(
                  updatedTable,
                  tempSheet,
                  field.col,
                  offset,
                  field.name,
                  {},
                );
                if (formula) cells[cellKey(newMaxRow, field.col)] = { raw: formula };
              }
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
                if (colNum >= oldMinCol && colNum <= newMaxCol) {
                  keptCols[colNum] = vals;
                }
              }
              nextAutoFilter = {
                range: {
                  minRow: oldMinRow,
                  maxRow: hasTotals ? Math.max(oldMinRow, newMaxRow - 1) : newMaxRow,
                  minCol: oldMinCol,
                  maxCol: newMaxCol,
                },
                columns: keptCols,
              };
            }
          }

          const syncSheetSqlSource =
            !s.sqlSource ||
            s.sqlSource.tableId === linkedTable.id ||
            (s.sqlSource.query === nextSource.query && s.sqlSource.fileName === nextSource.fileName);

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

      if (!options?.silent) {
        if (colsToAdd.length > 0 || manualColCount > 0) {
          const parts: string[] = [];
          parts.push(`${refreshedColCount} updated`);
          if (colsToAdd.length > 0) parts.push(`${colsToAdd.length} added`);
          if (manualColCount > 0) parts.push(`${manualColCount} manual kept`);
          showToast(`Refreshed "${linkedTable.name}" (${parts.join(', ')})`);
        } else {
          showToast(
            `Refreshed table "${linkedTable.name}" (${result.rowCount.toLocaleString()} rows × ${refreshedColCount} cols)`,
          );
        }
      }
      return true;
    },
    [updateWorkbook, showToast],
  );

  const applySqlRefreshFromSession = useCallback(
    (
      session: SqliteSession,
      targetSheetId: string,
      source: SheetSqlSource,
      options?: { silent?: boolean; queuePendingColumns?: boolean },
    ): 'refreshed' | 'pending-columns' | 'error' => {
      const result = session.runQuery(source.query);
      if (result.columns.length === 0) {
        if (!options?.silent) {
          showToast('Query returned no columns to display.', 'err');
        }
        return 'error';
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

      if (targetSheet && linkedTable && linkedTable.hasHeaders) {
        const existingFields = getTableColumnFields(linkedTable, targetSheet);
        const existingByKey = new Map<string, (typeof existingFields)[number]>();
        for (const f of existingFields) {
          if (!existingByKey.has(f.key)) existingByKey.set(f.key, f);
        }

        const matchedColSet = new Set<number>();
        const newColumns: Array<{ qIdx: number; name: string }> = [];
        let matchedCount = 0;

        result.columns.forEach((colName, qIdx) => {
          const cleanName = colName?.trim() || `Column ${qIdx + 1}`;
          const existing = existingByKey.get(cleanName.toLowerCase());
          if (existing && !matchedColSet.has(existing.col)) {
            matchedColSet.add(existing.col);
            if (!isTableColumnCalculated(linkedTable, existing.col)) {
              matchedCount += 1;
            }
          } else {
            newColumns.push({ qIdx, name: colName });
          }
        });

        const preservedManualCount = existingFields.filter((f) => !matchedColSet.has(f.col)).length;

        if (newColumns.length > 0) {
          const hasTotals = Boolean(linkedTable.showTotalsRow);
          const candidateDataMaxRow = linkedTable.range.minRow + Math.max(1, result.rows.length);
          const candidateMaxRow = hasTotals ? candidateDataMaxRow + 1 : candidateDataMaxRow;
          const candidateRange: NormalizedRange = {
            minRow: linkedTable.range.minRow,
            maxRow: candidateMaxRow,
            minCol: linkedTable.range.minCol,
            maxCol: linkedTable.range.maxCol + newColumns.length,
          };
          const overlap = findOverlappingTable(
            targetSheet.tables,
            candidateRange,
            linkedTable.id,
          );

          if (options?.queuePendingColumns !== false) {
            setPendingSqlNewColumns({
              sheetId: targetSheetId,
              tableId: linkedTable.id,
              tableName: linkedTable.name,
              sourceFileName: source.fileName,
              result,
              nextSource,
              matchedCount,
              preservedManualCount,
              newColumns,
              overlappingTableName: overlap?.name ?? null,
            });
          }
          return 'pending-columns';
        }

        const didRefresh = commitSqlTableRefresh(
          targetSheetId,
          linkedTable.id,
          result,
          nextSource,
          [],
          { silent: options?.silent },
        );
        if (!options?.silent) {
          const dups = findDuplicateQueryColumns(result.columns);
          if (dups.length > 0) {
            showToast(
              `Warning: duplicate field names (${dups.map((d) => `${d.name} ×${d.count}`).join(', ')}) — use SQL AS aliases`,
              'err',
            );
          }
        }
        return didRefresh ? 'refreshed' : 'error';
      }

      if (targetSheet && linkedTable) {
        // Fallback for headerless table: keep manual tail columns intact and refresh by position
        const didRefresh = commitSqlTableRefresh(
          targetSheetId,
          linkedTable.id,
          result,
          nextSource,
          [],
          { silent: options?.silent },
        );
        return didRefresh ? 'refreshed' : 'error';
      }

      // Legacy non-table SQL sheet fallback
      const rebuilt = buildSheetFromQueryResult(result, 'SQL Query', nextSource, undefined, false);
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.id === targetSheetId ? { ...rebuilt, id: s.id, name: s.name } : s,
        ),
      }));
      if (!options?.silent) {
        setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
        showToast(`Refreshed ${result.rowCount.toLocaleString()} rows from ${source.fileName}`);
      }
      return 'refreshed';
    },
    [updateWorkbook, showToast, commitSqlTableRefresh],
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
    let effectiveSource: SheetSqlSource = activeTbl
      ? { ...source, tableId: activeTbl.id, tableName: activeTbl.name }
      : source;
    const targetSheetId = activeSheet.id;

    // Read the latest saved text from a linked .sql file before executing
    if (effectiveSource.sqlFilePath) {
      try {
        const liveSql = (await readWorkspaceFile(backend, localRoot, effectiveSource.sqlFilePath)).trim();
        if (!liveSql) {
          showToast(`Linked SQL file “${effectiveSource.sqlFileName || effectiveSource.sqlFilePath}” is empty`, 'err');
          return;
        }
        effectiveSource = { ...effectiveSource, query: liveSql };
      } catch {
        showToast(
          `Could not read linked SQL file “${effectiveSource.sqlFileName || effectiveSource.sqlFilePath}”`,
          'err',
        );
        return;
      }
    }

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

  const handleRefreshAllSqlTables = useCallback(async () => {
    const sheets = docRef.current?.workbook.sheets;
    if (!sheets || sqlRefreshing) return;

    const targets: Array<{
      sheetId: string;
      label: string;
      source: SheetSqlSource;
    }> = [];

    for (const s of sheets) {
      const sheetTables = s.tables ?? [];
      for (const t of sheetTables) {
        if (!t.sqlSource) continue;
        targets.push({
          sheetId: s.id,
          label: t.name,
          source: { ...t.sqlSource, tableId: t.id, tableName: t.name },
        });
      }
      if (s.sqlSource) {
        const coveredByTable = sheetTables.some(
          (t) =>
            t.sqlSource &&
            ((s.sqlSource!.tableId && t.id === s.sqlSource!.tableId) ||
              (!s.sqlSource!.tableId &&
                s.sqlSource!.tableName &&
                t.name.toLowerCase() === s.sqlSource!.tableName.toLowerCase())),
        );
        if (!coveredByTable) {
          targets.push({
            sheetId: s.id,
            label: s.name,
            source: s.sqlSource,
          });
        }
      }
    }

    if (targets.length === 0) {
      showToast('No SQL-linked tables found in this workbook');
      return;
    }

    setSqlRefreshing(true);
    const openedSessions = new Map<string, SqliteSession>();
    let refreshedCount = 0;
    let pendingColumnsCount = 0;
    let skippedCount = 0;
    let failedCount = 0;
    let queuedPendingModal = false;

    try {
      for (const target of targets) {
        let effectiveSource = target.source;

        if (effectiveSource.sqlFilePath) {
          try {
            const liveSql = (
              await readWorkspaceFile(backend, localRoot, effectiveSource.sqlFilePath)
            ).trim();
            if (!liveSql) {
              failedCount += 1;
              continue;
            }
            effectiveSource = { ...effectiveSource, query: liveSql };
          } catch {
            failedCount += 1;
            continue;
          }
        }

        let session: SqliteSession | null = null;
        if (effectiveSource.sourcePath) {
          const cached = openedSessions.get(effectiveSource.sourcePath);
          if (cached) {
            session = cached;
          } else {
            try {
              const bytes = await readWorkspaceFileBinary(
                backend,
                localRoot,
                effectiveSource.sourcePath,
              );
              const opened = await SqliteSession.open(
                bytes,
                effectiveSource.fileName,
                effectiveSource.sourcePath,
              );
              openedSessions.set(effectiveSource.sourcePath, opened);
              session = opened;
            } catch {
              failedCount += 1;
              continue;
            }
          }
        } else {
          const activeSession = sqliteSessionRef.current;
          if (activeSession && activeSession.fileName === effectiveSource.fileName) {
            session = activeSession;
          } else {
            skippedCount += 1;
            continue;
          }
        }

        try {
          const status = applySqlRefreshFromSession(session, target.sheetId, effectiveSource, {
            silent: true,
            queuePendingColumns: !queuedPendingModal,
          });
          if (status === 'refreshed') {
            refreshedCount += 1;
          } else if (status === 'pending-columns') {
            pendingColumnsCount += 1;
            queuedPendingModal = true;
          } else {
            failedCount += 1;
          }
        } catch {
          failedCount += 1;
        }
      }
    } finally {
      for (const sess of openedSessions.values()) {
        sess.close();
      }
      setSqlRefreshing(false);
    }

    const parts: string[] = [];
    if (refreshedCount > 0) {
      parts.push(`Refreshed ${refreshedCount} SQL ${refreshedCount === 1 ? 'table' : 'tables'}`);
    }
    if (pendingColumnsCount > 0) {
      parts.push(`${pendingColumnsCount} with new columns to review`);
    }
    if (skippedCount > 0) {
      parts.push(`${skippedCount} skipped (open DB file to refresh)`);
    }
    if (failedCount > 0) {
      parts.push(`${failedCount} failed`);
    }
    if (parts.length === 0) {
      showToast('No SQL tables were refreshed', 'err');
      return;
    }
    showToast(parts.join(' · '), failedCount > 0 && refreshedCount === 0 ? 'err' : 'ok');
  }, [sqlRefreshing, backend, localRoot, applySqlRefreshFromSession, showToast]);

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

  const handleUnlinkSqlQuery = useCallback(
    (sheetId: string, tableId: string | null) => {
      const targetSheet = docRef.current?.workbook.sheets.find((s) => s.id === sheetId);
      if (!targetSheet) return;
      const targetTable = tableId
        ? targetSheet.tables?.find((t) => t.id === tableId)
        : undefined;
      const targetSource = targetTable?.sqlSource ?? targetSheet.sqlSource;
      if (!targetSource) return;

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          if (targetTable) {
            const nextTables = (s.tables ?? []).map((t) => {
              if (t.id !== targetTable.id || !t.sqlSource) return t;
              const { sqlSource: _omit, ...rest } = t;
              return rest;
            });
            const clearSheetSql = Boolean(
              s.sqlSource &&
                (s.sqlSource.tableId === targetTable.id ||
                  (!s.sqlSource.tableId &&
                    s.sqlSource.tableName?.toLowerCase() === targetTable.name.toLowerCase()) ||
                  (s.sqlSource.query === targetSource.query &&
                    s.sqlSource.fileName === targetSource.fileName)),
            );
            const { sqlSource: _sheetOmit, ...sheetRest } = s;
            return {
              ...sheetRest,
              ...(clearSheetSql || !s.sqlSource ? {} : { sqlSource: s.sqlSource }),
              tables: nextTables,
            };
          }
          const { sqlSource: _omit, ...sheetRest } = s;
          return sheetRest;
        }),
      }));

      setSqlMenuOpen(false);
      setSqlInspectorState((prev) =>
        prev && prev.sheetId === sheetId && prev.tableId === tableId ? null : prev,
      );
      setEditingSqlTarget((prev) =>
        prev && prev.sheetId === sheetId && prev.tableId === tableId ? null : prev,
      );
      showToast(
        targetTable
          ? `Unlinked SQL query from "${targetTable.name}" — table data kept`
          : `Unlinked SQL query from "${targetSheet.name}" — sheet data kept`,
      );
    },
    [updateWorkbook, showToast],
  );

  const handleEditSavedSqlQuery = useCallback(
    (target: {
      sheetId: string;
      tableId: string | null;
      targetLabel: string;
      source: SheetSqlSource;
    }) => {
      if (target.source.sqlFilePath) {
        void openFile(target.source.sqlFilePath);
        return;
      }
      setEditingSqlTarget(target);
      setSqliteOpen(true);
      const curSession = sqliteSessionRef.current;
      const matchesOpenSession = Boolean(
        curSession &&
          ((target.source.sourcePath && curSession.sourcePath === target.source.sourcePath) ||
            (!target.source.sourcePath && curSession.fileName === target.source.fileName)),
      );
      if (!matchesOpenSession && target.source.sourcePath) {
        void openFile(target.source.sourcePath);
      }
    },
    [openFile],
  );

  const handleInsertSqlQueryResult = useCallback(
    (
      result: SqliteQueryResult,
      tabName: string,
      mode: 'new-sheet' | 'replace-sheet',
      query: string,
      options?: {
        createAsTable?: boolean;
        tableName?: string;
        sqlFilePath?: string | null;
        sqlFileName?: string;
        dbFileName?: string;
        dbSourcePath?: string | null;
      },
    ) => {
      const createAsTable = options?.createAsTable ?? true;
      const rawTableLabel = options?.tableName?.trim() || tabName;
      const excludeSheetId = mode === 'replace-sheet' ? activeSheet?.id : undefined;
      const resolvedTableName = createAsTable
        ? suggestTableNameFromLabel(rawTableLabel, doc?.workbook, excludeSheetId)
        : undefined;

      const resolvedDbName = options?.dbFileName || sqliteSession?.fileName || '';
      const resolvedDbPath =
        options?.dbSourcePath !== undefined
          ? options.dbSourcePath
          : (sqliteSession?.sourcePath ?? null);

      const sqlSource: SheetSqlSource | undefined = resolvedDbName
        ? {
            query,
            fileName: resolvedDbName,
            sourcePath: resolvedDbPath,
            ...(options?.sqlFilePath ? { sqlFilePath: options.sqlFilePath } : {}),
            ...(options?.sqlFileName ? { sqlFileName: options.sqlFileName } : {}),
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
                ? result.rowCount === 0
                  ? `Created table “${resolvedTableName}” with headers and a blank row`
                  : `Created table “${resolvedTableName}” (${result.rowCount} rows)`
                : result.rowCount === 0
                  ? `Inserted headers into “${tabName}”`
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
      } else {
        updateActiveSheet((cur) => ({ ...built, id: cur.id, name: cur.name }));
      }
      setActiveSqlDoc(null);
      setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
      const destLabel = mode === 'new-sheet' ? tabName : activeSheet?.name || tabName;
      showToast(
        resolvedTableName
          ? result.rowCount === 0
            ? `Created table “${resolvedTableName}” on “${destLabel}” (headers + blank row)`
            : `Created table “${resolvedTableName}” on “${destLabel}” (${result.rowCount} rows)`
          : result.rowCount === 0
            ? `Inserted headers into “${destLabel}”`
            : `Inserted ${result.rowCount} rows into “${destLabel}”`,
      );
    },
    [
      activeSheet,
      doc,
      sqliteSession,
      backend,
      localRoot,
      refreshTree,
      openFile,
      showToast,
      updateWorkbook,
      updateActiveSheet,
    ],
  );

  const handleLinkSqlFileToTarget = useCallback(
    async (params: {
      sqlFilePath: string | null;
      sqlFileName: string;
      dbFileName: string;
      dbSourcePath: string | null;
      query: string;
      alsoRefresh: boolean;
    }) => {
      const target = sqlFileModalState;
      if (!target || target.mode !== 'link' || !target.sheetId) return;

      const targetSheet = docRef.current?.workbook.sheets.find((s) => s.id === target.sheetId);
      const targetTable = target.tableId
        ? targetSheet?.tables?.find((t) => t.id === target.tableId)
        : undefined;
      const existingSource = targetTable?.sqlSource ?? targetSheet?.sqlSource;

      const nextSource: SheetSqlSource = {
        query: params.query,
        fileName: params.dbFileName || existingSource?.fileName || 'database.db',
        sourcePath: params.dbSourcePath ?? existingSource?.sourcePath ?? null,
        sqlFilePath: params.sqlFilePath,
        sqlFileName: params.sqlFileName,
        lastRefreshedAt: existingSource?.lastRefreshedAt || '—',
        ...(targetTable ? { tableId: targetTable.id, tableName: targetTable.name } : {}),
      };

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== target.sheetId) return s;
          if (targetTable) {
            const syncSheetSql = Boolean(
              s.sqlSource &&
                (s.sqlSource.tableId === targetTable.id ||
                  (!s.sqlSource.tableId &&
                    s.sqlSource.tableName?.toLowerCase() === targetTable.name.toLowerCase())),
            );
            return {
              ...s,
              ...(syncSheetSql ? { sqlSource: nextSource } : {}),
              tables: (s.tables ?? []).map((t) =>
                t.id === targetTable.id ? { ...t, sqlSource: nextSource } : t,
              ),
            };
          }
          return { ...s, sqlSource: nextSource };
        }),
      }));

      if (!params.alsoRefresh) {
        showToast(`Linked ${params.sqlFileName} to ${target.targetLabel || 'table'}`);
        return;
      }

      setSqlRefreshing(true);
      let tempSession: SqliteSession | null = null;
      try {
        if (nextSource.sourcePath) {
          const bytes = await readWorkspaceFileBinary(backend, localRoot, nextSource.sourcePath);
          tempSession = await SqliteSession.open(bytes, nextSource.fileName, nextSource.sourcePath);
          applySqlRefreshFromSession(tempSession, target.sheetId, nextSource);
        } else if (sqliteSessionRef.current) {
          applySqlRefreshFromSession(sqliteSessionRef.current, target.sheetId, nextSource);
        } else {
          showToast(`Linked ${params.sqlFileName} — connect ${nextSource.fileName} to refresh`);
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not refresh linked SQL query', 'err');
      } finally {
        tempSession?.close();
        setSqlRefreshing(false);
      }
    },
    [sqlFileModalState, updateWorkbook, backend, localRoot, applySqlRefreshFromSession, showToast],
  );

  const handleSaveLinkedSqlQuery = useCallback(
    (updatedQuery: string, alsoRefresh: boolean) => {
      const target = editingSqlTarget;
      const trimmed = updatedQuery.trim();
      if (!target || !trimmed) return;

      const curSession = sqliteSessionRef.current;
      const nextSource: SheetSqlSource = {
        ...target.source,
        query: trimmed,
        ...(curSession
          ? {
              fileName: curSession.fileName,
              sourcePath: curSession.sourcePath,
            }
          : {}),
      };

      const targetSheet = docRef.current?.workbook.sheets.find((s) => s.id === target.sheetId);
      const targetTable = target.tableId
        ? targetSheet?.tables?.find((t) => t.id === target.tableId)
        : undefined;

      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== target.sheetId) return s;
          if (targetTable) {
            const tableSource: SheetSqlSource = {
              ...nextSource,
              tableId: targetTable.id,
              tableName: targetTable.name,
            };
            const syncSheetSql = Boolean(
              s.sqlSource &&
                (s.sqlSource.tableId === targetTable.id ||
                  (!s.sqlSource.tableId &&
                    s.sqlSource.tableName?.toLowerCase() === targetTable.name.toLowerCase()) ||
                  (s.sqlSource.query === target.source.query &&
                    s.sqlSource.fileName === target.source.fileName)),
            );
            return {
              ...s,
              ...(syncSheetSql ? { sqlSource: tableSource } : {}),
              tables: (s.tables ?? []).map((t) =>
                t.id === targetTable.id ? { ...t, sqlSource: tableSource } : t,
              ),
            };
          }
          return { ...s, sqlSource: nextSource };
        }),
      }));

      if (alsoRefresh) {
        const effectiveSource: SheetSqlSource = targetTable
          ? { ...nextSource, tableId: targetTable.id, tableName: targetTable.name }
          : nextSource;
        if (curSession) {
          setSqlRefreshing(true);
          try {
            applySqlRefreshFromSession(curSession, target.sheetId, effectiveSource);
            setEditingSqlTarget(null);
            setSqliteOpen(false);
          } catch (err) {
            showToast(err instanceof Error ? err.message : 'Could not run updated query', 'err');
          } finally {
            setSqlRefreshing(false);
          }
        } else {
          setEditingSqlTarget(null);
          setSqliteOpen(false);
          showToast(
            `Saved query for "${targetTable?.name ?? targetSheet?.name ?? 'table'}" — open its database to refresh`,
          );
        }
      } else {
        setEditingSqlTarget(null);
        setSqliteOpen(false);
        showToast(
          targetTable
            ? `Saved updated SQL query for "${targetTable.name}"`
            : `Saved updated SQL query for "${targetSheet?.name ?? 'sheet'}"`,
        );
      }
    },
    [editingSqlTarget, updateWorkbook, applySqlRefreshFromSession, showToast],
  );

  useEffect(() => {
    if (!sqlMenuOpen) return;
    const onPointerDown = (e: MouseEvent) => {
      if (sqlMenuRef.current && !sqlMenuRef.current.contains(e.target as Node)) {
        setSqlMenuOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSqlMenuOpen(false);
    };
    document.addEventListener('mousedown', onPointerDown);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [sqlMenuOpen]);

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

      // Resolve enclosing structured table when editing inside a table's data row
      const editingTable =
        activeSheet && editingCell
          ? findTableAt(activeSheet.tables, editingCell.row, editingCell.col) ?? null
          : null;
      const editingBounds = editingTable ? getTableDataBounds(editingTable) : null;
      const isEditingInTableData =
        Boolean(
          editingTable &&
            editingBounds?.hasDataRows &&
            editingCell &&
            editingCell.row >= editingBounds.minRow &&
            editingCell.row <= editingBounds.maxRow,
        );
      const tableFields =
        isEditingInTableData && editingTable && activeSheet
          ? getTableColumnFields(editingTable, activeSheet, evaluated)
          : null;

      const formatRefForPoint = (start: CellAddress, end: CellAddress): string => {
        if (
          isEditingInTableData &&
          editingTable &&
          editingCell &&
          tableFields &&
          start.row === editingCell.row &&
          end.row === editingCell.row &&
          start.col >= editingTable.range.minCol &&
          start.col <= editingTable.range.maxCol &&
          end.col >= editingTable.range.minCol &&
          end.col <= editingTable.range.maxCol
        ) {
          const minC = Math.min(start.col, end.col);
          const maxC = Math.max(start.col, end.col);
          const fStart = tableFields.find((f) => f.col === minC);
          const fEnd = tableFields.find((f) => f.col === maxC);
          if (fStart && minC === maxC) return formatThisRowRef(fStart.name);
          if (fStart && fEnd) return formatThisRowRangeRef(fStart.name, fEnd.name);
        }
        return formatRangeLabel({ start, end });
      };

      const findTrailingStandaloneStructRefStart = (before: string): number => {
        if (!before.endsWith(']')) return -1;
        let depth = 0;
        let openIdx = -1;
        for (let i = before.length - 1; i >= 1; i--) {
          const ch = before[i];
          if (before[i - 1] === "'" && "[]#'@".includes(ch)) {
            i--;
            continue;
          }
          if (ch === ']') depth++;
          else if (ch === '[') {
            depth--;
            if (depth === 0) {
              openIdx = i;
              break;
            }
          }
        }
        if (openIdx < 1) return -1;
        const prev = before[openIdx - 1];
        // Only treat standalone [...] (preceded by operator/delimiter/whitespace, not a table name)
        if (/[A-Za-z0-9_.]/.test(prev)) return -1;
        return openIdx;
      };

      const prevSpan = formulaPickedSpanRef.current;
      const caretStart = Math.min(
        currentValue.length,
        Math.max(0, formulaCaretRef.current.start ?? currentValue.length),
      );
      const caretEnd = Math.min(
        currentValue.length,
        Math.max(caretStart, formulaCaretRef.current.end ?? caretStart),
      );

      // Extend active reference into a range while dragging or Shift+clicking/Shift+arrowing
      if ((mode === 'drag' || mode === 'shift') && prevSpan) {
        const refText = formatRefForPoint(prevSpan.anchor, addr);
        const next =
          currentValue.slice(0, prevSpan.start) +
          refText +
          currentValue.slice(prevSpan.end);
        const nextEnd = prevSpan.start + refText.length;
        formulaPickedSpanRef.current = {
          start: prevSpan.start,
          end: nextEnd,
          anchor: prevSpan.anchor,
          focus: addr,
        };
        editValueRef.current = next;
        setEditValue(next);
        scheduleCaret(nextEnd, target);
        return;
      }

      const refText = formatRefForPoint(addr, addr);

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
          focus: addr,
        };
        editValueRef.current = next;
        setEditValue(next);
        scheduleCaret(nextEnd, target);
        return;
      }

      // Otherwise check if cursor is right after an existing typed cell ref / range token
      // or standalone [@[...]] token — if so, replace it; else insert at cursor.
      const before = currentValue.slice(0, caretStart);
      const trailingStructStart =
        caretStart === caretEnd ? findTrailingStandaloneStructRefStart(before) : -1;
      const trailingRefMatch =
        trailingStructStart < 0
          ? before.match(
              /(?<![A-Za-z0-9_])(\$?[A-Za-z]{1,3}\$?\d{1,6}(?::\$?[A-Za-z]{1,3}\$?\d{1,6})?)$/,
            )
          : null;

      let replaceStart = caretStart;
      const replaceEnd = caretEnd;
      if (trailingStructStart >= 0) {
        replaceStart = trailingStructStart;
      } else if (trailingRefMatch && caretStart === caretEnd) {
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
        focus: addr,
      };
      editValueRef.current = next;
      setEditValue(next);
      scheduleCaret(nextEnd, target);
    },
    [scheduleCaret, activeSheet, editingCell, evaluated],
  );

  const startEdit = useCallback(
    (addr: CellAddress, initialValue?: string) => {
      if (!activeSheet) return;
      if (
        !guardCellEdit(
          { minRow: addr.row, maxRow: addr.row, minCol: addr.col, maxCol: addr.col },
          'edit',
        )
      ) {
        return;
      }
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
    [activeSheet, clearFormulaPickState, guardCellEdit],
  );

  const helperAnalysis = useMemo(() => {
    if (!editingCell || !editValue.startsWith('=')) {
      return { autocomplete: null, signature: null };
    }
    const editingTable = activeSheet
      ? findTableAt(activeSheet.tables, editingCell.row, editingCell.col) ?? null
      : null;
    const editingBounds = editingTable ? getTableDataBounds(editingTable) : null;
    const activeTableHint =
      editingTable &&
      editingBounds?.hasDataRows &&
      editingCell.row >= editingBounds.minRow &&
      editingCell.row <= editingBounds.maxRow
        ? workbookTableHints.find((h) => h.id === editingTable.id) ?? null
        : null;
    return analyzeFormulaAtCaret(
      editValue,
      formulaCaretPos,
      workbookTableHints,
      activeTableHint,
      namedRangeHints,
      namedFunctionHints,
    );
  }, [
    activeSheet,
    editingCell,
    editValue,
    formulaCaretPos,
    workbookTableHints,
    namedRangeHints,
    namedFunctionHints,
  ]);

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
      if (isFormulaHelperVisible) {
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
      }

      // Arrow keys pick/move/extend cell references when editing a formula (Excel / Sheets style)
      if (
        editingCell &&
        activeSheet &&
        !e.ctrlKey &&
        !e.metaKey &&
        !e.altKey &&
        (e.key === 'ArrowUp' ||
          e.key === 'ArrowDown' ||
          e.key === 'ArrowLeft' ||
          e.key === 'ArrowRight')
      ) {
        const currentValue = editValueRef.current;
        if (currentValue.startsWith('=')) {
          const inputEl = e.currentTarget;
          const caretStart = Math.min(
            currentValue.length,
            Math.max(0, inputEl.selectionStart ?? formulaCaretRef.current.start ?? currentValue.length),
          );
          const caretEnd = Math.min(
            currentValue.length,
            Math.max(caretStart, inputEl.selectionEnd ?? formulaCaretRef.current.end ?? caretStart),
          );
          if (caretStart === caretEnd) {
            const prevSpan = formulaPickedSpanRef.current;
            const isActivePick =
              prevSpan !== null &&
              caretStart === prevSpan.end &&
              prevSpan.end <= currentValue.length;
            const before = currentValue.slice(0, caretStart);
            const inString = ((before.match(/"/g) ?? []).length % 2) === 1;
            const afterOperator =
              !inString && /[=+\-*/^&(,;:<>]\s*$/.test(before);

            if (isActivePick || afterOperator) {
              const dRow = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
              const dCol = e.key === 'ArrowLeft' ? -1 : e.key === 'ArrowRight' ? 1 : 0;
              const baseAddr = isActivePick
                ? (prevSpan.focus ?? prevSpan.anchor)
                : editingCell;
              const nextAddr: CellAddress = {
                row: Math.max(0, Math.min(activeSheet.rowCount - 1, baseAddr.row + dRow)),
                col: Math.max(0, Math.min(activeSheet.colCount - 1, baseAddr.col + dCol)),
              };
              e.preventDefault();
              formulaCaretRef.current = { start: caretStart, end: caretEnd };
              applyFormulaReference(nextAddr, e.shiftKey && isActivePick ? 'shift' : 'down');
              return true;
            }
          }
        }
      }

      return false;
    },
    [
      isFormulaHelperVisible,
      helperAnalysis.autocomplete,
      helperActiveIndex,
      handleAcceptFormulaSuggestion,
      editingCell,
      activeSheet,
      applyFormulaReference,
    ],
  );

  const commitEdit = useCallback(
    (move: 'down' | 'up' | 'right' | 'left' | 'stay' = 'down') => {
      if (!editingCell || !activeSheet) return;
      const k = cellKey(editingCell.row, editingCell.col);
      const existing = activeSheet.cells[k];
      if ((existing?.raw ?? '') !== editValue) {
        if (
          !guardCellEdit(
            {
              minRow: editingCell.row,
              maxRow: editingCell.row,
              minCol: editingCell.col,
              maxCol: editingCell.col,
            },
            'edit',
          )
        ) {
          setEditingCell(null);
          return;
        }
        // Compute table extensions synchronously so toast never drops under React 19 batching
        const previewCells = { ...activeSheet.cells };
        const previewUpdated = buildCellData(
          editValue,
          existing?.style,
          existing?.dropdownId,
          existing?.link,
        );
        if (previewUpdated) previewCells[k] = previewUpdated;
        else delete previewCells[k];
        const previewExt = extendTablesForBottomRange(
          activeSheet.tables,
          activeSheet.autoFilter,
          {
            minRow: editingCell.row,
            maxRow: editingCell.row,
            minCol: editingCell.col,
            maxCol: editingCell.col,
          },
          previewCells,
        );
        const extendedNames = previewExt.extendedTableNames;

        updateActiveSheet((sheet) => {
          const cells = { ...sheet.cells };
          const updated = buildCellData(
            editValue,
            existing?.style,
            existing?.dropdownId,
            existing?.link,
          );
          if (updated) cells[k] = updated;
          else delete cells[k];
          const ext = extendTablesForBottomRange(
            sheet.tables,
            sheet.autoFilter,
            {
              minRow: editingCell.row,
              maxRow: editingCell.row,
              minCol: editingCell.col,
              maxCol: editingCell.col,
            },
            cells,
          );
          const validDropdownIds = new Set((doc?.workbook.dropdowns ?? []).map((d) => d.id));
          for (const item of ext.extendedTables) {
            fillCalculatedFieldsForRows(
              item.table,
              item.prevMaxRow + 1,
              item.nextMaxRow,
              cells,
              shiftFormula,
              false,
            );
            applyColumnFormatsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
              force: false,
            });
            if (validDropdownIds.size > 0 && item.table.columnDropdowns) {
              applyColumnDropdownsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
                force: false,
                validDropdownIds,
              });
            }
          }
          // Ensure edits inside an existing table data row inherit the column's enforced format and dropdown
          if (ext.tables && ext.tables.length > 0) {
            for (const t of ext.tables) {
              if (editingCell.col < t.range.minCol || editingCell.col > t.range.maxCol) continue;
              const bounds = getTableDataBounds(t);
              if (
                !bounds.hasDataRows ||
                editingCell.row < bounds.minRow ||
                editingCell.row > bounds.maxRow
              ) {
                continue;
              }
              if (getTableColumnFormat(t, editingCell.col)) {
                applyColumnFormatsForRows(t, editingCell.row, editingCell.row, cells, {
                  onlyCols: [editingCell.col],
                  force: false,
                });
              }
              if (validDropdownIds.size > 0 && getTableColumnDropdown(t, editingCell.col)) {
                applyColumnDropdownsForRows(t, editingCell.row, editingCell.row, cells, {
                  onlyCols: [editingCell.col],
                  force: false,
                  validDropdownIds,
                });
              }
            }
          }

          let nextTables = ext.tables;
          const trimmedEdit = editValue.trim();
          if (trimmedEdit.startsWith('=') && nextTables && nextTables.length > 0) {
            let tablesChanged = false;
            const syncedTables = nextTables.map((t) => {
              if (editingCell.col < t.range.minCol || editingCell.col > t.range.maxCol) return t;
              const bounds = getTableDataBounds(t);
              if (!bounds.hasDataRows || editingCell.row < bounds.minRow || editingCell.row > bounds.maxRow) {
                return t;
              }
              if (!isTableColumnCalculated(t, editingCell.col)) return t;
              tablesChanged = true;
              const offset = editingCell.col - t.range.minCol;
              return {
                ...t,
                calculatedFields: {
                  ...(t.calculatedFields ?? {}),
                  [offset]: { formula: trimmedEdit, baseRow: editingCell.row },
                },
              };
            });
            if (tablesChanged) nextTables = syncedTables;
          }

          return {
            ...sheet,
            cells,
            tables: nextTables,
            autoFilter: ext.autoFilter,
          };
        });
        if (extendedNames.length > 0) {
          showToast(
            extendedNames.length === 1
              ? `Extended table "${extendedNames[0]}"`
              : `Extended ${extendedNames.length} tables`,
          );
        }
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
    [editingCell, activeSheet, doc?.workbook.dropdowns, editValue, updateActiveSheet, clearFormulaPickState, showToast],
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
    if (selectedRows.length > 0) {
      const sorted = Array.from(new Set(selectedRows))
        .filter((r) => r >= 0 && r < activeSheet.rowCount)
        .sort((a, b) => a - b);
      const runs: NormalizedRange[] = [];
      for (const row of sorted) {
        const last = runs[runs.length - 1];
        if (last && row === last.maxRow + 1) {
          last.maxRow = row;
        } else {
          runs.push({
            minRow: row,
            maxRow: row,
            minCol: 0,
            maxCol: activeSheet.colCount - 1,
          });
        }
      }
      return runs;
    }
    return [normalizeRange(selection)];
  }, [activeSheet, selection, selectedCols, selectedRows]);

  const applyStyleToSelection = useCallback(
    (updater: (prev: CellStyle | undefined) => CellStyle | undefined) => {
      if (!activeSheet) return;
      const targets = getTargetRanges();
      for (const t of targets) {
        if (!guardCellEdit(t, 'format cells in')) return;
      }
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        for (const n of targets) {
          for (let r = n.minRow; r <= n.maxRow; r++) {
            for (let c = n.minCol; c <= n.maxCol; c++) {
              const k = cellKey(r, c);
              const cur = cells[k];
              const nextStyle = updater(cur?.style);
              const nextCell = buildCellData(cur?.raw ?? '', nextStyle, cur?.dropdownId, cur?.link);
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

  const handleToggleStyle = useCallback(
    (key: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap') => {
      const turnOn = !activeStyle[key];
      applyStyleToSelection((prev) => ({ ...(prev || {}), [key]: turnOn || undefined }));
    },
    [activeStyle, applyStyleToSelection],
  );

  const handleSetAlign = useCallback(
    (align: HorizontalAlign) => {
      applyStyleToSelection((prev) => ({ ...(prev || {}), align }));
    },
    [applyStyleToSelection],
  );

  const handleSetColor = useCallback(
    (color: string | undefined) => {
      applyStyleToSelection((prev) => ({ ...(prev || {}), color }));
    },
    [applyStyleToSelection],
  );

  const handleSetBg = useCallback(
    (bg: string | undefined) => {
      applyStyleToSelection((prev) => ({ ...(prev || {}), bg }));
    },
    [applyStyleToSelection],
  );

  const handleSetNumFormat = useCallback(
    (numFormat: NumberFormatType) => {
      applyStyleToSelection((prev) => ({ ...(prev || {}), numFormat }));
      if (numFormat === 'datetime' || numFormat === 'timestamp' || numFormat === 'date') {
        const minW = numFormat === 'date' ? 116 : 156;
        const targets = getTargetRanges();
        updateActiveSheet((sheet) => {
          let changed = false;
          const nextColWidths = { ...sheet.colWidths };
          for (const n of targets) {
            for (let c = n.minCol; c <= n.maxCol; c++) {
              const curW = nextColWidths[c] ?? DEFAULT_COL_WIDTH;
              if (curW < minW) {
                nextColWidths[c] = minW;
                changed = true;
              }
            }
          }
          return changed ? { ...sheet, colWidths: nextColWidths } : sheet;
        }, false);
      }
    },
    [applyStyleToSelection, getTargetRanges, updateActiveSheet],
  );

  const handleAdjustDecimals = useCallback(
    (delta: number) => {
      const cur = activeStyle.decimals ?? (activeStyle.numFormat === 'percent' ? 1 : 2);
      const next = Math.max(0, Math.min(8, cur + delta));
      applyStyleToSelection((prev) => ({ ...(prev || {}), decimals: next }));
    },
    [activeStyle.decimals, activeStyle.numFormat, applyStyleToSelection],
  );

  const handleSetBorders = useCallback(
    (preset: BorderPreset) => {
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
              const nextCell = buildCellData(cur?.raw ?? '', nextStyle, cur?.dropdownId, cur?.link);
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

  const handleClearFormat = useCallback(() => {
    applyStyleToSelection(() => undefined);
  }, [applyStyleToSelection]);

  const handleSetFreeze = useCallback(
    (nextRows: number, nextCols: number) => {
      if (!activeSheet) return;
      const rows = Math.max(0, Math.min(Math.floor(nextRows), Math.max(0, activeSheet.rowCount - 1)));
      const cols = Math.max(0, Math.min(Math.floor(nextCols), Math.max(0, activeSheet.colCount - 1)));
      updateActiveSheet((s) => {
        const next: SheetData = { ...s, frozenRows: rows };
        if (cols > 0) {
          next.frozenCols = cols;
        } else {
          delete next.frozenCols;
        }
        return next;
      });
      const parts: string[] = [];
      if (rows > 0) parts.push(rows === 1 ? 'row 1' : `rows 1–${rows}`);
      if (cols > 0) parts.push(cols === 1 ? 'column A' : `columns A–${colIndexToLetter(cols - 1)}`);
      showToast(parts.length > 0 ? `Froze ${parts.join(' and ')}` : 'Unfroze rows and columns');
    },
    [activeSheet, showToast, updateActiveSheet],
  );
  const handleToggleGridlines = useCallback(() => {
    if (!activeSheet) return;
    const nextVisible = activeSheet.showGridlines === false;
    updateActiveSheet((s) => {
      const next: SheetData = { ...s };
      if (nextVisible) {
        delete next.showGridlines;
      } else {
        next.showGridlines = false;
      }
      return next;
    });
  }, [activeSheet, updateActiveSheet]);
  const handleToggleHeaders = useCallback(() => {
    if (!activeSheet) return;
    const nextVisible = activeSheet.showHeaders === false;
    updateActiveSheet((s) => {
      const next: SheetData = { ...s };
      if (nextVisible) {
        delete next.showHeaders;
      } else {
        next.showHeaders = false;
      }
      return next;
    });
  }, [activeSheet, updateActiveSheet]);
  const handleToggleFormulaBar = useCallback(() => {
    setShowFormulaBar((prev) => {
      const next = !prev;
      try {
        window.localStorage.setItem('foliosheets-show-formula-bar', String(next));
      } catch {
        // ignore storage errors
      }
      return next;
    });
  }, []);
  const handleToggleSidebar = useCallback(() => {
    setSidebarOpen((prev) => !prev);
  }, []);
  const handleSetGridZoom = useCallback((nextZoom: number) => {
    const clamped = Math.max(50, Math.min(200, Math.round(nextZoom)));
    setGridZoom(clamped);
    try {
      window.localStorage.setItem('foliosheets-grid-zoom', String(clamped));
    } catch {
      // ignore storage errors
    }
  }, []);
  const handleResetView = useCallback(() => {
    setGridZoom(100);
    setShowFormulaBar(true);
    try {
      window.localStorage.setItem('foliosheets-grid-zoom', '100');
      window.localStorage.setItem('foliosheets-show-formula-bar', 'true');
    } catch {
      // ignore storage errors
    }
    if (activeSheet && (activeSheet.showGridlines === false || activeSheet.showHeaders === false)) {
      updateActiveSheet((s) => {
        const next: SheetData = { ...s };
        delete next.showGridlines;
        delete next.showHeaders;
        return next;
      });
    }
  }, [activeSheet, updateActiveSheet]);
  const handleOpenTables = useCallback(
    () =>
      setTableModalState({
        open: true,
        mode: activeTable ? 'add-row' : 'create',
        tableId: activeTable?.id ?? null,
      }),
    [activeTable],
  );
  const handleOpenFind = useCallback(() => setModal({ type: 'find-replace' }), []);
  const handleOpenChartsToolbar = useCallback(() => {
    setEditingChartId(selectedChartId);
    setChartsOpen(true);
  }, [selectedChartId]);
  const handleOpenPivotToolbar = useCallback(() => {
    if (selectedCellPivot) {
      setPivotEditorId((prev) => (prev === selectedCellPivot.id ? null : selectedCellPivot.id));
      return;
    }
    setPivotModalState({
      open: true,
      mode: 'create',
      defaultTableId: activeTable?.id ?? null,
      editingPivot: null,
      editingPivotSheetId: null,
    });
  }, [activeTable, selectedCellPivot]);
  const handleCreatePivot = useCallback(
    (name: string, source: PivotSource, destSheetId: string, anchor: CellAddress) => {
      const pivot: SheetPivotTable = {
        id: createPivotId(),
        name: name.trim() || 'Pivot Table',
        anchor,
        source,
        rows: [],
        columns: [],
        filters: [],
        values: [],
        showRowTotals: true,
        showColTotals: true,
        sortRows: 'asc',
        sortCols: 'asc',
      };

      let createdTabName: string | null = null;
      if (destSheetId === NEW_SHEET_DEST_ID && doc) {
        const existingNames = new Set(doc.workbook.sheets.map((s) => s.name.toLowerCase()));
        let tabName = name.trim().slice(0, 31) || 'Pivot';
        if (existingNames.has(tabName.toLowerCase())) {
          let i = 2;
          while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
          tabName = `${tabName.slice(0, 27)} ${i}`;
        }
        createdTabName = tabName;
      } else if (
        destSheetId !== NEW_SHEET_DEST_ID &&
        doc &&
        !doc.workbook.sheets.some((s) => s.id === destSheetId && !s.dashboard)
      ) {
        showToast('Destination worksheet was not found.');
        return;
      }

      updateWorkbook((wb) => {
        if (destSheetId === NEW_SHEET_DEST_ID) {
          const existingNames = new Set(wb.sheets.map((s) => s.name.toLowerCase()));
          let tabName = createdTabName ?? (name.trim().slice(0, 31) || 'Pivot');
          if (existingNames.has(tabName.toLowerCase())) {
            let i = 2;
            while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
            tabName = `${tabName.slice(0, 27)} ${i}`;
          }
          const newSheet = createEmptySheet(tabName);
          newSheet.pivots = [{ ...pivot, anchor: { row: 0, col: 0 } }];
          return {
            ...wb,
            sheets: [...wb.sheets, newSheet],
            activeSheetId: newSheet.id,
          };
        }
        if (!wb.sheets.some((s) => s.id === destSheetId && !s.dashboard)) return wb;
        return {
          ...wb,
          activeSheetId: destSheetId,
          sheets: wb.sheets.map((s) =>
            s.id === destSheetId ? { ...s, pivots: [...(s.pivots ?? []), pivot] } : s,
          ),
        };
      });
      const destAddr = destSheetId === NEW_SHEET_DEST_ID ? { row: 0, col: 0 } : anchor;
      setSelection({ start: destAddr, end: destAddr });
      setPivotEditorId(pivot.id);
      showToast(
        createdTabName
          ? `Placed pivot table "${pivot.name}" on "${createdTabName}" at A1`
          : `Placed pivot table "${pivot.name}" at ${colIndexToLetter(destAddr.col)}${destAddr.row + 1}`,
      );
    },
    [doc, updateWorkbook, showToast],
  );
  const handleUpdatePivot = useCallback(
    (pivotId: string, updater: (prev: SheetPivotTable) => SheetPivotTable) => {
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.pivots?.some((p) => p.id === pivotId)
            ? {
                ...s,
                pivots: s.pivots.map((p) => (p.id === pivotId ? updater(p) : p)),
              }
            : s,
        ),
      }));
    },
    [updateWorkbook],
  );
  const handleChangePivotSource = useCallback(
    (pivotId: string, source: PivotSource) => {
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.pivots?.some((p) => p.id === pivotId)
            ? {
                ...s,
                pivots: s.pivots.map((p) => (p.id === pivotId ? { ...p, source } : p)),
              }
            : s,
        ),
      }));
      showToast('Pivot data source updated');
    },
    [updateWorkbook, showToast],
  );
  const handleMovePivot = useCallback(
    (pivotId: string, destSheetId: string, anchor: CellAddress) => {
      if (!doc) return;
      let movingPivot: SheetPivotTable | null = null;
      for (const s of doc.workbook.sheets) {
        const found = s.pivots?.find((p) => p.id === pivotId);
        if (found) {
          movingPivot = found;
          break;
        }
      }
      if (!movingPivot) return;

      let createdTabName: string | null = null;
      if (destSheetId === NEW_SHEET_DEST_ID) {
        const existingNames = new Set(doc.workbook.sheets.map((s) => s.name.toLowerCase()));
        let tabName = movingPivot.name.trim().slice(0, 31) || 'Pivot';
        if (existingNames.has(tabName.toLowerCase())) {
          let i = 2;
          while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
          tabName = `${tabName.slice(0, 27)} ${i}`;
        }
        createdTabName = tabName;
      } else if (!doc.workbook.sheets.some((s) => s.id === destSheetId && !s.dashboard)) {
        showToast('Destination worksheet was not found.');
        return;
      }

      updateWorkbook((wb) => {
        let moving: SheetPivotTable | null = null;
        let sourceSheetId: string | null = null;
        for (const s of wb.sheets) {
          const found = s.pivots?.find((p) => p.id === pivotId);
          if (found) {
            moving = found;
            sourceSheetId = s.id;
            break;
          }
        }
        if (!moving || !sourceSheetId) return wb;
        if (
          destSheetId !== NEW_SHEET_DEST_ID &&
          !wb.sheets.some((s) => s.id === destSheetId && !s.dashboard)
        ) {
          return wb;
        }

        // Clear cells on original sheet first
        let nextSheets = wb.sheets.map((s) =>
          s.id === sourceSheetId ? clearPivotFromSheet(s, pivotId) : s,
        );

        let actualDestSheetId = destSheetId;
        let actualAnchor = anchor;
        if (destSheetId === NEW_SHEET_DEST_ID) {
          const existingNames = new Set(nextSheets.map((s) => s.name.toLowerCase()));
          let tabName = createdTabName ?? (moving.name.trim().slice(0, 31) || 'Pivot');
          if (existingNames.has(tabName.toLowerCase())) {
            let i = 2;
            while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
            tabName = `${tabName.slice(0, 27)} ${i}`;
          }
          const newSheet = createEmptySheet(tabName);
          actualDestSheetId = newSheet.id;
          actualAnchor = { row: 0, col: 0 };
          newSheet.pivots = [{ ...moving, anchor: actualAnchor, lastBounds: undefined }];
          nextSheets = [...nextSheets, newSheet];
        } else {
          nextSheets = nextSheets.map((s) =>
            s.id === actualDestSheetId
              ? {
                  ...s,
                  pivots: [
                    ...(s.pivots ?? []),
                    { ...moving!, anchor: actualAnchor, lastBounds: undefined },
                  ],
                }
              : s,
          );
        }

        return {
          ...wb,
          sheets: nextSheets,
          activeSheetId: actualDestSheetId,
        };
      });
      const destAddr = destSheetId === NEW_SHEET_DEST_ID ? { row: 0, col: 0 } : anchor;
      setSelection({ start: destAddr, end: destAddr });
      showToast(
        createdTabName
          ? `Moved pivot table to "${createdTabName}" at A1`
          : `Moved pivot table to ${colIndexToLetter(destAddr.col)}${destAddr.row + 1}`,
      );
    },
    [doc, updateWorkbook, showToast],
  );
  const handleGridMovePivot = useCallback(
    (pivotId: string, anchor: CellAddress) => {
      if (!activeSheet || activeSheet.dashboard) return;
      const pivot = activeSheet.pivots?.find((p) => p.id === pivotId);
      if (!pivot) return;
      const pb = getPivotBounds(pivot);
      const projected = {
        minRow: anchor.row,
        minCol: anchor.col,
        maxRow: anchor.row + (pb.maxRow - pb.minRow),
        maxCol: anchor.col + (pb.maxCol - pb.minCol),
      };
      if (anchor.row === pb.minRow && anchor.col === pb.minCol) return;
      const check = checkPivotDestinationOverlap(activeSheet, anchor, pivotId, projected);
      if (check.overlapsPivot) {
        showToast(`Can't overlap pivot table "${check.overlapsPivot.name}".`);
        return;
      }
      handleMovePivot(pivotId, activeSheet.id, anchor);
    },
    [activeSheet, handleMovePivot, showToast],
  );
  const handleMoveRange = useCallback(
    (src: NormalizedRange, destAnchor: CellAddress) => {
      if (!activeSheet || activeSheet.dashboard) return;
      if (!guardCellEdit(src, 'move cells from')) return;
      const destRange: NormalizedRange = {
        minRow: destAnchor.row,
        maxRow: destAnchor.row + (src.maxRow - src.minRow),
        minCol: destAnchor.col,
        maxCol: destAnchor.col + (src.maxCol - src.minCol),
      };
      if (!guardCellEdit(destRange, 'move cells into')) return;
      const res = moveSheetRange(activeSheet, src, destAnchor);
      if (!res.ok) {
        showToast(res.reason);
        return;
      }
      if (res.dest.minRow === src.minRow && res.dest.minCol === src.minCol) return;
      updateActiveSheet((sheet) => {
        const applied = moveSheetRange(sheet, src, destAnchor);
        return applied.ok ? applied.sheet : sheet;
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
      setSelection({
        start: { row: res.dest.minRow, col: res.dest.minCol },
        end: { row: res.dest.maxRow, col: res.dest.maxCol },
      });
    },
    [activeSheet, updateActiveSheet, showToast],
  );
  const handleOpenChangePivotSource = useCallback((pivot: SheetPivotTable) => {
    setPivotModalState({
      open: true,
      mode: 'change-source',
      defaultTableId: pivot.source.kind === 'table' ? pivot.source.tableId : null,
      editingPivot: pivot,
      editingPivotSheetId: null,
    });
  }, []);
  const handleCopyPivot = useCallback(
    (pivotId: string, copyName: string, destSheetId: string, anchor: CellAddress) => {
      if (!doc) return;
      let sourcePivot: SheetPivotTable | null = null;
      for (const s of doc.workbook.sheets) {
        const found = s.pivots?.find((p) => p.id === pivotId);
        if (found) {
          sourcePivot = found;
          break;
        }
      }
      if (!sourcePivot) return;

      const destAddr = destSheetId === NEW_SHEET_DEST_ID ? { row: 0, col: 0 } : anchor;
      const cloned = clonePivotTable(sourcePivot, {
        name: copyName,
        anchor: destAddr,
      });

      let createdTabName: string | null = null;
      if (destSheetId === NEW_SHEET_DEST_ID) {
        const existingNames = new Set(doc.workbook.sheets.map((s) => s.name.toLowerCase()));
        let tabName = cloned.name.trim().slice(0, 31) || 'Pivot Copy';
        if (existingNames.has(tabName.toLowerCase())) {
          let i = 2;
          while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
          tabName = `${tabName.slice(0, 27)} ${i}`;
        }
        createdTabName = tabName;
      } else if (!doc.workbook.sheets.some((s) => s.id === destSheetId && !s.dashboard)) {
        showToast('Destination worksheet was not found.');
        return;
      }

      updateWorkbook((wb) => {
        let nextSheets = wb.sheets;
        let actualDestSheetId = destSheetId;

        if (destSheetId === NEW_SHEET_DEST_ID) {
          const existingNames = new Set(nextSheets.map((s) => s.name.toLowerCase()));
          let tabName = createdTabName ?? (cloned.name.trim().slice(0, 31) || 'Pivot Copy');
          if (existingNames.has(tabName.toLowerCase())) {
            let i = 2;
            while (existingNames.has(`${tabName.slice(0, 27)} ${i}`.toLowerCase())) i++;
            tabName = `${tabName.slice(0, 27)} ${i}`;
          }
          const newSheet = createEmptySheet(tabName);
          actualDestSheetId = newSheet.id;
          newSheet.pivots = [cloned];
          nextSheets = [...nextSheets, newSheet];
        } else {
          if (!nextSheets.some((s) => s.id === actualDestSheetId && !s.dashboard)) return wb;
          nextSheets = nextSheets.map((s) =>
            s.id === actualDestSheetId
              ? {
                  ...s,
                  pivots: [...(s.pivots ?? []), cloned],
                }
              : s,
          );
        }

        return {
          ...wb,
          sheets: nextSheets,
          activeSheetId: actualDestSheetId,
        };
      });
      setSelection({ start: destAddr, end: destAddr });
      setPivotEditorId(cloned.id);
      showToast(
        createdTabName
          ? `Pasted pivot table copy on "${createdTabName}" at A1`
          : `Pasted pivot table copy at ${colIndexToLetter(destAddr.col)}${destAddr.row + 1}`,
      );
    },
    [doc, updateWorkbook, showToast],
  );
  const handleOpenMovePivot = useCallback((pivot: SheetPivotTable, ownerSheetId: string) => {
    setPivotModalState({
      open: true,
      mode: 'move',
      defaultTableId: null,
      editingPivot: pivot,
      editingPivotSheetId: ownerSheetId,
    });
  }, []);
  const handleOpenCopyPivot = useCallback((pivot: SheetPivotTable, ownerSheetId: string) => {
    setPivotModalState({
      open: true,
      mode: 'copy',
      defaultTableId: null,
      editingPivot: pivot,
      editingPivotSheetId: ownerSheetId,
    });
  }, []);
  const handleGoToPivotSource = useCallback(
    (pivot: SheetPivotTable) => {
      if (!doc) return;
      if (pivot.source.kind === 'table') {
        const src = pivot.source;
        const foundSheet = doc.workbook.sheets.find((s) =>
          s.tables?.some((t) => t.id === src.tableId),
        );
        const foundTable = foundSheet?.tables?.find((t) => t.id === src.tableId);
        if (foundSheet && foundTable) {
          updateWorkbook((wb) => ({ ...wb, activeSheetId: foundSheet.id }), false);
          setSelection({
            start: { row: foundTable.range.minRow, col: foundTable.range.minCol },
            end: { row: foundTable.range.maxRow, col: foundTable.range.maxCol },
          });
        }
      } else {
        const src = pivot.source;
        const foundSheet = doc.workbook.sheets.find((s) => s.id === src.sheetId);
        if (foundSheet) {
          updateWorkbook((wb) => ({ ...wb, activeSheetId: foundSheet.id }), false);
          setSelection({
            start: { row: src.range.minRow, col: src.range.minCol },
            end: { row: src.range.maxRow, col: src.range.maxCol },
          });
        }
      }
    },
    [doc, updateWorkbook],
  );
  const handleSelectPivotBounds = useCallback(
    (pivot: SheetPivotTable) => {
      const b = getPivotBounds(pivot);
      if (doc) {
        const owner = doc.workbook.sheets.find((s) => s.pivots?.some((p) => p.id === pivot.id));
        if (owner && owner.id !== doc.workbook.activeSheetId) {
          updateWorkbook((wb) => ({ ...wb, activeSheetId: owner.id }), false);
        }
      }
      setSelection({
        start: { row: b.minRow, col: b.minCol },
        end: { row: b.maxRow, col: b.maxCol },
      });
    },
    [doc, updateWorkbook],
  );
  const handleChartPivot = useCallback(
    (pivot: SheetPivotTable) => {
      const b = getPivotBounds(pivot);
      if (doc) {
        const owner = doc.workbook.sheets.find((s) => s.pivots?.some((p) => p.id === pivot.id));
        if (owner && owner.id !== doc.workbook.activeSheetId) {
          updateWorkbook((wb) => ({ ...wb, activeSheetId: owner.id }), false);
        }
      }
      // Exclude bottom grand total row if present so charts compare categories cleanly
      const maxRow =
        pivot.showColTotals && b.maxRow > b.minRow + 1 ? b.maxRow - 1 : b.maxRow;
      // Exclude rightmost grand total column if present when column fields exist
      const maxCol =
        pivot.showRowTotals && pivot.columns.length > 0 && b.maxCol > b.minCol + 1
          ? b.maxCol - 1
          : b.maxCol;
      setSelection({
        start: { row: b.minRow, col: b.minCol },
        end: { row: maxRow, col: maxCol },
      });
      setEditingChartId(null);
      setChartsOpen(true);
    },
    [doc, updateWorkbook],
  );
  const handleExportPivotCsv = useCallback(
    (result: PivotComputationResult, name: string) => {
      const matrix = pivotResultToMatrix(result);
      const escapeCell = (v: string) =>
        /[",\n\r]/.test(v) ? `"${v.replace(/"/g, '""')}"` : v;
      const csv = matrix.map((row) => row.map(escapeCell).join(',')).join('\r\n');
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const safeName = (name.trim() || 'pivot-table').replace(/[^a-zA-Z0-9._-]+/g, '_');
      a.download = `${safeName}.csv`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showToast(`Exported "${safeName}.csv"`);
    },
    [showToast],
  );
  const handleDeletePivot = useCallback(
    (pivotId: string) => {
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.pivots?.some((p) => p.id === pivotId) ? clearPivotFromSheet(s, pivotId) : s,
        ),
      }));
      setPivotEditorId((prev) => (prev === pivotId ? null : prev));
      showToast('Pivot table deleted');
    },
    [updateWorkbook, showToast],
  );
  const clearCommentHoverTimers = useCallback(() => {
    if (hoverCommentShowTimerRef.current !== null) {
      window.clearTimeout(hoverCommentShowTimerRef.current);
      hoverCommentShowTimerRef.current = null;
    }
    if (hoverCommentHideTimerRef.current !== null) {
      window.clearTimeout(hoverCommentHideTimerRef.current);
      hoverCommentHideTimerRef.current = null;
    }
  }, []);

  const clearCommentJumpTimers = useCallback(() => {
    for (const id of commentJumpTimersRef.current) {
      window.clearTimeout(id);
    }
    commentJumpTimersRef.current = [];
  }, []);

  useEffect(() => {
    return () => {
      clearCommentHoverTimers();
      clearCommentJumpTimers();
    };
  }, [clearCommentHoverTimers, clearCommentJumpTimers]);

  // Dismiss stale comment overlays when switching sheet tabs (keeps cross-sheet jump targets)
  useEffect(() => {
    const sid = activeSheet?.id ?? null;
    setActiveCommentTarget((cur) => (cur && cur.sheetId !== sid ? null : cur));
    setHoverCommentTarget((cur) => (cur && cur.sheetId !== sid ? null : cur));
  }, [activeSheet?.id]);

  // Dismiss floating comment hover previews immediately when any container scrolls
  useEffect(() => {
    if (!hoverCommentTarget) return;
    const onScroll = () => {
      clearCommentHoverTimers();
      setHoverCommentTarget(null);
    };
    window.addEventListener('scroll', onScroll, { capture: true, passive: true });
    return () => window.removeEventListener('scroll', onScroll, true);
  }, [hoverCommentTarget, clearCommentHoverTimers]);

  const handleChangeCommentAuthor = useCallback((name: string) => {
    setCommentAuthor(name);
    saveCommentAuthor(name);
  }, []);

  const workbookOpenCommentCount = useMemo(
    () => countOpenWorkbookComments(doc?.workbook),
    [doc?.workbook],
  );

  const getCellRectOrFallback = useCallback((row: number, col: number): DOMRect => {
    const key = cellKey(row, col);
    const el = document.querySelector(`[data-cell="${key}"]`);
    if (el) return el.getBoundingClientRect();
    return new DOMRect(
      Math.max(24, window.innerWidth / 2 - 170),
      Math.max(80, window.innerHeight / 2 - 140),
      24,
      24,
    );
  }, []);

  const handleOpenCommentForCell = useCallback(
    (addr: CellAddress, anchorRect?: DOMRect, targetSheetId?: string) => {
      if (!activeSheet || activeSheet.dashboard) return;
      clearCommentHoverTimers();
      setHoverCommentTarget(null);
      setActiveCommentTarget({
        sheetId: targetSheetId ?? activeSheet.id,
        row: addr.row,
        col: addr.col,
        rect: anchorRect ?? getCellRectOrFallback(addr.row, addr.col),
      });
    },
    [activeSheet, clearCommentHoverTimers, getCellRectOrFallback],
  );

  const handleCommentCellEnter = useCallback(
    (addr: CellAddress, rect: DOMRect) => {
      const sheet = activeSheetRef.current;
      if (!sheet || sheet.dashboard || activeCommentTargetRef.current) return;
      if (hoverCommentHideTimerRef.current !== null) {
        window.clearTimeout(hoverCommentHideTimerRef.current);
        hoverCommentHideTimerRef.current = null;
      }
      if (hoverCommentShowTimerRef.current !== null) {
        window.clearTimeout(hoverCommentShowTimerRef.current);
      }
      const sid = sheet.id;
      hoverCommentShowTimerRef.current = window.setTimeout(() => {
        hoverCommentShowTimerRef.current = null;
        if (activeCommentTargetRef.current) return;
        setHoverCommentTarget({ sheetId: sid, row: addr.row, col: addr.col, rect });
      }, 180);
    },
    [],
  );

  const handleCommentCellLeave = useCallback(() => {
    if (hoverCommentShowTimerRef.current !== null) {
      window.clearTimeout(hoverCommentShowTimerRef.current);
      hoverCommentShowTimerRef.current = null;
    }
    if (hoverCommentHideTimerRef.current !== null) {
      window.clearTimeout(hoverCommentHideTimerRef.current);
    }
    hoverCommentHideTimerRef.current = window.setTimeout(() => {
      hoverCommentHideTimerRef.current = null;
      setHoverCommentTarget(null);
    }, 220);
  }, []);

  const handleCommentCardEnter = useCallback(() => {
    if (hoverCommentHideTimerRef.current !== null) {
      window.clearTimeout(hoverCommentHideTimerRef.current);
      hoverCommentHideTimerRef.current = null;
    }
  }, []);

  const handlePostComment = useCallback(
    (sheetId: string, row: number, col: number, text: string, author: string) => {
      const cleanText = text.trim();
      if (!cleanText) return;
      const cleanAuthor = author.trim();
      const k = cellKey(row, col);
      const now = new Date().toISOString();
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId) return s;
          const prevComments = s.comments ?? {};
          const existing = prevComments[k];
          const newMsg = {
            id: createCommentId('msg'),
            text: cleanText,
            ...(cleanAuthor ? { author: cleanAuthor } : {}),
            createdAt: now,
          };
          const nextThread = existing
            ? {
                ...existing,
                messages: [...existing.messages, newMsg],
              }
            : {
                id: createCommentId('cmt'),
                createdAt: now,
                resolved: false,
                messages: [newMsg],
              };
          return {
            ...s,
            comments: {
              ...prevComments,
              [k]: nextThread,
            },
          };
        }),
      }));
      if (doc && (doc.fileType === 'csv' || doc.fileType === 'tsv')) {
        showToast('Save as a workbook (.lgrid.json) to keep comments when reopening or sharing');
      }
    },
    [updateWorkbook, doc, showToast],
  );

  const handleEditCommentMessage = useCallback(
    (sheetId: string, row: number, col: number, messageId: string, text: string) => {
      const cleanText = text.trim();
      if (!cleanText) return;
      const k = cellKey(row, col);
      const now = new Date().toISOString();
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId || !s.comments?.[k]) return s;
          const thread = s.comments[k];
          const nextMessages = thread.messages.map((m) =>
            m.id === messageId ? { ...m, text: cleanText, updatedAt: now } : m,
          );
          return {
            ...s,
            comments: {
              ...s.comments,
              [k]: { ...thread, messages: nextMessages },
            },
          };
        }),
      }));
    },
    [updateWorkbook],
  );

  const handleDeleteCommentMessage = useCallback(
    (sheetId: string, row: number, col: number, messageId: string) => {
      const k = cellKey(row, col);
      let deletedThread = false;
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId || !s.comments?.[k]) return s;
          const thread = s.comments[k];
          const nextMessages = thread.messages.filter((m) => m.id !== messageId);
          const nextComments = { ...s.comments };
          if (nextMessages.length === 0) {
            delete nextComments[k];
            deletedThread = true;
          } else {
            nextComments[k] = { ...thread, messages: nextMessages };
          }
          return {
            ...s,
            ...(Object.keys(nextComments).length > 0
              ? { comments: nextComments }
              : { comments: undefined }),
          };
        }),
      }));
      if (deletedThread) {
        setActiveCommentTarget((cur) =>
          cur && cur.sheetId === sheetId && cur.row === row && cur.col === col ? null : cur,
        );
        showToast('Comment thread deleted');
      }
    },
    [updateWorkbook, showToast],
  );

  const handleToggleResolveComment = useCallback(
    (sheetId: string, row: number, col: number) => {
      const k = cellKey(row, col);
      const now = new Date().toISOString();
      const authorClean = commentAuthor.trim();
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId || !s.comments?.[k]) return s;
          const thread = s.comments[k];
          const nextResolved = !thread.resolved;
          return {
            ...s,
            comments: {
              ...s.comments,
              [k]: {
                ...thread,
                resolved: nextResolved,
                ...(nextResolved
                  ? {
                      resolvedAt: now,
                      ...(authorClean ? { resolvedBy: authorClean } : {}),
                    }
                  : { resolvedAt: undefined, resolvedBy: undefined }),
              },
            },
          };
        }),
      }));
    },
    [updateWorkbook, commentAuthor],
  );

  const handleDeleteCommentThread = useCallback(
    (sheetId: string, row: number, col: number) => {
      const k = cellKey(row, col);
      updateWorkbook((wb) => ({
        ...wb,
        sheets: wb.sheets.map((s) => {
          if (s.id !== sheetId || !s.comments?.[k]) return s;
          const nextComments = { ...s.comments };
          delete nextComments[k];
          return {
            ...s,
            ...(Object.keys(nextComments).length > 0
              ? { comments: nextComments }
              : { comments: undefined }),
          };
        }),
      }));
      setActiveCommentTarget((cur) =>
        cur && cur.sheetId === sheetId && cur.row === row && cur.col === col ? null : cur,
      );
      setHoverCommentTarget((cur) =>
        cur && cur.sheetId === sheetId && cur.row === row && cur.col === col ? null : cur,
      );
      showToast('Comment thread deleted');
    },
    [updateWorkbook, showToast],
  );

  const handleJumpToComment = useCallback(
    (sheetId: string, row: number, col: number) => {
      if (!doc) return;
      clearCommentHoverTimers();
      clearCommentJumpTimers();
      setHoverCommentTarget(null);
      if (doc.workbook.activeSheetId !== sheetId) {
        updateWorkbook((wb) => ({ ...wb, activeSheetId: sheetId }), false);
      }
      setSelectedCols([]);
      setSelectedRows([]);
      setSelection({ start: { row, col }, end: { row, col } });
      const outerTimer = window.setTimeout(() => {
        const key = cellKey(row, col);
        const el = document.querySelector(`[data-cell="${key}"]`);
        if (el) {
          el.scrollIntoView({ block: 'center', inline: 'center', behavior: 'smooth' });
          const innerTimer = window.setTimeout(() => {
            const refreshed = document.querySelector(`[data-cell="${key}"]`);
            setActiveCommentTarget({
              sheetId,
              row,
              col,
              rect: refreshed ? refreshed.getBoundingClientRect() : getCellRectOrFallback(row, col),
            });
          }, 160);
          commentJumpTimersRef.current.push(innerTimer);
        } else {
          setActiveCommentTarget({
            sheetId,
            row,
            col,
            rect: getCellRectOrFallback(row, col),
          });
        }
      }, 40);
      commentJumpTimersRef.current.push(outerTimer);
    },
    [doc, clearCommentHoverTimers, clearCommentJumpTimers, updateWorkbook, getCellRectOrFallback],
  );

  const handleToggleCommentsPanel = useCallback(() => {
    setCommentsPanelOpen((v) => !v);
  }, []);

  const handleOpenDocsToolbar = useCallback(
    () => setFunctionDocsState({ open: true, tab: 'functions', fnName: null }),
    [],
  );
  const handleOpenSqliteToolbar = useCallback(() => setSqliteOpen(true), []);
  const handleImportCsvToolbar = useCallback(() => csvInputRef.current?.click(), []);
  const handleCloseMobileSidebar = useCallback(() => setSidebarOpen(false), []);
  const handleReturnHome = useCallback(() => {
    if (activeSqlDocRef.current?.isDirty) {
      void handleSaveSqlDoc(activeSqlDocRef.current);
    }
    if (docRef.current?.isDirty && !docRef.current.isPreview) {
      void saveDocumentRef.current?.(docRef.current);
    }
    setActiveSqlDoc(null);
    setEditingCell(null);
    setOpenFilterMenu(null);
    setOpenTableFormatMenu(null);
    setCellDropdownPopover(null);
    setActiveCommentTarget(null);
    setHoverCommentTarget(null);
    setShowHome(true);
  }, [handleSaveSqlDoc]);
  const handleOpenDataEntry = useCallback(() => setDataEntryOpen(true), []);
  const handleSidebarReconnect = useCallback(() => void handleReconnectFolder(), [handleReconnectFolder]);
  const handleSidebarConnectLocal = useCallback(() => void handleConnectLocalFolder(), [handleConnectLocalFolder]);
  const handleSidebarSelectSavedRoot = useCallback(
    (folder: SavedRootFolder) => void handleSelectSavedRoot(folder),
    [handleSelectSavedRoot],
  );
  const handleSidebarRemoveSavedRoot = useCallback(
    (folder: SavedRootFolder) => void handleRemoveSavedRoot(folder),
    [handleRemoveSavedRoot],
  );
  const handleSidebarSwitchBrowser = useCallback(
    () => void handleSwitchToBrowserWorkspace(),
    [handleSwitchToBrowserWorkspace],
  );
  const handleSidebarRefresh = useCallback(() => void refreshTree(), [refreshTree]);
  const handleSidebarOpenFile = useCallback((entry: WorkspaceEntry) => void openFile(entry.path), [openFile]);
  const handleSidebarOpenSplit = useCallback(
    (entry: WorkspaceEntry, side: 'left' | 'right') => void openSplitFile(entry.path, side),
    [openSplitFile],
  );
  const handleSidebarDragStart = useCallback((entry: WorkspaceEntry) => {
    setDraggingSidebarFile(entry);
    setDropHoverSide(null);
  }, []);
  const handleSidebarDragEnd = useCallback(() => {
    setDraggingSidebarFile(null);
    setDropHoverSide(null);
  }, []);
  const handleSidebarNewFile = useCallback(
    (parentDir: string) => setModal({ type: 'new-file', parentDir }),
    [],
  );
  const handleSidebarNewFolder = useCallback(
    (parentDir: string) => setModal({ type: 'new-folder', parentDir }),
    [],
  );
  const handleSidebarMove = useCallback(
    (entry: WorkspaceEntry) => setModal({ type: 'move', entry }),
    [],
  );
  const handleSidebarRename = useCallback(
    (entry: WorkspaceEntry) => setModal({ type: 'rename', entry }),
    [],
  );
  const handleSidebarDelete = useCallback(
    (entry: WorkspaceEntry) => setModal({ type: 'delete', entry }),
    [],
  );
  const handleSidebarCopyLink = useCallback(
    (entry: WorkspaceEntry) => void handleCopyWorkspaceLink(entry),
    [handleCopyWorkspaceLink],
  );

  // --- Clear, Copy, Cut, Paste ---
  const clearSelectedCells = useCallback(() => {
    if (!activeSheet) return;
    const targets = getTargetRanges();
    for (const n of targets) {
      if (!guardCellEdit(n, 'clear cells in')) return;
    }
    updateActiveSheet((sheet) => {
      const cells = { ...sheet.cells };
      for (const n of targets) {
        for (let r = n.minRow; r <= n.maxRow; r++) {
          for (let c = n.minCol; c <= n.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = cells[k];
            if (!cur) continue;
            if (cur.style || cur.dropdownId) {
              cells[k] = {
                raw: '',
                ...(cur.style ? { style: cur.style } : {}),
                ...(cur.dropdownId ? { dropdownId: cur.dropdownId } : {}),
              };
            } else {
              delete cells[k];
            }
          }
        }
      }
      return { ...sheet, cells };
    });
  }, [activeSheet, getTargetRanges, updateActiveSheet]);

  const internalClipboardRef = useRef<{
    text: string;
    cells: Array<Array<{ raw: string; dropdownId?: string; link?: string } | null>>;
  } | null>(null);

  const copySelectionToClipboard = useCallback(
    async (isCut = false) => {
      if (!activeSheet) return;
      const n = normalizeRange(selection);
      if (isCut && !guardCellEdit(n, 'cut cells from')) return;
      const lines: string[] = [];
      const clipCells: Array<Array<{ raw: string; dropdownId?: string; link?: string } | null>> = [];
      for (let r = n.minRow; r <= n.maxRow; r++) {
        const vals: string[] = [];
        const rowClip: Array<{ raw: string; dropdownId?: string; link?: string } | null> = [];
        for (let c = n.minCol; c <= n.maxCol; c++) {
          const cellObj = activeSheet.cells[cellKey(r, c)];
          vals.push(cellObj?.raw ?? '');
          rowClip.push(
            cellObj
              ? {
                  raw: cellObj.raw,
                  ...(cellObj.dropdownId ? { dropdownId: cellObj.dropdownId } : {}),
                  ...(cellObj.link ? { link: cellObj.link } : {}),
                }
              : null,
          );
        }
        lines.push(vals.join('\t'));
        clipCells.push(rowClip);
      }
      const text = lines.join('\n');
      internalClipboardRef.current = { text, cells: clipCells };
      if (textBoxClipboardRef.current) {
        textBoxClipboardRef.current = null;
        setTextBoxClipboard(null);
      }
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
      const clip = internalClipboardRef.current;
      const normalizeClipText = (s: string) => s.replace(/\r\n/g, '\n').replace(/\n$/, '');
      const matchesInternalClip =
        clip !== null && normalizeClipText(clip.text) === normalizeClipText(text);
      const rows = parseDelimited(text, text.includes('\t') ? '\t' : ',');
      const startR = selection.start.row;
      const startC = selection.start.col;
      const maxCols = rows.reduce((m, rVals) => Math.max(m, rVals.length), 1);
      if (
        !guardCellEdit(
          {
            minRow: startR,
            maxRow: startR + Math.max(0, rows.length - 1),
            minCol: startC,
            maxCol: startC + maxCols - 1,
          },
          'paste into',
        )
      ) {
        return;
      }
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        let maxPasteCols = 1;
        rows.forEach((rVals, ri) => {
          maxPasteCols = Math.max(maxPasteCols, rVals.length);
          rVals.forEach((val, ci) => {
            const k = cellKey(startR + ri, startC + ci);
            const prev = cells[k];
            const clipCell = matchesInternalClip ? clip?.cells[ri]?.[ci] : undefined;
            const nextDropdownId = matchesInternalClip
              ? clipCell?.dropdownId
              : prev?.dropdownId;
            const rawNextLink = matchesInternalClip ? clipCell?.link : prev?.link;
            const nextLink = rawNextLink ? sanitizeCellLinkUrl(rawNextLink) ?? undefined : undefined;
            if (val === '' && !prev?.style && !nextDropdownId && !nextLink) {
              delete cells[k];
            } else {
              cells[k] = {
                raw: val,
                ...(prev?.style ? { style: prev.style } : {}),
                ...(nextDropdownId ? { dropdownId: nextDropdownId } : {}),
                ...(nextLink ? { link: nextLink } : {}),
              };
            }
          });
        });
        const ext = extendTablesForBottomRange(
          sheet.tables,
          sheet.autoFilter,
          {
            minRow: startR,
            maxRow: startR + rows.length - 1,
            minCol: startC,
            maxCol: startC + maxPasteCols - 1,
          },
          cells,
        );
        const validDropdownIds = new Set((doc?.workbook.dropdowns ?? []).map((d) => d.id));
        for (const item of ext.extendedTables) {
          fillCalculatedFieldsForRows(
            item.table,
            item.prevMaxRow + 1,
            item.nextMaxRow,
            cells,
            shiftFormula,
            false,
          );
          applyColumnFormatsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
            force: false,
          });
          if (validDropdownIds.size > 0 && item.table.columnDropdowns) {
            applyColumnDropdownsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
              force: false,
              validDropdownIds,
            });
          }
        }
        if (ext.tables && ext.tables.length > 0) {
          const pasteMaxR = startR + rows.length - 1;
          const pasteMaxC = startC + maxPasteCols - 1;
          for (const t of ext.tables) {
            const bounds = getTableDataBounds(t);
            if (!bounds.hasDataRows) continue;
            const r0 = Math.max(bounds.minRow, startR);
            const r1 = Math.min(bounds.maxRow, pasteMaxR);
            if (r1 < r0 || pasteMaxC < t.range.minCol || startC > t.range.maxCol) continue;
            if (t.columnFormats) {
              applyColumnFormatsForRows(t, r0, r1, cells, { force: false });
            }
            if (validDropdownIds.size > 0 && t.columnDropdowns) {
              applyColumnDropdownsForRows(t, r0, r1, cells, {
                force: false,
                validDropdownIds,
              });
            }
          }
        }
        return {
          ...sheet,
          rowCount: Math.max(sheet.rowCount, startR + rows.length + 5),
          colCount: Math.max(sheet.colCount, startC + maxPasteCols + 2),
          cells,
          tables: ext.tables,
          autoFilter: ext.autoFilter,
        };
      });
    },
    [activeSheet, doc?.workbook.dropdowns, selection.start.row, selection.start.col, updateActiveSheet],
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
      text = internalClipboardRef.current.text;
    }
    if (!text) {
      showToast('Clipboard is empty');
      return;
    }
    pasteTextAtSelection(text);
    showToast('Pasted');
  }, [activeSheet, pasteTextAtSelection, showToast]);

  // --- Workbook Cell Dropdowns ---
  const workbookDropdowns = useMemo(
    () => doc?.workbook.dropdowns ?? [],
    [doc?.workbook.dropdowns],
  );

  const dropdownUsageCounts = useMemo(() => {
    if (!doc || !dropdownManagerOpen) return {};
    return computeDropdownUsageCounts(doc.workbook);
  }, [doc?.workbook.dropdowns, doc?.workbook.sheets, dropdownManagerOpen]);

  const isCellContextMenuOpen = contextMenu?.target.kind === 'cell';

  const selectionDropdownStats = useMemo(() => {
    if (!activeSheet || (!dropdownManagerOpen && !isCellContextMenuOpen)) {
      return { count: 0, hasDropdown: false };
    }
    const ranges = getTargetRanges();
    let count = 0;
    for (const n of ranges) {
      count += (n.maxRow - n.minRow + 1) * (n.maxCol - n.minCol + 1);
    }
    if (workbookDropdowns.length === 0) {
      return { count, hasDropdown: false };
    }
    const validIds = new Set(workbookDropdowns.map((d) => d.id));
    let hasDropdown = false;
    const cellEntries = Object.entries(activeSheet.cells);
    if (count > cellEntries.length) {
      // Sparse scan: faster for full-column, full-row, or select-all selections
      for (const [key, cell] of cellEntries) {
        if (!cell.dropdownId || !validIds.has(cell.dropdownId)) continue;
        const ref = parseCellRef(key);
        if (!ref) continue;
        if (
          ranges.some(
            (n) =>
              ref.row >= n.minRow &&
              ref.row <= n.maxRow &&
              ref.col >= n.minCol &&
              ref.col <= n.maxCol,
          )
        ) {
          hasDropdown = true;
          break;
        }
      }
    } else {
      for (const n of ranges) {
        for (let r = n.minRow; r <= n.maxRow && !hasDropdown; r++) {
          for (let c = n.minCol; c <= n.maxCol; c++) {
            const id = activeSheet.cells[cellKey(r, c)]?.dropdownId;
            if (id && validIds.has(id)) {
              hasDropdown = true;
              break;
            }
          }
        }
        if (hasDropdown) break;
      }
    }
    return { count, hasDropdown };
  }, [activeSheet, getTargetRanges, workbookDropdowns, dropdownManagerOpen, isCellContextMenuOpen]);

  const handleToggleDropdownManager = useCallback((anchorRect?: DOMRect) => {
    setDropdownManagerOpen((prev) => {
      const next = !prev;
      if (next) {
        setDropdownAnchorRect(anchorRect ?? null);
        // Always start on the clean dropdown list when clicking the toolbar button
        setActiveDropdownId(null);
      }
      return next;
    });
  }, []);

  const handleApplyDropdownToSelection = useCallback(
    (dropdownId: string) => {
      if (!activeSheet || !doc) return;
      const dd = findDropdownById(doc.workbook.dropdowns, dropdownId);
      if (!dd) return;
      const targets = getTargetRanges();
      let count = 0;
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        for (const n of targets) {
          for (let r = n.minRow; r <= n.maxRow; r++) {
            for (let c = n.minCol; c <= n.maxCol; c++) {
              const k = cellKey(r, c);
              const cur = cells[k];
              cells[k] = {
                raw: cur?.raw ?? '',
                ...(cur?.style ? { style: cur.style } : {}),
                dropdownId,
              };
              count++;
            }
          }
        }
        return { ...sheet, cells };
      });
      showToast(
        count === 1
          ? `Inserted “${dd.name}” dropdown`
          : `Inserted “${dd.name}” dropdown into ${count} cells`,
      );
    },
    [activeSheet, doc, getTargetRanges, updateActiveSheet, showToast],
  );

  const handleRemoveDropdownFromSelection = useCallback(() => {
    if (!activeSheet) return;
    const targets = getTargetRanges();
    let removed = 0;
    updateActiveSheet((sheet) => {
      const cells = { ...sheet.cells };
      for (const n of targets) {
        for (let r = n.minRow; r <= n.maxRow; r++) {
          for (let c = n.minCol; c <= n.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = cells[k];
            if (!cur?.dropdownId) continue;
            removed++;
            const updated = buildCellData(cur.raw, cur.style, undefined, cur.link);
            if (updated) cells[k] = updated;
            else delete cells[k];
          }
        }
      }
      return { ...sheet, cells };
    });
    if (removed > 0) {
      showToast(
        removed === 1 ? 'Removed dropdown from cell' : `Removed dropdown from ${removed} cells`,
      );
    }
  }, [activeSheet, getTargetRanges, updateActiveSheet, showToast]);

  const handleOpenLinkModal = useCallback(
    (addr?: CellAddress) => {
      if (!activeSheet || activeSheet.dashboard) return;
      if (editingCell) commitEdit('stay');
      const target = addr ?? selection.start;
      setSelection({ start: target, end: target });
      setSelectedCols([]);
      setSelectedRows([]);
      setLinkModalState({ open: true, addr: target, sheetId: activeSheet.id });
    },
    [activeSheet, editingCell, commitEdit, selection.start],
  );

  const handleSaveLink = useCallback(
    (displayText: string, rawUrl: string) => {
      const target = linkModalState.addr;
      if (!activeSheet || !target) return;
      if (linkModalState.sheetId && linkModalState.sheetId !== activeSheet.id) {
        setLinkModalState({ open: false, addr: null, sheetId: null });
        return;
      }
      const safeUrl = sanitizeCellLinkUrl(rawUrl);
      if (!safeUrl) {
        showToast('Enter a valid link (http, https, mailto, or tel).', 'err');
        return;
      }
      const k = cellKey(target.row, target.col);
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        const existing = cells[k];
        const nextRaw = displayText.trim() || safeUrl;
        const updated = buildCellData(nextRaw, existing?.style, existing?.dropdownId, safeUrl);
        if (updated) cells[k] = updated;
        else delete cells[k];
        return { ...sheet, cells };
      });
      setLinkModalState({ open: false, addr: null, sheetId: null });
      showToast(`Saved link in ${k}`);
    },
    [activeSheet, linkModalState.addr, linkModalState.sheetId, updateActiveSheet, showToast],
  );

  const handleRemoveLink = useCallback(
    (addr?: CellAddress) => {
      const target = addr ?? linkModalState.addr ?? selection.start;
      if (!activeSheet || !target) return;
      if (!addr && linkModalState.sheetId && linkModalState.sheetId !== activeSheet.id) {
        setLinkModalState({ open: false, addr: null, sheetId: null });
        return;
      }
      const k = cellKey(target.row, target.col);
      const existing = activeSheet.cells[k];
      if (!existing) {
        setLinkModalState({ open: false, addr: null, sheetId: null });
        return;
      }
      const isFormulaLink = /^\s*=\s*HYPERLINK\s*\(/i.test(existing.raw);
      const fallbackText = isFormulaLink
        ? formatDisplayValue(evaluated[k], existing.style)
        : existing.raw;
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        const cur = cells[k];
        if (!cur) return sheet;
        const updated = buildCellData(
          isFormulaLink ? fallbackText : cur.raw,
          cur.style,
          cur.dropdownId,
          undefined,
        );
        if (updated) cells[k] = updated;
        else delete cells[k];
        return { ...sheet, cells };
      });
      setLinkModalState({ open: false, addr: null, sheetId: null });
      showToast(`Removed link from ${k}`);
    },
    [
      activeSheet,
      linkModalState.addr,
      linkModalState.sheetId,
      selection.start,
      evaluated,
      updateActiveSheet,
      showToast,
    ],
  );

  const handleCreateDropdown = useCallback(
    (applyToSelection: boolean) => {
      if (!doc) return;
      const existingNames = (doc.workbook.dropdowns ?? []).map((d) => d.name);
      const created = createDefaultDropdown(existingNames);
      const targets = applyToSelection && activeSheet ? getTargetRanges() : [];
      updateWorkbook((wb) => {
        const nextDropdowns = [...(wb.dropdowns ?? []), created];
        if (!applyToSelection || targets.length === 0) {
          return { ...wb, dropdowns: nextDropdowns };
        }
        return {
          ...wb,
          dropdowns: nextDropdowns,
          sheets: wb.sheets.map((s) => {
            if (s.id !== wb.activeSheetId) return s;
            const cells = { ...s.cells };
            for (const n of targets) {
              for (let r = n.minRow; r <= n.maxRow; r++) {
                for (let c = n.minCol; c <= n.maxCol; c++) {
                  const k = cellKey(r, c);
                  const cur = cells[k];
                  cells[k] = {
                    raw: cur?.raw ?? '',
                    ...(cur?.style ? { style: cur.style } : {}),
                    dropdownId: created.id,
                  };
                }
              }
            }
            return { ...s, cells };
          }),
        };
      });
      const btnRect = document
        .querySelector('[data-dropdown-manager-btn="true"]')
        ?.getBoundingClientRect();
      if (btnRect) setDropdownAnchorRect(btnRect);
      setActiveDropdownId(created.id);
      setDropdownManagerOpen(true);
      const isDelimitedFile = doc.fileType === 'csv' || doc.fileType === 'tsv';
      if (isDelimitedFile) {
        setDismissedCsvDropdownNoticePath((prev) => (prev === doc.path ? null : prev));
      }
      showToast(
        isDelimitedFile
          ? `Created “${created.name}” — save as a workbook to keep dropdowns`
          : applyToSelection
            ? `Created “${created.name}” and inserted into selection`
            : `Created “${created.name}” dropdown`,
      );
    },
    [doc, activeSheet, getTargetRanges, updateWorkbook, showToast],
  );

  const handleOpenDropdownFromRange = useCallback(
    (mode: 'create' | 'add', targetDropdownId?: string | null) => {
      if (!doc || !activeSheet || activeSheet.dashboard) return;
      const ranges = getTargetRanges();
      if (ranges.length === 0) return;

      // Infer smart default name from table column header or cell directly above a single-column selection
      let preferredName: string | undefined;
      if (ranges.length === 1 && ranges[0].minCol === ranges[0].maxCol) {
        const { minRow, minCol } = ranges[0];
        const table = findTableAt(activeSheet.tables, minRow, minCol);
        if (table?.hasHeaders && minRow >= table.range.minRow) {
          const hk = cellKey(table.range.minRow, minCol);
          const hdrEval = evaluated[hk];
          const hdrCell = activeSheet.cells[hk];
          const hdrText = (
            hdrEval !== undefined && hdrEval !== null
              ? formatDisplayValue(hdrEval, hdrCell?.style)
              : hdrCell?.raw ?? ''
          ).trim();
          if (hdrText && minRow > table.range.minRow) {
            preferredName = hdrText;
          }
        }
        if (!preferredName && minRow > 0) {
          const ak = cellKey(minRow - 1, minCol);
          const aboveEval = evaluated[ak];
          const aboveCell = activeSheet.cells[ak];
          const aboveText = (
            aboveEval !== undefined && aboveEval !== null
              ? formatDisplayValue(aboveEval, aboveCell?.style)
              : aboveCell?.raw ?? ''
          ).trim();
          if (aboveText && Number.isNaN(Number(aboveText.replace(/[,$%]/g, '')))) {
            preferredName = aboveText;
          }
        }
      }

      const existingNames = (doc.workbook.dropdowns ?? []).map((d) => d.name);
      const extraction = extractDistinctValuesFromRanges({
        cells: activeSheet.cells,
        ranges,
        extraKeys: Object.keys(evaluated),
        getDisplayValue: (_r, _c, k) => {
          const evalVal = evaluated[k];
          const cell = activeSheet.cells[k];
          if (evalVal !== undefined && evalVal !== null) {
            return formatDisplayValue(evalVal, cell?.style);
          }
          if (!cell) return null;
          return cell.raw ?? null;
        },
        parseKey: (k) => parseCellRef(k),
        makeKey: cellKey,
        formatRange: formatRangeA1,
        preferredName,
        existingNames,
      });

      setDropdownManagerOpen(false);
      setDropdownFromRangeState({
        open: true,
        mode: mode === 'add' && (doc.workbook.dropdowns?.length ?? 0) > 0 ? 'add' : 'create',
        targetDropdownId: targetDropdownId ?? null,
        ranges,
        extraction,
      });
    },
    [doc, activeSheet, getTargetRanges, evaluated],
  );

  const handleCommitDropdownFromRange = useCallback(
    (payload: DropdownFromRangeCommitPayload) => {
      if (!doc || !activeSheet) return;
      const { mode, name, targetDropdownId, selectedLabels, applyToSelection, ranges } = payload;

      let targetName = name.trim() || 'Dropdown';
      let addedCount = 0;
      const appliedCellCount = applyToSelection
        ? ranges.reduce(
            (sum, n) => sum + (n.maxRow - n.minRow + 1) * (n.maxCol - n.minCol + 1),
            0,
          )
        : 0;

      if (mode === 'create') {
        const dedupedLabels: string[] = [];
        const seen = new Set<string>();
        for (const raw of selectedLabels) {
          const t = raw.trim();
          const low = t.toLowerCase();
          if (!t || seen.has(low)) continue;
          seen.add(low);
          dedupedLabels.push(t);
        }
        if (dedupedLabels.length === 0) return;

        const created: CellDropdown = {
          id: createDropdownId(),
          name: targetName,
          options: dedupedLabels.map((label, idx) => ({
            id: createDropdownOptionId(),
            label,
            color: pickNextDropdownColor(idx),
          })),
        };
        addedCount = created.options.length;

        updateWorkbook((wb) => {
          const nextDropdowns = [...(wb.dropdowns ?? []), created];
          if (!applyToSelection || ranges.length === 0) {
            return { ...wb, dropdowns: nextDropdowns };
          }
          return {
            ...wb,
            dropdowns: nextDropdowns,
            sheets: wb.sheets.map((s) => {
              if (s.id !== wb.activeSheetId) return s;
              const cells = { ...s.cells };
              for (const n of ranges) {
                for (let r = n.minRow; r <= n.maxRow; r++) {
                  for (let c = n.minCol; c <= n.maxCol; c++) {
                    const k = cellKey(r, c);
                    const cur = cells[k];
                    cells[k] = {
                      raw: cur?.raw ?? '',
                      ...(cur?.style ? { style: cur.style } : {}),
                      dropdownId: created.id,
                    };
                  }
                }
              }
              return { ...s, cells };
            }),
          };
        });
      } else {
        if (!targetDropdownId) return;
        const existing = findDropdownById(doc.workbook.dropdowns, targetDropdownId);
        if (!existing) return;
        targetName = existing.name;

        const existingLower = new Set(
          existing.options.map((o) => o.label.trim().toLowerCase()).filter(Boolean),
        );
        const newOptions = [] as CellDropdown['options'];
        let colorIdx = existing.options.length;
        for (const raw of selectedLabels) {
          const t = raw.trim();
          const low = t.toLowerCase();
          if (!t || existingLower.has(low)) continue;
          existingLower.add(low);
          newOptions.push({
            id: createDropdownOptionId(),
            label: t,
            color: pickNextDropdownColor(colorIdx++),
          });
        }
        addedCount = newOptions.length;

        if (addedCount === 0 && (!applyToSelection || ranges.length === 0)) return;

        updateWorkbook((wb) => {
          const nextDropdowns =
            addedCount > 0
              ? (wb.dropdowns ?? []).map((d) =>
                  d.id === targetDropdownId
                    ? { ...d, options: [...d.options, ...newOptions] }
                    : d,
                )
              : (wb.dropdowns ?? []);
          if (!applyToSelection || ranges.length === 0) {
            return { ...wb, dropdowns: nextDropdowns };
          }
          return {
            ...wb,
            dropdowns: nextDropdowns,
            sheets: wb.sheets.map((s) => {
              if (s.id !== wb.activeSheetId) return s;
              const cells = { ...s.cells };
              for (const n of ranges) {
                for (let r = n.minRow; r <= n.maxRow; r++) {
                  for (let c = n.minCol; c <= n.maxCol; c++) {
                    const k = cellKey(r, c);
                    const cur = cells[k];
                    cells[k] = {
                      raw: cur?.raw ?? '',
                      ...(cur?.style ? { style: cur.style } : {}),
                      dropdownId: targetDropdownId,
                    };
                  }
                }
              }
              return { ...s, cells };
            }),
          };
        });
      }

      const isDelimitedFile = doc.fileType === 'csv' || doc.fileType === 'tsv';
      if (isDelimitedFile) {
        setDismissedCsvDropdownNoticePath((prev) => (prev === doc.path ? null : prev));
      }

      if (isDelimitedFile) {
        showToast(`Updated “${targetName}” — save as a workbook to keep dropdowns`);
      } else if (mode === 'create') {
        showToast(
          applyToSelection && appliedCellCount > 0
            ? `Created “${targetName}” with ${addedCount} ${addedCount === 1 ? 'option' : 'options'} and applied to ${appliedCellCount} ${appliedCellCount === 1 ? 'cell' : 'cells'}`
            : `Created “${targetName}” with ${addedCount} ${addedCount === 1 ? 'option' : 'options'}`,
        );
      } else if (addedCount > 0) {
        showToast(
          applyToSelection && appliedCellCount > 0
            ? `Added ${addedCount} ${addedCount === 1 ? 'value' : 'values'} to “${targetName}” and applied to ${appliedCellCount} ${appliedCellCount === 1 ? 'cell' : 'cells'}`
            : `Added ${addedCount} ${addedCount === 1 ? 'value' : 'values'} to “${targetName}”`,
        );
      } else {
        showToast(
          appliedCellCount === 1
            ? `Applied “${targetName}” dropdown to cell`
            : `Applied “${targetName}” dropdown to ${appliedCellCount} cells`,
        );
      }
    },
    [doc, activeSheet, updateWorkbook, showToast],
  );

  const handleRenameDropdown = useCallback(
    (dropdownId: string, name: string) => {
      updateWorkbook((wb) => ({
        ...wb,
        dropdowns: (wb.dropdowns ?? []).map((d) =>
          d.id === dropdownId ? { ...d, name } : d,
        ),
      }));
    },
    [updateWorkbook],
  );

  const handleAddDropdownOption = useCallback(
    (dropdownId: string, label: string, color: string) => {
      const opt = { id: createDropdownOptionId(), label, color };
      updateWorkbook((wb) => ({
        ...wb,
        dropdowns: (wb.dropdowns ?? []).map((d) =>
          d.id === dropdownId ? { ...d, options: [...d.options, opt] } : d,
        ),
      }));
    },
    [updateWorkbook],
  );

  const handleUpdateDropdownOption = useCallback(
    (
      dropdownId: string,
      optionId: string,
      patch: { label?: string; color?: string },
    ) => {
      updateWorkbook((wb) => {
        const targetDd = (wb.dropdowns ?? []).find((d) => d.id === dropdownId);
        const oldOpt = targetDd?.options.find((o) => o.id === optionId);
        const oldLabelLower = oldOpt?.label.trim().toLowerCase();
        const renamedLabel =
          patch.label !== undefined && oldOpt && patch.label !== oldOpt.label
            ? patch.label
            : null;
        const nextDropdowns = (wb.dropdowns ?? []).map((d) =>
          d.id === dropdownId
            ? {
                ...d,
                options: d.options.map((o) =>
                  o.id === optionId ? { ...o, ...patch } : o,
                ),
              }
            : d,
        );
        if (!renamedLabel || !oldLabelLower) {
          return { ...wb, dropdowns: nextDropdowns };
        }
        // Keep existing cells that picked the old option label in sync with the renamed label
        const nextSheets = wb.sheets.map((s) => {
          let changed = false;
          const cells = { ...s.cells };
          for (const [k, cell] of Object.entries(cells)) {
            if (
              cell.dropdownId === dropdownId &&
              cell.raw.trim().toLowerCase() === oldLabelLower
            ) {
              cells[k] = { ...cell, raw: renamedLabel };
              changed = true;
            }
          }
          return changed ? { ...s, cells } : s;
        });
        return { ...wb, dropdowns: nextDropdowns, sheets: nextSheets };
      });
    },
    [updateWorkbook],
  );

  const handleDeleteDropdownOption = useCallback(
    (dropdownId: string, optionId: string) => {
      updateWorkbook((wb) => ({
        ...wb,
        dropdowns: (wb.dropdowns ?? []).map((d) =>
          d.id === dropdownId
            ? { ...d, options: d.options.filter((o) => o.id !== optionId) }
            : d,
        ),
      }));
    },
    [updateWorkbook],
  );

  const handleDeleteDropdown = useCallback(
    (dropdownId: string) => {
      if (!doc) return;
      const target = findDropdownById(doc.workbook.dropdowns, dropdownId);
      updateWorkbook((wb) => ({
        ...wb,
        dropdowns: (wb.dropdowns ?? []).filter((d) => d.id !== dropdownId),
        sheets: wb.sheets.map((s) => {
          let changed = false;
          const cells = { ...s.cells };
          for (const [k, cell] of Object.entries(cells)) {
            if (cell.dropdownId !== dropdownId) continue;
            changed = true;
            const updated = buildCellData(cell.raw, cell.style, undefined, cell.link);
            if (updated) cells[k] = updated;
            else delete cells[k];
          }
          let tablesChanged = false;
          const nextTables = s.tables?.map((t) => {
            if (!t.columnDropdowns) return t;
            let matched = false;
            const nextMap: Record<number, string> = {};
            for (const [offsetStr, id] of Object.entries(t.columnDropdowns)) {
              if (id === dropdownId) {
                matched = true;
              } else {
                nextMap[Number(offsetStr)] = id;
              }
            }
            if (!matched) return t;
            tablesChanged = true;
            const cleaned = cleanColumnDropdownsMap(nextMap);
            const { columnDropdowns: _oldDd, ...rest } = t;
            return cleaned ? { ...rest, columnDropdowns: cleaned } : rest;
          });
          if (!changed && !tablesChanged) return s;
          return {
            ...s,
            ...(changed ? { cells } : {}),
            ...(tablesChanged ? { tables: nextTables } : {}),
          };
        }),
      }));
      if (activeDropdownId === dropdownId) {
        setActiveDropdownId(null);
      }
      if (cellDropdownPopover?.dropdownId === dropdownId) {
        setCellDropdownPopover(null);
      }
      if (target) {
        showToast(`Deleted “${target.name}” dropdown`);
      }
    },
    [doc, activeDropdownId, cellDropdownPopover, updateWorkbook, showToast],
  );

  const handleOpenCellDropdown = useCallback(
    (addr: CellAddress, dropdownId: string, anchorRect: DOMRect) => {
      if (editingCell) commitEdit('stay');
      setSelection({ start: addr, end: addr });
      setSelectedCols([]);
      setSelectedRows([]);
      setCellDropdownPopover({
        row: addr.row,
        col: addr.col,
        dropdownId,
        rect: anchorRect,
      });
    },
    [editingCell, commitEdit],
  );

  const handlePickDropdownValue = useCallback(
    (row: number, col: number, value: string) => {
      if (!activeSheet) return;
      const k = cellKey(row, col);
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        const existing = cells[k];
        const updated = buildCellData(
          value,
          existing?.style,
          existing?.dropdownId,
          existing?.link,
        );
        if (updated) cells[k] = updated;
        else delete cells[k];
        const ext = extendTablesForBottomRange(
          sheet.tables,
          sheet.autoFilter,
          { minRow: row, maxRow: row, minCol: col, maxCol: col },
          cells,
        );
        const validDropdownIds = new Set((doc?.workbook.dropdowns ?? []).map((d) => d.id));
        for (const item of ext.extendedTables) {
          fillCalculatedFieldsForRows(
            item.table,
            item.prevMaxRow + 1,
            item.nextMaxRow,
            cells,
            shiftFormula,
            false,
          );
          applyColumnFormatsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
            force: false,
          });
          if (validDropdownIds.size > 0 && item.table.columnDropdowns) {
            applyColumnDropdownsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
              force: false,
              validDropdownIds,
            });
          }
        }
        return { ...sheet, cells, tables: ext.tables, autoFilter: ext.autoFilter };
      });
      setCellDropdownPopover(null);
    },
    [activeSheet, doc?.workbook.dropdowns, updateActiveSheet],
  );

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
      if (!guardCellEdit(target, 'autofill cells in')) return;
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
              ...(srcCell.dropdownId ? { dropdownId: srcCell.dropdownId } : {}),
            };
          }
        }
        const ext = extendTablesForBottomRange(sheet.tables, sheet.autoFilter, target, cells);
        const validDropdownIds = new Set((doc?.workbook.dropdowns ?? []).map((d) => d.id));
        for (const item of ext.extendedTables) {
          fillCalculatedFieldsForRows(
            item.table,
            item.prevMaxRow + 1,
            item.nextMaxRow,
            cells,
            shiftFormula,
            false,
          );
          applyColumnFormatsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
            force: false,
          });
          if (validDropdownIds.size > 0 && item.table.columnDropdowns) {
            applyColumnDropdownsForRows(item.table, item.prevMaxRow + 1, item.nextMaxRow, cells, {
              force: false,
              validDropdownIds,
            });
          }
        }
        return { ...sheet, cells, tables: ext.tables, autoFilter: ext.autoFilter };
      });
      setSelection({
        start: { row: target.minRow, col: target.minCol },
        end: { row: target.maxRow, col: target.maxCol },
      });
    },
    [activeSheet, doc?.workbook.dropdowns, updateActiveSheet],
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

  const handleResizeRow = useCallback(
    (row: number, height: number) => {
      updateActiveSheet((sheet) => ({
        ...sheet,
        rowHeights: { ...sheet.rowHeights, [row]: height },
      }), false);
    },
    [updateActiveSheet],
  );

  const insertRowAt = useCallback(
    (insertAt: number, count = 1) => {
      if (activeSheet && !guardSheetEdit(activeSheet.id, 'insert rows on')) return;
      const n = Math.max(1, Math.floor(count));
      updateWorkbook((wb) => {
        const activeId = wb.activeSheetId;
        const targetSheetName = wb.sheets.find((s) => s.id === activeId)?.name ?? '';
        const adjustTableFormulas = (
          tables: typeof wb.sheets[number]['tables'],
          formulaSheetName: string,
          requireBang: boolean,
        ) => {
          if (!tables || tables.length === 0) return tables;
          let tablesChanged = false;
          const nextTables = tables.map((t) => {
            if (!t.calculatedFields) return t;
            let calcChanged = false;
            const nextCalc: typeof t.calculatedFields = {};
            for (const [k, cf] of Object.entries(t.calculatedFields)) {
              const off = Number(k);
              if (cf.formula && (!requireBang || cf.formula.includes('!'))) {
                const nextFormula = adjustFormulaForInsert(
                  cf.formula,
                  'row',
                  insertAt,
                  n,
                  targetSheetName,
                  formulaSheetName,
                );
                if (nextFormula !== cf.formula) {
                  calcChanged = true;
                  nextCalc[off] = { ...cf, formula: nextFormula };
                  continue;
                }
              }
              nextCalc[off] = cf;
            }
            if (!calcChanged) return t;
            tablesChanged = true;
            return { ...t, calculatedFields: nextCalc };
          });
          return tablesChanged ? nextTables : tables;
        };
        const nextNamedRanges = shiftNamedRangesOnInsertRow(wb.namedRanges, activeId, insertAt, n);
        return {
          ...wb,
          ...(nextNamedRanges ? { namedRanges: nextNamedRanges } : {}),
          sheets: wb.sheets.map((sheet) => {
            if (sheet.id !== activeId) {
              const shiftedPivots = shiftPivotsOnInsertRow(
                sheet.pivots,
                sheet.id,
                activeId,
                insertAt,
                n,
              );
              let nextCells = sheet.cells;
              let cellsChanged = false;
              for (const [k, v] of Object.entries(sheet.cells)) {
                if (!v.raw.startsWith('=') || !v.raw.includes('!')) continue;
                const nextRaw = adjustFormulaForInsert(
                  v.raw,
                  'row',
                  insertAt,
                  n,
                  targetSheetName,
                  sheet.name,
                );
                if (nextRaw !== v.raw) {
                  if (!cellsChanged) {
                    nextCells = { ...sheet.cells };
                    cellsChanged = true;
                  }
                  nextCells[k] = { ...v, raw: nextRaw };
                }
              }
              const nextTables = adjustTableFormulas(sheet.tables, sheet.name, true);
              const shiftedCharts = shiftChartsOnInsert(
                sheet.charts,
                sheet.id,
                activeId,
                'row',
                insertAt,
                n,
              );
              const shiftedDashboard = shiftDashboardChartsOnInsert(
                sheet.dashboard,
                sheet.id,
                activeId,
                'row',
                insertAt,
                n,
              );
              if (
                shiftedPivots === sheet.pivots &&
                !cellsChanged &&
                nextTables === sheet.tables &&
                shiftedCharts === sheet.charts &&
                shiftedDashboard === sheet.dashboard
              ) {
                return sheet;
              }
              return {
                ...sheet,
                cells: nextCells,
                pivots: shiftedPivots,
                ...(nextTables ? { tables: nextTables } : { tables: undefined }),
                ...(shiftedCharts !== sheet.charts ? { charts: shiftedCharts } : {}),
                ...(shiftedDashboard !== sheet.dashboard ? { dashboard: shiftedDashboard } : {}),
              };
            }
            const cells: Record<string, CellData> = {};
            for (const [k, v] of Object.entries(sheet.cells)) {
              const ref = parseCellRef(k);
              if (!ref) continue;
              const nr = ref.row >= insertAt ? ref.row + n : ref.row;
              if (v.raw.startsWith('=')) {
                const nextRaw = adjustFormulaForInsert(
                  v.raw,
                  'row',
                  insertAt,
                  n,
                  targetSheetName,
                  sheet.name,
                );
                cells[cellKey(nr, ref.col)] = nextRaw === v.raw ? v : { ...v, raw: nextRaw };
              } else {
                cells[cellKey(nr, ref.col)] = v;
              }
            }
            const rowHeights: Record<number, number> = {};
            for (const [rStr, h] of Object.entries(sheet.rowHeights)) {
              const r = Number(rStr);
              rowHeights[r >= insertAt ? r + n : r] = h;
            }
            let autoFilter = sheet.autoFilter;
            if (autoFilter) {
              const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
              autoFilter = {
                ...autoFilter,
                range: {
                  minRow: insertAt <= minRow ? minRow + n : minRow,
                  maxRow: insertAt <= maxRow ? maxRow + n : maxRow,
                  minCol,
                  maxCol,
                },
              };
            }
            const merges = shiftMergesOnInsertRow(sheet.merges, insertAt, n);
            const tables = adjustTableFormulas(
              shiftTablesOnInsertRow(sheet.tables, insertAt, undefined, n),
              sheet.name,
              false,
            );
            const pivots = shiftPivotsOnInsertRow(sheet.pivots, sheet.id, activeId, insertAt, n);
            const conditionalFormats = shiftConditionalFormatsOnInsertRow(
              sheet.conditionalFormats,
              insertAt,
              n,
            );
            if (tables && tables.length > 0) {
              const validDropdownIds = new Set((wb.dropdowns ?? []).map((d) => d.id));
              if (validDropdownIds.size > 0) {
                for (const t of tables) {
                  if (!t.columnDropdowns) continue;
                  const bounds = getTableDataBounds(t);
                  if (bounds.hasDataRows && insertAt >= bounds.minRow && insertAt <= bounds.maxRow) {
                    applyColumnDropdownsForRows(t, insertAt, Math.min(bounds.maxRow, insertAt + n - 1), cells, {
                      force: false,
                      validDropdownIds,
                    });
                  }
                }
              }
            }
            const comments = shiftCommentsOnInsertRow(sheet.comments, insertAt, n);
            const charts = shiftChartsOnInsert(sheet.charts, sheet.id, activeId, 'row', insertAt, n);
            const dashboard = shiftDashboardChartsOnInsert(
              sheet.dashboard,
              sheet.id,
              activeId,
              'row',
              insertAt,
              n,
            );
            return {
              ...sheet,
              rowCount: sheet.rowCount + n,
              cells,
              rowHeights,
              autoFilter,
              ...(comments ? { comments } : { comments: undefined }),
              ...(merges ? { merges } : { merges: undefined }),
              ...(tables ? { tables } : { tables: undefined }),
              ...(pivots ? { pivots } : { pivots: undefined }),
              ...(conditionalFormats
                ? { conditionalFormats }
                : { conditionalFormats: undefined }),
              ...(charts !== sheet.charts ? { charts } : {}),
              ...(dashboard !== sheet.dashboard ? { dashboard } : {}),
            };
          }),
        };
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
    },
    [updateWorkbook],
  );

  const toolbarRowInsertCount = useMemo(() => {
    if (selectedRows.length > 0) return selectedRows.length;
    if (!activeSheet) return 1;
    const norm = normalizeRange(selection);
    if (selectedCols.length > 0) return 1;
    if (norm.minRow === 0 && norm.maxRow === activeSheet.rowCount - 1) return 1;
    return Math.max(1, norm.maxRow - norm.minRow + 1);
  }, [selectedRows, selectedCols, selection, activeSheet]);

  const toolbarColInsertCount = useMemo(() => {
    if (selectedCols.length > 0) return selectedCols.length;
    if (!activeSheet) return 1;
    const norm = normalizeRange(selection);
    if (selectedRows.length > 0) return 1;
    if (norm.minCol === 0 && norm.maxCol === activeSheet.colCount - 1) return 1;
    return Math.max(1, norm.maxCol - norm.minCol + 1);
  }, [selectedRows, selectedCols, selection, activeSheet]);

  const handleInsertRow = useCallback(() => {
    const insertAt =
      selectedRows.length > 0
        ? Math.min(...selectedRows)
        : Math.min(selection.start.row, selection.end.row);
    insertRowAt(insertAt, toolbarRowInsertCount);
  }, [insertRowAt, selectedRows, selection.start.row, selection.end.row, toolbarRowInsertCount]);

  const deleteRowsAt = useCallback(
    (rowsToDelete: number[]) => {
      if (!activeSheet) return;
      if (!guardSheetEdit(activeSheet.id, 'delete rows on')) return;
      const validDesc = Array.from(new Set(rowsToDelete))
        .filter((r) => r >= 0 && r < activeSheet.rowCount)
        .sort((a, b) => b - a);
      if (validDesc.length === 0) return;
      const validAsc = [...validDesc].reverse();
      const delSet = new Set(validAsc);
      const countBefore = (idx: number): number => {
        let lo = 0;
        let hi = validAsc.length;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (validAsc[mid] < idx) lo = mid + 1;
          else hi = mid;
        }
        return lo;
      };
      const nextRowCount = Math.max(10, activeSheet.rowCount - validAsc.length);

      updateWorkbook((wb) => {
        const activeId = wb.activeSheetId;
        const targetSheetName = wb.sheets.find((s) => s.id === activeId)?.name ?? '';
        const adjustTableFormulas = (
          tables: typeof activeSheet.tables,
          formulaSheetName: string,
          requireBang: boolean,
        ) => {
          if (!tables || tables.length === 0) return tables;
          let tablesChanged = false;
          const nextTables = tables.map((t) => {
            if (!t.calculatedFields) return t;
            let calcChanged = false;
            const nextCalc: typeof t.calculatedFields = {};
            for (const [k, cf] of Object.entries(t.calculatedFields)) {
              const off = Number(k);
              if (cf.formula && (!requireBang || cf.formula.includes('!'))) {
                const nextFormula = adjustFormulaForDelete(
                  cf.formula,
                  'row',
                  validAsc,
                  targetSheetName,
                  formulaSheetName,
                );
                if (nextFormula !== cf.formula) {
                  calcChanged = true;
                  nextCalc[off] = { ...cf, formula: nextFormula };
                  continue;
                }
              }
              nextCalc[off] = cf;
            }
            if (!calcChanged) return t;
            tablesChanged = true;
            return { ...t, calculatedFields: nextCalc };
          });
          return tablesChanged ? nextTables : tables;
        };
        let nextNamedRanges = wb.namedRanges;
        for (const delAt of validDesc) {
          nextNamedRanges = shiftNamedRangesOnDeleteRow(nextNamedRanges, activeId, delAt);
        }
        return {
          ...wb,
          ...(nextNamedRanges ? { namedRanges: nextNamedRanges } : {}),
          sheets: wb.sheets.map((sheet) => {
            if (sheet.id !== activeId) {
              let shiftedPivots = sheet.pivots;
              for (const delAt of validDesc) {
                shiftedPivots = shiftPivotsOnDeleteRow(
                  shiftedPivots,
                  sheet.id,
                  activeId,
                  delAt,
                );
              }
              let nextCells = sheet.cells;
              let cellsChanged = false;
              for (const [k, v] of Object.entries(sheet.cells)) {
                if (!v.raw.startsWith('=') || !v.raw.includes('!')) continue;
                const nextRaw = adjustFormulaForDelete(
                  v.raw,
                  'row',
                  validAsc,
                  targetSheetName,
                  sheet.name,
                );
                if (nextRaw !== v.raw) {
                  if (!cellsChanged) {
                    nextCells = { ...sheet.cells };
                    cellsChanged = true;
                  }
                  nextCells[k] = { ...v, raw: nextRaw };
                }
              }
              const nextTables = adjustTableFormulas(sheet.tables, sheet.name, true);
              const shiftedCharts = shiftChartsOnDelete(
                sheet.charts,
                sheet.id,
                activeId,
                'row',
                validAsc,
              );
              const shiftedDashboard = shiftDashboardChartsOnDelete(
                sheet.dashboard,
                sheet.id,
                activeId,
                'row',
                validAsc,
              );
              if (
                shiftedPivots === sheet.pivots &&
                !cellsChanged &&
                nextTables === sheet.tables &&
                shiftedCharts === sheet.charts &&
                shiftedDashboard === sheet.dashboard
              ) {
                return sheet;
              }
              return {
                ...sheet,
                cells: nextCells,
                pivots: shiftedPivots,
                ...(nextTables ? { tables: nextTables } : { tables: undefined }),
                ...(shiftedCharts !== sheet.charts ? { charts: shiftedCharts } : {}),
                ...(shiftedDashboard !== sheet.dashboard ? { dashboard: shiftedDashboard } : {}),
              };
            }
            // Single-pass cell & rowHeight remap: O(cellCount) regardless of how many rows are deleted
            const cells: Record<string, CellData> = {};
            for (const [k, v] of Object.entries(sheet.cells)) {
              const ref = parseCellRef(k);
              if (!ref || delSet.has(ref.row)) continue;
              const nr = ref.row - countBefore(ref.row);
              if (v.raw.startsWith('=')) {
                const nextRaw = adjustFormulaForDelete(
                  v.raw,
                  'row',
                  validAsc,
                  targetSheetName,
                  sheet.name,
                );
                cells[cellKey(nr, ref.col)] = nextRaw === v.raw ? v : { ...v, raw: nextRaw };
              } else {
                cells[cellKey(nr, ref.col)] = v;
              }
            }
            const rowHeights: Record<number, number> = {};
            for (const [rStr, h] of Object.entries(sheet.rowHeights)) {
              const r = Number(rStr);
              if (delSet.has(r)) continue;
              rowHeights[r - countBefore(r)] = h;
            }
            let autoFilter = sheet.autoFilter;
            let merges = sheet.merges;
            let tables = sheet.tables;
            let pivots = sheet.pivots;
            let conditionalFormats = sheet.conditionalFormats;
            for (const delAt of validDesc) {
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
              merges = shiftMergesOnDeleteRow(merges, delAt);
              tables = shiftTablesOnDeleteRow(tables, delAt);
              pivots = shiftPivotsOnDeleteRow(pivots, sheet.id, activeId, delAt);
              conditionalFormats = shiftConditionalFormatsOnDeleteRow(conditionalFormats, delAt);
            }
            tables = adjustTableFormulas(tables, sheet.name, false);
            const nextSheetRowCount = Math.max(10, sheet.rowCount - validAsc.length);
            const deletedFrozenRows = validAsc.filter((idx) => idx < sheet.frozenRows).length;
            const nextFrozenRows = Math.max(
              0,
              Math.min(sheet.frozenRows - deletedFrozenRows, nextSheetRowCount - 1),
            );
            const comments = shiftCommentsOnDeleteRows(sheet.comments, delSet, countBefore);
            const charts = shiftChartsOnDelete(sheet.charts, sheet.id, activeId, 'row', validAsc);
            const dashboard = shiftDashboardChartsOnDelete(
              sheet.dashboard,
              sheet.id,
              activeId,
              'row',
              validAsc,
            );
            return {
              ...sheet,
              rowCount: nextSheetRowCount,
              frozenRows: nextFrozenRows,
              cells,
              rowHeights,
              autoFilter,
              ...(comments ? { comments } : { comments: undefined }),
              ...(merges ? { merges } : { merges: undefined }),
              ...(tables ? { tables } : { tables: undefined }),
              ...(pivots ? { pivots } : { pivots: undefined }),
              ...(conditionalFormats
                ? { conditionalFormats }
                : { conditionalFormats: undefined }),
              ...(charts !== sheet.charts ? { charts } : {}),
              ...(dashboard !== sheet.dashboard ? { dashboard } : {}),
            };
          }),
        };
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
      setSelectedRows([]);
      setSelection((prev) => ({
        start: { row: Math.min(prev.start.row, nextRowCount - 1), col: prev.start.col },
        end: { row: Math.min(prev.end.row, nextRowCount - 1), col: prev.end.col },
      }));
    },
    [activeSheet, updateWorkbook],
  );

  const handleDeleteRow = useCallback(
    () => deleteRowsAt([selection.start.row]),
    [deleteRowsAt, selection.start.row],
  );

  const insertColAt = useCallback(
    (insertAt: number, count = 1) => {
      if (activeSheet && !guardSheetEdit(activeSheet.id, 'insert columns on')) return;
      const n = Math.max(1, Math.floor(count));
      updateWorkbook((wb) => {
        const activeId = wb.activeSheetId;
        const targetSheetName = wb.sheets.find((s) => s.id === activeId)?.name ?? '';
        const adjustTableFormulas = (
          tables: typeof wb.sheets[number]['tables'],
          formulaSheetName: string,
          requireBang: boolean,
        ) => {
          if (!tables || tables.length === 0) return tables;
          let tablesChanged = false;
          const nextTables = tables.map((t) => {
            if (!t.calculatedFields) return t;
            let calcChanged = false;
            const nextCalc: typeof t.calculatedFields = {};
            for (const [k, cf] of Object.entries(t.calculatedFields)) {
              const off = Number(k);
              if (cf.formula && (!requireBang || cf.formula.includes('!'))) {
                const nextFormula = adjustFormulaForInsert(
                  cf.formula,
                  'col',
                  insertAt,
                  n,
                  targetSheetName,
                  formulaSheetName,
                );
                if (nextFormula !== cf.formula) {
                  calcChanged = true;
                  nextCalc[off] = { ...cf, formula: nextFormula };
                  continue;
                }
              }
              nextCalc[off] = cf;
            }
            if (!calcChanged) return t;
            tablesChanged = true;
            return { ...t, calculatedFields: nextCalc };
          });
          return tablesChanged ? nextTables : tables;
        };
        const nextNamedRanges = shiftNamedRangesOnInsertCol(wb.namedRanges, activeId, insertAt, n);
        return {
          ...wb,
          ...(nextNamedRanges ? { namedRanges: nextNamedRanges } : {}),
          sheets: wb.sheets.map((sheet) => {
            if (sheet.id !== activeId) {
              const shiftedPivots = shiftPivotsOnInsertCol(
                sheet.pivots,
                sheet.id,
                activeId,
                insertAt,
                n,
              );
              let nextCells = sheet.cells;
              let cellsChanged = false;
              for (const [k, v] of Object.entries(sheet.cells)) {
                if (!v.raw.startsWith('=') || !v.raw.includes('!')) continue;
                const nextRaw = adjustFormulaForInsert(
                  v.raw,
                  'col',
                  insertAt,
                  n,
                  targetSheetName,
                  sheet.name,
                );
                if (nextRaw !== v.raw) {
                  if (!cellsChanged) {
                    nextCells = { ...sheet.cells };
                    cellsChanged = true;
                  }
                  nextCells[k] = { ...v, raw: nextRaw };
                }
              }
              const nextTables = adjustTableFormulas(sheet.tables, sheet.name, true);
              const shiftedCharts = shiftChartsOnInsert(
                sheet.charts,
                sheet.id,
                activeId,
                'col',
                insertAt,
                n,
              );
              const shiftedDashboard = shiftDashboardChartsOnInsert(
                sheet.dashboard,
                sheet.id,
                activeId,
                'col',
                insertAt,
                n,
              );
              if (
                shiftedPivots === sheet.pivots &&
                !cellsChanged &&
                nextTables === sheet.tables &&
                shiftedCharts === sheet.charts &&
                shiftedDashboard === sheet.dashboard
              ) {
                return sheet;
              }
              return {
                ...sheet,
                cells: nextCells,
                pivots: shiftedPivots,
                ...(nextTables ? { tables: nextTables } : { tables: undefined }),
                ...(shiftedCharts !== sheet.charts ? { charts: shiftedCharts } : {}),
                ...(shiftedDashboard !== sheet.dashboard ? { dashboard: shiftedDashboard } : {}),
              };
            }
            const cells: Record<string, CellData> = {};
            for (const [k, v] of Object.entries(sheet.cells)) {
              const ref = parseCellRef(k);
              if (!ref) continue;
              const nc = ref.col >= insertAt ? ref.col + n : ref.col;
              if (v.raw.startsWith('=')) {
                const nextRaw = adjustFormulaForInsert(
                  v.raw,
                  'col',
                  insertAt,
                  n,
                  targetSheetName,
                  sheet.name,
                );
                cells[cellKey(ref.row, nc)] = nextRaw === v.raw ? v : { ...v, raw: nextRaw };
              } else {
                cells[cellKey(ref.row, nc)] = v;
              }
            }
            const colWidths: Record<number, number> = {};
            for (const [cStr, w] of Object.entries(sheet.colWidths)) {
              const c = Number(cStr);
              colWidths[c >= insertAt ? c + n : c] = w;
            }
            let autoFilter = sheet.autoFilter;
            if (autoFilter) {
              const { minRow, maxRow, minCol, maxCol } = autoFilter.range;
              const nextColumns: Record<number, string[]> = {};
              for (const [cStr, vals] of Object.entries(autoFilter.columns)) {
                const c = Number(cStr);
                nextColumns[c >= insertAt ? c + n : c] = vals;
              }
              autoFilter = {
                range: {
                  minRow,
                  maxRow,
                  minCol: insertAt <= minCol ? minCol + n : minCol,
                  maxCol: insertAt <= maxCol ? maxCol + n : maxCol,
                },
                columns: nextColumns,
              };
            }
            const merges = shiftMergesOnInsertCol(sheet.merges, insertAt, n);
            const tables = adjustTableFormulas(
              shiftTablesOnInsertCol(sheet.tables, insertAt, n),
              sheet.name,
              false,
            );
            const pivots = shiftPivotsOnInsertCol(sheet.pivots, sheet.id, activeId, insertAt, n);
            const conditionalFormats = shiftConditionalFormatsOnInsertCol(
              sheet.conditionalFormats,
              insertAt,
              n,
            );
            const comments = shiftCommentsOnInsertCol(sheet.comments, insertAt, n);
            const charts = shiftChartsOnInsert(sheet.charts, sheet.id, activeId, 'col', insertAt, n);
            const dashboard = shiftDashboardChartsOnInsert(
              sheet.dashboard,
              sheet.id,
              activeId,
              'col',
              insertAt,
              n,
            );
            return {
              ...sheet,
              colCount: sheet.colCount + n,
              cells,
              colWidths,
              autoFilter,
              ...(comments ? { comments } : { comments: undefined }),
              ...(merges ? { merges } : { merges: undefined }),
              ...(tables ? { tables } : { tables: undefined }),
              ...(pivots ? { pivots } : { pivots: undefined }),
              ...(conditionalFormats
                ? { conditionalFormats }
                : { conditionalFormats: undefined }),
              ...(charts !== sheet.charts ? { charts } : {}),
              ...(dashboard !== sheet.dashboard ? { dashboard } : {}),
            };
          }),
        };
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
    },
    [updateWorkbook],
  );

  const handleInsertCol = useCallback(() => {
    const insertAt =
      selectedCols.length > 0
        ? Math.min(...selectedCols)
        : Math.min(selection.start.col, selection.end.col);
    insertColAt(insertAt, toolbarColInsertCount);
  }, [insertColAt, selectedCols, selection.start.col, selection.end.col, toolbarColInsertCount]);

  const deleteColsAt = useCallback(
    (colsToDelete: number[]) => {
      if (!activeSheet) return;
      if (!guardSheetEdit(activeSheet.id, 'delete columns on')) return;
      const validDesc = Array.from(new Set(colsToDelete))
        .filter((c) => c >= 0 && c < activeSheet.colCount)
        .sort((a, b) => b - a);
      if (validDesc.length === 0) return;
      const validAsc = [...validDesc].reverse();
      const delSet = new Set(validAsc);
      const countBefore = (idx: number): number => {
        let lo = 0;
        let hi = validAsc.length;
        while (lo < hi) {
          const mid = (lo + hi) >> 1;
          if (validAsc[mid] < idx) lo = mid + 1;
          else hi = mid;
        }
        return lo;
      };

      // Compute touched table names & clamped column count synchronously from activeSheet
      const touchedIds = new Set<string>();
      for (const t of activeSheet.tables ?? []) {
        const remainingCols =
          t.range.maxCol -
          t.range.minCol +
          1 -
          validAsc.filter((c) => c >= t.range.minCol && c <= t.range.maxCol).length;
        if (
          remainingCols > 0 &&
          validAsc.some((c) => c >= t.range.minCol && c <= t.range.maxCol)
        ) {
          touchedIds.add(t.id);
        }
      }
      const updatedTableNames = (activeSheet.tables ?? [])
        .filter((t) => touchedIds.has(t.id))
        .map((t) => t.name);
      const nextColCountMax = Math.max(5, activeSheet.colCount - validAsc.length);

      updateWorkbook((wb) => {
        const activeId = wb.activeSheetId;
        const targetSheetName = wb.sheets.find((s) => s.id === activeId)?.name ?? '';
        const adjustTableFormulas = (
          tables: typeof activeSheet.tables,
          formulaSheetName: string,
          requireBang: boolean,
        ) => {
          if (!tables || tables.length === 0) return tables;
          let tablesChanged = false;
          const nextTables = tables.map((t) => {
            if (!t.calculatedFields) return t;
            let calcChanged = false;
            const nextCalc: typeof t.calculatedFields = {};
            for (const [k, cf] of Object.entries(t.calculatedFields)) {
              const off = Number(k);
              if (cf.formula && (!requireBang || cf.formula.includes('!'))) {
                const nextFormula = adjustFormulaForDelete(
                  cf.formula,
                  'col',
                  validAsc,
                  targetSheetName,
                  formulaSheetName,
                );
                if (nextFormula !== cf.formula) {
                  calcChanged = true;
                  nextCalc[off] = { ...cf, formula: nextFormula };
                  continue;
                }
              }
              nextCalc[off] = cf;
            }
            if (!calcChanged) return t;
            tablesChanged = true;
            return { ...t, calculatedFields: nextCalc };
          });
          return tablesChanged ? nextTables : tables;
        };
        let nextNamedRanges = wb.namedRanges;
        for (const delAt of validDesc) {
          nextNamedRanges = shiftNamedRangesOnDeleteCol(nextNamedRanges, activeId, delAt);
        }
        return {
          ...wb,
          ...(nextNamedRanges ? { namedRanges: nextNamedRanges } : {}),
          sheets: wb.sheets.map((sheet) => {
            if (sheet.id !== activeId) {
              let shiftedPivots = sheet.pivots;
              for (const delAt of validDesc) {
                shiftedPivots = shiftPivotsOnDeleteCol(
                  shiftedPivots,
                  sheet.id,
                  activeId,
                  delAt,
                );
              }
              let nextCells = sheet.cells;
              let cellsChanged = false;
              for (const [k, v] of Object.entries(sheet.cells)) {
                if (!v.raw.startsWith('=') || !v.raw.includes('!')) continue;
                const nextRaw = adjustFormulaForDelete(
                  v.raw,
                  'col',
                  validAsc,
                  targetSheetName,
                  sheet.name,
                );
                if (nextRaw !== v.raw) {
                  if (!cellsChanged) {
                    nextCells = { ...sheet.cells };
                    cellsChanged = true;
                  }
                  nextCells[k] = { ...v, raw: nextRaw };
                }
              }
              const nextTables = adjustTableFormulas(sheet.tables, sheet.name, true);
              const shiftedCharts = shiftChartsOnDelete(
                sheet.charts,
                sheet.id,
                activeId,
                'col',
                validAsc,
              );
              const shiftedDashboard = shiftDashboardChartsOnDelete(
                sheet.dashboard,
                sheet.id,
                activeId,
                'col',
                validAsc,
              );
              if (
                shiftedPivots === sheet.pivots &&
                !cellsChanged &&
                nextTables === sheet.tables &&
                shiftedCharts === sheet.charts &&
                shiftedDashboard === sheet.dashboard
              ) {
                return sheet;
              }
              return {
                ...sheet,
                cells: nextCells,
                pivots: shiftedPivots,
                ...(nextTables ? { tables: nextTables } : { tables: undefined }),
                ...(shiftedCharts !== sheet.charts ? { charts: shiftedCharts } : {}),
                ...(shiftedDashboard !== sheet.dashboard ? { dashboard: shiftedDashboard } : {}),
              };
            }
            // Single-pass cell & colWidth remap: O(cellCount) regardless of how many columns are deleted
            const cells: Record<string, CellData> = {};
            for (const [k, v] of Object.entries(sheet.cells)) {
              const ref = parseCellRef(k);
              if (!ref || delSet.has(ref.col)) continue;
              const nc = ref.col - countBefore(ref.col);
              if (v.raw.startsWith('=')) {
                const nextRaw = adjustFormulaForDelete(
                  v.raw,
                  'col',
                  validAsc,
                  targetSheetName,
                  sheet.name,
                );
                cells[cellKey(ref.row, nc)] = nextRaw === v.raw ? v : { ...v, raw: nextRaw };
              } else {
                cells[cellKey(ref.row, nc)] = v;
              }
            }
            const colWidths: Record<number, number> = {};
            for (const [cStr, w] of Object.entries(sheet.colWidths)) {
              const c = Number(cStr);
              if (delSet.has(c)) continue;
              colWidths[c - countBefore(c)] = w;
            }
            let autoFilter = sheet.autoFilter;
            let merges = sheet.merges;
            let tables = sheet.tables;
            let pivots = sheet.pivots;
            let conditionalFormats = sheet.conditionalFormats;
            for (const delAt of validDesc) {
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
              merges = shiftMergesOnDeleteCol(merges, delAt);
              tables = shiftTablesOnDeleteCol(tables, delAt);
              pivots = shiftPivotsOnDeleteCol(pivots, sheet.id, activeId, delAt);
              conditionalFormats = shiftConditionalFormatsOnDeleteCol(conditionalFormats, delAt);
            }
            tables = adjustTableFormulas(tables, sheet.name, false);
            const nextSheetColCount = Math.max(5, sheet.colCount - validAsc.length);
            const prevFrozenCols = sheet.frozenCols ?? 0;
            const deletedFrozenCols = validAsc.filter((idx) => idx < prevFrozenCols).length;
            const nextFrozenCols = Math.max(
              0,
              Math.min(prevFrozenCols - deletedFrozenCols, nextSheetColCount - 1),
            );
            const comments = shiftCommentsOnDeleteCols(sheet.comments, delSet, countBefore);
            const charts = shiftChartsOnDelete(sheet.charts, sheet.id, activeId, 'col', validAsc);
            const dashboard = shiftDashboardChartsOnDelete(
              sheet.dashboard,
              sheet.id,
              activeId,
              'col',
              validAsc,
            );
            return {
              ...sheet,
              colCount: nextSheetColCount,
              ...(nextFrozenCols > 0 ? { frozenCols: nextFrozenCols } : { frozenCols: undefined }),
              cells,
              colWidths,
              autoFilter,
              ...(comments ? { comments } : { comments: undefined }),
              ...(merges ? { merges } : { merges: undefined }),
              ...(tables ? { tables } : { tables: undefined }),
              ...(pivots ? { pivots } : { pivots: undefined }),
              ...(conditionalFormats
                ? { conditionalFormats }
                : { conditionalFormats: undefined }),
              ...(charts !== sheet.charts ? { charts } : {}),
              ...(dashboard !== sheet.dashboard ? { dashboard } : {}),
            };
          }),
        };
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
      setSelectedCols([]);
      setSelection((prev) => ({
        start: { row: prev.start.row, col: Math.min(prev.start.col, nextColCountMax - 1) },
        end: { row: prev.end.row, col: Math.min(prev.end.col, nextColCountMax - 1) },
      }));
      if (updatedTableNames.length > 0) {
        showToast(
          updatedTableNames.length === 1
            ? `Updated table "${updatedTableNames[0]}" fields`
            : `Updated ${updatedTableNames.length} tables`,
        );
      }
    },
    [activeSheet, showToast, updateWorkbook],
  );

  const handleDeleteCol = useCallback(
    () => deleteColsAt([selection.start.col]),
    [deleteColsAt, selection.start.col],
  );

  const resetColWidths = useCallback(
    (colsToReset: number[]) => {
      updateActiveSheet((sheet) => {
        const nextWidths = { ...sheet.colWidths };
        for (const c of colsToReset) delete nextWidths[c];
        return { ...sheet, colWidths: nextWidths };
      });
    },
    [updateActiveSheet],
  );

  const resetRowHeights = useCallback(
    (rowsToReset: number[]) => {
      updateActiveSheet((sheet) => {
        const nextHeights = { ...sheet.rowHeights };
        for (const r of rowsToReset) delete nextHeights[r];
        return { ...sheet, rowHeights: nextHeights };
      });
    },
    [updateActiveSheet],
  );

  const sortColAt = useCallback(
    (sortCol: number, asc: boolean) => {
      if (!activeSheet) return;
      if (!guardSheetEdit(activeSheet.id, 'sort rows on')) return;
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
          const cmp = String(av).localeCompare(String(bv), undefined, {
            numeric: true,
            sensitivity: 'base',
          });
          return asc ? cmp : -cmp;
        });

        const nextCells: Record<string, CellData> = {};
        for (const [k, v] of Object.entries(sheet.cells)) {
          const ref = parseCellRef(k);
          if (ref && (ref.row < startRow || ref.row > maxRow)) {
            nextCells[k] = v;
          }
        }
        const rowRemap = new Map<number, number>();
        snapshot.forEach((item, idx) => {
          const targetRow = startRow + idx;
          if (item.origRow !== targetRow) {
            rowRemap.set(item.origRow, targetRow);
          }
          for (const [colStr, data] of Object.entries(item.rowMap)) {
            nextCells[cellKey(targetRow, Number(colStr))] = data;
          }
        });

        let nextComments = sheet.comments;
        if (sheet.comments && rowRemap.size > 0) {
          const updatedComments: Record<string, CellCommentThread> = {};
          let movedAny = false;
          for (const [k, thread] of Object.entries(sheet.comments)) {
            const ref = parseCellRef(k);
            if (ref && ref.row >= startRow && ref.row <= maxRow) {
              const targetRow = rowRemap.get(ref.row);
              if (targetRow !== undefined) {
                updatedComments[cellKey(targetRow, ref.col)] = thread;
                movedAny = true;
                continue;
              }
            }
            updatedComments[k] = thread;
          }
          if (movedAny) {
            nextComments = updatedComments;
          }
        }

        return {
          ...sheet,
          cells: nextCells,
          ...(sheet.comments !== undefined ? { comments: nextComments } : {}),
        };
      });
      setActiveCommentTarget(null);
      setHoverCommentTarget(null);
      showToast(`Sorted column ${colIndexToLetter(sortCol)} ${asc ? 'A–Z' : 'Z–A'}`);
    },
    [activeSheet, evaluated, showToast, updateActiveSheet],
  );

  const handleSortCol = (asc: boolean) => sortColAt(selection.start.col, asc);

  // --- Find & Replace ---
  const findReplaceSheets = useMemo(
    () =>
      doc
        ? doc.workbook.sheets
            .filter((s) => !s.dashboard)
            .map((s) => ({ id: s.id, name: s.name }))
        : [],
    [doc],
  );

  const activeSelectionRange = useMemo(() => normalizeRange(selection), [selection]);

  const handleComputeFindMatches = useCallback(
    (options: FindReplaceOptions) => {
      if (!doc || !activeSheet) return { matches: [] as FindMatchItem[] };
      return findAllMatches(doc.workbook, activeSheet.id, evaluated, options);
    },
    [doc, activeSheet, evaluated],
  );

  const handleJumpToFindMatch = useCallback(
    (match: FindMatchItem) => {
      if (!doc) return;
      if (doc.workbook.activeSheetId !== match.sheetId) {
        updateWorkbook((wb) => ({ ...wb, activeSheetId: match.sheetId }), false);
      }
      setSelection({
        start: { row: match.row, col: match.col },
        end: { row: match.row, col: match.col },
      });
    },
    [doc, updateWorkbook],
  );

  const handleReplaceOne = useCallback(
    (match: FindMatchItem, options: FindReplaceOptions) => {
      if (!doc) return { replaced: false, skippedFormula: false };
      const res = applyReplaceSingle(doc.workbook, match, options);
      if (res.replaced) {
        updateWorkbook(() => res.workbook, true);
      }
      return {
        replaced: res.replaced,
        skippedFormula: res.skippedFormula,
        error: res.error,
      };
    },
    [doc, updateWorkbook],
  );

  const handleReplaceAll = useCallback(
    (options: FindReplaceOptions) => {
      if (!doc || !activeSheet) {
        return { replacedCount: 0, skippedFormulas: 0, affectedSheets: 0 };
      }
      const res = applyReplaceAll(doc.workbook, activeSheet.id, evaluated, options);
      if (res.replacedCount > 0) {
        updateWorkbook(() => res.workbook, true);
      }
      return {
        replacedCount: res.replacedCount,
        skippedFormulas: res.skippedFormulas,
        affectedSheets: res.affectedSheets,
        error: res.error,
      };
    },
    [doc, activeSheet, evaluated, updateWorkbook],
  );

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
        if (activeSqlDocRef.current) {
          if (!e.shiftKey) void handleSaveSqlDoc();
          return;
        }
        if (e.shiftKey) openSaveAsModal();
        else void saveDocument();
        return;
      }

      if (
        activeSqlDocRef.current ||
        target?.closest?.('[data-sql-ide="true"]') ||
        functionDocsState.open ||
        chartsOpen ||
        showHome ||
        tableModalState.open ||
        dataEntryOpen ||
        customFormModalState.open ||
        pivotModalState.open ||
        dropdownFromRangeState.open ||
        sendToSqliteState.open ||
        shareModalOpen ||
        sqliteOpen
      ) {
        return;
      }

      if (rangePickSession) {
        // Allow only non-mutating range/sheet navigation shortcuts while visually picking cells
        const isNavKey =
          e.key === 'ArrowUp' ||
          e.key === 'ArrowDown' ||
          e.key === 'ArrowLeft' ||
          e.key === 'ArrowRight' ||
          e.key === 'Home' ||
          e.key === 'End' ||
          e.key === 'PageUp' ||
          e.key === 'PageDown';
        if (!isNavKey) {
          return;
        }
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setModal({ type: 'find-replace' });
        return;
      }

      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'h' && !e.shiftKey && !e.altKey) {
        e.preventDefault();
        setModal({ type: 'find-replace', focusReplace: true });
        return;
      }

      if ((e.metaKey || e.ctrlKey) && (e.key === '/' || e.code === 'Slash') && !e.altKey) {
        e.preventDefault();
        setFunctionDocsState((prev) =>
          prev.open && prev.tab === 'shortcuts'
            ? { ...prev, open: false }
            : { open: true, tab: 'shortcuts', fnName: null },
        );
        return;
      }

      if (inInput || target?.isContentEditable || modal.type !== 'none' || protectionModalState.open || Boolean(unlockPrompt) || openFilterMenu || openTableFormatMenu || editingCell || editingTextBoxId) return;
      if (!activeSheet) return;

      if (e.key === 'Escape' && (selectedChartId || selectedTextBoxId)) {
        e.preventDefault();
        setSelectedChartId(null);
        setSelectedTextBoxId(null);
        return;
      }

      if ((e.key === 'Delete' || e.key === 'Backspace') && selectedTextBoxId && !editingTextBoxId) {
        e.preventDefault();
        handleDeleteTextBox(selectedTextBoxId);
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
      if (mod && keyLower === 'k' && !e.shiftKey) {
        if (!activeSheet.dashboard) {
          e.preventDefault();
          handleOpenLinkModal(selection.start);
          return;
        }
      }
      if (mod && e.shiftKey && keyLower === 'm') {
        if (!activeSheet.dashboard) {
          e.preventDefault();
          handleOpenCommentForCell(selection.start);
          return;
        }
      }
      if (mod && keyLower === 'c' && !e.shiftKey) {
        e.preventDefault();
        if (selectedTextBoxId && !editingTextBoxId) {
          handleCopyTextBox(selectedTextBoxId);
          return;
        }
        void copySelectionToClipboard(false);
        return;
      }
      if (mod && keyLower === 'x' && !e.shiftKey) {
        e.preventDefault();
        if (selectedTextBoxId && !editingTextBoxId) {
          handleCopyTextBox(selectedTextBoxId);
          handleDeleteTextBox(selectedTextBoxId);
          return;
        }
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
          const candidateSheets = rangePickSession
            ? doc.workbook.sheets.filter((s) => !s.dashboard)
            : doc.workbook.sheets;
          if (candidateSheets.length <= 1) return;
          const idx = candidateSheets.findIndex((s) => s.id === doc.workbook.activeSheetId);
          const nextIdx =
            e.key === 'PageDown'
              ? Math.min(candidateSheets.length - 1, idx + 1)
              : Math.max(0, idx - 1);
          if (nextIdx !== idx && nextIdx >= 0) {
            updateWorkbook((wb) => ({ ...wb, activeSheetId: candidateSheets[nextIdx].id }), false);
            setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
          }
        }
        return;
      }

      const { row, col } = selection.start;
      const moveSelection = (nr: number, nc: number, extend: boolean) => {
        setSelectedCols([]);
        setSelectedRows([]);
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
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable)
      ) {
        return;
      }
      if (
        showHome ||
        !activeSheet ||
        editingCell ||
        editingTextBoxId ||
        modal.type !== 'none' ||
        Boolean(rangePickSession) ||
        functionDocsState.open ||
        chartsOpen ||
        tableModalState.open ||
        dataEntryOpen ||
        customFormModalState.open ||
        protectionModalState.open ||
        Boolean(unlockPrompt) ||
        pivotModalState.open ||
        dropdownFromRangeState.open ||
        sendToSqliteState.open ||
        shareModalOpen ||
        sqliteOpen
      ) {
        return;
      }
      if (textBoxClipboardRef.current && !activeSheet.dashboard) {
        e.preventDefault();
        handlePasteTextBox();
        return;
      }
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
    setOpenTableFormatMenu(null);
    setOpenFilterMenu((prev) => (prev?.col === col ? null : { col, rect }));
  }, []);
  const handleOpenTableFormatMenu = useCallback(
    (tableId: string, col: number, rect: DOMRect) => {
      setOpenFilterMenu(null);
      setOpenTableFormatMenu((prev) =>
        prev?.tableId === tableId && prev.col === col ? null : { tableId, col, rect },
      );
    },
    [],
  );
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
  const handleCreateFile = async (
    parentDir: string,
    name: string,
    fileType: 'workbook' | 'csv' | 'sql',
  ) => {
    try {
      const fullPath =
        fileType === 'sql'
          ? await createWorkspaceSqlFile(backend, localRoot, parentDir, name)
          : await createWorkspaceSpreadsheet(backend, localRoot, parentDir, name, fileType);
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
      const sqlCur = activeSqlDocRef.current;
      if (sqlCur) {
        if (sqlCur.path === entry.path) {
          setActiveSqlDoc((prev) =>
            prev ? { ...prev, path: nextPath, name: baseNameOf(nextPath) } : null,
          );
        } else if (sqlCur.path.startsWith(`${entry.path}/`)) {
          const updatedSql = `${nextPath}${sqlCur.path.slice(entry.path.length)}`;
          setActiveSqlDoc((prev) => (prev ? { ...prev, path: updatedSql } : null));
        }
      }
      showToast(`Moved “${entry.name}”`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Move failed', 'err');
    }
  };

  const handleDragMove = useCallback(
    async (srcPath: string, destDir: string) => {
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
        const sqlCur = activeSqlDocRef.current;
        if (sqlCur) {
          if (sqlCur.path === srcPath) {
            setActiveSqlDoc((prev) =>
              prev ? { ...prev, path: nextPath, name: baseNameOf(nextPath) } : null,
            );
          } else if (sqlCur.path.startsWith(`${srcPath}/`)) {
            const updatedSql = `${nextPath}${sqlCur.path.slice(srcPath.length)}`;
            setActiveSqlDoc((prev) => (prev ? { ...prev, path: updatedSql } : null));
          }
        }
        showToast(`Moved to ${destDir || 'root folder'}`);
      } catch (err) {
        showToast(err instanceof Error ? err.message : 'Could not move item', 'err');
      }
    },
    [backend, doc, localRoot, refreshTree, showToast],
  );

  const handleSidebarDragMove = useCallback(
    (src: string, dest: string) => void handleDragMove(src, dest),
    [handleDragMove],
  );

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
      const sqlCur = activeSqlDocRef.current;
      if (sqlCur) {
        if (sqlCur.path === entry.path) {
          setActiveSqlDoc((prev) =>
            prev ? { ...prev, path: nextPath, name: baseNameOf(nextPath) } : null,
          );
        } else if (sqlCur.path.startsWith(`${entry.path}/`)) {
          const updatedSql = `${nextPath}${sqlCur.path.slice(entry.path.length)}`;
          setActiveSqlDoc((prev) => (prev ? { ...prev, path: updatedSql } : null));
        }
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
    const isSqlDocAffected =
      activeSqlDocRef.current !== null &&
      (activeSqlDocRef.current.path === entry.path ||
        activeSqlDocRef.current.path.startsWith(`${entry.path}/`));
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
      if (isSqlDocAffected) {
        setActiveSqlDoc(null);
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
    if (!guardWorkbookEdit('add a sheet to')) return;
    const nextName = `Sheet ${doc.workbook.sheets.length + 1}`;
    const sheet = createEmptySheet(nextName);
    updateWorkbook((wb) => ({
      ...wb,
      sheets: [...wb.sheets, sheet],
      activeSheetId: sheet.id,
    }));
  };

  const handleAddDashboard = useCallback(() => {
    if (!doc) return;
    if (!guardWorkbookEdit('add a dashboard to')) return;
    const existingNames = new Set(doc.workbook.sheets.map((s) => s.name.toLowerCase()));
    let nextName = 'Dashboard';
    if (existingNames.has(nextName.toLowerCase())) {
      let i = 2;
      while (existingNames.has(`dashboard ${i}`)) i++;
      nextName = `Dashboard ${i}`;
    }
    const sheet = createEmptySheet(nextName);
    const firstInsightId = 'insight-1';
    sheet.dashboard = {
      layout: '2x2',
      slots: [null, null, null, null],
      insights: [
        {
          id: firstInsightId,
          name: 'Insight 1',
          layout: '2x2',
          slots: [null, null, null, null],
        },
      ],
      activeInsightId: firstInsightId,
    };
    updateWorkbook((wb) => ({
      ...wb,
      sheets: [...wb.sheets, sheet],
      activeSheetId: sheet.id,
    }));
    setPivotEditorId(null);
    setSelectedChartId(null);
    showToast(`Added "${nextName}" tab`);
  }, [doc, updateWorkbook, showToast]);

  const handleUpdateDashboard = useCallback(
    (updater: (prev: DashboardConfig) => DashboardConfig) => {
      const curSheet = protSheetRef.current;
      if (curSheet && !guardSheetEdit(curSheet.id, 'edit dashboard')) return;
      updateActiveSheet((s) => {
        if (!s.dashboard) return s;
        return { ...s, dashboard: updater(s.dashboard) };
      });
    },
    [guardSheetEdit, updateActiveSheet],
  );

  // --- Visual cross-workbook range & cell picker ---
  const docPathForPickReset = doc?.path ?? null;
  useEffect(() => {
    setRangePickSession(null);
    setPendingSheetChartDraft(null);
    setPendingPivotDraft(null);
    setPendingDashRestore(null);
  }, [docPathForPickReset]);

  // Keep live picked sheet & range synced with user clicks/drags and bottom tab switches
  useEffect(() => {
    if (!rangePickSession || !activeSheet || activeSheet.dashboard) return;
    const norm = normalizePickedRange(normalizeRange(selection), rangePickSession.kind);
    if (
      rangePickSession.pickedSheetId !== activeSheet.id ||
      rangePickSession.pickedRange.minRow !== norm.minRow ||
      rangePickSession.pickedRange.maxRow !== norm.maxRow ||
      rangePickSession.pickedRange.minCol !== norm.minCol ||
      rangePickSession.pickedRange.maxCol !== norm.maxCol
    ) {
      setRangePickSession((prev) =>
        prev
          ? {
              ...prev,
              pickedSheetId: activeSheet.id,
              pickedRange: norm,
            }
          : null,
      );
    }
  }, [rangePickSession, activeSheet, selection]);

  const startRangePick = useCallback(
    (params: {
      target: RangePickSession['target'];
      kind: RangePickKind;
      label: string;
      initialSheetId: string;
      initialRange: NormalizedRange;
      snapshot: RangePickDraftSnapshot;
      originInsightId?: string | null;
    }) => {
      if (!doc || !activeSheet) return;
      if (editingCell) cancelEdit();
      setCellDropdownPopover(null);
      setOpenFilterMenu(null);
      setOpenTableFormatMenu(null);

      const dataSheets = doc.workbook.sheets.filter((s) => !s.dashboard);
      const targetSheet =
        dataSheets.find((s) => s.id === params.initialSheetId) ?? dataSheets[0];
      if (!targetSheet) return;

      const rawNorm = normalizePickedRange(params.initialRange, params.kind);
      const maxR = Math.max(0, targetSheet.rowCount - 1);
      const maxC = Math.max(0, targetSheet.colCount - 1);
      const clamped: NormalizedRange = {
        minRow: Math.min(rawNorm.minRow, maxR),
        maxRow: Math.min(rawNorm.maxRow, maxR),
        minCol: Math.min(rawNorm.minCol, maxC),
        maxCol: Math.min(rawNorm.maxCol, maxC),
      };

      setPendingSheetChartDraft(null);
      setPendingPivotDraft(null);
      setPendingDashRestore(null);

      setRangePickSession({
        target: params.target,
        kind: params.kind,
        label: params.label,
        originSheetId: activeSheet.id,
        originInsightId: params.originInsightId ?? null,
        pickedSheetId: targetSheet.id,
        pickedRange: clamped,
        snapshot: params.snapshot,
      });

      if (targetSheet.id !== activeSheet.id) {
        updateWorkbook((wb) => ({ ...wb, activeSheetId: targetSheet.id }), false);
      }
      setSelection({
        start: { row: clamped.minRow, col: clamped.minCol },
        end: { row: clamped.maxRow, col: clamped.maxCol },
      });
    },
    [doc, activeSheet, editingCell, cancelEdit, updateWorkbook],
  );

  const restoreOriginAfterPick = useCallback(
    (
      session: RangePickSession,
      snapshot: RangePickDraftSnapshot,
    ) => {
      if (!doc) return;
      const originExists = doc.workbook.sheets.some((s) => s.id === session.originSheetId);
      const targetOriginId = originExists
        ? session.originSheetId
        : doc.workbook.sheets[0]?.id ?? session.pickedSheetId;

      if (
        doc.workbook.activeSheetId !== targetOriginId ||
        session.originInsightId
      ) {
        updateWorkbook(
          (wb) => ({
            ...wb,
            activeSheetId: targetOriginId,
            sheets: session.originInsightId
              ? wb.sheets.map((s) =>
                  s.id === targetOriginId && s.dashboard
                    ? {
                        ...s,
                        dashboard: {
                          ...s.dashboard,
                          activeInsightId: session.originInsightId ?? s.dashboard.activeInsightId,
                        },
                      }
                    : s,
                )
              : wb.sheets,
          }),
          false,
        );
      }

      if (snapshot.target === 'sheet-chart') {
        setPendingSheetChartDraft(snapshot.data);
        setEditingChartId(snapshot.data.editingChartId);
        setChartsOpen(true);
      } else if (
        (snapshot.target === 'pivot-source' || snapshot.target === 'pivot-dest') &&
        snapshot.data.hideDestination
      ) {
        setPendingDashRestore({ sheetId: targetOriginId, snapshot });
      } else if (snapshot.target === 'pivot-source' || snapshot.target === 'pivot-dest') {
        setPendingPivotDraft(snapshot.data);
        setPivotModalState({
          open: true,
          mode: snapshot.data.mode,
          defaultTableId: snapshot.data.defaultTableId ?? null,
          editingPivot: snapshot.data.editingPivot,
          editingPivotSheetId: snapshot.data.editingPivotSheetId ?? null,
        });
      } else if (
        snapshot.target === 'dash-chart' ||
        snapshot.target === 'dash-cell-range' ||
        snapshot.target === 'dash-kpi'
      ) {
        setPendingDashRestore({ sheetId: targetOriginId, snapshot });
      } else if (snapshot.target === 'named-range') {
        setPendingNameManagerDraft(snapshot.data);
        setNameManagerCreateSeed(null);
        setNameManagerOpen(true);
      } else if (
        snapshot.target === 'conditional-format-range' ||
        snapshot.target === 'conditional-format-ref'
      ) {
        setPendingConditionalDraft(snapshot.data);
        setConditionalFormatOpen(true);
      }
    },
    [doc, updateWorkbook],
  );

  const confirmRangePick = useCallback(() => {
    if (!rangePickSession || !doc) return;
    const session = rangePickSession;
    const pickedSheet = doc.workbook.sheets.find((s) => s.id === session.pickedSheetId);
    const pickedSheetName = pickedSheet?.name ?? 'Sheet';
    const norm = normalizePickedRange(session.pickedRange, session.kind);
    const a1 = formatRangeA1(norm);

    let updatedSnapshot: RangePickDraftSnapshot = session.snapshot;
    if (session.snapshot.target === 'sheet-chart') {
      const data = session.snapshot.data;
      const isCrossSheet = session.pickedSheetId !== session.originSheetId;
      const field = data.chartPickField ?? session.chartPickField ?? { kind: 'data-range' as const };
      if (field.kind === 'x-axis') {
        updatedSnapshot = {
          target: 'sheet-chart',
          data: {
            ...data,
            draft: {
              ...data.draft,
              dataMode: 'series',
              xAxisRange: {
                sourceSheetId: session.pickedSheetId,
                range: norm,
                hasHeader: data.draft.xAxisRange?.hasHeader ?? true,
              },
            },
          },
        };
      } else if (field.kind === 'series') {
        updatedSnapshot = {
          target: 'sheet-chart',
          data: {
            ...data,
            draft: {
              ...data.draft,
              dataMode: 'series',
              seriesConfigs: (data.draft.seriesConfigs ?? []).map((sc) =>
                sc.id === field.seriesId
                  ? {
                      ...sc,
                      sourceSheetId: session.pickedSheetId,
                      range: norm,
                    }
                  : sc,
              ),
            },
          },
        };
      } else {
        updatedSnapshot = {
          target: 'sheet-chart',
          data: {
            ...data,
            sourceSheetId: session.pickedSheetId,
            rangeText: a1,
            draft: {
              ...data.draft,
              sourceSheetId: isCrossSheet ? session.pickedSheetId : undefined,
              range: norm,
            },
          },
        };
      }
    } else if (session.snapshot.target === 'pivot-source') {
      const data = session.snapshot.data;
      updatedSnapshot = {
        target: 'pivot-source',
        data: {
          ...data,
          sourceKind: 'range',
          selectedSheetId: session.pickedSheetId,
          rangeInput: a1,
        },
      };
    } else if (session.snapshot.target === 'pivot-dest') {
      const data = session.snapshot.data;
      updatedSnapshot = {
        target: 'pivot-dest',
        data: {
          ...data,
          destSheetId: session.pickedSheetId,
          anchorInput: a1,
        },
      };
    } else if (session.snapshot.target === 'dash-chart') {
      const data = session.snapshot.data;
      const field = data.chartPickField ?? session.chartPickField ?? { kind: 'data-range' as const };
      if (field.kind === 'x-axis') {
        updatedSnapshot = {
          target: 'dash-chart',
          data: {
            ...data,
            draft: {
              ...data.draft,
              dataMode: 'series',
              xAxisRange: {
                sourceSheetId: session.pickedSheetId,
                range: norm,
                hasHeader: data.draft.xAxisRange?.hasHeader ?? true,
              },
            },
          },
        };
      } else if (field.kind === 'series') {
        updatedSnapshot = {
          target: 'dash-chart',
          data: {
            ...data,
            draft: {
              ...data.draft,
              dataMode: 'series',
              seriesConfigs: (data.draft.seriesConfigs ?? []).map((sc) =>
                sc.id === field.seriesId
                  ? {
                      ...sc,
                      sourceSheetId: session.pickedSheetId,
                      range: norm,
                    }
                  : sc,
              ),
            },
          },
        };
      } else {
        updatedSnapshot = {
          target: 'dash-chart',
          data: {
            ...data,
            sourceKind: 'range',
            sourceSheetId: session.pickedSheetId,
            rangeText: a1,
            draft: { ...data.draft, range: norm },
          },
        };
      }
    } else if (session.snapshot.target === 'dash-cell-range') {
      const data = session.snapshot.data;
      updatedSnapshot = {
        target: 'dash-cell-range',
        data: {
          ...data,
          sourceKind: 'range',
          sourceSheetId: session.pickedSheetId,
          rangeText: a1,
          title: data.titleEdited ? data.title : `${pickedSheetName} ${a1}`,
        },
      };
    } else if (session.snapshot.target === 'dash-kpi') {
      const data = session.snapshot.data;
      if (data.field === 'submetric' && data.kpi.submetric) {
        updatedSnapshot = {
          target: 'dash-kpi',
          data: {
            ...data,
            submetricRangeText: a1,
            kpi: {
              ...data.kpi,
              showSubmetric: true,
              submetric: {
                ...data.kpi.submetric,
                sourceKind: 'range',
                sourceSheetId: session.pickedSheetId,
                sourceTableId: undefined,
                tableColumnIndex: undefined,
                range: norm,
              },
            },
          },
        };
      } else {
        updatedSnapshot = {
          target: 'dash-kpi',
          data: {
            ...data,
            metricRangeText: a1,
            kpi: {
              ...data.kpi,
              metric: {
                ...data.kpi.metric,
                sourceKind: 'range',
                sourceSheetId: session.pickedSheetId,
                sourceTableId: undefined,
                tableColumnIndex: undefined,
                range: norm,
              },
            },
          },
        };
      }
    } else if (session.snapshot.target === 'named-range') {
      const data = session.snapshot.data;
      updatedSnapshot = {
        target: 'named-range',
        data: {
          ...data,
          sheetId: session.pickedSheetId,
          rangeText: a1,
        },
      };
    } else if (session.snapshot.target === 'conditional-format-range') {
      const data = session.snapshot.data;
      updatedSnapshot = {
        target: 'conditional-format-range',
        data: {
          ...data,
          rangeText: a1,
          rule: {
            ...data.rule,
            range: norm,
          },
        },
      };
    } else if (session.snapshot.target === 'conditional-format-ref') {
      const data = session.snapshot.data;
      const addr = { row: norm.minRow, col: norm.minCol };
      const isCrossSheet = session.pickedSheetId !== session.originSheetId;
      const prefix = isCrossSheet ? formatSheetRefPrefix(pickedSheetName) : '';
      updatedSnapshot = {
        target: 'conditional-format-ref',
        data: {
          ...data,
          refText: `${prefix}${formatCellRefWithLocks(
            addr,
            data.rule.refLockRow,
            data.rule.refLockCol,
          )}`,
          rule: {
            ...data.rule,
            refCell: addr,
            refNamedRange: undefined,
            refSheetId: isCrossSheet ? session.pickedSheetId : undefined,
          },
        },
      };
    }

    setRangePickSession(null);
    restoreOriginAfterPick(session, updatedSnapshot);
  }, [rangePickSession, doc, restoreOriginAfterPick]);

  const cancelRangePick = useCallback(() => {
    if (!rangePickSession) return;
    const session = rangePickSession;
    setRangePickSession(null);
    restoreOriginAfterPick(session, session.snapshot);
  }, [rangePickSession, restoreOriginAfterPick]);

  // --- Workbook Named Ranges ---
  const handleOpenNameManager = useCallback(() => {
    setPendingNameManagerDraft(null);
    setNameManagerCreateSeed(null);
    setNameManagerOpen(true);
  }, []);

  // --- Conditional Formatting ---
  const handleOpenConditionalFormatting = useCallback(() => {
    setPendingConditionalDraft(null);
    setConditionalFormatOpen(true);
  }, []);

  const handleClearPendingConditionalDraft = useCallback(() => {
    setPendingConditionalDraft(null);
  }, []);

  const handleUpdateConditionalFormats = useCallback(
    (rules: import('./spreadsheet/types').ConditionalFormatRule[]) => {
      updateActiveSheet((sheet) => ({
        ...sheet,
        ...(rules.length > 0 ? { conditionalFormats: rules } : { conditionalFormats: undefined }),
      }));
    },
    [updateActiveSheet],
  );

  const handleOpenDefineNamedRange = useCallback(
    (range?: NormalizedRange) => {
      if (!activeSheet || activeSheet.dashboard) {
        handleOpenNameManager();
        return;
      }
      setPendingNameManagerDraft(null);
      setNameManagerCreateSeed({
        sheetId: activeSheet.id,
        range: range ?? normalizeRange(selection),
      });
      setNameManagerOpen(true);
    },
    [activeSheet, selection, handleOpenNameManager],
  );

  const handleCreateNamedRange = useCallback(
    (payload: { name: string; sheetId: string; range: NormalizedRange; comment?: string }) => {
      const created: NamedRange = {
        id: createNamedRangeId(),
        name: payload.name,
        sheetId: payload.sheetId,
        range: payload.range,
        ...(payload.comment ? { comment: payload.comment } : {}),
      };
      updateWorkbook((wb) => ({
        ...wb,
        namedRanges: [...(wb.namedRanges ?? []), created],
      }));
      showToast(`Named range "${created.name}" created`);
    },
    [updateWorkbook, showToast],
  );

  const handleUpdateNamedRange = useCallback(
    (payload: {
      id: string;
      name: string;
      sheetId: string;
      range: NormalizedRange;
      comment?: string;
    }) => {
      const prevWb = doc?.workbook;
      const existingBefore = prevWb?.namedRanges?.find((nr) => nr.id === payload.id);
      const renamedFrom =
        existingBefore && existingBefore.name !== payload.name ? existingBefore.name : null;
      let updatedFormulaCount = 0;
      if (prevWb && renamedFrom) {
        for (const s of prevWb.sheets) {
          for (const cell of Object.values(s.cells)) {
            if (!cell.raw || !cell.raw.startsWith('=')) continue;
            if (renameNamedRangeInFormula(cell.raw, renamedFrom, payload.name) !== cell.raw) {
              updatedFormulaCount++;
            }
          }
          for (const t of s.tables ?? []) {
            if (!t.calculatedFields) continue;
            for (const cf of Object.values(t.calculatedFields)) {
              if (cf?.formula && renameNamedRangeInFormula(cf.formula, renamedFrom, payload.name) !== cf.formula) {
                updatedFormulaCount++;
              }
            }
          }
        }
      }

      updateWorkbook((wb) => {
        const list = wb.namedRanges ?? [];
        const existing = list.find((nr) => nr.id === payload.id);
        if (!existing) return wb;
        const oldName = existing.name;
        const isRenamed = oldName !== payload.name;

        const nextList = list.map((nr) =>
          nr.id === payload.id
            ? {
                id: nr.id,
                name: payload.name,
                sheetId: payload.sheetId,
                range: payload.range,
                ...(payload.comment ? { comment: payload.comment } : {}),
              }
            : nr,
        );

        const nextSheets = isRenamed
          ? wb.sheets.map((s) => {
              let sheetChanged = false;
              let nextCells = s.cells;
              for (const [k, cell] of Object.entries(s.cells)) {
                if (!cell.raw || !cell.raw.startsWith('=')) continue;
                const rewritten = renameNamedRangeInFormula(cell.raw, oldName, payload.name);
                if (rewritten !== cell.raw) {
                  if (!sheetChanged) {
                    nextCells = { ...s.cells };
                    sheetChanged = true;
                  }
                  nextCells[k] = { ...cell, raw: rewritten };
                }
              }
              let tablesChanged = false;
              const nextTables = s.tables?.map((t) => {
                if (!t.calculatedFields) return t;
                let cfChanged = false;
                const nextCF = { ...t.calculatedFields };
                for (const [colKey, cf] of Object.entries(t.calculatedFields)) {
                  if (!cf?.formula) continue;
                  const rewritten = renameNamedRangeInFormula(cf.formula, oldName, payload.name);
                  if (rewritten !== cf.formula) {
                    cfChanged = true;
                    nextCF[Number(colKey)] = { ...cf, formula: rewritten };
                  }
                }
                if (!cfChanged) return t;
                tablesChanged = true;
                return { ...t, calculatedFields: nextCF };
              });
              let cfRulesChanged = false;
              const nextConditionalFormats = s.conditionalFormats?.map((rule) => {
                if (
                  rule.kind === 'compare-cell' &&
                  rule.refNamedRange &&
                  rule.refNamedRange.toLowerCase() === oldName.toLowerCase()
                ) {
                  cfRulesChanged = true;
                  return { ...rule, refNamedRange: payload.name };
                }
                return rule;
              });
              if (!sheetChanged && !tablesChanged && !cfRulesChanged) return s;
              return {
                ...s,
                ...(sheetChanged ? { cells: nextCells } : {}),
                ...(tablesChanged && nextTables ? { tables: nextTables } : {}),
                ...(cfRulesChanged && nextConditionalFormats
                  ? { conditionalFormats: nextConditionalFormats }
                  : {}),
              };
            })
          : wb.sheets;

        return {
          ...wb,
          sheets: nextSheets,
          namedRanges: nextList,
        };
      });
      if (renamedFrom && updatedFormulaCount > 0) {
        showToast(
          `Renamed "${renamedFrom}" to "${payload.name}" (${updatedFormulaCount} ${updatedFormulaCount === 1 ? 'formula' : 'formulas'} updated)`,
        );
      } else {
        showToast(`Named range "${payload.name}" updated`);
      }
    },
    [doc?.workbook, updateWorkbook, showToast],
  );

  const handleDeleteNamedRange = useCallback(
    (id: string) => {
      const target = workbookNamedRanges.find((nr) => nr.id === id);
      updateWorkbook((wb) => {
        const next = (wb.namedRanges ?? []).filter((nr) => nr.id !== id);
        return {
          ...wb,
          namedRanges: next.length > 0 ? next : undefined,
        };
      });
      if (target) {
        showToast(`Deleted named range "${target.name}"`);
      }
    },
    [workbookNamedRanges, updateWorkbook, showToast],
  );

  const handleCreateNamedFunction = useCallback(
    (payload: {
      name: string;
      params: NamedFunctionParam[];
      body: string;
      description?: string;
    }) => {
      const now = new Date().toISOString();
      const created: NamedFunction = {
        id: createNamedFunctionId(),
        name: payload.name.trim(),
        params: payload.params.map((p) => ({
          name: p.name.trim(),
          ...(p.optional ? { optional: true } : {}),
          ...(p.description?.trim() ? { description: p.description.trim() } : {}),
        })),
        body: normalizeFunctionBody(payload.body),
        ...(payload.description?.trim() ? { description: payload.description.trim() } : {}),
        createdAt: now,
        updatedAt: now,
      };
      updateWorkbook((wb) => ({
        ...wb,
        namedFunctions: [...(wb.namedFunctions ?? []), created],
      }));
      showToast(`Named function "${created.name}" created`);
    },
    [updateWorkbook, showToast],
  );

  const handleUpdateNamedFunction = useCallback(
    (payload: {
      id: string;
      name: string;
      params: NamedFunctionParam[];
      body: string;
      description?: string;
    }) => {
      const prevWb = doc?.workbook;
      const existingBefore = prevWb?.namedFunctions?.find((nf) => nf.id === payload.id);
      const nextName = payload.name.trim();
      const nextBody = normalizeFunctionBody(payload.body);
      const renamedFrom =
        existingBefore && existingBefore.name !== nextName ? existingBefore.name : null;
      let updatedFormulaCount = 0;

      if (prevWb && renamedFrom) {
        for (const s of prevWb.sheets) {
          for (const cell of Object.values(s.cells)) {
            if (!cell.raw || !cell.raw.startsWith('=')) continue;
            if (renameNamedFunctionInFormula(cell.raw, renamedFrom, nextName) !== cell.raw) {
              updatedFormulaCount++;
            }
          }
          for (const t of s.tables ?? []) {
            if (!t.calculatedFields) continue;
            for (const cf of Object.values(t.calculatedFields)) {
              if (
                cf?.formula &&
                renameNamedFunctionInFormula(cf.formula, renamedFrom, nextName) !== cf.formula
              ) {
                updatedFormulaCount++;
              }
            }
          }
        }
        for (const nf of prevWb.namedFunctions ?? []) {
          if (nf.id === payload.id) continue;
          if (renameNamedFunctionInFormula(nf.body, renamedFrom, nextName) !== nf.body) {
            updatedFormulaCount++;
          }
        }
      }

      const now = new Date().toISOString();
      updateWorkbook((wb) => {
        const list = wb.namedFunctions ?? [];
        const existing = list.find((nf) => nf.id === payload.id);
        if (!existing) return wb;
        const oldName = existing.name;
        const isRenamed = oldName !== nextName;

        const nextList = list.map((nf) => {
          if (nf.id === payload.id) {
            return {
              id: nf.id,
              name: nextName,
              params: payload.params.map((p) => ({
                name: p.name.trim(),
                ...(p.optional ? { optional: true } : {}),
                ...(p.description?.trim() ? { description: p.description.trim() } : {}),
              })),
              body: nextBody,
              ...(payload.description?.trim()
                ? { description: payload.description.trim() }
                : {}),
              ...(nf.createdAt ? { createdAt: nf.createdAt } : {}),
              updatedAt: now,
            };
          }
          if (isRenamed) {
            const rewrittenBody = renameNamedFunctionInFormula(nf.body, oldName, nextName);
            if (rewrittenBody !== nf.body) {
              return { ...nf, body: rewrittenBody, updatedAt: now };
            }
          }
          return nf;
        });

        const nextSheets = isRenamed
          ? wb.sheets.map((s) => {
              let sheetChanged = false;
              let nextCells = s.cells;
              for (const [k, cell] of Object.entries(s.cells)) {
                if (!cell.raw || !cell.raw.startsWith('=')) continue;
                const rewritten = renameNamedFunctionInFormula(cell.raw, oldName, nextName);
                if (rewritten !== cell.raw) {
                  if (!sheetChanged) {
                    nextCells = { ...s.cells };
                    sheetChanged = true;
                  }
                  nextCells[k] = { ...cell, raw: rewritten };
                }
              }
              let tablesChanged = false;
              const nextTables = s.tables?.map((t) => {
                if (!t.calculatedFields) return t;
                let cfChanged = false;
                const nextCF = { ...t.calculatedFields };
                for (const [colKey, cf] of Object.entries(t.calculatedFields)) {
                  if (!cf?.formula) continue;
                  const rewritten = renameNamedFunctionInFormula(cf.formula, oldName, nextName);
                  if (rewritten !== cf.formula) {
                    cfChanged = true;
                    nextCF[Number(colKey)] = { ...cf, formula: rewritten };
                  }
                }
                if (!cfChanged) return t;
                tablesChanged = true;
                return { ...t, calculatedFields: nextCF };
              });
              if (!sheetChanged && !tablesChanged) return s;
              return {
                ...s,
                ...(sheetChanged ? { cells: nextCells } : {}),
                ...(tablesChanged && nextTables ? { tables: nextTables } : {}),
              };
            })
          : wb.sheets;

        return {
          ...wb,
          sheets: nextSheets,
          namedFunctions: nextList,
        };
      });

      if (renamedFrom && updatedFormulaCount > 0) {
        showToast(
          `Renamed "${renamedFrom}" to "${nextName}" (${updatedFormulaCount} ${updatedFormulaCount === 1 ? 'formula' : 'formulas'} updated)`,
        );
      } else {
        showToast(`Named function "${nextName}" updated`);
      }
    },
    [doc?.workbook, updateWorkbook, showToast],
  );

  const handleDeleteNamedFunction = useCallback(
    (id: string) => {
      const target = workbookNamedFunctions.find((nf) => nf.id === id);
      updateWorkbook((wb) => {
        const next = (wb.namedFunctions ?? []).filter((nf) => nf.id !== id);
        return {
          ...wb,
          namedFunctions: next.length > 0 ? next : undefined,
        };
      });
      if (target) {
        showToast(`Deleted named function "${target.name}"`);
      }
    },
    [workbookNamedFunctions, updateWorkbook, showToast],
  );

  const handleJumpToNamedRange = useCallback(
    (nr: NamedRange) => {
      if (!doc) return;
      const targetSheet = doc.workbook.sheets.find((s) => s.id === nr.sheetId);
      if (!targetSheet) return;
      if (doc.workbook.activeSheetId !== nr.sheetId) {
        updateWorkbook((wb) => ({ ...wb, activeSheetId: nr.sheetId }), false);
      }
      setSelection({
        start: { row: nr.range.minRow, col: nr.range.minCol },
        end: { row: nr.range.maxRow, col: nr.range.maxCol },
      });
      setSelectedCols([]);
      setSelectedRows([]);
    },
    [doc, updateWorkbook],
  );

  // Capture Enter/Escape globally while visually picking a range/cell on the grid
  useEffect(() => {
    if (!rangePickSession) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        confirmRangePick();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        cancelRangePick();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [rangePickSession, confirmRangePick, cancelRangePick]);

  // Keep formatting, formula, and mobile editing bars visible above the soft
  // keyboard and Android password-manager / autofill accessory strip.
  useEffect(() => {
    const vv = window.visualViewport;
    if (!vv) return;
    const root = document.documentElement;
    let timer1: number | undefined;
    let timer2: number | undefined;

    const syncViewport = () => {
      const scale = vv.scale || 1;
      const isZoomed = Math.abs(scale - 1) > 0.05;
      const heightDiff = window.innerHeight - vv.height;
      const kbOpen = !isZoomed && (heightDiff > 32 || vv.offsetTop > 0);

      if (kbOpen) {
        root.style.setProperty('--fs-vvh', `${Math.round(vv.height)}px`);
        root.style.setProperty('--fs-vv-top', `${Math.round(vv.offsetTop)}px`);
        root.classList.add('fs-kb-open');
      } else {
        root.classList.remove('fs-kb-open');
        root.style.removeProperty('--fs-vvh');
        root.style.removeProperty('--fs-vv-top');
      }
    };

    const scheduleSync = () => {
      syncViewport();
      window.clearTimeout(timer1);
      window.clearTimeout(timer2);
      timer1 = window.setTimeout(syncViewport, 120);
      timer2 = window.setTimeout(syncViewport, 350);
    };

    syncViewport();
    vv.addEventListener('resize', syncViewport);
    vv.addEventListener('scroll', syncViewport);
    window.addEventListener('focusin', scheduleSync);
    window.addEventListener('focusout', scheduleSync);

    return () => {
      window.clearTimeout(timer1);
      window.clearTimeout(timer2);
      vv.removeEventListener('resize', syncViewport);
      vv.removeEventListener('scroll', syncViewport);
      window.removeEventListener('focusin', scheduleSync);
      window.removeEventListener('focusout', scheduleSync);
      root.classList.remove('fs-kb-open');
      root.style.removeProperty('--fs-vvh');
      root.style.removeProperty('--fs-vv-top');
    };
  }, []);

  const handleJumpToDashboardWidget = useCallback(
    (ref: DashboardWidgetRef) => {
      if (!doc) return;
      if (ref.kind === 'chart') {
        const owner = doc.workbook.sheets.find((s) =>
          s.charts?.some((c) => c.id === ref.chartId),
        );
        const chart = owner?.charts?.find((c) => c.id === ref.chartId);
        if (owner && chart) {
          updateWorkbook((wb) => ({ ...wb, activeSheetId: owner.id }), false);
          setSelectedChartId(chart.id);
          setSelection({
            start: { row: chart.range.minRow, col: chart.range.minCol },
            end: { row: chart.range.maxRow, col: chart.range.maxCol },
          });
        }
      } else if (ref.kind === 'inline-chart') {
        const srcSheet = doc.workbook.sheets.find((s) => s.id === ref.sourceSheetId);
        if (srcSheet) {
          const liveTable = ref.sourceTableId
            ? srcSheet.tables?.find((t) => t.id === ref.sourceTableId)
            : undefined;
          const r = liveTable?.range ?? ref.chart.range;
          updateWorkbook((wb) => ({ ...wb, activeSheetId: srcSheet.id }), false);
          setSelection({
            start: { row: r.minRow, col: r.minCol },
            end: { row: r.maxRow, col: r.maxCol },
          });
        }
      } else if (ref.kind === 'cell-range') {
        const srcSheet = doc.workbook.sheets.find((s) => s.id === ref.cellRange.sourceSheetId);
        if (srcSheet) {
          const liveTable = ref.cellRange.sourceTableId
            ? srcSheet.tables?.find((t) => t.id === ref.cellRange.sourceTableId)
            : undefined;
          const r = liveTable?.range ?? ref.cellRange.range;
          updateWorkbook((wb) => ({ ...wb, activeSheetId: srcSheet.id }), false);
          setSelection({
            start: { row: r.minRow, col: r.minCol },
            end: { row: r.maxRow, col: r.maxCol },
          });
        }
      } else if (ref.kind === 'kpi') {
        const m = ref.kpi.metric;
        const srcSheet =
          doc.workbook.sheets.find((s) => s.id === m.sourceSheetId) ??
          (m.sourceKind === 'table' && m.sourceTableId
            ? doc.workbook.sheets.find((s) =>
                s.tables?.some((t) => t.id === m.sourceTableId),
              )
            : undefined);
        if (srcSheet) {
          const liveTable =
            m.sourceKind === 'table' && m.sourceTableId
              ? srcSheet.tables?.find((t) => t.id === m.sourceTableId)
              : undefined;
          const r = liveTable?.range ?? m.range;
          updateWorkbook((wb) => ({ ...wb, activeSheetId: srcSheet.id }), false);
          setSelection({
            start: { row: r.minRow, col: r.minCol },
            end: { row: r.maxRow, col: r.maxCol },
          });
        }
      } else if (ref.kind === 'inline-pivot') {
        const src = ref.pivot.source;
        const srcSheet = doc.workbook.sheets.find((s) => s.id === src.sheetId);
        if (srcSheet) {
          const tableRange =
            src.kind === 'table'
              ? srcSheet.tables?.find((t) => t.id === src.tableId)?.range
              : src.range;
          updateWorkbook((wb) => ({ ...wb, activeSheetId: srcSheet.id }), false);
          if (tableRange) {
            setSelection({
              start: { row: tableRange.minRow, col: tableRange.minCol },
              end: { row: tableRange.maxRow, col: tableRange.maxCol },
            });
          }
        }
      } else if (ref.kind === 'pivot') {
        const owner = doc.workbook.sheets.find((s) =>
          s.pivots?.some((p) => p.id === ref.pivotId),
        );
        const pivot = owner?.pivots?.find((p) => p.id === ref.pivotId);
        if (owner && pivot) {
          const b = getPivotBounds(pivot);
          updateWorkbook((wb) => ({ ...wb, activeSheetId: owner.id }), false);
          setSelection({
            start: { row: b.minRow, col: b.minCol },
            end: { row: b.maxRow, col: b.maxCol },
          });
          setPivotEditorId(pivot.id);
        }
      }
    },
    [doc, updateWorkbook],
  );

  const handleReorderSheet = useCallback(
    (dragId: string, targetId: string, side: 'before' | 'after') => {
      if (dragId === targetId) return;
      if (!guardWorkbookEdit('reorder sheets in')) return;
      updateWorkbook((wb) => {
        const fromIdx = wb.sheets.findIndex((s) => s.id === dragId);
        const toIdx = wb.sheets.findIndex((s) => s.id === targetId);
        if (fromIdx === -1 || toIdx === -1) return wb;
        let insertIdx = side === 'after' ? toIdx + 1 : toIdx;
        if (fromIdx < insertIdx) insertIdx -= 1;
        if (insertIdx === fromIdx) return wb;
        const next = [...wb.sheets];
        const [moved] = next.splice(fromIdx, 1);
        next.splice(insertIdx, 0, moved);
        return { ...wb, sheets: next };
      });
    },
    [updateWorkbook],
  );

  // Clean up any pending sheet tab touch-drag listeners
  useEffect(() => {
    const clearTouchSheetDrag = () => {
      const state = sheetTouchDragRef.current;
      if (state?.timer !== null && state?.timer !== undefined) {
        window.clearTimeout(state.timer);
      }
      sheetTouchDragRef.current = null;
      setDraggingSheetId(null);
      setSheetDropTarget(null);
    };

    const handleTouchMove = (e: TouchEvent) => {
      const state = sheetTouchDragRef.current;
      if (!state) return;
      const touch = e.touches[0];
      if (!touch) return;
      if (!state.active) {
        const dx = touch.clientX - state.startX;
        const dy = touch.clientY - state.startY;
        if (dx * dx + dy * dy > 64) {
          clearTouchSheetDrag();
        }
        return;
      }
      e.preventDefault();
      const bar = sheetTabsBarRef.current;
      if (!bar) return;
      const tabs = Array.from(bar.querySelectorAll<HTMLElement>('[data-sheet-tab]'));
      let best: { sheetId: string; side: 'before' | 'after' } | null = null;
      for (const el of tabs) {
        const id = el.dataset.sheetTab;
        if (!id) continue;
        const rect = el.getBoundingClientRect();
        if (touch.clientX >= rect.left && touch.clientX <= rect.right) {
          best = {
            sheetId: id,
            side: touch.clientX < rect.left + rect.width / 2 ? 'before' : 'after',
          };
          break;
        }
      }
      if (!best && tabs.length > 0) {
        const firstRect = tabs[0].getBoundingClientRect();
        const lastRect = tabs[tabs.length - 1].getBoundingClientRect();
        const firstId = tabs[0].dataset.sheetTab;
        const lastId = tabs[tabs.length - 1].dataset.sheetTab;
        if (touch.clientX < firstRect.left && firstId) {
          best = { sheetId: firstId, side: 'before' };
        } else if (touch.clientX > lastRect.right && lastId) {
          best = { sheetId: lastId, side: 'after' };
        }
      }
      if (best && best.sheetId !== state.sheetId) {
        state.target = best;
        setSheetDropTarget((prev) =>
          prev && prev.sheetId === best!.sheetId && prev.side === best!.side ? prev : best,
        );
      } else {
        state.target = null;
        setSheetDropTarget((prev) => (prev === null ? prev : null));
      }
    };

    const handleTouchEnd = (e: TouchEvent) => {
      const state = sheetTouchDragRef.current;
      if (!state) return;
      if (state.active) {
        e.preventDefault();
        if (state.target) {
          handleReorderSheet(state.sheetId, state.target.sheetId, state.target.side);
        }
      }
      clearTouchSheetDrag();
    };

    window.addEventListener('touchmove', handleTouchMove, { passive: false });
    window.addEventListener('touchend', handleTouchEnd);
    window.addEventListener('touchcancel', clearTouchSheetDrag);
    return () => {
      window.removeEventListener('touchmove', handleTouchMove);
      window.removeEventListener('touchend', handleTouchEnd);
      window.removeEventListener('touchcancel', clearTouchSheetDrag);
      if (sheetTouchDragRef.current?.timer !== null && sheetTouchDragRef.current?.timer !== undefined) {
        window.clearTimeout(sheetTouchDragRef.current.timer);
      }
    };
  }, [handleReorderSheet]);

  const handleDeleteSheet = (sheetId: string) => {
    if (!doc || doc.workbook.sheets.length <= 1) return;
    if (!guardSheetEdit(sheetId, 'delete')) return;
    updateWorkbook((wb) => {
      const remaining = wb.sheets.filter((s) => s.id !== sheetId);
      const nextProtections = wb.protections?.filter((p) => p.sheetId !== sheetId);
      const copy: WorkbookData = {
        ...wb,
        sheets: remaining,
        activeSheetId: wb.activeSheetId === sheetId ? remaining[0].id : wb.activeSheetId,
      };
      if (nextProtections && nextProtections.length > 0) copy.protections = nextProtections;
      else delete copy.protections;
      return copy;
    });
  };

  const handleDuplicateSheet = (sheetId: string) => {
    if (!doc) return;
    if (!guardWorkbookEdit('duplicate a sheet in')) return;
    const source = doc.workbook.sheets.find((s) => s.id === sheetId);
    if (!source) return;
    const existingNames = new Set(doc.workbook.sheets.map((s) => s.name));
    let copyName = `${source.name} Copy`;
    let n = 2;
    while (existingNames.has(copyName)) {
      copyName = `${source.name} Copy ${n}`;
      n++;
    }
    const newSheetId = `sheet-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    const clone: SheetData = {
      ...JSON.parse(JSON.stringify(source)),
      id: newSheetId,
      name: copyName,
    };

    // Give copied structured tables fresh IDs and unique names so they never collide across sheets.
    const tableIdMap = new Map<string, string>();
    const tableNameMap = new Map<string, string>();
    const usedTableNamesLower = new Set<string>();
    for (const s of doc.workbook.sheets) {
      for (const t of s.tables ?? []) {
        usedTableNamesLower.add(t.name.toLowerCase());
      }
    }
    if (clone.tables && clone.tables.length > 0) {
      clone.tables = clone.tables.map((t) => {
        const nextId = createTableId();
        tableIdMap.set(t.id, nextId);
        let nextName = t.name;
        let suffix = 2;
        while (usedTableNamesLower.has(nextName.toLowerCase())) {
          nextName = `${t.name}_${suffix}`;
          suffix++;
        }
        usedTableNamesLower.add(nextName.toLowerCase());
        if (nextName !== t.name) {
          tableNameMap.set(t.name, nextName);
        }
        return { ...t, id: nextId, name: nextName };
      });
    }

    // Rewrite structured table references inside the copied sheet's formulas and column templates.
    if (tableNameMap.size > 0) {
      const rewriteFormulas = (formula: string) => {
        let next = formula;
        for (const [oldName, newName] of tableNameMap.entries()) {
          next = renameTableInFormula(next, oldName, newName);
        }
        return next;
      };
      for (const [ck, cell] of Object.entries(clone.cells)) {
        if (cell.raw.startsWith('=')) {
          const rewritten = rewriteFormulas(cell.raw);
          if (rewritten !== cell.raw) {
            clone.cells[ck] = { ...cell, raw: rewritten };
          }
        }
      }
      if (clone.tables) {
        clone.tables = clone.tables.map((t) => {
          let nextCalc = t.calculatedFields;
          if (t.calculatedFields) {
            nextCalc = {};
            for (const [colIdx, cf] of Object.entries(t.calculatedFields)) {
              nextCalc[Number(colIdx)] = cf.formula
                ? { ...cf, formula: rewriteFormulas(cf.formula) }
                : cf;
            }
          }
          const nextTableSql = t.sqlSource
            ? {
                ...t.sqlSource,
                tableId: t.id,
                tableName: t.name,
              }
            : undefined;
          return {
            ...t,
            ...(nextCalc ? { calculatedFields: nextCalc } : {}),
            ...(nextTableSql ? { sqlSource: nextTableSql } : {}),
          };
        });
      }
      if (clone.sqlSource?.tableId && tableIdMap.has(clone.sqlSource.tableId)) {
        const mappedId = tableIdMap.get(clone.sqlSource.tableId)!;
        const mappedName =
          clone.sqlSource.tableName && tableNameMap.has(clone.sqlSource.tableName)
            ? tableNameMap.get(clone.sqlSource.tableName)!
            : clone.sqlSource.tableName;
        clone.sqlSource = {
          ...clone.sqlSource,
          tableId: mappedId,
          ...(mappedName ? { tableName: mappedName } : {}),
        };
      }
    } else if (clone.sqlSource?.tableId && tableIdMap.has(clone.sqlSource.tableId)) {
      clone.sqlSource = {
        ...clone.sqlSource,
        tableId: tableIdMap.get(clone.sqlSource.tableId)!,
      };
    }

    // Clone every pivot table with fresh IDs and rebind same-sheet sources to the copy.
    if (clone.pivots && clone.pivots.length > 0) {
      clone.pivots = clone.pivots.map((pivot) => {
        const copied = clonePivotTable(pivot, {
          name: pivot.name,
          anchor: pivot.anchor,
        });
        const remappedSource =
          copied.source.sheetId === source.id
            ? copied.source.kind === 'table'
              ? {
                  ...copied.source,
                  sheetId: newSheetId,
                  tableId: tableIdMap.get(copied.source.tableId) ?? copied.source.tableId,
                  ...(copied.source.tableName && tableNameMap.has(copied.source.tableName)
                    ? { tableName: tableNameMap.get(copied.source.tableName)! }
                    : {}),
                }
              : {
                  ...copied.source,
                  sheetId: newSheetId,
                }
            : copied.source;
        return {
          ...copied,
          ...(pivot.lastBounds ? { lastBounds: { ...pivot.lastBounds } } : {}),
          source: remappedSource,
        };
      });
    }

    // Clone every chart with fresh IDs and rebind same-sheet ranges/tables to the copy.
    if (clone.charts && clone.charts.length > 0) {
      clone.charts = clone.charts.map((chart) =>
        cloneChartForSheetCopy(chart, source.id, newSheetId, tableIdMap, tableNameMap),
      );
    }

    // Clone every floating text box with a fresh ID.
    if (clone.textBoxes && clone.textBoxes.length > 0) {
      clone.textBoxes = clone.textBoxes.map((tb) => deepCloneTextBox(tb, createTextBoxId()));
    }

    // Clone inline dashboard pivot and chart widgets with fresh IDs (keeping active slots in sync with insights).
    if (clone.dashboard) {
      const inlinePivotMap = new Map<string, { slotId: string; pivot: SheetPivotTable }>();
      const inlineChartMap = new Map<string, { slotId: string; chart: SheetChart }>();
      const cloneSlotList = (slots: NonNullable<SheetData['dashboard']>['slots']) =>
        slots.map((slot) => {
          if (!slot) return slot;
          if (slot.kind === 'inline-pivot') {
            let mapped = inlinePivotMap.get(slot.id);
            if (!mapped) {
              mapped = {
                slotId: `dpivot-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
                pivot: clonePivotTable(slot.pivot, {
                  name: slot.pivot.name,
                  anchor: slot.pivot.anchor,
                }),
              };
              inlinePivotMap.set(slot.id, mapped);
            }
            return {
              ...slot,
              id: mapped.slotId,
              pivot: mapped.pivot,
            };
          }
          if (slot.kind === 'inline-chart') {
            let mapped = inlineChartMap.get(slot.id);
            if (!mapped) {
              mapped = {
                slotId: `dchart-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
                chart: cloneChartForSheetCopy(
                  slot.chart,
                  source.id,
                  newSheetId,
                  tableIdMap,
                  tableNameMap,
                ),
              };
              inlineChartMap.set(slot.id, mapped);
            }
            return {
              ...slot,
              id: mapped.slotId,
              chart: mapped.chart,
            };
          }
          return slot;
        });

      clone.dashboard = {
        ...clone.dashboard,
        slots: cloneSlotList(clone.dashboard.slots),
        ...(clone.dashboard.insights
          ? {
              insights: clone.dashboard.insights.map((ins) => ({
                ...ins,
                slots: cloneSlotList(ins.slots),
              })),
            }
          : {}),
      };
    }

    updateWorkbook((wb) => {
      const idx = wb.sheets.findIndex((s) => s.id === sheetId);
      const next = [...wb.sheets];
      next.splice(idx >= 0 ? idx + 1 : next.length, 0, clone);
      return { ...wb, sheets: next, activeSheetId: clone.id };
    });
    const copiedParts: string[] = [];
    const pivotCount = clone.pivots?.length ?? 0;
    const chartCount = clone.charts?.length ?? 0;
    if (chartCount > 0) copiedParts.push(`${chartCount} chart${chartCount === 1 ? '' : 's'}`);
    if (pivotCount > 0) {
      copiedParts.push(`${pivotCount} pivot table${pivotCount === 1 ? '' : 's'}`);
    }
    showToast(
      copiedParts.length > 0
        ? `Duplicated "${source.name}" (copied ${copiedParts.join(' and ')})`
        : `Duplicated "${source.name}"`,
    );
  };

  const handleCellContextMenu = useCallback(
    (e: React.MouseEvent, addr: CellAddress) => {
      if (!activeSheet) return;
      if (editingCell) commitEdit('stay');
      if (selectedChartId) setSelectedChartId(null);
      const normSel = normalizeRange(selection);
      const insideSelectedCols = selectedCols.length > 0 && selectedCols.includes(addr.col);
      const insideSelectedRows = selectedRows.length > 0 && selectedRows.includes(addr.row);
      const insideNorm =
        selectedCols.length === 0 &&
        selectedRows.length === 0 &&
        addr.row >= normSel.minRow &&
        addr.row <= normSel.maxRow &&
        addr.col >= normSel.minCol &&
        addr.col <= normSel.maxCol;
      if (!insideSelectedCols && !insideSelectedRows && !insideNorm) {
        const m = findMergeAt(activeSheet.merges, addr.row, addr.col);
        setSelectedCols([]);
        setSelectedRows([]);
        setSelection(
          m
            ? { start: { row: m.minRow, col: m.minCol }, end: { row: m.maxRow, col: m.maxCol } }
            : { start: addr, end: addr },
        );
      }
      setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'cell', row: addr.row, col: addr.col } });
    },
    [activeSheet, editingCell, commitEdit, selectedChartId, selection, selectedCols, selectedRows],
  );

  const handleColHeaderContextMenu = useCallback(
    (e: React.MouseEvent, col: number) => {
      if (!activeSheet) return;
      if (editingCell) commitEdit('stay');
      if (selectedChartId) setSelectedChartId(null);
      const normSel = normalizeRange(selection);
      const isFullColSel = normSel.minRow === 0 && normSel.maxRow === activeSheet.rowCount - 1;
      const inSelected =
        selectedCols.length > 0
          ? selectedCols.includes(col)
          : isFullColSel && col >= normSel.minCol && col <= normSel.maxCol;
      if (!inSelected) {
        setSelectedCols([]);
        setSelectedRows([]);
        setSelection({
          start: { row: 0, col },
          end: { row: activeSheet.rowCount - 1, col },
        });
      }
      setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'col-header', col } });
    },
    [activeSheet, editingCell, commitEdit, selectedChartId, selection, selectedCols],
  );

  const handleRowHeaderContextMenu = useCallback(
    (e: React.MouseEvent, row: number) => {
      if (!activeSheet) return;
      if (editingCell) commitEdit('stay');
      if (selectedChartId) setSelectedChartId(null);
      const normSel = normalizeRange(selection);
      const isFullRowSel = normSel.minCol === 0 && normSel.maxCol === activeSheet.colCount - 1;
      const inSelected =
        selectedRows.length > 0
          ? selectedRows.includes(row)
          : isFullRowSel && row >= normSel.minRow && row <= normSel.maxRow;
      if (!inSelected) {
        setSelectedCols([]);
        setSelectedRows([]);
        setSelection({
          start: { row, col: 0 },
          end: { row, col: activeSheet.colCount - 1 },
        });
      }
      setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'row-header', row } });
    },
    [activeSheet, editingCell, commitEdit, selectedChartId, selection, selectedRows],
  );

  const handleCornerContextMenu = useCallback((e: React.MouseEvent) => {
    setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'corner' } });
  }, []);

  const handleChartContextMenu = useCallback((e: React.MouseEvent, chartId: string) => {
    setContextMenu({ x: e.clientX, y: e.clientY, target: { kind: 'chart', chartId } });
  }, []);

  const handleFinishSheetRename = (sheetId: string) => {
    const trimmed = sheetRenameDraft.trim();
    const existing = doc?.workbook.sheets.find((s) => s.id === sheetId)?.name;
    if (trimmed && trimmed !== existing) {
      if (!guardSheetEdit(sheetId, 'rename')) {
        setRenamingSheetId(null);
        return;
      }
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

  if (showHome) {
    return (
      <div className="relative h-full w-full overflow-hidden">
        <HomePage
          backend={backend}
          savedRoots={savedRoots}
          activeRootId={activeRootId}
          pendingReconnectName={pendingHandle?.name ?? null}
          activeDocName={doc?.name ?? null}
          darkMode={darkMode}
          onToggleDarkMode={() => setDarkMode((d) => !d)}
          onOpenBrowserWorkspace={async () => {
            if (backend !== 'browser') {
              await handleSwitchToBrowserWorkspace();
            }
            setShowHome(false);
          }}
          onResumeWorkspace={() => setShowHome(false)}
          onConnectLocalFolder={async () => {
            const ok = await handleConnectLocalFolder();
            if (ok) setShowHome(false);
            return ok;
          }}
          onSelectSavedRoot={async (folder) => {
            const ok = await handleSelectSavedRoot(folder);
            if (ok) setShowHome(false);
            return ok;
          }}
          onRemoveSavedRoot={handleRemoveSavedRoot}
          onReconnectPending={async () => {
            const ok = await handleReconnectFolder();
            if (ok) setShowHome(false);
          }}
        />
        <OfflineIndicator />
        {toast && (
          <div
            className={`fixed bottom-8 left-1/2 -translate-x-1/2 z-50 flex items-center gap-2 rounded-lg px-3.5 py-2 text-xs font-medium shadow-lg ${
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

          <button
            type="button"
            onClick={handleReturnHome}
            className="flex items-center gap-2 min-w-0 rounded-md px-1 py-0.5 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors cursor-pointer"
            title="Return to Home"
            aria-label="Return to FolioSheets Home"
          >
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
          </button>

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
          {doc && activeSheet && (activeTable?.sqlSource || activeSheet?.sqlSource) && (() => {
            const linkedSqlTable = activeTable?.sqlSource ? activeTable : null;
            const activeSqlSource = linkedSqlTable?.sqlSource ?? activeSheet.sqlSource;
            if (!activeSqlSource) return null;
            const targetLabel = linkedSqlTable
              ? `Table: ${linkedSqlTable.name}`
              : `Sheet: ${activeSheet.name}`;
            return (
              <div ref={sqlMenuRef} className="relative shrink-0">
                <div className="inline-flex items-stretch overflow-hidden rounded-lg border border-[#0D6E52]/30 bg-[#ECFDF5] min-h-[34px]">
                  <button
                    type="button"
                    onClick={() => {
                      setSqlMenuOpen(false);
                      void handleRefreshSqlSheet(linkedSqlTable?.id);
                    }}
                    disabled={sqlRefreshing}
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-60 whitespace-nowrap cursor-pointer"
                    title={`Re-run SQL query on ${activeSqlSource.fileName} (Last refreshed ${activeSqlSource.lastRefreshedAt})\n${activeSqlSource.query}`}
                  >
                    <RefreshCw className={`h-3.5 w-3.5 ${sqlRefreshing ? 'animate-spin' : ''}`} />
                    <span className="hidden sm:inline">
                      {sqlRefreshing ? 'Refreshing…' : 'Refresh SQL'}
                    </span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setSqlMenuOpen((o) => !o)}
                    aria-haspopup="menu"
                    aria-expanded={sqlMenuOpen}
                    aria-label="SQL query options"
                    title="SQL query options"
                    className="inline-flex items-center justify-center border-l border-[#0D6E52]/25 px-1.5 text-[#065F46] hover:bg-[#D1FAE5] cursor-pointer"
                  >
                    <ChevronDown className="h-3.5 w-3.5" />
                  </button>
                </div>

                {sqlMenuOpen && (
                  <div
                    role="menu"
                    aria-label="SQL query options"
                    className="absolute right-0 top-full z-40 mt-1.5 w-52 overflow-hidden rounded-lg border border-slate-200 bg-white py-1 shadow-lg"
                  >
                    <div className="border-b border-slate-100 px-3 py-1.5 text-[10px] font-medium uppercase tracking-wide text-slate-400 truncate">
                      {targetLabel}
                    </div>
                    <button
                      type="button"
                      role="menuitem"
                      disabled={sqlRefreshing}
                      onClick={() => {
                        setSqlMenuOpen(false);
                        void handleRefreshSqlSheet(linkedSqlTable?.id);
                      }}
                      className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] disabled:opacity-50 cursor-pointer"
                    >
                      <RefreshCw className={`h-3.5 w-3.5 ${sqlRefreshing ? 'animate-spin' : ''}`} />
                      <span>Refresh SQL query</span>
                    </button>
                    {(() => {
                      const totalSqlTargets = doc.workbook.sheets.reduce((acc, s) => {
                        const sheetTables = s.tables ?? [];
                        const tableCount = sheetTables.filter((t) => Boolean(t.sqlSource)).length;
                        const coveredByTable = Boolean(
                          s.sqlSource &&
                            sheetTables.some(
                              (t) =>
                                t.sqlSource &&
                                ((s.sqlSource!.tableId && t.id === s.sqlSource!.tableId) ||
                                  (!s.sqlSource!.tableId &&
                                    s.sqlSource!.tableName &&
                                    t.name.toLowerCase() === s.sqlSource!.tableName.toLowerCase())),
                            ),
                        );
                        return acc + tableCount + (s.sqlSource && !coveredByTable ? 1 : 0);
                      }, 0);
                      return (
                        <button
                          type="button"
                          role="menuitem"
                          disabled={sqlRefreshing || totalSqlTargets === 0}
                          onClick={() => {
                            setSqlMenuOpen(false);
                            void handleRefreshAllSqlTables();
                          }}
                          title="Refresh all tables linked to a SQLite database file in this workbook"
                          className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] disabled:opacity-50 cursor-pointer"
                        >
                          <Database className="h-3.5 w-3.5 text-slate-500" />
                          <span className="flex-1 truncate">Refresh all</span>
                          {totalSqlTargets > 0 && (
                            <span className="text-[10px] font-medium text-slate-400 tabular-nums">
                              {totalSqlTargets}
                            </span>
                          )}
                        </button>
                      );
                    })()}
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setSqlMenuOpen(false);
                        setSqlInspectorState({
                          sheetId: activeSheet.id,
                          tableId: linkedSqlTable?.id ?? null,
                          targetLabel,
                          source: activeSqlSource,
                        });
                      }}
                      className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-slate-700 hover:bg-slate-50 hover:text-slate-900 cursor-pointer"
                    >
                      <Code2 className="h-3.5 w-3.5 text-slate-500" />
                      <span>Inspect saved query…</span>
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setSqlMenuOpen(false);
                        setSqlFileModalState({
                          open: true,
                          mode: 'link',
                          sheetId: activeSheet.id,
                          tableId: linkedSqlTable?.id ?? null,
                          targetLabel,
                          initialSqlFilePath: activeSqlSource.sqlFilePath ?? null,
                          initialDbSourcePath: activeSqlSource.sourcePath ?? null,
                          initialDbFileName: activeSqlSource.fileName,
                        });
                      }}
                      className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-slate-700 hover:bg-slate-50 hover:text-slate-900 cursor-pointer"
                    >
                      <FileCode2 className="h-3.5 w-3.5 text-slate-500" />
                      <span>Choose .sql file…</span>
                    </button>
                    {activeSqlSource.sqlFilePath && (
                      <button
                        type="button"
                        role="menuitem"
                        onClick={() => {
                          setSqlMenuOpen(false);
                          void openFile(activeSqlSource.sqlFilePath!);
                        }}
                        className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                      >
                        <FileCode2 className="h-3.5 w-3.5 text-[#0D6E52]" />
                        <span>Open .sql in IDE</span>
                      </button>
                    )}
                    <div className="my-1 border-t border-slate-100" />
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() =>
                        handleUnlinkSqlQuery(activeSheet.id, linkedSqlTable?.id ?? null)
                      }
                      className="flex w-full items-center gap-2 px-3 py-2 text-left text-xs text-red-600 hover:bg-red-50 cursor-pointer"
                    >
                      <Unlink2 className="h-3.5 w-3.5" />
                      <span>Unlink query</span>
                    </button>
                  </div>
                )}
              </div>
            );
          })()}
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
          {(activeSqlDoc || (doc && !doc.isPreview)) && (
            <button
              type="button"
              disabled={activeSqlDoc ? activeSqlDoc.saving : false}
              onClick={() => {
                if (activeSqlDoc) {
                  void handleSaveSqlDoc();
                } else {
                  void saveDocument();
                }
              }}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-slate-300 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
              title={activeSqlDoc ? 'Save .sql file (Ctrl+S)' : 'Save now (Ctrl+S)'}
            >
              {activeSqlDoc ? (
                !activeSqlDoc.isDirty && !activeSqlDoc.saving ? (
                  <Check className="h-3.5 w-3.5 text-[#0D6E52]" />
                ) : (
                  <Save className="h-3.5 w-3.5 text-slate-600" />
                )
              ) : saveState === 'saved' && doc && !doc.isDirty ? (
                <Check className="h-3.5 w-3.5 text-[#0D6E52]" />
              ) : (
                <Save className="h-3.5 w-3.5 text-slate-600" />
              )}
              <span className="hidden sm:inline">
                {activeSqlDoc?.saving ? 'Saving…' : 'Save'}
              </span>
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
            onClick={() => setDarkMode((d) => !d)}
            className="inline-flex h-[34px] w-[34px] items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] shrink-0 cursor-pointer"
            title={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
            aria-label={darkMode ? 'Switch to light mode' : 'Switch to dark mode'}
            aria-pressed={darkMode}
          >
            {darkMode ? <Sun className="h-3.5 w-3.5" /> : <Moon className="h-3.5 w-3.5" />}
          </button>
          <PWAInstallButton />
        </div>
      </header>

      {/* Main Split Workspace */}
      <div className="flex flex-1 min-h-0 overflow-hidden">
        <FileSidebar
          open={sidebarOpen}
          onCloseMobile={handleCloseMobileSidebar}
          backend={backend}
          rootName={localRoot?.name || 'Local Folder'}
          savedRoots={savedRoots}
          activeRootId={activeRootId}
          entries={entries}
          activeFilePath={activeSqlDoc ? activeSqlDoc.path : doc?.isPreview ? null : doc?.path ?? null}
          secondaryFilePath={splitFilePath}
          secondarySide={splitFilePath ? splitSide : undefined}
          pendingReconnectName={pendingHandle?.name ?? null}
          onReconnect={handleSidebarReconnect}
          onConnectLocalFolder={handleSidebarConnectLocal}
          onSelectSavedRoot={handleSidebarSelectSavedRoot}
          onRemoveSavedRoot={handleSidebarRemoveSavedRoot}
          onSwitchToBrowserWorkspace={handleSidebarSwitchBrowser}
          onRefresh={handleSidebarRefresh}
          onOpenFile={handleSidebarOpenFile}
          onOpenSplit={handleSidebarOpenSplit}
          onCloseSplit={handleCloseSplit}
          onDragFileStart={handleSidebarDragStart}
          onDragFileEnd={handleSidebarDragEnd}
          onRequestNewFile={handleSidebarNewFile}
          onRequestNewFolder={handleSidebarNewFolder}
          onRequestMove={handleSidebarMove}
          onRequestRename={handleSidebarRename}
          onRequestDelete={handleSidebarDelete}
          onCopyLink={handleSidebarCopyLink}
          onDragMove={handleSidebarDragMove}
          onOpenDataEntry={handleOpenDataEntry}
          onOpenSqlite={handleOpenSqliteToolbar}
          onImportCsv={handleImportCsvToolbar}
          onReturnHome={handleReturnHome}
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
                {classifyFileKind(baseNameOf(splitFilePath)) === 'sql' ? (
                  <Suspense
                    fallback={
                      <div className="flex flex-1 items-center justify-center bg-slate-50 text-xs text-slate-400">
                        Loading SQL pane…
                      </div>
                    }
                  >
                    <SplitSqlPane
                      ref={splitPaneRef}
                      filePath={splitFilePath}
                      side="left"
                      backend={backend}
                      localRoot={localRoot}
                      renameSignal={splitRenameSignal}
                      deletedPathsRef={deletedPathsRef}
                      session={sqliteSession}
                      tables={sqliteTables}
                      workspaceDbFiles={workspaceDbFiles}
                      hasActiveWorkbook={Boolean(doc)}
                      hasActiveSheet={Boolean(activeSheet)}
                      darkMode={darkMode}
                      onSwapSides={handleSwapSplitSides}
                      onPromoteToMain={(p) => void handlePromoteSplitToMain(p)}
                      onClose={handleCloseSplit}
                      onOpenWorkspaceDb={(entry) => void handleSelectWorkspaceDbForIde(entry)}
                      onPickLocalDbFile={(file) => void handlePickLocalDbFileForIde(file)}
                      onDatabaseChanged={handlePersistSqliteChanges}
                      onInsertResult={(result, tabName, mode, query, options) => {
                        handleInsertSqlQueryResult(result, tabName, mode, query, {
                          createAsTable: options.createAsTable,
                          tableName: options.tableName,
                          sqlFilePath: options.sqlFilePath,
                          sqlFileName: options.sqlFileName,
                        });
                      }}
                      onNotify={showToast}
                    />
                  </Suspense>
                ) : (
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
                )}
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
          {splitFilePath && (
            <div className="flex h-9 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/90 px-2.5">
              <div className="flex min-w-0 flex-1 items-center gap-1.5">
                {activeSqlDoc ? (
                  <FileCode2 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                ) : doc?.fileType === 'workbook' ? (
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                ) : (
                  <FileText className="h-3.5 w-3.5 shrink-0 text-slate-500" />
                )}
                <span
                  className="truncate text-xs font-semibold text-slate-800"
                  title={activeSqlDoc ? activeSqlDoc.path : doc?.path ?? ''}
                >
                  {activeSqlDoc ? activeSqlDoc.name : doc?.name ?? 'No file open'}
                </span>
                {(activeSqlDoc || doc) && (
                  <span
                    className={`hidden sm:inline shrink-0 whitespace-nowrap text-[11px] ${
                      (activeSqlDoc ? activeSqlDoc.saving : saveState === 'saving')
                        ? 'text-slate-400'
                        : (activeSqlDoc ? activeSqlDoc.isDirty : doc?.isDirty)
                          ? 'text-amber-700'
                          : 'text-slate-400'
                    }`}
                  >
                    {activeSqlDoc
                      ? activeSqlDoc.saving
                        ? 'Saving…'
                        : activeSqlDoc.isDirty
                          ? 'Unsaved'
                          : 'Saved'
                      : saveState === 'saving'
                        ? 'Saving…'
                        : doc?.isDirty
                          ? 'Unsaved'
                          : 'Saved'}
                  </span>
                )}
              </div>
              <div className="flex shrink-0 items-center gap-0.5">
                <button
                  type="button"
                  onClick={handleSwapSplitSides}
                  className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer whitespace-nowrap shrink-0"
                  title="Swap left and right sides"
                  aria-label="Swap left and right sides"
                >
                  <ArrowLeftRight className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={handleCloseSplit}
                  className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer whitespace-nowrap shrink-0"
                  title="Keep this pane full screen"
                  aria-label="Keep this pane full screen"
                >
                  <Maximize2 className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={handleClosePrimarySplitPane}
                  className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer whitespace-nowrap shrink-0"
                  title="Close this pane"
                  aria-label="Close this pane"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          )}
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
          ) : activeSqlDoc ? (
            <Suspense
              fallback={
                <div className="flex flex-1 items-center justify-center bg-slate-50 text-xs text-slate-400">
                  Loading SQL IDE…
                </div>
              }
            >
              <SqlIdeWorkspace
                filePath={activeSqlDoc.path}
                fileName={activeSqlDoc.name}
                content={activeSqlDoc.content}
                isDirty={activeSqlDoc.isDirty}
                saving={activeSqlDoc.saving}
                session={sqliteSession}
                tables={sqliteTables}
                workspaceDbFiles={workspaceDbFiles}
                hasActiveWorkbook={Boolean(doc)}
                hasActiveSheet={Boolean(activeSheet)}
                embeddedSplitHeader={Boolean(splitFilePath)}
                darkMode={darkMode}
                onChangeContent={(next) =>
                  setActiveSqlDoc((prev) =>
                    prev && prev.path === activeSqlDoc.path
                      ? { ...prev, content: next, isDirty: true }
                      : prev,
                  )
                }
                onSaveFile={() => void handleSaveSqlDoc()}
                onCloseIde={() => {
                  if (splitFilePathRef.current && !doc) {
                    handleClosePrimarySplitPane();
                    return;
                  }
                  if (activeSqlDocRef.current?.isDirty) {
                    void handleSaveSqlDoc(activeSqlDocRef.current);
                  }
                  setActiveSqlDoc(null);
                }}
                onOpenWorkspaceDb={(entry) => void handleSelectWorkspaceDbForIde(entry)}
                onPickLocalDbFile={(file) => void handlePickLocalDbFileForIde(file)}
                onDatabaseChanged={handlePersistSqliteChanges}
                onInsertResult={(result, tabName, mode, query, options) => {
                  handleInsertSqlQueryResult(result, tabName, mode, query, {
                    createAsTable: options.createAsTable,
                    tableName: options.tableName,
                    sqlFilePath: options.sqlFilePath,
                    sqlFileName: options.sqlFileName,
                  });
                }}
                onNotify={showToast}
              />
            </Suspense>
          ) : !doc || !activeSheet ? (
            <div className="flex flex-1 flex-col items-center justify-center p-8 text-center">
              <div className="mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ECFDF5] text-[#0D6E52]">
                <FolderOpen className="h-6 w-6" />
              </div>
              <h2 className="text-lg font-semibold text-slate-900">
                No spreadsheet open
              </h2>
              <p className="mt-1.5 max-w-sm text-sm text-slate-500">
                Create a new workbook, CSV file, or SQLite query file, or select any item from the folder sidebar.
              </p>
              <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
                <button
                  type="button"
                  onClick={() => setModal({ type: 'new-file', parentDir: '' })}
                  className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
                >
                  New file
                </button>
                <button
                  type="button"
                  onClick={() => void handleCreateFile('', 'Query', 'sql')}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                >
                  <FileCode2 className="h-3.5 w-3.5" />
                  New SQL query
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
              {activeSheet.dashboard ? (
                <Suspense
                  fallback={
                    <div className="flex flex-1 items-center justify-center bg-slate-50 text-xs text-slate-500">
                      Loading dashboard…
                    </div>
                  }
                >
                  {(() => {
                    const activeDashProtection = findActiveSheetProtection(
                      doc.workbook,
                      activeSheet.id,
                    );
                    const protectedLabel = activeDashProtection
                      ? activeDashProtection.label ||
                        formatProtectionTargetLabel(activeDashProtection, doc.workbook.sheets)
                      : undefined;
                    return (
                      <DashboardView
                        sheet={activeSheet}
                        dashboard={activeSheet.dashboard}
                        workbook={doc.workbook}
                        isProtected={Boolean(activeDashProtection)}
                        protectedLabel={protectedLabel}
                        onRequestUnlock={
                          activeDashProtection
                            ? () =>
                                setUnlockPrompt({
                                  rule: activeDashProtection,
                                  actionLabel: 'edit dashboard',
                                })
                            : undefined
                        }
                        pendingRestore={
                          pendingDashRestore?.sheetId === activeSheet.id
                            ? pendingDashRestore.snapshot
                            : null
                        }
                        onClearPendingRestore={() => setPendingDashRestore(null)}
                        onStartRangePick={(target, kind, label, initialSheetId, initialRange, snapshot, originInsightId) =>
                          startRangePick({
                            target,
                            kind,
                            label,
                            initialSheetId,
                            initialRange,
                            snapshot,
                            originInsightId,
                          })
                        }
                        onUpdateDashboard={handleUpdateDashboard}
                        onJumpToWidget={handleJumpToDashboardWidget}
                        onSaveTableMetric={handleSaveTableMetric}
                        onNotify={showToast}
                      />
                    );
                  })()}
                </Suspense>
              ) : (
                <>
              {/* Formatting Toolbar */}
              <div
                aria-disabled={Boolean(rangePickSession) || undefined}
                className={rangePickSession ? 'pointer-events-none opacity-55 shrink-0 transition-opacity' : 'contents'}
              >
              <FormatToolbar
                activeStyle={activeStyle}
                canUndo={history.length > 0}
                canRedo={future.length > 0}
                frozenRows={activeSheet.frozenRows}
                frozenCols={activeSheet.frozenCols ?? 0}
                activeRow={selection.start.row}
                activeCol={selection.start.col}
                maxRows={activeSheet.rowCount}
                maxCols={activeSheet.colCount}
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
                selectedRowCount={toolbarRowInsertCount}
                selectedColCount={toolbarColInsertCount}
                onSetFreeze={handleSetFreeze}
                filterActive={Boolean(activeAutoFilter)}
                filterCount={filterColCount}
                filterRangeLabel={activeFilterRangeLabel}
                onToggleFilter={handleToggleFilter}
                activeTableName={activeTable?.name ?? null}
                tableCount={workbookTableCount}
                onOpenTables={handleOpenTables}
                onOpenFind={handleOpenFind}
                chartCount={activeSheet.charts?.length ?? 0}
                onOpenCharts={handleOpenChartsToolbar}
                activePivotName={selectedCellPivot?.name ?? null}
                pivotCount={workbookPivotCount}
                onOpenPivot={handleOpenPivotToolbar}
                textBoxCount={activeSheet.textBoxes?.length ?? 0}
                onAddTextBox={handleAddTextBox}
                dropdownCount={workbookDropdowns.length}
                dropdownManagerOpen={dropdownManagerOpen}
                onToggleDropdownManager={handleToggleDropdownManager}
                namedRangeCount={workbookNamedRanges.length}
                namedFunctionCount={workbookNamedFunctions.length}
                onOpenNameManager={handleOpenNameManager}
                conditionalFormatCount={activeSheet.conditionalFormats?.length ?? 0}
                onOpenConditionalFormatting={handleOpenConditionalFormatting}
                hasActiveLink={Boolean(activeCellLinkInfo)}
                onOpenLink={() => handleOpenLinkModal(selection.start)}
                commentCount={workbookOpenCommentCount}
                commentsPanelOpen={commentsPanelOpen}
                onToggleCommentsPanel={handleToggleCommentsPanel}
                onOpenSqlFileModal={() =>
                  setSqlFileModalState({
                    open: true,
                    mode: 'insert',
                  })
                }
                onOpenFunctionDocs={handleOpenDocsToolbar}
                showGridlines={activeSheet.showGridlines !== false}
                showHeaders={activeSheet.showHeaders !== false}
                showFormulaBar={showFormulaBar}
                sidebarOpen={sidebarOpen}
                zoom={gridZoom}
                onToggleGridlines={handleToggleGridlines}
                onToggleHeaders={handleToggleHeaders}
                onToggleFormulaBar={handleToggleFormulaBar}
                onToggleSidebar={handleToggleSidebar}
                onSetZoom={handleSetGridZoom}
                onResetView={handleResetView}
                protectionCount={countActiveProtections(doc?.workbook)}
                onOpenProtections={() => handleOpenProtectionManager({ mode: 'list' })}
              />
              </div>

              {dropdownManagerOpen && (
                <Suspense fallback={null}>
                  <DropdownManagerBar
                    dropdowns={workbookDropdowns}
                    activeDropdownId={activeDropdownId}
                    anchorRect={dropdownAnchorRect}
                    selectedCellCount={selectionDropdownStats.count}
                    selectionHasDropdown={selectionDropdownStats.hasDropdown}
                    usageCounts={dropdownUsageCounts}
                    onSelectDropdown={setActiveDropdownId}
                    onCreateDropdown={handleCreateDropdown}
                    onRenameDropdown={handleRenameDropdown}
                    onAddOption={handleAddDropdownOption}
                    onUpdateOption={handleUpdateDropdownOption}
                    onDeleteOption={handleDeleteDropdownOption}
                    onDeleteDropdown={handleDeleteDropdown}
                    onApplyToSelection={handleApplyDropdownToSelection}
                    onRemoveFromSelection={handleRemoveDropdownFromSelection}
                    onOpenFromRange={handleOpenDropdownFromRange}
                    onClose={() => setDropdownManagerOpen(false)}
                  />
                </Suspense>
              )}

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

              {/* CSV/TSV Dropdown Persistence Notice */}
              {!doc.isPreview &&
                (doc.fileType === 'csv' || doc.fileType === 'tsv') &&
                workbookDropdowns.length > 0 &&
                dismissedCsvDropdownNoticePath !== doc.path && (
                  <div className="flex flex-wrap items-center justify-between gap-2 border-b border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900 shrink-0">
                    <div className="min-w-0">
                      <span className="font-semibold">
                        {doc.fileType.toUpperCase()} files cannot save managed dropdowns.
                      </span>{' '}
                      <span className="text-amber-800">
                        Save this file as a FolioSheets workbook to keep your dropdowns across sessions.
                      </span>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={openSaveAsModal}
                        className="rounded-md bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#0A5842] whitespace-nowrap cursor-pointer"
                      >
                        Save as workbook…
                      </button>
                      <button
                        type="button"
                        onClick={() => setDismissedCsvDropdownNoticePath(doc.path)}
                        className="rounded-md border border-amber-200 bg-white px-2.5 py-1.5 text-xs font-medium text-amber-900 hover:bg-amber-100 whitespace-nowrap cursor-pointer"
                      >
                        Dismiss
                      </button>
                    </div>
                  </div>
                )}

              {/* Formula Bar */}
              {showFormulaBar && (
              <div
                aria-disabled={Boolean(rangePickSession) || undefined}
                className={`relative flex h-11 sm:h-9 shrink-0 items-center border-b border-slate-200 bg-white transition-opacity ${
                  rangePickSession ? 'pointer-events-none opacity-55' : ''
                }`}
              >
                <form onSubmit={handleAddressJump} autoComplete="off" className="shrink-0">
                  <input
                    type="text"
                    name="fs-cell-ref"
                    autoComplete="off"
                    autoCorrect="off"
                    autoCapitalize="characters"
                    spellCheck={false}
                    data-lpignore="true"
                    data-1p-ignore="true"
                    data-bwignore="true"
                    data-form-type="other"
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
                  type="text"
                  name="fs-formula-bar"
                  autoComplete="off"
                  autoCorrect="off"
                  autoCapitalize="none"
                  spellCheck={false}
                  data-lpignore="true"
                  data-1p-ignore="true"
                  data-bwignore="true"
                  data-form-type="other"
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
                            setFunctionDocsState({ open: true, tab: 'functions', fnName: fn.name });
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
                    onOpenDocs={(fnName) =>
                      setFunctionDocsState({ open: true, tab: 'functions', fnName })
                    }
                    onClose={() => setFormulaHelperOpen(false)}
                  />
                )}
              </div>
              )}

              {/* Active Grid + Optional Docked Pivot Editor Drawer */}
              <div className="flex flex-1 min-h-0 overflow-hidden relative">
              {rangePickSession && (
                <FloatingRangePickerBar
                  label={rangePickSession.label}
                  kind={rangePickSession.kind}
                  sheetName={
                    doc.workbook.sheets.find((s) => s.id === rangePickSession.pickedSheetId)?.name ??
                    activeSheet.name
                  }
                  pickedRange={rangePickSession.pickedRange}
                  onConfirm={confirmRangePick}
                  onCancel={cancelRangePick}
                />
              )}
              <SpreadsheetGrid
                sheet={activeSheet}
                evaluated={evaluated}
                workbook={doc.workbook}
                evalCache={chartEvalCache}
                isPickingRange={Boolean(rangePickSession)}
                spilledFrom={evalResult.spilledFrom}
                spillRanges={evalResult.spillRanges}
                spillErrors={evalResult.spillErrors}
                selection={selection}
                selectedCols={selectedCols}
                selectedRows={selectedRows}
                editingCell={editingCell}
                editValue={editValue}
                pendingCaret={pendingCaret}
                autoFilter={activeAutoFilter}
                hiddenRows={hiddenRows}
                onOpenFilterMenu={handleOpenFilterMenu}
                onOpenTableFormatMenu={handleOpenTableFormatMenu}
                onSelect={handleGridSelect}
                onSelectColumns={handleSelectColumns}
                onSelectRows={handleSelectRows}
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
                onResizeRow={handleResizeRow}
                onFillRange={handleFillRange}
                onMoveRange={handleMoveRange}
                onMovePivot={handleGridMovePivot}
                onRequestExpandRows={handleExpandRows}
                onRequestExpandCols={handleExpandCols}
                selectedChartId={selectedChartId}
                selectedChartRange={selectedChartRange}
                selectedPivotRange={selectedPivotRange}
                onSelectChart={handleSelectChart}
                onEditChart={handleEditChart}
                onDuplicateChart={handleDuplicateChart}
                onDeleteChart={handleDeleteChart}
                onCommitChartLayout={handleCommitChartLayout}
                onCellContextMenu={handleCellContextMenu}
                onColHeaderContextMenu={handleColHeaderContextMenu}
                onRowHeaderContextMenu={handleRowHeaderContextMenu}
                onCornerContextMenu={handleCornerContextMenu}
                onChartContextMenu={handleChartContextMenu}
                selectedTextBoxId={selectedTextBoxId}
                editingTextBoxId={editingTextBoxId}
                onSelectTextBox={handleSelectTextBox}
                onStartEditTextBox={handleStartEditTextBox}
                onStopEditTextBox={handleStopEditTextBox}
                onUpdateTextBox={handleUpdateTextBox}
                onCopyTextBox={handleCopyTextBox}
                onDuplicateTextBox={handleDuplicateTextBox}
                onDeleteTextBox={handleDeleteTextBox}
                onCommitTextBoxLayout={handleCommitTextBoxLayout}
                onTextBoxContextMenu={handleTextBoxContextMenu}
                onQuickAddTableColumn={handleQuickAddTableColumn}
                dropdowns={workbookDropdowns}
                onOpenCellDropdown={handleOpenCellDropdown}
                comments={activeSheet.comments}
                onCommentCellEnter={handleCommentCellEnter}
                onCommentCellLeave={handleCommentCellLeave}
                onEditLink={handleOpenLinkModal}
                onRemoveLink={handleRemoveLink}
                editSelectAllSeq={editSelectAllSeq}
                zoom={gridZoom}
              />
              {commentsPanelOpen && (
                <Suspense fallback={null}>
                  <CommentsPanel
                    workbook={doc.workbook}
                    activeSheetId={activeSheet.id}
                    activeCellLabel={cellKey(selection.start.row, selection.start.col)}
                    defaultAuthor={commentAuthor}
                    onChangeDefaultAuthor={handleChangeCommentAuthor}
                    onJumpToComment={handleJumpToComment}
                    onAddCommentAtActiveCell={() => handleOpenCommentForCell(selection.start)}
                    onToggleResolveComment={handleToggleResolveComment}
                    onClose={() => setCommentsPanelOpen(false)}
                  />
                </Suspense>
              )}
              {editorPivotLocation && (
                <Suspense fallback={null}>
                  <PivotEditorDrawer
                    pivot={editorPivotLocation.pivot}
                    ownerSheet={editorPivotLocation.sheet}
                    workbook={doc.workbook}
                    onUpdatePivot={handleUpdatePivot}
                    onOpenChangeSource={handleOpenChangePivotSource}
                    onOpenMove={handleOpenMovePivot}
                    onOpenCopy={handleOpenCopyPivot}
                    onGoToSource={handleGoToPivotSource}
                    onSelectBounds={handleSelectPivotBounds}
                    onChartPivot={handleChartPivot}
                    onExportCsv={handleExportPivotCsv}
                    onDeletePivot={handleDeletePivot}
                    onSaveTableMetric={handleSaveTableMetric}
                    onClose={() => setPivotEditorId(null)}
                  />
                </Suspense>
              )}
              </div>

              {/* Mobile Formula Quick-Key Strip (visible while editing on narrow screens) */}
              {editingCell && (
                <div className="md:hidden flex shrink-0 items-center gap-1 overflow-x-auto no-scrollbar border-t border-slate-200 bg-slate-50 px-2 pt-1.5 pb-[max(0.375rem,env(safe-area-inset-bottom))] md:pb-1.5">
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
                </>
              )}

              {/* Bottom Sheet Tabs & Selection Summary Bar */}
              <footer
                className={`${
                  editingCell ? 'hidden sm:flex' : 'flex'
                } h-auto min-h-[44px] sm:min-h-0 sm:h-9 shrink-0 items-center justify-between border-t border-slate-200 bg-slate-50 px-2 py-1 sm:py-0 pb-[max(0.25rem,env(safe-area-inset-bottom))] sm:pb-0 gap-2`}
              >
                <div
                  ref={sheetTabsBarRef}
                  className="flex items-center gap-1 overflow-x-auto no-scrollbar min-w-0"
                >
                  <button
                    type="button"
                    disabled={Boolean(rangePickSession)}
                    onClick={handleAddDashboard}
                    className={`inline-flex h-8 sm:h-6 shrink-0 items-center gap-1 rounded-md border border-[#0D6E52]/35 bg-[#ECFDF5] px-2 text-[11px] font-semibold text-[#065F46] transition-colors ${
                      rangePickSession
                        ? 'opacity-40 cursor-not-allowed'
                        : 'hover:bg-[#D1FAE5] hover:border-[#0D6E52]/60 cursor-pointer'
                    }`}
                    title="Add a new Dashboard tab for charts and pivot tables"
                    aria-label="Add new Dashboard tab"
                  >
                    <Plus className="h-3 w-3 shrink-0" />
                    <LayoutDashboard className="h-3.5 w-3.5 sm:h-3 sm:w-3 shrink-0" />
                    <span className="hidden sm:inline">Dashboard</span>
                  </button>
                  <button
                    type="button"
                    disabled={Boolean(rangePickSession)}
                    onClick={handleAddSheet}
                    className={`inline-flex h-8 sm:h-6 shrink-0 items-center gap-1 rounded-md border border-sky-300/80 bg-sky-50 px-2 text-[11px] font-semibold text-sky-800 dark:border-sky-700/60 dark:bg-sky-950/50 dark:text-sky-300 transition-colors ${
                      rangePickSession
                        ? 'opacity-40 cursor-not-allowed'
                        : 'hover:bg-sky-100 hover:border-sky-400 dark:hover:bg-sky-900/60 cursor-pointer'
                    }`}
                    title="Add sheet"
                    aria-label="Add sheet"
                  >
                    <Plus className="h-3 w-3 shrink-0" />
                    <span>Sheet</span>
                  </button>
                  <span aria-hidden="true" className="mx-1 h-4 w-px shrink-0 bg-slate-300" />

                  {doc.workbook.sheets.map((s) => {
                    const active = s.id === activeSheet.id;
                    const renaming = renamingSheetId === s.id;
                    const blockedByPick = Boolean(rangePickSession && s.dashboard);
                    const canReorder =
                      !renaming && !rangePickSession && doc.workbook.sheets.length > 1;
                    const isDraggingThis = draggingSheetId === s.id;
                    const isDropBefore =
                      sheetDropTarget?.sheetId === s.id && sheetDropTarget.side === 'before';
                    const isDropAfter =
                      sheetDropTarget?.sheetId === s.id && sheetDropTarget.side === 'after';
                    return (
                      <div
                        key={s.id}
                        data-sheet-tab={s.id}
                        draggable={canReorder}
                        onDragStart={(e) => {
                          if (!canReorder) return;
                          setDraggingSheetId(s.id);
                          setSheetDropTarget(null);
                          e.dataTransfer.effectAllowed = 'move';
                          e.dataTransfer.setData('text/plain', s.id);
                        }}
                        onDragOver={(e) => {
                          if (!draggingSheetId || draggingSheetId === s.id) return;
                          e.preventDefault();
                          e.dataTransfer.dropEffect = 'move';
                          const rect = e.currentTarget.getBoundingClientRect();
                          const side: 'before' | 'after' =
                            e.clientX < rect.left + rect.width / 2 ? 'before' : 'after';
                          setSheetDropTarget((prev) =>
                            prev && prev.sheetId === s.id && prev.side === side
                              ? prev
                              : { sheetId: s.id, side },
                          );
                        }}
                        onDrop={(e) => {
                          if (!draggingSheetId) return;
                          e.preventDefault();
                          const rect = e.currentTarget.getBoundingClientRect();
                          const side: 'before' | 'after' =
                            e.clientX < rect.left + rect.width / 2 ? 'before' : 'after';
                          handleReorderSheet(draggingSheetId, s.id, side);
                          setDraggingSheetId(null);
                          setSheetDropTarget(null);
                        }}
                        onDragEnd={() => {
                          setDraggingSheetId(null);
                          setSheetDropTarget(null);
                        }}
                        onTouchStart={(e) => {
                          if (!canReorder) return;
                          const touch = e.touches[0];
                          if (!touch) return;
                          if (sheetTouchDragRef.current?.timer) {
                            window.clearTimeout(sheetTouchDragRef.current.timer);
                          }
                          const timer = window.setTimeout(() => {
                            if (sheetTouchDragRef.current?.sheetId === s.id) {
                              sheetTouchDragRef.current.active = true;
                              setDraggingSheetId(s.id);
                            }
                          }, 220);
                          sheetTouchDragRef.current = {
                            sheetId: s.id,
                            startX: touch.clientX,
                            startY: touch.clientY,
                            active: false,
                            timer,
                            target: null,
                          };
                        }}
                        onContextMenu={(e) => {
                          if (rangePickSession) return;
                          e.preventDefault();
                          e.stopPropagation();
                          setContextMenu({
                            x: e.clientX,
                            y: e.clientY,
                            target: { kind: 'sheet-tab', sheetId: s.id },
                          });
                        }}
                        className={`group relative flex items-center gap-1 rounded-md px-2.5 h-8 sm:h-7 text-xs shrink-0 transition-colors select-none ${
                          active
                            ? rangePickSession
                              ? 'bg-white text-[#065F46] font-semibold shadow-[0_1px_2px_rgba(0,0,0,0.06)] border border-[#0D6E52] ring-1 ring-[#0D6E52]/30'
                              : 'bg-white text-[#065F46] font-semibold shadow-[0_1px_2px_rgba(0,0,0,0.06)] border border-slate-200'
                            : blockedByPick
                              ? 'text-slate-400 opacity-45'
                              : 'text-slate-600 hover:bg-slate-200/70'
                        } ${isDraggingThis ? 'opacity-45' : ''} ${
                          canReorder ? 'cursor-grab active:cursor-grabbing' : ''
                        }`}
                      >
                        {isDropBefore && (
                          <span
                            aria-hidden="true"
                            className="pointer-events-none absolute -left-[3px] top-1 bottom-1 z-20 w-[2px] rounded-full bg-[#0D6E52]"
                          />
                        )}
                        {isDropAfter && (
                          <span
                            aria-hidden="true"
                            className="pointer-events-none absolute -right-[3px] top-1 bottom-1 z-20 w-[2px] rounded-full bg-[#0D6E52]"
                          />
                        )}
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
                            disabled={blockedByPick}
                            onClick={() => {
                              if (blockedByPick) return;
                              if (editingCell) commitEdit('stay');
                              updateWorkbook((wb) => ({ ...wb, activeSheetId: s.id }), false);
                              setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
                            }}
                            onDoubleClick={() => {
                              if (rangePickSession) return;
                              setRenamingSheetId(s.id);
                              setSheetRenameDraft(s.name);
                            }}
                            className={`inline-flex items-center gap-1 whitespace-nowrap ${
                              blockedByPick ? 'cursor-not-allowed' : 'cursor-pointer'
                            }`}
                            title={
                              blockedByPick
                                ? 'Switch to a data worksheet while picking a range'
                                : rangePickSession
                                  ? `Switch to ${s.name} to pick cells`
                                  : s.dashboard
                                    ? 'Dashboard tab (double-click to rename)'
                                    : s.pivots?.length
                                      ? 'Contains pivot table (double-click to rename)'
                                      : 'Double-click to rename sheet'
                            }
                          >
                            {s.dashboard ? (
                              <LayoutDashboard className="h-3 w-3 shrink-0 opacity-85" />
                            ) : s.pivots?.length ? (
                              <TableProperties className="h-3 w-3 shrink-0 opacity-80" />
                            ) : null}
                            {s.name}
                            {isSheetTabProtected(doc.workbook, s.id) && (
                              <Lock
                                className="h-2.5 w-2.5 shrink-0 text-amber-600"
                                aria-label="Protected sheet"
                              />
                            )}
                          </button>
                        )}
                        {active && doc.workbook.sheets.length > 1 && !renaming && !rangePickSession && (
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
                {!activeSheet.dashboard && selectionStats && selectionStats.count > 1 && (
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
                {classifyFileKind(baseNameOf(splitFilePath)) === 'sql' ? (
                  <Suspense
                    fallback={
                      <div className="flex flex-1 items-center justify-center bg-slate-50 text-xs text-slate-400">
                        Loading SQL pane…
                      </div>
                    }
                  >
                    <SplitSqlPane
                      ref={splitPaneRef}
                      filePath={splitFilePath}
                      side="right"
                      backend={backend}
                      localRoot={localRoot}
                      renameSignal={splitRenameSignal}
                      deletedPathsRef={deletedPathsRef}
                      session={sqliteSession}
                      tables={sqliteTables}
                      workspaceDbFiles={workspaceDbFiles}
                      hasActiveWorkbook={Boolean(doc)}
                      hasActiveSheet={Boolean(activeSheet)}
                      darkMode={darkMode}
                      onSwapSides={handleSwapSplitSides}
                      onPromoteToMain={(p) => void handlePromoteSplitToMain(p)}
                      onClose={handleCloseSplit}
                      onOpenWorkspaceDb={(entry) => void handleSelectWorkspaceDbForIde(entry)}
                      onPickLocalDbFile={(file) => void handlePickLocalDbFileForIde(file)}
                      onDatabaseChanged={handlePersistSqliteChanges}
                      onInsertResult={(result, tabName, mode, query, options) => {
                        handleInsertSqlQueryResult(result, tabName, mode, query, {
                          createAsTable: options.createAsTable,
                          tableName: options.tableName,
                          sqlFilePath: options.sqlFilePath,
                          sqlFileName: options.sqlFileName,
                        });
                      }}
                      onNotify={showToast}
                    />
                  </Suspense>
                ) : (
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
                )}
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
        findReplaceSheets={findReplaceSheets}
        activeSheetId={activeSheet?.id ?? ''}
        activeSelectionRange={activeSelectionRange}
        onComputeFindMatches={handleComputeFindMatches}
        onJumpToFindMatch={handleJumpToFindMatch}
        onReplaceOne={handleReplaceOne}
        onReplaceAll={handleReplaceAll}
        onImportCsvChoice={(mode, fileName, content, delimiter) =>
          void handleImportCsvChoice(mode, fileName, content, delimiter)
        }
      />

      {/* Lazy-loaded Modals (code-split to keep initial bundle lean) */}
      <Suspense fallback={null}>
        {dataEntryOpen && (
          <DataEntryModal
            open={dataEntryOpen}
            hasWorkbook={Boolean(doc && activeSheet)}
            tableCount={workbookTableCount}
            customFormCount={doc?.workbook.customForms?.length ?? 0}
            activeTableName={activeTable?.name ?? null}
            sqliteConnectedName={sqliteSession?.fileName ?? null}
            sqliteTableCount={sqliteTables.length}
            workspaceDbCount={workspaceDbFiles.length}
            onClose={() => setDataEntryOpen(false)}
            onSelectTableForms={() => {
              const firstTableId =
                activeTable?.id ??
                activeSheet?.tables?.[0]?.id ??
                doc?.workbook.sheets.find((s) => (s.tables?.length ?? 0) > 0)?.tables?.[0]?.id ??
                null;
              setTableModalState({
                open: true,
                mode: workbookTableCount > 0 ? 'add-row' : 'create',
                tableId: firstTableId,
              });
            }}
            onSelectCustomForms={() =>
              setCustomFormModalState({
                open: true,
                formId: null,
                view: (doc?.workbook.customForms?.length ?? 0) > 0 ? 'list' : 'create',
              })
            }
            onSelectSqliteEditor={() => setSqliteOpen(true)}
          />
        )}
        {protectionModalState.open && doc && activeSheet && (
          <ProtectionModal
            open={protectionModalState.open}
            sheets={doc.workbook.sheets}
            activeSheetId={activeSheet.id}
            activeSelection={normalizeRange(selection)}
            protections={doc.workbook.protections ?? []}
            initialRequest={protectionModalState.initialRequest}
            onSaveProtections={handleSaveProtections}
            onToast={showToast}
            onClose={() => setProtectionModalState({ open: false, initialRequest: null })}
          />
        )}
        <UnlockProtectionModal
          rule={unlockPrompt?.rule ?? null}
          actionLabel={unlockPrompt?.actionLabel ?? 'edit'}
          sheets={doc?.workbook.sheets ?? []}
          onUnlocked={handleUnlockFromPrompt}
          onOpenManager={() => {
            setUnlockPrompt(null);
            handleOpenProtectionManager({ mode: 'list' });
          }}
          onClose={() => setUnlockPrompt(null)}
        />
        {customFormModalState.open && doc && (
          <CustomFormModal
            open={customFormModalState.open}
            workbook={doc.workbook}
            initialFormId={customFormModalState.formId}
            initialView={customFormModalState.view}
            onClose={() => setCustomFormModalState((prev) => ({ ...prev, open: false }))}
            onSaveForm={(form) => {
              updateWorkbook((wb) => {
                const existing = wb.customForms ?? [];
                const idx = existing.findIndex((f) => f.id === form.id);
                const next =
                  idx >= 0
                    ? existing.map((f, i) => (i === idx ? form : f))
                    : [...existing, form];
                return { ...wb, customForms: next };
              });
              showToast(`Saved custom form "${form.name}"`);
            }}
            onDeleteForm={(formId) => {
              const removedName = doc.workbook.customForms?.find((f) => f.id === formId)?.name;
              updateWorkbook((wb) => {
                const next = (wb.customForms ?? []).filter((f) => f.id !== formId);
                return { ...wb, ...(next.length > 0 ? { customForms: next } : { customForms: undefined }) };
              });
              showToast(removedName ? `Deleted custom form "${removedName}"` : 'Deleted custom form');
            }}
            onSubmitForm={(form, valuesByInputId, keepOpen) => {
              const payloads = buildCustomFormSubmissionPayloads(
                doc.workbook,
                form,
                valuesByInputId,
              );
              const insertedTables: string[] = [];
              const skippedTables: string[] = [];
              const payloadKeySet = new Set(payloads.map((p) => `${p.sheetId}::${p.tableId}`));

              for (const binding of form.tables) {
                const sh = doc.workbook.sheets.find((s) => s.id === binding.sheetId);
                const tbl = sh?.tables?.find((t) => t.id === binding.tableId);
                if (!sh || !tbl) {
                  skippedTables.push('Missing table');
                } else if (payloadKeySet.has(`${sh.id}::${tbl.id}`)) {
                  insertedTables.push(tbl.name);
                }
              }

              if (payloads.length > 0) {
                updateWorkbook((wb) => {
                  const bySheet = new Map<string, typeof payloads>();
                  for (const p of payloads) {
                    const list = bySheet.get(p.sheetId) ?? [];
                    list.push(p);
                    bySheet.set(p.sheetId, list);
                  }
                  return {
                    ...wb,
                    sheets: wb.sheets.map((s) => {
                      const sheetPayloads = bySheet.get(s.id);
                      if (!sheetPayloads || sheetPayloads.length === 0) return s;

                      let nextCells = { ...s.cells };
                      let nextRowCount = s.rowCount;
                      let nextAutoFilter = s.autoFilter;
                      let nextTables = [...(s.tables ?? [])];
                      const validDropdownIds = new Set((wb.dropdowns ?? []).map((d) => d.id));

                      for (const p of sheetPayloads) {
                        const liveTable = nextTables.find((t) => t.id === p.tableId);
                        if (!liveTable) continue;

                        const liveBounds = getTableDataBounds(liveTable);
                        const reuseRow =
                          liveBounds.hasDataRows &&
                          liveBounds.minRow === liveBounds.maxRow &&
                          Array.from(
                            { length: liveBounds.maxCol - liveBounds.minCol + 1 },
                            (_, i) => liveBounds.minCol + i,
                          ).every(
                            (col) => (nextCells[cellKey(liveBounds.minRow, col)]?.raw?.trim() ?? '') === '',
                          );

                        const insertAt = reuseRow
                          ? liveBounds.minRow
                          : liveTable.showTotalsRow
                            ? liveTable.range.maxRow
                            : liveBounds.maxRow + 1;

                        if (!reuseRow && liveTable.showTotalsRow) {
                          const shifted: Record<string, CellData> = {};
                          for (const [k, v] of Object.entries(nextCells)) {
                            const ref = parseCellRef(k);
                            if (!ref) continue;
                            if (
                              ref.row >= insertAt &&
                              ref.col >= liveTable.range.minCol &&
                              ref.col <= liveTable.range.maxCol
                            ) {
                              shifted[cellKey(ref.row + 1, ref.col)] = v;
                            } else {
                              shifted[k] = v;
                            }
                          }
                          nextCells = shifted;
                        }

                        for (let col = liveTable.range.minCol; col <= liveTable.range.maxCol; col++) {
                          const rawVal = p.values[col];
                          if (rawVal !== undefined && rawVal !== '') {
                            const k = cellKey(insertAt, col);
                            nextCells[k] = { ...(nextCells[k] ?? {}), raw: rawVal };
                          }
                        }

                        fillCalculatedFieldsForRows(
                          liveTable,
                          insertAt,
                          insertAt,
                          nextCells,
                          shiftFormula,
                          false,
                        );
                        applyColumnFormatsForRows(liveTable, insertAt, insertAt, nextCells, {
                          force: false,
                        });
                        if (validDropdownIds.size > 0 && liveTable.columnDropdowns) {
                          applyColumnDropdownsForRows(liveTable, insertAt, insertAt, nextCells, {
                            force: false,
                            validDropdownIds,
                          });
                        }

                        const nextMaxRow = reuseRow
                          ? liveTable.range.maxRow
                          : liveTable.range.maxRow + 1;
                        nextRowCount = Math.max(nextRowCount, nextMaxRow + 1);

                        const autoFilterMatches =
                          !reuseRow &&
                          nextAutoFilter &&
                          nextAutoFilter.range.minRow === liveTable.range.minRow &&
                          nextAutoFilter.range.maxRow === liveTable.range.maxRow &&
                          nextAutoFilter.range.minCol === liveTable.range.minCol &&
                          nextAutoFilter.range.maxCol === liveTable.range.maxCol;
                        if (autoFilterMatches && nextAutoFilter) {
                          nextAutoFilter = {
                            ...nextAutoFilter,
                            range: { ...nextAutoFilter.range, maxRow: nextMaxRow },
                          };
                        }

                        nextTables = nextTables.map((t) =>
                          t.id === p.tableId
                            ? { ...t, range: { ...t.range, maxRow: nextMaxRow } }
                            : t,
                        );
                      }

                      return {
                        ...s,
                        rowCount: nextRowCount,
                        cells: nextCells,
                        ...(nextAutoFilter ? { autoFilter: nextAutoFilter } : {}),
                        tables: nextTables,
                      };
                    }),
                  };
                });
              }

              if (!keepOpen && insertedTables.length > 0) {
                showToast(
                  `Added row to ${insertedTables.join(', ')}${
                    skippedTables.length > 0 ? ` (${skippedTables.length} missing table skipped)` : ''
                  }`,
                );
              }
              return { insertedTables, skippedTables };
            }}
          />
        )}
        {pendingSqlNewColumns && (
          <SqlNewColumnsModal
            open={Boolean(pendingSqlNewColumns)}
            tableName={pendingSqlNewColumns.tableName}
            sourceFileName={pendingSqlNewColumns.sourceFileName}
            matchedCount={pendingSqlNewColumns.matchedCount}
            preservedManualCount={pendingSqlNewColumns.preservedManualCount}
            newColumns={pendingSqlNewColumns.newColumns}
            overlappingTableName={pendingSqlNewColumns.overlappingTableName}
            onCancel={() => setPendingSqlNewColumns(null)}
            onSkipAndRefresh={() => {
              const pending = pendingSqlNewColumns;
              setPendingSqlNewColumns(null);
              commitSqlTableRefresh(
                pending.sheetId,
                pending.tableId,
                pending.result,
                pending.nextSource,
                [],
              );
            }}
            onAddAndRefresh={(selectedQIndices) => {
              const pending = pendingSqlNewColumns;
              setPendingSqlNewColumns(null);
              commitSqlTableRefresh(
                pending.sheetId,
                pending.tableId,
                pending.result,
                pending.nextSource,
                selectedQIndices,
              );
            }}
          />
        )}
        {sqlInspectorState && (
          <SqlQueryInspectorModal
            open={Boolean(sqlInspectorState)}
            targetLabel={sqlInspectorState.targetLabel}
            source={sqlInspectorState.source}
            refreshing={sqlRefreshing}
            onClose={() => setSqlInspectorState(null)}
            onRefresh={() =>
              void handleRefreshSqlSheet(sqlInspectorState.tableId ?? undefined)
            }
            onEditInSqlEditor={() => handleEditSavedSqlQuery(sqlInspectorState)}
            onChooseSqlFile={() =>
              setSqlFileModalState({
                open: true,
                mode: 'link',
                sheetId: sqlInspectorState.sheetId,
                tableId: sqlInspectorState.tableId,
                targetLabel: sqlInspectorState.targetLabel,
                initialSqlFilePath: sqlInspectorState.source.sqlFilePath ?? null,
                initialDbSourcePath: sqlInspectorState.source.sourcePath ?? null,
                initialDbFileName: sqlInspectorState.source.fileName,
              })
            }
            onUnlink={() =>
              handleUnlinkSqlQuery(sqlInspectorState.sheetId, sqlInspectorState.tableId)
            }
          />
        )}
        {sqlFileModalState?.open && (
          <SqlFileLinkModal
            open={sqlFileModalState.open}
            mode={sqlFileModalState.mode}
            targetLabel={sqlFileModalState.targetLabel}
            initialSqlFilePath={sqlFileModalState.initialSqlFilePath ?? null}
            initialDbSourcePath={sqlFileModalState.initialDbSourcePath ?? null}
            initialDbFileName={sqlFileModalState.initialDbFileName ?? null}
            workspaceSqlFiles={workspaceSqlFiles}
            workspaceDbFiles={workspaceDbFiles}
            session={sqliteSession}
            backend={backend}
            localRoot={localRoot}
            hasActiveSheet={Boolean(activeSheet)}
            darkMode={darkMode}
            onClose={() => setSqlFileModalState(null)}
            onInsertResult={(result, tabName, mode, query, options) =>
              handleInsertSqlQueryResult(result, tabName, mode, query, options)
            }
            onLinkSqlFile={(params) => void handleLinkSqlFileToTarget(params)}
            onOpenSqlInIde={(entryPath) => void openFile(entryPath)}
          />
        )}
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
            editingLink={editingSqlTarget}
            onCancelEditLink={() => setEditingSqlTarget(null)}
            onSaveLinkedQuery={handleSaveLinkedSqlQuery}
            onClose={() => {
              setEditingSqlTarget(null);
              setSqliteOpen(false);
            }}
            onPickLocalDbFile={(file) => void handlePickLocalDbFile(file)}
            onOpenWorkspaceDb={(entry) => void openFile(entry.path)}
            onCreateNewDb={handleCreateSqliteDb}
            onDownloadDb={handleDownloadSqliteDb}
            onDownloadSqlDump={handleDownloadSqliteSqlDump}
            onDatabaseChanged={handlePersistSqliteChanges}
            onDisconnect={handleDisconnectSqlite}
            onSendFromSheet={() => {
              const selNorm = normalizeRange(selection);
              setSqliteOpen(false);
              setSendToSqliteState({
                open: true,
                sourceKind: activeTable ? 'table' : 'range',
                tableId: activeTable?.id ?? null,
                range: selNorm,
              });
            }}
            onInsertResult={(result, tabName, mode, query, options) =>
              handleInsertSqlQueryResult(result, tabName, mode, query, options)
            }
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

        {functionDocsState.open && (
          <FunctionDocsModal
            open={functionDocsState.open}
            initialTab={functionDocsState.tab}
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
            workbook={doc?.workbook}
            evalCache={chartEvalCache}
            defaultRange={(() => {
              const selNorm = normalizeRange(selection);
              if (selNorm.maxRow > selNorm.minRow || selNorm.maxCol > selNorm.minCol) {
                return selNorm;
              }
              return findCurrentRegion(activeSheet, evaluated, selNorm.minRow, selNorm.minCol);
            })()}
            initialChartId={editingChartId}
            restoredDraft={pendingSheetChartDraft}
            onStartRangePick={(initialSheetId, initialRange, snapshot) => {
              const pickLabel =
                snapshot.chartPickField?.kind === 'x-axis'
                  ? 'Pick X-axis label range'
                  : snapshot.chartPickField?.kind === 'series'
                    ? 'Pick series values range'
                    : 'Pick chart data range';
              setChartsOpen(false);
              setPendingSheetChartDraft(null);
              startRangePick({
                target: 'sheet-chart',
                kind: 'range',
                label: pickLabel,
                initialSheetId,
                initialRange,
                snapshot: { target: 'sheet-chart', data: snapshot },
              });
            }}
            onSaveChart={handleSaveChart}
            onDeleteChart={handleDeleteChart}
            onSaveTableMetric={handleSaveTableMetric}
            onClose={() => {
              setChartsOpen(false);
              setEditingChartId(null);
              setPendingSheetChartDraft(null);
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
            onApplyCalculatedFormula={handleApplyCalculatedFieldFormula}
            onConvertToRange={handleConvertTableToRange}
            onJumpToTable={handleJumpToTable}
            onCopyText={handleCopyTableText}
            onSetTableColumnDropdown={handleSetTableColumnDropdown}
            onCreateTableColumnDropdown={handleCreateTableColumnDropdown}
            customFormCount={doc.workbook.customForms?.length ?? 0}
            onOpenCustomForms={() =>
              setCustomFormModalState({
                open: true,
                formId: null,
                view: (doc.workbook.customForms?.length ?? 0) > 0 ? 'list' : 'create',
              })
            }
            onSendToSqlite={(tableId) =>
              setSendToSqliteState({
                open: true,
                sourceKind: 'table',
                tableId,
                range: null,
              })
            }
          />
        )}
        {sendToSqliteState.open && activeSheet && doc && (
          <SendToSqliteModal
            open={sendToSqliteState.open}
            workbook={doc.workbook}
            activeSheet={activeSheet}
            selection={normalizeRange(selection)}
            initialSourceKind={sendToSqliteState.sourceKind}
            initialTableId={sendToSqliteState.tableId ?? null}
            initialRange={sendToSqliteState.range ?? null}
            initialTableSelectionOnly={sendToSqliteState.tableSelectionOnly ?? false}
            activeSqliteSession={sqliteSession}
            workspaceDbFiles={workspaceDbFiles}
            backend={backend}
            localRoot={localRoot}
            workspaceLabel={backend === 'local' && localRoot ? localRoot.name : 'Browser Workspace'}
            onClose={() => setSendToSqliteState((prev) => ({ ...prev, open: false }))}
            onDbUpdated={async ({ sourcePath, fileName, tableName, mode, insertedCount, openInExplorer }) => {
              if (sqliteSessionRef.current && sourcePath && sqliteSessionRef.current.sourcePath === sourcePath) {
                setSqliteTables(sqliteSessionRef.current.listTables());
                setSqliteDirty(false);
              } else if (sqliteSessionRef.current && !sourcePath) {
                setSqliteTables(sqliteSessionRef.current.listTables());
                setSqliteDirty(true);
              }
              await refreshTree();
              if (!openInExplorer) {
                showToast(
                  mode === 'create-table'
                    ? `Created “${tableName}” (${insertedCount.toLocaleString()} ${insertedCount === 1 ? 'row' : 'rows'}) in ${fileName}`
                    : `Inserted ${insertedCount.toLocaleString()} ${insertedCount === 1 ? 'row' : 'rows'} into “${tableName}”`,
                );
              } else if (sourcePath) {
                if (sqliteSessionRef.current?.sourcePath === sourcePath) {
                  setSqliteTables(sqliteSessionRef.current.listTables());
                  setSqliteOpen(true);
                } else {
                  await openFile(sourcePath);
                }
              } else if (sqliteSessionRef.current) {
                setSqliteOpen(true);
              }
            }}
          />
        )}
        {pivotModalState.open && activeSheet && doc && (
          <PivotTableModal
            open={pivotModalState.open}
            mode={pivotModalState.mode}
            workbook={doc.workbook}
            activeSheet={activeSheet}
            defaultRange={
              pivotModalState.mode === 'create'
                ? (() => {
                    const selNorm = normalizeRange(selection);
                    if (selNorm.maxRow > selNorm.minRow || selNorm.maxCol > selNorm.minCol) {
                      return selNorm;
                    }
                    return findCurrentRegion(activeSheet, evaluated, selNorm.minRow, selNorm.minCol);
                  })()
                : null
            }
            defaultSelection={pivotModalState.mode === 'create' ? normalizeRange(selection) : null}
            defaultTableId={pivotModalState.defaultTableId}
            editingPivot={pivotModalState.editingPivot}
            editingPivotSheetId={pivotModalState.editingPivotSheetId}
            restoredDraft={pendingPivotDraft}
            onStartRangePick={(target, kind, label, initialSheetId, initialRange, snapshot) => {
              setPivotModalState((prev) => ({ ...prev, open: false }));
              setPendingPivotDraft(null);
              startRangePick({
                target,
                kind,
                label,
                initialSheetId,
                initialRange,
                snapshot: { target, data: snapshot },
              });
            }}
            onClose={() => {
              setPivotModalState((prev) => ({ ...prev, open: false }));
              setPendingPivotDraft(null);
            }}
            onCreatePivot={handleCreatePivot}
            onChangeSource={handleChangePivotSource}
            onMovePivot={handleMovePivot}
            onCopyPivot={handleCopyPivot}
          />
        )}
      </Suspense>

      <Suspense fallback={null}>
        {dropdownFromRangeState.open && (
          <DropdownFromRangeModal
            open={dropdownFromRangeState.open}
            initialMode={dropdownFromRangeState.mode}
            initialTargetDropdownId={dropdownFromRangeState.targetDropdownId}
            dropdowns={workbookDropdowns}
            ranges={dropdownFromRangeState.ranges}
            extraction={dropdownFromRangeState.extraction}
            onConfirm={handleCommitDropdownFromRange}
            onClose={() => setDropdownFromRangeState((prev) => ({ ...prev, open: false }))}
          />
        )}

        {nameManagerOpen && doc && (
          <NameManagerModal
          open={nameManagerOpen}
          workbook={doc.workbook}
          activeSheetId={doc.workbook.activeSheetId}
          selectionRange={normalizeRange(selection)}
          evalCache={chartEvalCache}
          initialCreateSeed={nameManagerCreateSeed}
          restoredDraft={pendingNameManagerDraft}
          onStartRangePick={(snapshot, initialRange) => {
            setNameManagerOpen(false);
            setPendingNameManagerDraft(null);
            setNameManagerCreateSeed(null);
            startRangePick({
              target: 'named-range',
              kind: 'range',
              label: `Pick cells for named range${snapshot.name.trim() ? ` “${snapshot.name.trim()}”` : ''}`,
              initialSheetId: snapshot.sheetId || doc.workbook.activeSheetId,
              initialRange,
              snapshot: { target: 'named-range', data: snapshot },
            });
          }}
          onCreate={handleCreateNamedRange}
          onUpdate={handleUpdateNamedRange}
          onDelete={handleDeleteNamedRange}
          onJumpToRange={handleJumpToNamedRange}
          onCreateFunction={handleCreateNamedFunction}
          onUpdateFunction={handleUpdateNamedFunction}
          onDeleteFunction={handleDeleteNamedFunction}
          onClose={() => {
            setNameManagerOpen(false);
            setPendingNameManagerDraft(null);
            setNameManagerCreateSeed(null);
          }}
        />
      )}

      {linkModalState.open &&
        activeSheet &&
        !activeSheet.dashboard &&
        linkModalState.addr &&
        (!linkModalState.sheetId || linkModalState.sheetId === activeSheet.id) && (() => {
        const linkAddr = linkModalState.addr;
        const linkKey = cellKey(linkAddr.row, linkAddr.col);
        const linkCell = activeSheet.cells[linkKey];
        const linkDisplay = linkCell ? formatDisplayValue(evaluated[linkKey], linkCell.style) : '';
        const resolved = resolveCellLink(
          linkCell,
          linkDisplay,
          activeSheet,
          evaluated,
          doc?.workbook,
          chartEvalCache,
        );
        const isFormulaLink = Boolean(
          linkCell?.raw && /^\s*=\s*HYPERLINK\s*\(/i.test(linkCell.raw),
        );
        const initialText = isFormulaLink ? linkDisplay : linkCell?.raw ?? '';
        return (
          <LinkModal
            open={linkModalState.open}
            cellAddress={linkKey}
            initialText={initialText}
            initialUrl={resolved?.url ?? ''}
            hasExistingLink={Boolean(resolved && resolved.source !== 'auto')}
            isFormulaLink={isFormulaLink}
            onClose={() => setLinkModalState({ open: false, addr: null, sheetId: null })}
            onSave={handleSaveLink}
            onRemove={() => handleRemoveLink(linkAddr)}
          />
        );
      })()}

      {conditionalFormatOpen && activeSheet && !activeSheet.dashboard && (
        <ConditionalFormatModal
          open={conditionalFormatOpen}
          sheet={activeSheet}
          workbook={doc?.workbook}
          selectionRange={normalizeRange(selection)}
          restoreDraft={pendingConditionalDraft}
          onClearRestoreDraft={handleClearPendingConditionalDraft}
          onUpdateRules={handleUpdateConditionalFormats}
          onClose={() => {
            setConditionalFormatOpen(false);
            setPendingConditionalDraft(null);
          }}
          onStartPickRange={(snapshot) => {
            setConditionalFormatOpen(false);
            setPendingConditionalDraft(null);
            startRangePick({
              target: 'conditional-format-range',
              kind: 'range',
              label: 'Select range for conditional formatting',
              initialSheetId: activeSheet.id,
              initialRange: snapshot.rule.range,
              snapshot: { target: 'conditional-format-range', data: snapshot },
            });
          }}
          onStartPickRefCell={(snapshot) => {
            setConditionalFormatOpen(false);
            setPendingConditionalDraft(null);
            const namedRef = snapshot.rule.refNamedRange
              ? findNamedRangeByName(snapshot.rule.refNamedRange, doc?.workbook)
              : null;
            const initialSheetId =
              namedRef?.sheetId ?? snapshot.rule.refSheetId ?? activeSheet.id;
            const refAddr = namedRef
              ? {
                  row: Math.min(namedRef.range.minRow, namedRef.range.maxRow),
                  col: Math.min(namedRef.range.minCol, namedRef.range.maxCol),
                }
              : snapshot.rule.refCell ?? {
                  row: snapshot.rule.range.minRow,
                  col: Math.min(activeSheet.colCount - 1, snapshot.rule.range.maxCol + 1),
                };
            startRangePick({
              target: 'conditional-format-ref',
              kind: 'cell',
              label: 'Pick comparison cell (carries down with range)',
              initialSheetId,
              initialRange: {
                minRow: refAddr.row,
                maxRow: refAddr.row,
                minCol: refAddr.col,
                maxCol: refAddr.col,
              },
              snapshot: { target: 'conditional-format-ref', data: snapshot },
            });
          }}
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

      {/* Structured Table Column Format Popover */}
      {openTableFormatMenu && activeSheet && (() => {
        const fmtTable = activeSheet.tables?.find((t) => t.id === openTableFormatMenu.tableId);
        if (!fmtTable || !fmtTable.hasHeaders) return null;
        if (
          openTableFormatMenu.col < fmtTable.range.minCol ||
          openTableFormatMenu.col > fmtTable.range.maxCol
        ) {
          return null;
        }
        const headerVal =
          activeSheet.cells[cellKey(fmtTable.range.minRow, openTableFormatMenu.col)]?.raw ?? '';
        const headerText = headerVal.trim() || colIndexToLetter(openTableFormatMenu.col);
        const currentFormat = getTableColumnFormat(fmtTable, openTableFormatMenu.col) ?? 'auto';
        const currentDropdownId = getTableColumnDropdown(fmtTable, openTableFormatMenu.col);
        return (
          <TableColumnFormatPopover
            key={`${fmtTable.id}:${openTableFormatMenu.col}`}
            tableName={fmtTable.name}
            headerText={headerText}
            currentFormat={currentFormat}
            anchorRect={openTableFormatMenu.rect}
            onSelect={(fmt) =>
              handleSetTableColumnFormat(fmtTable.id, openTableFormatMenu.col, fmt)
            }
            dropdowns={workbookDropdowns}
            currentDropdownId={currentDropdownId}
            onSelectDropdownField={(ddId) =>
              handleSetTableColumnDropdown(
                activeSheet.id,
                fmtTable.id,
                openTableFormatMenu.col,
                ddId,
              )
            }
            onCreateDropdownForField={() =>
              handleCreateDropdownForTableField(fmtTable.id, openTableFormatMenu.col)
            }
            isCalculatedField={isTableColumnCalculated(fmtTable, openTableFormatMenu.col)}
            onToggleCalculatedField={(enable) =>
              handleToggleTableHeaderCalculatedField(
                fmtTable.id,
                openTableFormatMenu.col,
                enable,
              )
            }
            onClose={() => setOpenTableFormatMenu(null)}
          />
        );
      })()}

      {/* Cell Dropdown Picker Popover */}
      {cellDropdownPopover && activeSheet && (() => {
        const dd = findDropdownById(workbookDropdowns, cellDropdownPopover.dropdownId);
        if (!dd) return null;
        const curRaw =
          activeSheet.cells[cellKey(cellDropdownPopover.row, cellDropdownPopover.col)]?.raw ?? '';
        return (
          <CellDropdownPopover
            key={`${cellDropdownPopover.row},${cellDropdownPopover.col}:${dd.id}`}
            dropdown={dd}
            currentValue={curRaw}
            anchorRect={cellDropdownPopover.rect}
            onSelect={(val) =>
              handlePickDropdownValue(cellDropdownPopover.row, cellDropdownPopover.col, val)
            }
            onEditCustom={() => {
              const addr = { row: cellDropdownPopover.row, col: cellDropdownPopover.col };
              setCellDropdownPopover(null);
              startEdit(addr);
            }}
            onManageDropdown={(ddId) => {
              setCellDropdownPopover(null);
              const btnRect = document
                .querySelector('[data-dropdown-manager-btn="true"]')
                ?.getBoundingClientRect();
              setDropdownAnchorRect(btnRect ?? null);
              setActiveDropdownId(ddId);
              setDropdownManagerOpen(true);
            }}
            onClose={() => setCellDropdownPopover(null)}
          />
        );
      })()}

      {/* Cell Comment Hover Preview */}
      {hoverCommentTarget && !activeCommentTarget && doc && (() => {
        const hoverSheet = doc.workbook.sheets.find((s) => s.id === hoverCommentTarget.sheetId);
        const key = cellKey(hoverCommentTarget.row, hoverCommentTarget.col);
        const thread = hoverSheet?.comments?.[key];
        if (!hoverSheet || !thread || thread.messages.length === 0) return null;
        return (
          <CommentHoverCard
            cellLabel={key}
            thread={thread}
            anchorRect={hoverCommentTarget.rect}
            onPointerEnter={handleCommentCardEnter}
            onPointerLeave={handleCommentCellLeave}
            onOpenThread={() =>
              handleOpenCommentForCell(
                { row: hoverCommentTarget.row, col: hoverCommentTarget.col },
                hoverCommentTarget.rect,
                hoverCommentTarget.sheetId,
              )
            }
            onToggleResolve={() =>
              handleToggleResolveComment(
                hoverCommentTarget.sheetId,
                hoverCommentTarget.row,
                hoverCommentTarget.col,
              )
            }
          />
        );
      })()}

      {/* Interactive Cell Comment Thread Popover */}
      {activeCommentTarget && doc && (() => {
        const commentSheet = doc.workbook.sheets.find((s) => s.id === activeCommentTarget.sheetId);
        if (!commentSheet) return null;
        const key = cellKey(activeCommentTarget.row, activeCommentTarget.col);
        const thread = commentSheet.comments?.[key] ?? null;
        return (
          <CellCommentPopover
            cellLabel={key}
            sheetName={commentSheet.name}
            thread={thread}
            anchorRect={activeCommentTarget.rect}
            defaultAuthor={commentAuthor}
            onChangeDefaultAuthor={handleChangeCommentAuthor}
            onPost={(text, author) =>
              handlePostComment(
                activeCommentTarget.sheetId,
                activeCommentTarget.row,
                activeCommentTarget.col,
                text,
                author,
              )
            }
            onEditMessage={(messageId, text) =>
              handleEditCommentMessage(
                activeCommentTarget.sheetId,
                activeCommentTarget.row,
                activeCommentTarget.col,
                messageId,
                text,
              )
            }
            onDeleteMessage={(messageId) =>
              handleDeleteCommentMessage(
                activeCommentTarget.sheetId,
                activeCommentTarget.row,
                activeCommentTarget.col,
                messageId,
              )
            }
            onToggleResolve={() =>
              handleToggleResolveComment(
                activeCommentTarget.sheetId,
                activeCommentTarget.row,
                activeCommentTarget.col,
              )
            }
            onDeleteThread={() =>
              handleDeleteCommentThread(
                activeCommentTarget.sheetId,
                activeCommentTarget.row,
                activeCommentTarget.col,
              )
            }
            onClose={() => setActiveCommentTarget(null)}
          />
        );
      })()}

      {/* Context Menu (Cells, Rows, Columns, Corner, Sheet Tabs, Charts) */}
      {contextMenu && activeSheet && doc && (() => {
        const t = contextMenu.target;
        const normSel = normalizeRange(selection);
        const isMac =
          typeof navigator !== 'undefined' && /Mac|iPhone|iPad/i.test(navigator.platform);
        const modKey = isMac ? '⌘' : 'Ctrl+';
        const items: ContextMenuItem[] = [];

        if (t.kind === 'cell') {
          const clickedTable = findTableAt(activeSheet.tables, t.row, t.col);
          const cellObj = activeSheet.cells[cellKey(t.row, t.col)];
          const isSingle =
            selectedCols.length === 0 &&
            selectedRows.length === 0 &&
            normSel.minRow === normSel.maxRow &&
            normSel.minCol === normSel.maxCol;
          const isFormula = Boolean(cellObj?.raw?.startsWith('='));
          const temporal = isTemporalFormat(cellObj?.style?.numFormat)
            ? cellObj?.style?.numFormat
            : undefined;
          const targetColLabel = colIndexToLetter(t.col);

          if (clickedTable) {
            items.push({ type: 'header', id: 'tbl-hdr', label: `Table: ${clickedTable.name}` });
          }

          items.push(
            {
              id: 'cut',
              label: 'Cut',
              icon: <Scissors className="h-3.5 w-3.5" />,
              shortcut: `${modKey}X`,
              onSelect: () => void copySelectionToClipboard(true),
            },
            {
              id: 'copy',
              label: 'Copy',
              icon: <Copy className="h-3.5 w-3.5" />,
              shortcut: `${modKey}C`,
              onSelect: () => void copySelectionToClipboard(false),
            },
            {
              id: 'paste',
              label: 'Paste',
              icon: <ClipboardPaste className="h-3.5 w-3.5" />,
              shortcut: `${modKey}V`,
              onSelect: () => {
                if (textBoxClipboardRef.current) {
                  handlePasteTextBox();
                  return;
                }
                void pasteFromClipboard();
              },
            },
            ...(textBoxClipboard
              ? [
                  {
                    id: 'paste-textbox',
                    label: `Paste text box "${textBoxClipboard.item.textBox.title.trim() || 'Text Box'}"`,
                    icon: <ClipboardPaste className="h-3.5 w-3.5" />,
                    onSelect: () => handlePasteTextBox(),
                  },
                ]
              : []),
          );

          if (isSingle) {
            items.push({
              id: 'edit-cell',
              label:
                temporal && !isFormula
                  ? temporal === 'date'
                    ? 'Pick date…'
                    : temporal === 'time'
                      ? 'Pick time…'
                      : temporal === 'timestamp'
                        ? 'Pick timestamp…'
                        : 'Pick date & time…'
                  : 'Edit cell',
              icon:
                temporal && !isFormula ? (
                  <Calendar className="h-3.5 w-3.5" />
                ) : (
                  <Pencil className="h-3.5 w-3.5" />
                ),
              onSelect: () => startEdit({ row: t.row, col: t.col }),
            });
          }

          // Dropdown insert / remove submenu (works for single cell AND multi-cell selections)
          const dropdownSubItems: ContextMenuItem[] = workbookDropdowns.map((dd) => {
            const firstPreset = getDropdownColorPreset(dd.options[0]?.color);
            return {
              id: `apply-dd-${dd.id}`,
              label: dd.name,
              icon: (
                <span
                  className="h-2.5 w-2.5 rounded-full border border-black/10"
                  style={{ backgroundColor: firstPreset.dot }}
                />
              ),
              shortcut: `${dd.options.length}`,
              onSelect: () => handleApplyDropdownToSelection(dd.id),
            };
          });
          if (dropdownSubItems.length > 0) {
            dropdownSubItems.push({ type: 'separator', id: 'sep-dd-actions' });
          }
          dropdownSubItems.push(
            {
              id: 'create-dd',
              label: 'New dropdown…',
              icon: <Plus className="h-3.5 w-3.5" />,
              onSelect: () => handleCreateDropdown(true),
            },
            {
              id: 'create-dd-from-range',
              label: 'Create dropdown from selection…',
              icon: <ListPlus className="h-3.5 w-3.5" />,
              onSelect: () => handleOpenDropdownFromRange('create', null),
            },
            ...(workbookDropdowns.length > 0
              ? [
                  {
                    id: 'add-dd-from-range',
                    label: 'Add distinct values to dropdown…',
                    icon: <ListPlus className="h-3.5 w-3.5" />,
                    onSelect: () => handleOpenDropdownFromRange('add', workbookDropdowns[0].id),
                  } satisfies ContextMenuItem,
                ]
              : []),
            {
              id: 'manage-dd',
              label: 'Manage dropdowns…',
              icon: <ChevronDownSquare className="h-3.5 w-3.5" />,
              onSelect: () => {
                const btnRect = document
                  .querySelector('[data-dropdown-manager-btn="true"]')
                  ?.getBoundingClientRect();
                setDropdownAnchorRect(btnRect ?? null);
                setActiveDropdownId(null);
                setDropdownManagerOpen(true);
              },
            },
          );
          items.push({
            type: 'submenu',
            id: 'insert-dropdown',
            label:
              selectionDropdownStats.count > 1
                ? `Insert dropdown (${selectionDropdownStats.count})`
                : 'Insert dropdown',
            icon: <ChevronDownSquare className="h-3.5 w-3.5" />,
            children: dropdownSubItems,
          });
          if (selectionDropdownStats.hasDropdown) {
            items.push({
              id: 'remove-dropdown',
              label:
                selectionDropdownStats.count > 1
                  ? 'Remove dropdowns'
                  : 'Remove dropdown',
              icon: <X className="h-3.5 w-3.5" />,
              onSelect: handleRemoveDropdownFromSelection,
            });
          }
          {
            const ctxKey = cellKey(t.row, t.col);
            const ctxCell = activeSheet.cells[ctxKey];
            const ctxDisplay = ctxCell ? formatDisplayValue(evaluated[ctxKey], ctxCell.style) : '';
            const ctxLink = resolveCellLink(
              ctxCell,
              ctxDisplay,
              activeSheet,
              evaluated,
              doc?.workbook,
              chartEvalCache,
            );
            items.push({
              id: 'edit-cell-link',
              label: ctxLink ? 'Edit link…' : 'Insert link…',
              shortcut: `${modKey}K`,
              icon: <Link2 className="h-3.5 w-3.5" />,
              onSelect: () => handleOpenLinkModal({ row: t.row, col: t.col }),
            });
            if (ctxLink) {
              items.push({
                id: 'copy-cell-link',
                label: 'Copy link',
                icon: <Copy className="h-3.5 w-3.5" />,
                onSelect: () => {
                  void navigator.clipboard?.writeText(ctxLink.url).catch(() => {});
                  showToast('Copied link to clipboard');
                },
              });
              if (ctxLink.source !== 'auto') {
                items.push({
                  id: 'remove-cell-link',
                  label: 'Remove link',
                  icon: <Unlink2 className="h-3.5 w-3.5" />,
                  onSelect: () => handleRemoveLink({ row: t.row, col: t.col }),
                });
              }
            }
          }
          items.push({
            id: 'define-named-range',
            label: 'Define named range…',
            icon: <Tag className="h-3.5 w-3.5" />,
            onSelect: () => handleOpenDefineNamedRange(normalizeRange(selection)),
          });
          {
            const selRange = normalizeRange(selection);
            const cellProt = findActiveCellProtection(doc.workbook, activeSheet.id, t.row, t.col);
            const exactRangeProt = findExactRangeProtection(doc.workbook, activeSheet.id, selRange);
            items.push({
              id: 'protect-range',
              label: exactRangeProt
                ? 'Manage range protection…'
                : cellProt
                  ? 'Manage protection…'
                  : 'Protect range…',
              icon: cellProt ? <Lock className="h-3.5 w-3.5" /> : <Shield className="h-3.5 w-3.5" />,
              onSelect: () =>
                handleOpenProtectionManager(
                  exactRangeProt || cellProt
                    ? { mode: 'list' }
                    : { mode: 'create', scope: 'range', sheetId: activeSheet.id, range: selRange },
                ),
            });
          }

          const inSelRows = t.row >= normSel.minRow && t.row <= normSel.maxRow;
          const inSelCols = t.col >= normSel.minCol && t.col <= normSel.maxCol;
          const isFullColSel = normSel.minRow === 0 && normSel.maxRow === activeSheet.rowCount - 1;
          const isFullRowSel = normSel.minCol === 0 && normSel.maxCol === activeSheet.colCount - 1;
          const cellRowInsertCount =
            selectedRows.length > 0
              ? selectedRows.length
              : inSelRows && !isFullColSel
                ? normSel.maxRow - normSel.minRow + 1
                : 1;
          const cellColInsertCount =
            selectedCols.length > 0
              ? selectedCols.length
              : inSelCols && !isFullRowSel
                ? normSel.maxCol - normSel.minCol + 1
                : 1;
          const cellInsertRowAt =
            selectedRows.length > 0
              ? Math.min(...selectedRows)
              : inSelRows && !isFullColSel
                ? normSel.minRow
                : t.row;
          const cellInsertColAt =
            selectedCols.length > 0
              ? Math.min(...selectedCols)
              : inSelCols && !isFullRowSel
                ? normSel.minCol
                : t.col;

          items.push(
            { type: 'separator', id: 'sep-ins' },
            {
              id: 'ins-row-above',
              label:
                cellRowInsertCount === 1
                  ? 'Insert row above'
                  : `Insert ${cellRowInsertCount} rows above`,
              icon: <Rows3 className="h-3.5 w-3.5" />,
              onSelect: () => insertRowAt(cellInsertRowAt, cellRowInsertCount),
            },
            {
              id: 'ins-col-left',
              label:
                cellColInsertCount === 1
                  ? 'Insert column left'
                  : `Insert ${cellColInsertCount} columns left`,
              icon: <Columns3 className="h-3.5 w-3.5" />,
              onSelect: () => insertColAt(cellInsertColAt, cellColInsertCount),
            },
            {
              id: 'del-row',
              label: `Delete row ${t.row + 1}`,
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => deleteRowsAt([t.row]),
            },
            {
              id: 'del-col',
              label: `Delete column ${targetColLabel}`,
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => deleteColsAt([t.col]),
            },
          );

          if (isMergedSelection || canMergeCells || clickedTable || !isSingle) {
            items.push({ type: 'separator', id: 'sep-obj' });
          }

          if (isMergedSelection) {
            items.push({
              id: 'unmerge',
              label: 'Unmerge cells',
              icon: <Split className="h-3.5 w-3.5" />,
              onSelect: handleToggleMerge,
            });
          } else if (canMergeCells) {
            items.push({
              id: 'merge',
              label: 'Merge cells',
              icon: <Merge className="h-3.5 w-3.5" />,
              onSelect: handleToggleMerge,
            });
          }

          const clickedPivot = findPivotAt(activeSheet.pivots, t.row, t.col);
          if (clickedPivot) {
            items.push(
              { type: 'separator', id: 'sep-pivot' },
              {
                id: 'piv-edit',
                label: `Edit pivot "${clickedPivot.name}"…`,
                icon: <TableProperties className="h-3.5 w-3.5" />,
                onSelect: () => setPivotEditorId(clickedPivot.id),
              },
              {
                id: 'piv-chart',
                label: 'Create chart from pivot…',
                icon: <BarChart3 className="h-3.5 w-3.5" />,
                onSelect: () => handleChartPivot(clickedPivot),
              },
              {
                id: 'piv-source',
                label: 'Change pivot data source…',
                icon: <Database className="h-3.5 w-3.5" />,
                onSelect: () => handleOpenChangePivotSource(clickedPivot),
              },
              {
                id: 'piv-move',
                label: 'Move pivot table…',
                icon: <ArrowDownToLine className="h-3.5 w-3.5" />,
                onSelect: () => handleOpenMovePivot(clickedPivot, activeSheet.id),
              },
              {
                id: 'piv-copy',
                label: 'Copy & paste pivot table…',
                icon: <Copy className="h-3.5 w-3.5" />,
                onSelect: () => handleOpenCopyPivot(clickedPivot, activeSheet.id),
              },
              {
                id: 'piv-delete',
                label: 'Delete pivot table',
                icon: <Trash2 className="h-3.5 w-3.5" />,
                danger: true,
                onSelect: () => handleDeletePivot(clickedPivot.id),
              },
            );
          }

          if (clickedTable) {
            items.push(
              {
                id: 'tbl-add-row',
                label: 'Add row to table…',
                icon: <Plus className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setTableModalState({ open: true, mode: 'add-row', tableId: clickedTable.id }),
              },
              {
                id: 'tbl-add-field',
                label: 'Add field to table…',
                icon: <Columns3 className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setTableModalState({ open: true, mode: 'add-field', tableId: clickedTable.id }),
              },
              {
                id: 'tbl-manage',
                label: 'Manage table…',
                icon: <Table2 className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setTableModalState({ open: true, mode: 'manage', tableId: clickedTable.id }),
              },
              {
                id: 'tbl-pivot',
                label: 'Create pivot table…',
                icon: <TableProperties className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setPivotModalState({
                    open: true,
                    mode: 'create',
                    defaultTableId: clickedTable.id,
                    editingPivot: null,
                  }),
              },
              {
                id: 'tbl-send-sqlite',
                label: 'Send table to SQLite…',
                icon: <Database className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setSendToSqliteState({
                    open: true,
                    sourceKind: 'table',
                    tableId: clickedTable.id,
                    range: null,
                    tableSelectionOnly: false,
                  }),
              },
              ...(() => {
                const bounds = getTableDataBounds(clickedTable);
                if (!bounds.hasDataRows) return [];
                const minRow = Math.max(normSel.minRow, bounds.minRow);
                const maxRow = Math.min(normSel.maxRow, bounds.maxRow);
                const minCol = Math.max(normSel.minCol, bounds.minCol);
                const maxCol = Math.min(normSel.maxCol, bounds.maxCol);
                if (minRow > maxRow || minCol > maxCol) return [];
                const isSubset =
                  minRow > bounds.minRow ||
                  maxRow < bounds.maxRow ||
                  minCol > bounds.minCol ||
                  maxCol < bounds.maxCol;
                if (!isSubset) return [];
                return [
                  {
                    id: 'tbl-send-selected-sqlite',
                    label: 'Send selected cells to SQLite…',
                    icon: <Database className="h-3.5 w-3.5" />,
                    onSelect: () =>
                      setSendToSqliteState({
                        open: true,
                        sourceKind: 'table',
                        tableId: clickedTable.id,
                        range: null,
                        tableSelectionOnly: true,
                      }),
                  } as ContextMenuItem,
                ];
              })(),
            );
          } else if (!isSingle) {
            items.push(
              {
                id: 'create-table',
                label: 'Create table from selection…',
                icon: <Table2 className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setTableModalState({ open: true, mode: 'create', tableId: null }),
              },
              {
                id: 'create-chart',
                label: 'Create chart from selection…',
                icon: <BarChart3 className="h-3.5 w-3.5" />,
                onSelect: () => {
                  setEditingChartId(null);
                  setChartsOpen(true);
                },
              },
              {
                id: 'create-pivot',
                label: 'Create pivot table from selection…',
                icon: <TableProperties className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setPivotModalState({
                    open: true,
                    mode: 'create',
                    defaultTableId: null,
                    editingPivot: null,
                  }),
              },
              {
                id: 'range-send-sqlite',
                label: 'Send range to SQLite…',
                icon: <Database className="h-3.5 w-3.5" />,
                onSelect: () =>
                  setSendToSqliteState({
                    open: true,
                    sourceKind: 'range',
                    tableId: null,
                    range: normalizeRange(selection),
                  }),
              },
            );
          }

          items.push(
            { type: 'separator', id: 'sep-sort' },
            {
              id: 'sort-asc',
              label: `Sort column ${targetColLabel} A–Z`,
              icon: <ArrowDownAZ className="h-3.5 w-3.5" />,
              onSelect: () => sortColAt(t.col, true),
            },
            {
              id: 'sort-desc',
              label: `Sort column ${targetColLabel} Z–A`,
              icon: <ArrowUpZA className="h-3.5 w-3.5" />,
              onSelect: () => sortColAt(t.col, false),
            },
            { type: 'separator', id: 'sep-comment' },
            ...(() => {
              const cmtKey = cellKey(t.row, t.col);
              const existingThread = activeSheet.comments?.[cmtKey];
              if (!existingThread) {
                return [
                  {
                    id: 'add-comment',
                    label: 'Add comment',
                    icon: <MessageSquarePlus className="h-3.5 w-3.5" />,
                    shortcut: `${modKey}⇧M`,
                    onSelect: () => handleOpenCommentForCell({ row: t.row, col: t.col }),
                  } satisfies ContextMenuItem,
                ];
              }
              return [
                {
                  id: 'view-comment',
                  label: 'View comment',
                  icon: <MessageSquare className="h-3.5 w-3.5" />,
                  shortcut: `${modKey}⇧M`,
                  onSelect: () => handleOpenCommentForCell({ row: t.row, col: t.col }),
                } satisfies ContextMenuItem,
                {
                  id: 'resolve-comment',
                  label: existingThread.resolved ? 'Reopen comment' : 'Resolve comment',
                  icon: existingThread.resolved ? (
                    <RotateCcw className="h-3.5 w-3.5" />
                  ) : (
                    <Check className="h-3.5 w-3.5" />
                  ),
                  onSelect: () => handleToggleResolveComment(activeSheet.id, t.row, t.col),
                } satisfies ContextMenuItem,
                {
                  id: 'delete-comment',
                  label: 'Delete comment',
                  icon: <Trash2 className="h-3.5 w-3.5" />,
                  onSelect: () => handleDeleteCommentThread(activeSheet.id, t.row, t.col),
                } satisfies ContextMenuItem,
              ];
            })(),
            { type: 'separator', id: 'sep-clr' },
            {
              id: 'clear-val',
              label: 'Clear contents',
              icon: <Eraser className="h-3.5 w-3.5" />,
              shortcut: 'Del',
              onSelect: clearSelectedCells,
            },
            {
              id: 'clear-fmt',
              label: 'Clear formatting',
              icon: <RemoveFormatting className="h-3.5 w-3.5" />,
              onSelect: handleClearFormat,
            },
          );
        } else if (t.kind === 'col-header') {
          const targetCols =
            selectedCols.length > 0
              ? selectedCols
              : normSel.minRow === 0 && normSel.maxRow === activeSheet.rowCount - 1
                ? Array.from(
                    { length: normSel.maxCol - normSel.minCol + 1 },
                    (_, i) => normSel.minCol + i,
                  )
                : [t.col];
          const minCol = Math.min(...targetCols);
          const maxCol = Math.max(...targetCols);
          const colLabel =
            targetCols.length === 1
              ? `Column ${colIndexToLetter(targetCols[0])}`
              : `${targetCols.length} columns selected`;

          items.push(
            { type: 'header', id: 'col-hdr', label: colLabel },
            {
              id: 'cut',
              label: 'Cut',
              icon: <Scissors className="h-3.5 w-3.5" />,
              shortcut: `${modKey}X`,
              onSelect: () => void copySelectionToClipboard(true),
            },
            {
              id: 'copy',
              label: 'Copy',
              icon: <Copy className="h-3.5 w-3.5" />,
              shortcut: `${modKey}C`,
              onSelect: () => void copySelectionToClipboard(false),
            },
            {
              id: 'paste',
              label: 'Paste',
              icon: <ClipboardPaste className="h-3.5 w-3.5" />,
              shortcut: `${modKey}V`,
              onSelect: () => void pasteFromClipboard(),
            },
            { type: 'separator', id: 'sep-col-ins' },
            {
              id: 'ins-col-left',
              label:
                targetCols.length === 1
                  ? 'Insert column left'
                  : `Insert ${targetCols.length} columns left`,
              icon: <Columns3 className="h-3.5 w-3.5" />,
              onSelect: () => insertColAt(minCol, targetCols.length),
            },
            {
              id: 'ins-col-right',
              label:
                targetCols.length === 1
                  ? 'Insert column right'
                  : `Insert ${targetCols.length} columns right`,
              icon: <Columns3 className="h-3.5 w-3.5" />,
              onSelect: () => insertColAt(maxCol + 1, targetCols.length),
            },
            {
              id: 'del-cols',
              label:
                targetCols.length === 1
                  ? `Delete column ${colIndexToLetter(targetCols[0])}`
                  : `Delete ${targetCols.length} columns`,
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => deleteColsAt(targetCols),
            },
            { type: 'separator', id: 'sep-col-sort' },
            {
              id: 'sort-asc',
              label: `Sort column ${colIndexToLetter(t.col)} A–Z`,
              icon: <ArrowDownAZ className="h-3.5 w-3.5" />,
              onSelect: () => sortColAt(t.col, true),
            },
            {
              id: 'sort-desc',
              label: `Sort column ${colIndexToLetter(t.col)} Z–A`,
              icon: <ArrowUpZA className="h-3.5 w-3.5" />,
              onSelect: () => sortColAt(t.col, false),
            },
            { type: 'separator', id: 'sep-col-freeze' },
            {
              id: 'freeze-up-to-col',
              label:
                t.col === 0
                  ? 'Freeze column A'
                  : `Freeze up to column ${colIndexToLetter(t.col)}`,
              icon: <Pin className="h-3.5 w-3.5" />,
              onSelect: () => handleSetFreeze(activeSheet.frozenRows, t.col + 1),
            },
            ...((activeSheet.frozenCols ?? 0) > 0
              ? [
                  {
                    id: 'unfreeze-cols',
                    label: 'Unfreeze columns',
                    icon: <Pin className="h-3.5 w-3.5 opacity-60" />,
                    onSelect: () => handleSetFreeze(activeSheet.frozenRows, 0),
                  },
                ]
              : []),
            {
              id: 'reset-w',
              label: targetCols.length === 1 ? 'Reset column width' : 'Reset column widths',
              icon: <RotateCcw className="h-3.5 w-3.5" />,
              onSelect: () => resetColWidths(targetCols),
            },
            { type: 'separator', id: 'sep-col-clr' },
            {
              id: 'clear-val',
              label: 'Clear contents',
              icon: <Eraser className="h-3.5 w-3.5" />,
              shortcut: 'Del',
              onSelect: clearSelectedCells,
            },
            {
              id: 'clear-fmt',
              label: 'Clear formatting',
              icon: <RemoveFormatting className="h-3.5 w-3.5" />,
              onSelect: handleClearFormat,
            },
          );
        } else if (t.kind === 'row-header') {
          const targetRows =
            selectedRows.length > 0
              ? selectedRows
              : normSel.minCol === 0 && normSel.maxCol === activeSheet.colCount - 1
                ? Array.from(
                    { length: normSel.maxRow - normSel.minRow + 1 },
                    (_, i) => normSel.minRow + i,
                  )
                : [t.row];
          const minRow = Math.min(...targetRows);
          const maxRow = Math.max(...targetRows);
          const rowLabel =
            targetRows.length === 1
              ? `Row ${targetRows[0] + 1}`
              : `${targetRows.length} rows selected`;

          items.push(
            { type: 'header', id: 'row-hdr', label: rowLabel },
            {
              id: 'cut',
              label: 'Cut',
              icon: <Scissors className="h-3.5 w-3.5" />,
              shortcut: `${modKey}X`,
              onSelect: () => void copySelectionToClipboard(true),
            },
            {
              id: 'copy',
              label: 'Copy',
              icon: <Copy className="h-3.5 w-3.5" />,
              shortcut: `${modKey}C`,
              onSelect: () => void copySelectionToClipboard(false),
            },
            {
              id: 'paste',
              label: 'Paste',
              icon: <ClipboardPaste className="h-3.5 w-3.5" />,
              shortcut: `${modKey}V`,
              onSelect: () => void pasteFromClipboard(),
            },
            { type: 'separator', id: 'sep-row-ins' },
            {
              id: 'ins-row-above',
              label:
                targetRows.length === 1
                  ? 'Insert row above'
                  : `Insert ${targetRows.length} rows above`,
              icon: <Rows3 className="h-3.5 w-3.5" />,
              onSelect: () => insertRowAt(minRow, targetRows.length),
            },
            {
              id: 'ins-row-below',
              label:
                targetRows.length === 1
                  ? 'Insert row below'
                  : `Insert ${targetRows.length} rows below`,
              icon: <Rows3 className="h-3.5 w-3.5" />,
              onSelect: () => insertRowAt(maxRow + 1, targetRows.length),
            },
            {
              id: 'del-rows',
              label:
                targetRows.length === 1
                  ? `Delete row ${targetRows[0] + 1}`
                  : `Delete ${targetRows.length} rows`,
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => deleteRowsAt(targetRows),
            },
            { type: 'separator', id: 'sep-row-opt' },
          );
          items.push({
            id: 'freeze-up-to-row',
            label: t.row === 0 ? 'Freeze row 1' : `Freeze up to row ${t.row + 1}`,
            icon: <Pin className="h-3.5 w-3.5" />,
            onSelect: () => handleSetFreeze(t.row + 1, activeSheet.frozenCols ?? 0),
          });
          if (activeSheet.frozenRows > 0) {
            items.push({
              id: 'unfreeze-rows',
              label: 'Unfreeze rows',
              icon: <Pin className="h-3.5 w-3.5 opacity-60" />,
              onSelect: () => handleSetFreeze(0, activeSheet.frozenCols ?? 0),
            });
          }
          items.push(
            {
              id: 'reset-h',
              label: targetRows.length === 1 ? 'Reset row height' : 'Reset row heights',
              icon: <RotateCcw className="h-3.5 w-3.5" />,
              onSelect: () => resetRowHeights(targetRows),
            },
            { type: 'separator', id: 'sep-row-clr' },
            {
              id: 'clear-val',
              label: 'Clear contents',
              icon: <Eraser className="h-3.5 w-3.5" />,
              shortcut: 'Del',
              onSelect: clearSelectedCells,
            },
            {
              id: 'clear-fmt',
              label: 'Clear formatting',
              icon: <RemoveFormatting className="h-3.5 w-3.5" />,
              onSelect: handleClearFormat,
            },
          );
        } else if (t.kind === 'corner') {
          items.push(
            {
              id: 'sel-all',
              label: 'Select all',
              shortcut: `${modKey}A`,
              onSelect: () => {
                setSelectedCols([]);
                setSelectedRows([]);
                setSelection({
                  start: { row: 0, col: 0 },
                  end: { row: activeSheet.rowCount - 1, col: activeSheet.colCount - 1 },
                });
              },
            },
            {
              id: 'copy',
              label: 'Copy all',
              icon: <Copy className="h-3.5 w-3.5" />,
              shortcut: `${modKey}C`,
              onSelect: () => void copySelectionToClipboard(false),
            },
            { type: 'separator', id: 'sep-all' },
            {
              id: 'clear-val',
              label: 'Clear contents',
              icon: <Eraser className="h-3.5 w-3.5" />,
              onSelect: clearSelectedCells,
            },
            {
              id: 'clear-fmt',
              label: 'Clear formatting',
              icon: <RemoveFormatting className="h-3.5 w-3.5" />,
              onSelect: handleClearFormat,
            },
          );
        } else if (t.kind === 'sheet-tab') {
          const targetSheet = doc.workbook.sheets.find((s) => s.id === t.sheetId);
          if (!targetSheet) return null;
          const canDelete = doc.workbook.sheets.length > 1;
          items.push(
            { type: 'header', id: 'sh-hdr', label: targetSheet.name },
            {
              id: 'rename-sheet',
              label: 'Rename',
              icon: <Pencil className="h-3.5 w-3.5" />,
              onSelect: () => {
                setRenamingSheetId(targetSheet.id);
                setSheetRenameDraft(targetSheet.name);
              },
            },
            {
              id: 'dup-sheet',
              label: 'Duplicate',
              icon: <Copy className="h-3.5 w-3.5" />,
              onSelect: () => handleDuplicateSheet(targetSheet.id),
            },
            {
              id: 'new-sheet',
              label: 'Add new sheet',
              icon: <Plus className="h-3.5 w-3.5" />,
              onSelect: handleAddSheet,
            },
            {
              id: 'new-dashboard',
              label: 'Add new Dashboard tab',
              icon: <LayoutDashboard className="h-3.5 w-3.5" />,
              onSelect: handleAddDashboard,
            },
            { type: 'separator', id: 'sep-sh-prot' },
            ...(() => {
              const sheetRule = findSheetOnlyProtection(doc.workbook, targetSheet.id);
              const wbRule = findActiveWorkbookProtection(doc.workbook);
              return [
                {
                  id: 'protect-sheet',
                  label: sheetRule
                    ? sheetRule.enabled
                      ? 'Manage sheet protection…'
                      : 'Manage sheet lock…'
                    : 'Protect sheet…',
                  icon: sheetRule?.enabled ? (
                    <Lock className="h-3.5 w-3.5" />
                  ) : (
                    <Shield className="h-3.5 w-3.5" />
                  ),
                  onSelect: () =>
                    handleOpenProtectionManager(
                      sheetRule
                        ? { mode: 'list' }
                        : { mode: 'create', scope: 'sheet', sheetId: targetSheet.id },
                    ),
                },
                {
                  id: 'protect-workbook',
                  label: wbRule ? 'Manage workbook protection…' : 'Protect workbook…',
                  icon: wbRule ? (
                    <Lock className="h-3.5 w-3.5" />
                  ) : (
                    <Shield className="h-3.5 w-3.5" />
                  ),
                  onSelect: () =>
                    handleOpenProtectionManager(
                      wbRule ? { mode: 'list' } : { mode: 'create', scope: 'workbook' },
                    ),
                },
              ] satisfies ContextMenuItem[];
            })(),
            { type: 'separator', id: 'sep-sh' },
            {
              id: 'del-sheet',
              label: 'Delete sheet',
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              disabled: !canDelete,
              onSelect: () => handleDeleteSheet(targetSheet.id),
            },
          );
        } else if (t.kind === 'chart') {
          const chart = activeSheet.charts?.find((c) => c.id === t.chartId);
          if (!chart) return null;
          items.push(
            { type: 'header', id: 'ch-hdr', label: chart.title.trim() || 'Untitled chart' },
            {
              id: 'edit-chart',
              label: 'Edit chart…',
              icon: <Pencil className="h-3.5 w-3.5" />,
              onSelect: () => handleEditChart(chart.id),
            },
            {
              id: 'dup-chart',
              label: 'Duplicate chart',
              icon: <Copy className="h-3.5 w-3.5" />,
              onSelect: () => handleDuplicateChart(chart.id),
            },
            { type: 'separator', id: 'sep-ch' },
            {
              id: 'del-chart',
              label: 'Delete chart',
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => handleDeleteChart(chart.id),
            },
          );
        } else if (t.kind === 'textbox') {
          const item = activeSheet.textBoxes?.find((tb) => tb.id === t.textBoxId);
          if (!item) return null;
          items.push(
            { type: 'header', id: 'tb-hdr', label: item.textBox.title.trim() || 'Text Box' },
            {
              id: 'edit-tb',
              label: 'Edit text',
              icon: <Pencil className="h-3.5 w-3.5" />,
              onSelect: () => handleStartEditTextBox(item.id),
            },
            {
              id: 'copy-tb',
              label: 'Copy text box',
              icon: <Copy className="h-3.5 w-3.5" />,
              shortcut: `${modKey}C`,
              onSelect: () => handleCopyTextBox(item.id),
            },
            ...(textBoxClipboard
              ? [
                  {
                    id: 'paste-tb',
                    label: 'Paste text box',
                    icon: <ClipboardPaste className="h-3.5 w-3.5" />,
                    shortcut: `${modKey}V`,
                    onSelect: () => handlePasteTextBox(),
                  },
                ]
              : []),
            {
              id: 'dup-tb',
              label: 'Duplicate text box',
              icon: <Copy className="h-3.5 w-3.5" />,
              onSelect: () => handleDuplicateTextBox(item.id),
            },
            { type: 'separator', id: 'sep-tb' },
            {
              id: 'del-tb',
              label: 'Delete text box',
              icon: <Trash2 className="h-3.5 w-3.5" />,
              danger: true,
              onSelect: () => handleDeleteTextBox(item.id),
            },
          );
        }

        return (
          <ContextMenu
            x={contextMenu.x}
            y={contextMenu.y}
            items={items}
            onClose={() => setContextMenu(null)}
          />
        );
      })()}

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

function findAllSqlFiles(items: WorkspaceEntry[]): WorkspaceEntry[] {
  const out: WorkspaceEntry[] = [];
  for (const item of items) {
    if (item.type === 'file' && item.kind === 'sql') {
      out.push(item);
    } else if (item.type === 'directory' && item.children) {
      out.push(...findAllSqlFiles(item.children));
    }
  }
  return out;
}
