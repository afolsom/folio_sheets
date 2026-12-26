import {
  ArrowLeftRight,
  FileSpreadsheet,
  FileText,
  Maximize2,
  Save,
  X,
} from 'lucide-react';
import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import { duplicateChart } from '../spreadsheet/chartUtils';
import { computeHiddenRows } from '../spreadsheet/filterUtils';
import {
  buildCellData,
  cellKey,
  evaluateSheetWithSpills,
  formatDisplayValue,
  formatRangeLabel,
  getSelectionStats,
  normalizeRange,
  parseDelimited,
  parseWorkbookContent,
  serializeWorkbookContent,
  shiftFormula,
} from '../spreadsheet/formulaEngine';
import {
  expandRangeForMerges,
  findMergeAt,
} from '../spreadsheet/mergeUtils';
import type {
  CellAddress,
  ChartLayout,
  EvalValue,
  NormalizedRange,
  SelectionRange,
  SheetData,
  StorageBackend,
  WorkbookData,
} from '../spreadsheet/types';
import {
  baseNameOf,
  classifyFileKind,
  readWorkspaceFile,
  writeWorkspaceFile,
} from '../storage/fileSystem';
import { SpreadsheetGrid } from './SpreadsheetGrid';

const EMPTY_HIDDEN_ROWS = new Set<number>();

export interface SplitPaneHandle {
  flushSave: () => Promise<void>;
}

export interface SplitPaneViewerProps {
  filePath: string;
  side: 'left' | 'right';
  backend: StorageBackend;
  localRoot: FileSystemDirectoryHandle | null;
  renameSignal: { from: string; to: string; seq: number } | null;
  deletedPathsRef: React.MutableRefObject<Set<string>>;
  onSwapSides: () => void;
  onPromoteToMain: (filePath: string, chartId?: string) => void;
  onClose: () => void;
  onNotify: (message: string, tone?: 'ok' | 'err') => void;
  onDirtyChange?: (isDirty: boolean) => void;
}

interface LoadedSplitDoc {
  path: string;
  name: string;
  backend: StorageBackend;
  fileType: 'workbook' | 'csv' | 'tsv';
  workbook: WorkbookData;
  isDirty: boolean;
}

export const SplitPaneViewer = forwardRef<SplitPaneHandle, SplitPaneViewerProps>(
  (
    {
      filePath,
      side,
      backend,
      localRoot,
      renameSignal,
      deletedPathsRef,
      onSwapSides,
      onPromoteToMain,
      onClose,
      onNotify,
      onDirtyChange,
    },
    ref,
  ) => {
    const [doc, setDoc] = useState<LoadedSplitDoc | null>(null);
    const [loading, setLoading] = useState(true);
    const [error, setError] = useState<string | null>(null);
    const [saveState, setSaveState] = useState<'saved' | 'saving' | 'dirty' | 'error'>('saved');

    const [selection, setSelection] = useState<SelectionRange>({
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    });
    const [editingCell, setEditingCell] = useState<CellAddress | null>(null);
    const [editValue, setEditValue] = useState('');
    const [selectedChartId, setSelectedChartId] = useState<string | null>(null);
    const [pendingCaret, setPendingCaret] = useState<{
      pos: number;
      seq: number;
      target: 'cell' | 'bar';
    } | null>(null);

    const containerRef = useRef<HTMLElement>(null);
    const barInputRef = useRef<HTMLInputElement>(null);
    const docRef = useRef<LoadedSplitDoc | null>(null);
    docRef.current = doc;
    const autoSaveTimerRef = useRef<number | null>(null);
    const lastRenamedToRef = useRef<string | null>(null);
    const isFormulaMode = editingCell !== null && editValue.trimStart().startsWith('=');

    // Sync live doc path when renamed/moved in sidebar without reloading/losing edits
    useEffect(() => {
      if (!renameSignal) return;
      const current = docRef.current;
      if (!current) return;
      if (current.path === renameSignal.from) {
        lastRenamedToRef.current = renameSignal.to;
        setDoc({
          ...current,
          path: renameSignal.to,
          name: baseNameOf(renameSignal.to),
        });
      } else if (current.path.startsWith(`${renameSignal.from}/`)) {
        const updated = `${renameSignal.to}${current.path.slice(renameSignal.from.length)}`;
        lastRenamedToRef.current = updated;
        setDoc({ ...current, path: updated });
      }
    }, [renameSignal]);

    const persistDoc = useCallback(
      async (target: LoadedSplitDoc): Promise<void> => {
        if (deletedPathsRef.current.has(target.path)) return;
        for (const del of deletedPathsRef.current) {
          if (target.path.startsWith(`${del}/`)) return;
        }
        setSaveState('saving');
        try {
          const content = serializeWorkbookContent(target.workbook, target.fileType);
          await writeWorkspaceFile(target.backend, localRoot, target.path, content);
          setDoc((prev) =>
            prev && prev.path === target.path && prev.workbook === target.workbook
              ? { ...prev, isDirty: false }
              : prev,
          );
          setSaveState('saved');
        } catch (err) {
          setSaveState('error');
          onNotify(err instanceof Error ? err.message : 'Split pane save failed', 'err');
        }
      },
      [deletedPathsRef, localRoot, onNotify],
    );

    const flushSave = useCallback(async (): Promise<void> => {
      if (autoSaveTimerRef.current !== null) {
        window.clearTimeout(autoSaveTimerRef.current);
        autoSaveTimerRef.current = null;
      }
      const current = docRef.current;
      if (current && current.isDirty) {
        await persistDoc(current);
      }
    }, [persistDoc]);

    useImperativeHandle(ref, () => ({ flushSave }), [flushSave]);

    useEffect(() => {
      const flushOnExit = () => {
        const current = docRef.current;
        if (!current || !current.isDirty) return;
        if (autoSaveTimerRef.current !== null) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
        void persistDoc(current);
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
    }, [persistDoc]);

    useEffect(() => {
      onDirtyChange?.(Boolean(doc?.isDirty));
    }, [doc?.isDirty, onDirtyChange]);

    // Load file when filePath or backend changes (skipping pure rename path updates)
    useEffect(() => {
      if (lastRenamedToRef.current === filePath) {
        lastRenamedToRef.current = null;
        return;
      }
      let cancelled = false;
      const load = async () => {
        setLoading(true);
        setError(null);
        setEditingCell(null);
        setSelectedChartId(null);
        try {
          const name = baseNameOf(filePath);
          const kind = classifyFileKind(name);
          if (kind !== 'workbook' && kind !== 'csv' && kind !== 'tsv') {
            throw new Error('Only spreadsheet files (.lgrid.json, .csv, .tsv) can open in split view.');
          }
          const content = await readWorkspaceFile(backend, localRoot, filePath);
          if (cancelled) return;
          const sheetName =
            name.replace(/\.(lgrid\.json|sheet\.json|lgrid|csv|tsv)$/i, '') || 'Sheet 1';
          const workbook = parseWorkbookContent(content, kind, sheetName);
          setDoc({
            path: filePath,
            name,
            backend,
            fileType: kind,
            workbook,
            isDirty: false,
          });
          setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
          setSaveState('saved');
        } catch (err) {
          if (cancelled) return;
          setDoc(null);
          setError(err instanceof Error ? err.message : 'Could not open file in split view.');
        } finally {
          if (!cancelled) setLoading(false);
        }
      };
      void load();
      return () => {
        cancelled = true;
      };
    }, [filePath, backend, localRoot]);

    // Debounced auto-save when doc becomes dirty
    useEffect(() => {
      if (!doc || !doc.isDirty) return;
      setSaveState('dirty');
      if (autoSaveTimerRef.current !== null) {
        window.clearTimeout(autoSaveTimerRef.current);
      }
      const snapshot = doc;
      autoSaveTimerRef.current = window.setTimeout(() => {
        autoSaveTimerRef.current = null;
        void persistDoc(snapshot);
      }, 650);
      return () => {
        if (autoSaveTimerRef.current !== null) {
          window.clearTimeout(autoSaveTimerRef.current);
          autoSaveTimerRef.current = null;
        }
      };
    }, [doc, persistDoc]);

    // Derived active sheet & evaluation
    const activeSheet: SheetData | null = useMemo(() => {
      if (!doc) return null;
      return (
        doc.workbook.sheets.find((s) => s.id === doc.workbook.activeSheetId) ||
        doc.workbook.sheets[0] ||
        null
      );
    }, [doc]);

    const evalCacheRef = useRef<{
      activeSheetId: string;
      namedRanges: WorkbookData['namedRanges'];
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

    const hiddenRows = useMemo(
      () =>
        activeSheet && activeSheet.autoFilter
          ? computeHiddenRows(activeSheet, evaluated, activeSheet.autoFilter)
          : EMPTY_HIDDEN_ROWS,
      [activeSheet, evaluated],
    );

    const selectionStats = useMemo(() => {
      if (!activeSheet) return null;
      return getSelectionStats(activeSheet, evaluated, selection);
    }, [activeSheet, evaluated, selection]);

    const chartEvalCacheRef = useRef<{
      namedRanges: WorkbookData['namedRanges'];
      deps: Array<{
        id: string;
        name: string;
        rowCount: number;
        colCount: number;
        cells: SheetData['cells'];
        tables: SheetData['tables'];
      }>;
      activeSheetId: string;
      activeEvaluated: Record<string, EvalValue>;
      neededKey: string;
      cache: Map<string, Record<string, EvalValue>>;
    } | null>(null);

    const chartEvalCache = useMemo(() => {
      const empty = new Map<string, Record<string, EvalValue>>();
      if (!activeSheet) {
        chartEvalCacheRef.current = null;
        return empty;
      }
      const sheets = doc?.workbook.sheets ?? [activeSheet];
      const neededIds = new Set<string>();
      for (const c of activeSheet.charts ?? []) {
        if (c.sourceSheetId && c.sourceSheetId !== activeSheet.id) {
          neededIds.add(c.sourceSheetId);
        }
        if (c.xAxisRange?.sourceSheetId && c.xAxisRange.sourceSheetId !== activeSheet.id) {
          neededIds.add(c.xAxisRange.sourceSheetId);
        }
        for (const sc of c.seriesConfigs ?? []) {
          if (sc.sourceSheetId && sc.sourceSheetId !== activeSheet.id) {
            neededIds.add(sc.sourceSheetId);
          }
        }
      }
      const neededKey = Array.from(neededIds).sort().join('|');
      const prev = chartEvalCacheRef.current;
      const dataUnchanged =
        prev !== null &&
        prev.namedRanges === doc?.workbook.namedRanges &&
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
      const nextCache =
        dataUnchanged && prev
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
        deps: sheets.map((s) => ({
          id: s.id,
          name: s.name,
          rowCount: s.rowCount,
          colCount: s.colCount,
          cells: s.cells,
          tables: s.tables,
        })),
        activeSheetId: activeSheet.id,
        activeEvaluated: evaluated,
        neededKey,
        cache: nextCache,
      };
      return nextCache;
    }, [activeSheet, doc?.workbook, evaluated]);

    const selectedChartRange: NormalizedRange | null = useMemo(() => {
      if (!selectedChartId || !activeSheet?.charts) return null;
      const chart = activeSheet.charts.find((c) => c.id === selectedChartId);
      if (!chart || chart.dataMode === 'series') return null;
      const resolvedSourceId = chart.sourceSheetId ?? activeSheet.id;
      return resolvedSourceId === activeSheet.id ? chart.range : null;
    }, [selectedChartId, activeSheet]);

    const updateActiveSheet = useCallback((updater: (sheet: SheetData) => SheetData) => {
      setDoc((prev) => {
        if (!prev) return prev;
        const targetId = prev.workbook.activeSheetId;
        const nextSheets = prev.workbook.sheets.map((s) => (s.id === targetId ? updater(s) : s));
        return {
          ...prev,
          workbook: { ...prev.workbook, sheets: nextSheets },
          isDirty: true,
        };
      });
    }, []);

    const activeKey = cellKey(selection.start.row, selection.start.col);
    const activeCell = activeSheet?.cells[activeKey];
    const barDisplayValue = editingCell ? editValue : activeCell?.raw ?? '';

    const handleSelect = useCallback(
      (range: SelectionRange) => {
        if (!activeSheet) return;
        const norm = normalizeRange(range);
        const expanded = expandRangeForMerges(norm, activeSheet.merges);
        const next: SelectionRange =
          range.start.row === range.end.row && range.start.col === range.end.col
            ? {
                start: { row: expanded.minRow, col: expanded.minCol },
                end: { row: expanded.maxRow, col: expanded.maxCol },
              }
            : {
                start: range.start,
                end: {
                  row: range.end.row >= range.start.row ? expanded.maxRow : expanded.minRow,
                  col: range.end.col >= range.start.col ? expanded.maxCol : expanded.minCol,
                },
              };
        setSelection(next);
        setSelectedChartId(null);
      },
      [activeSheet],
    );

    const startEdit = useCallback(
      (addr: CellAddress, initialValue?: string) => {
        if (!activeSheet) return;
        const merge = findMergeAt(activeSheet.merges, addr.row, addr.col);
        const anchor = merge ? { row: merge.minRow, col: merge.minCol } : addr;
        const k = cellKey(anchor.row, anchor.col);
        const raw = initialValue !== undefined ? initialValue : activeSheet.cells[k]?.raw ?? '';
        setSelection({
          start: anchor,
          end: merge ? { row: merge.maxRow, col: merge.maxCol } : anchor,
        });
        setEditingCell(anchor);
        setEditValue(raw);
        setSelectedChartId(null);
        setPendingCaret({ pos: raw.length, seq: Date.now(), target: 'cell' });
      },
      [activeSheet],
    );

    const moveSelection = useCallback(
      (nr: number, nc: number, extend: boolean) => {
        if (!activeSheet) return;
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
      },
      [activeSheet, selection.start],
    );

    const commitEdit = useCallback(
      (move: 'down' | 'up' | 'right' | 'left' | 'stay' = 'stay') => {
        if (!editingCell || !activeSheet) return;
        const k = cellKey(editingCell.row, editingCell.col);
        const existing = activeSheet.cells[k];
        const nextCell = buildCellData(editValue, existing?.style);
        if ((existing?.raw ?? '') !== editValue) {
          updateActiveSheet((sheet) => {
            const cells = { ...sheet.cells };
            if (nextCell) cells[k] = nextCell;
            else delete cells[k];
            return { ...sheet, cells };
          });
        }
        const cur = editingCell;
        setEditingCell(null);
        setEditValue('');
        if (move !== 'stay') {
          const m = findMergeAt(activeSheet.merges, cur.row, cur.col);
          let nr = cur.row;
          let nc = cur.col;
          if (move === 'down') nr = (m ? m.maxRow : cur.row) + 1;
          else if (move === 'up') nr = (m ? m.minRow : cur.row) - 1;
          else if (move === 'right') nc = (m ? m.maxCol : cur.col) + 1;
          else if (move === 'left') nc = (m ? m.minCol : cur.col) - 1;
          moveSelection(nr, nc, false);
        }
        containerRef.current?.focus({ preventScroll: true });
      },
      [editingCell, activeSheet, editValue, updateActiveSheet, moveSelection],
    );

    const cancelEdit = useCallback(() => {
      setEditingCell(null);
      setEditValue('');
      containerRef.current?.focus({ preventScroll: true });
    }, []);

    const clearSelectedCells = useCallback(() => {
      if (!activeSheet) return;
      const norm = normalizeRange(selection);
      updateActiveSheet((sheet) => {
        const cells = { ...sheet.cells };
        let changed = false;
        for (let r = norm.minRow; r <= norm.maxRow; r++) {
          for (let c = norm.minCol; c <= norm.maxCol; c++) {
            const k = cellKey(r, c);
            const cur = cells[k];
            if (!cur || !cur.raw) continue;
            const next = buildCellData('', cur.style);
            if (next) cells[k] = next;
            else delete cells[k];
            changed = true;
          }
        }
        return changed ? { ...sheet, cells } : sheet;
      });
    }, [activeSheet, selection, updateActiveSheet]);

    const handleResizeCol = useCallback(
      (col: number, width: number) => {
        updateActiveSheet((sheet) => ({
          ...sheet,
          colWidths: { ...sheet.colWidths, [col]: Math.max(48, Math.min(600, Math.round(width))) },
        }));
      },
      [updateActiveSheet],
    );

    const handleFillRange = useCallback(
      (source: NormalizedRange, target: NormalizedRange) => {
        if (!activeSheet) return;
        const srcRows = source.maxRow - source.minRow + 1;
        const srcCols = source.maxCol - source.minCol + 1;
        updateActiveSheet((sheet) => {
          const cells = { ...sheet.cells };
          for (let r = target.minRow; r <= target.maxRow; r++) {
            for (let c = target.minCol; c <= target.maxCol; c++) {
              if (
                r >= source.minRow &&
                r <= source.maxRow &&
                c >= source.minCol &&
                c <= source.maxCol
              ) {
                continue;
              }
              const sr = source.minRow + (((r - source.minRow) % srcRows) + srcRows) % srcRows;
              const sc = source.minCol + (((c - source.minCol) % srcCols) + srcCols) % srcCols;
              const srcCell = sheet.cells[cellKey(sr, sc)];
              const destKey = cellKey(r, c);
              if (!srcCell) {
                delete cells[destKey];
                continue;
              }
              const raw = srcCell.raw.startsWith('=')
                ? shiftFormula(srcCell.raw, r - sr, c - sc)
                : srcCell.raw;
              cells[destKey] = srcCell.style ? { raw, style: { ...srcCell.style } } : { raw };
            }
          }
          return { ...sheet, cells };
        });
      },
      [activeSheet, updateActiveSheet],
    );

    const handleExpandRows = useCallback(() => {
      updateActiveSheet((sheet) => ({ ...sheet, rowCount: sheet.rowCount + 25 }));
    }, [updateActiveSheet]);

    const handleExpandCols = useCallback(() => {
      updateActiveSheet((sheet) => ({ ...sheet, colCount: sheet.colCount + 5 }));
    }, [updateActiveSheet]);

    const handleDuplicateChart = useCallback(
      (chartId: string) => {
        if (!activeSheet?.charts) return;
        const original = activeSheet.charts.find((c) => c.id === chartId);
        if (!original) return;
        const copy = duplicateChart(original, activeSheet, activeSheet.charts);
        updateActiveSheet((sheet) => ({
          ...sheet,
          charts: [...(sheet.charts ?? []), copy],
        }));
        setSelectedChartId(copy.id);
      },
      [activeSheet, updateActiveSheet],
    );

    const handleDeleteChart = useCallback(
      (chartId: string) => {
        updateActiveSheet((sheet) => ({
          ...sheet,
          charts: (sheet.charts ?? []).filter((c) => c.id !== chartId),
        }));
        setSelectedChartId((prev) => (prev === chartId ? null : prev));
      },
      [updateActiveSheet],
    );

    const handleCommitChartLayout = useCallback(
      (chartId: string, layout: ChartLayout) => {
        updateActiveSheet((sheet) => ({
          ...sheet,
          charts: (sheet.charts ?? []).map((c) => (c.id === chartId ? { ...c, layout } : c)),
        }));
      },
      [updateActiveSheet],
    );

    const handleEditChart = useCallback(
      (chartId: string) => {
        void (async () => {
          await flushSave();
          onPromoteToMain(filePath, chartId);
        })();
      },
      [flushSave, onPromoteToMain, filePath],
    );

    const handlePromote = useCallback(() => {
      void (async () => {
        await flushSave();
        onPromoteToMain(docRef.current?.path || filePath);
      })();
    }, [flushSave, onPromoteToMain, filePath]);

    const handleCloseClick = useCallback(() => {
      void (async () => {
        await flushSave();
        onClose();
      })();
    }, [flushSave, onClose]);

    const copySelection = useCallback(() => {
      if (!activeSheet) return;
      const norm = normalizeRange(selection);
      const rows: string[] = [];
      for (let r = norm.minRow; r <= norm.maxRow; r++) {
        const cols: string[] = [];
        for (let c = norm.minCol; c <= norm.maxCol; c++) {
          const k = cellKey(r, c);
          const cell = activeSheet.cells[k];
          const val = evaluated[k];
          const text =
            cell?.raw?.startsWith('=') && val !== undefined
              ? formatDisplayValue(val, cell.style)
              : cell?.raw ?? '';
          cols.push(text);
        }
        rows.push(cols.join('\t'));
      }
      void navigator.clipboard?.writeText(rows.join('\n')).catch(() => {});
    }, [activeSheet, selection, evaluated]);

    const handleContainerPaste = useCallback(
      (e: React.ClipboardEvent) => {
        const target = e.target as HTMLElement | null;
        if (
          target &&
          (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT')
        ) {
          return;
        }
        if (!activeSheet || editingCell) return;
        const text = e.clipboardData?.getData('text/plain');
        if (!text) return;
        e.preventDefault();
        const matrix = parseDelimited(text.replace(/\r\n/g, '\n'), '\t');
        const startR = selection.start.row;
        const startC = selection.start.col;
        updateActiveSheet((sheet) => {
          const cells = { ...sheet.cells };
          let maxR = sheet.rowCount;
          let maxC = sheet.colCount;
          for (let dr = 0; dr < matrix.length; dr++) {
            for (let dc = 0; dc < matrix[dr].length; dc++) {
              const r = startR + dr;
              const c = startC + dc;
              if (r >= maxR) maxR = r + 1;
              if (c >= maxC) maxC = c + 1;
              const k = cellKey(r, c);
              const next = buildCellData(matrix[dr][dc], cells[k]?.style);
              if (next) cells[k] = next;
              else delete cells[k];
            }
          }
          return { ...sheet, rowCount: maxR, colCount: maxC, cells };
        });
      },
      [activeSheet, editingCell, selection.start, updateActiveSheet],
    );

    const handleContainerKeyDown = useCallback(
      (e: React.KeyboardEvent) => {
        const target = e.target as HTMLElement | null;
        const inInput =
          target &&
          (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT');
        const mod = e.metaKey || e.ctrlKey;

        if (mod && e.key.toLowerCase() === 's' && !e.shiftKey) {
          e.preventDefault();
          e.stopPropagation();
          void flushSave();
          return;
        }

        if (inInput || editingCell || !activeSheet) return;

        if (e.key === 'Escape' && selectedChartId) {
          e.preventDefault();
          setSelectedChartId(null);
          return;
        }

        if (mod && e.key.toLowerCase() === 'c') {
          copySelection();
          return;
        }

        const { row, col } = selection.start;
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
          const m = !e.shiftKey ? findMergeAt(activeSheet.merges, origin.row, origin.col) : undefined;
          const stepRow = m ? (dRow > 0 ? m.maxRow : dRow < 0 ? m.minRow : origin.row) : origin.row;
          const stepCol = m ? (dCol > 0 ? m.maxCol : dCol < 0 ? m.minCol : origin.col) : origin.col;
          let nextR = stepRow + dRow;
          const nextC = stepCol + dCol;
          if (dRow !== 0 && hiddenRows.size > 0) {
            while (nextR >= 0 && nextR < activeSheet.rowCount && hiddenRows.has(nextR)) {
              nextR += dRow;
            }
            if (nextR < 0 || nextR >= activeSheet.rowCount) nextR = origin.row;
          }
          moveSelection(nextR, nextC, e.shiftKey);
        } else if (e.key === 'Tab') {
          e.preventDefault();
          const m = findMergeAt(activeSheet.merges, row, col);
          const tabCol = m ? (e.shiftKey ? m.minCol - 1 : m.maxCol + 1) : col + (e.shiftKey ? -1 : 1);
          moveSelection(row, tabCol, false);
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
      },
      [
        flushSave,
        editingCell,
        activeSheet,
        selectedChartId,
        copySelection,
        selection,
        hiddenRows,
        moveSelection,
        startEdit,
        clearSelectedCells,
      ],
    );

    const handleSwitchSheet = useCallback((sheetId: string) => {
      setDoc((prev) => {
        if (!prev || prev.workbook.activeSheetId === sheetId) return prev;
        return {
          ...prev,
          workbook: { ...prev.workbook, activeSheetId: sheetId },
        };
      });
      setEditingCell(null);
      setSelectedChartId(null);
      setSelection({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
    }, []);

    // No-op formula click handlers when not in formula editing mode
    const noopFormulaDown = useCallback((_addr: CellAddress, _shiftKey: boolean) => {}, []);
    const noopFormulaDrag = useCallback((_addr: CellAddress) => {}, []);
    const noopFormulaEnd = useCallback(() => {}, []);
    const noopFocus = useCallback(() => {}, []);
    const noopCaret = useCallback((_s: number, _e: number) => {}, []);

    const saveLabel =
      saveState === 'saving'
        ? 'Saving…'
        : saveState === 'dirty'
          ? 'Unsaved'
          : saveState === 'error'
            ? 'Save error'
            : 'Saved';

    const borderClass =
      side === 'left'
        ? 'border-b md:border-b-0 md:border-r border-slate-200'
        : 'border-t md:border-t-0 md:border-l border-slate-200';

    return (
      <section
        ref={containerRef}
        data-split-pane="true"
        tabIndex={-1}
        aria-label={`Split view: ${doc?.name ?? baseNameOf(filePath)}`}
        onKeyDown={handleContainerKeyDown}
        onPaste={handleContainerPaste}
        className={`flex flex-col min-w-0 min-h-0 h-full overflow-hidden bg-white outline-none ${borderClass}`}
      >
        {/* Slim Split Header */}
        <div className="flex h-9 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/90 px-2.5">
          <div className="flex min-w-0 flex-1 items-center gap-1.5">
            {doc?.fileType === 'workbook' ? (
              <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
            ) : (
              <FileText className="h-3.5 w-3.5 shrink-0 text-slate-500" />
            )}
            <span
              className="truncate text-xs font-semibold text-slate-800"
              title={doc?.path ?? filePath}
            >
              {doc?.name ?? baseNameOf(filePath)}
            </span>
            {doc && (
              <span
                className={`hidden sm:inline shrink-0 whitespace-nowrap text-[11px] ${
                  saveState === 'error'
                    ? 'text-red-600'
                    : saveState === 'dirty'
                      ? 'text-amber-700'
                      : 'text-slate-400'
                }`}
              >
                {saveLabel}
              </span>
            )}
          </div>

          <div className="flex shrink-0 items-center gap-0.5">
            {doc?.isDirty && (
              <button
                type="button"
                onClick={() => void flushSave()}
                className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer whitespace-nowrap shrink-0"
                title="Save split file"
                aria-label="Save split file"
              >
                <Save className="h-3.5 w-3.5" />
              </button>
            )}
            <button
              type="button"
              onClick={onSwapSides}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer whitespace-nowrap shrink-0"
              title="Swap left and right sides"
              aria-label="Swap left and right sides"
            >
              <ArrowLeftRight className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={handlePromote}
              className="rounded p-1 text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer whitespace-nowrap shrink-0"
              title="Open as main editor"
              aria-label="Open as main editor"
            >
              <Maximize2 className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              onClick={handleCloseClick}
              className="rounded p-1 text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer whitespace-nowrap shrink-0"
              title="Close split view"
              aria-label="Close split view"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>

        {/* Loading / Error states */}
        {loading && (
          <div className="flex flex-1 items-center justify-center p-6 text-xs text-slate-500">
            Loading {baseNameOf(filePath)}…
          </div>
        )}

        {!loading && error && (
          <div className="flex flex-1 flex-col items-center justify-center gap-2 p-6 text-center">
            <p className="text-xs font-medium text-red-700">{error}</p>
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Close split
            </button>
          </div>
        )}

        {/* Active Split Spreadsheet */}
        {!loading && !error && doc && activeSheet && (
          <>
            {/* Compact Formula Bar */}
            <div className="flex h-8 shrink-0 items-center gap-1.5 border-b border-slate-200 bg-white px-2">
              <span className="min-w-[46px] shrink-0 rounded bg-slate-100 px-1.5 py-0.5 text-center font-mono text-[11px] font-semibold text-slate-700">
                {formatRangeLabel(selection)}
              </span>
              <span className="shrink-0 font-serif text-xs italic text-slate-400 select-none">
                fx
              </span>
              <input
                ref={barInputRef}
                type="text"
                value={barDisplayValue}
                aria-label="Split pane formula bar"
                onFocus={() => {
                  if (!editingCell) {
                    const anchor = selection.start;
                    const k = cellKey(anchor.row, anchor.col);
                    setEditingCell(anchor);
                    setEditValue(activeSheet.cells[k]?.raw ?? '');
                  }
                }}
                onChange={(e) => {
                  if (!editingCell) setEditingCell(selection.start);
                  setEditValue(e.target.value);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault();
                    commitEdit(e.shiftKey ? 'up' : 'down');
                  } else if (e.key === 'Escape') {
                    e.preventDefault();
                    cancelEdit();
                  } else if (e.key === 'Tab') {
                    e.preventDefault();
                    commitEdit(e.shiftKey ? 'left' : 'right');
                  }
                }}
                className={`min-w-0 flex-1 bg-transparent px-1 py-0.5 font-mono text-base sm:text-xs text-slate-900 outline-none ${
                  isFormulaMode ? 'text-[#0D6E52]' : ''
                }`}
                placeholder="Select a cell or type =formula"
              />
            </div>

            {/* Grid Viewport */}
            <div className="relative flex flex-1 min-h-0 overflow-hidden">
              <SpreadsheetGrid
                sheet={activeSheet}
                evaluated={evaluated}
                workbook={doc?.workbook}
                evalCache={chartEvalCache}
                spilledFrom={evalResult.spilledFrom}
                spillRanges={evalResult.spillRanges}
                spillErrors={evalResult.spillErrors}
                selection={selection}
                editingCell={editingCell}
                editValue={editValue}
                pendingCaret={pendingCaret}
                onSelect={handleSelect}
                onStartEdit={startEdit}
                onEditChange={setEditValue}
                onCellInputFocus={noopFocus}
                onCellCaretChange={noopCaret}
                onFormulaCellPointerDown={noopFormulaDown}
                onFormulaCellPointerDrag={noopFormulaDrag}
                onFormulaCellPointerEnd={noopFormulaEnd}
                onCommitEdit={commitEdit}
                onCancelEdit={cancelEdit}
                onResizeCol={handleResizeCol}
                onFillRange={handleFillRange}
                onRequestExpandRows={handleExpandRows}
                onRequestExpandCols={handleExpandCols}
                autoFilter={activeSheet.autoFilter}
                hiddenRows={hiddenRows}
                selectedChartId={selectedChartId}
                selectedChartRange={selectedChartRange}
                onSelectChart={setSelectedChartId}
                onEditChart={handleEditChart}
                onDuplicateChart={handleDuplicateChart}
                onDeleteChart={handleDeleteChart}
                onCommitChartLayout={handleCommitChartLayout}
              />
            </div>

            {/* Compact Sheet Tabs Footer */}
            <footer className="flex h-8 shrink-0 items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-2">
              <div className="flex min-w-0 flex-1 items-center gap-1 overflow-x-auto no-scrollbar">
                {doc.workbook.sheets.map((s) => {
                  const isActive = s.id === doc.workbook.activeSheetId;
                  return (
                    <button
                      key={s.id}
                      type="button"
                      onClick={() => handleSwitchSheet(s.id)}
                      className={`shrink-0 whitespace-nowrap rounded px-2 py-0.5 text-[11px] font-medium transition-colors cursor-pointer ${
                        isActive
                          ? 'bg-white text-[#065F46] font-semibold ring-1 ring-[#0D6E52]/30 shadow-2xs'
                          : 'text-slate-600 hover:bg-slate-200/70 hover:text-slate-900'
                      }`}
                    >
                      {s.name}
                    </button>
                  );
                })}
              </div>
              {selectionStats && selectionStats.count > 1 && (
                <div className="hidden lg:flex shrink-0 items-center gap-2 whitespace-nowrap font-mono text-[10px] tabular-nums text-slate-500">
                  <span>Count: {selectionStats.count}</span>
                  {selectionStats.numericCount > 0 && (
                    <>
                      <span aria-hidden="true" className="text-slate-300">·</span>
                      <span className="font-semibold text-slate-800">
                        Sum:{' '}
                        {selectionStats.sum.toLocaleString(undefined, {
                          maximumFractionDigits: 4,
                        })}
                      </span>
                    </>
                  )}
                </div>
              )}
            </footer>
          </>
        )}
      </section>
    );
  },
);

SplitPaneViewer.displayName = 'SplitPaneViewer';
