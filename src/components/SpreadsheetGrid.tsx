import {
  Check,
  ChevronDown,
  ChevronDownSquare,
  Copy,
  ExternalLink,
  Filter,
  GripVertical,
  Pencil,
  Plus,
  Unlink,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { resolveCellLink } from '../spreadsheet/linkUtils';
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  cellKey,
  colIndexToLetter,
  formatDisplayValue,
  isErrorValue,
  normalizeRange,
  parseCellRef,
} from '../spreadsheet/formulaEngine';
import {
  buildMergeLookup,
  findMergeAt,
  rangesOverlap,
} from '../spreadsheet/mergeUtils';
import { findNamedRangeByName } from '../spreadsheet/namedRangeUtils';
import {
  checkPivotDestinationOverlap,
  findPivotAt,
  getPivotBounds,
} from '../spreadsheet/pivotTableUtils';
import {
  findTableByName,
  getTableColumnDropdown,
  getTableColumnFormat,
  getTableDataBounds,
  getTableTheme,
  isTableColumnCalculated,
  resolveStructuredReference,
} from '../spreadsheet/tableUtils';
import {
  fromDateInputValue,
  isTemporalFormat,
  parseDateOrTimestamp,
  toDateInputValue,
} from '../spreadsheet/dateFunctions';
import { getDropdownColorPreset } from '../spreadsheet/dropdownUtils';
import { evaluateConditionalFormats } from '../spreadsheet/conditionalFormatUtils';
import type {
  CellAddress,
  CellCommentThread,
  CellDropdown,
  ChartLayout,
  DashboardTextBox,
  EvalValue,
  NormalizedRange,
  SelectionRange,
  SheetAutoFilter,
  SheetData,
  SheetPivotTable,
  SpillRangeInfo,
  WorkbookData,
} from '../spreadsheet/types';
import { TableFormatIcon, getTableFormatMeta } from './TableColumnFormatPopover';
import { FloatingChartsLayer } from './FloatingChartsLayer';
import { FloatingTextBoxesLayer } from './FloatingTextBoxesLayer';

const PIVOT_BG_VAR_MAP: Record<string, string> = {
  '#FFFFFF': 'var(--fs-piv-bg-white, #FFFFFF)',
  '#F8FAFC': 'var(--fs-piv-bg-stripe, #F8FAFC)',
  '#F1F5F9': 'var(--fs-piv-bg-total, #F1F5F9)',
  '#E2E8F0': 'var(--fs-piv-bg-grand, #E2E8F0)',
  '#ECFDF5': 'var(--fs-piv-bg-header, #ECFDF5)',
  '#FEF2F2': 'var(--fs-piv-bg-warn, #FEF2F2)',
};

const PIVOT_TEXT_VAR_MAP: Record<string, string> = {
  '#065F46': 'var(--fs-piv-text-header, #065F46)',
  '#0F172A': 'var(--fs-piv-text-strong, #0F172A)',
  '#1E293B': 'var(--fs-piv-text-body, #1E293B)',
  '#64748B': 'var(--fs-piv-text-muted, #64748B)',
  '#94A3B8': 'var(--fs-piv-text-blank, #94A3B8)',
  '#991B1B': 'var(--fs-piv-text-warn, #991B1B)',
};

const PIVOT_BORDER_VAR_MAP: Record<string, string> = {
  '#0D6E52': 'var(--fs-piv-bdr-accent, #0D6E52)',
  '#A7F3D0': 'var(--fs-piv-bdr-accent-soft, #A7F3D0)',
  '#E2E8F0': 'var(--fs-piv-bdr-subtle, #E2E8F0)',
  '#94A3B8': 'var(--fs-piv-bdr-total, #94A3B8)',
  '#475569': 'var(--fs-piv-bdr-strong, #475569)',
  '#64748B': 'var(--fs-piv-bdr-mid, #64748B)',
  '#EF4444': 'var(--fs-piv-bdr-warn, #EF4444)',
};

const mapPivotBg = (hex?: string): string | undefined =>
  hex ? PIVOT_BG_VAR_MAP[hex.toUpperCase()] ?? hex : undefined;
const mapPivotText = (hex?: string): string | undefined =>
  hex ? PIVOT_TEXT_VAR_MAP[hex.toUpperCase()] ?? hex : undefined;
const mapPivotBorder = (hex?: string): string | undefined =>
  hex ? PIVOT_BORDER_VAR_MAP[hex.toUpperCase()] ?? hex : undefined;

const FORMULA_REF_COLORS = [
  '#2563EB',
  '#D97706',
  '#7C3AED',
  '#E11D48',
  '#0284C7',
  '#059669',
];

interface RefHighlight extends NormalizedRange {
  color: string;
}

function parseFormulaRefHighlights(
  formula: string,
  spillRanges: Record<string, SpillRangeInfo>,
  sheet: SheetData,
  editingRow: number,
  evaluated: Record<string, EvalValue>,
  editingCol = -1,
  workbook?: WorkbookData,
): RefHighlight[] {
  if (!formula.startsWith('=')) return [];
  const highlights: RefHighlight[] = [];
  const seen = new Map<string, string>();
  const getColor = (token: string): string => {
    const k = token.toUpperCase();
    let color = seen.get(k);
    if (!color) {
      color = FORMULA_REF_COLORS[seen.size % FORMULA_REF_COLORS.length];
      seen.set(k, color);
    }
    return color;
  };

  // Scan left-to-right to avoid matching cell-like tokens inside strings or table brackets [...]
  let i = 1;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i++;
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') i += 2;
          else {
            i++;
            break;
          }
        } else i++;
      }
      continue;
    }

    // Single-quoted sheet name literal ('My Sheet'!)
    if (ch === "'") {
      i++;
      while (i < formula.length) {
        if (formula[i] === "'") {
          if (formula[i + 1] === "'") i += 2;
          else {
            i++;
            break;
          }
        } else i++;
      }
      continue;
    }

    // Standalone implicit table reference: [@[Field]], [@Field], [[#This Row],[Field]]
    if (ch === '[') {
      i++; // skip outer [
      const specStart = i;
      let depth = 1;
      while (i < formula.length && depth > 0) {
        const c = formula[i];
        if (c === "'" && i + 1 < formula.length && "[]#'@".includes(formula[i + 1])) {
          i += 2;
          continue;
        }
        if (c === '[') depth++;
        else if (c === ']') depth--;
        if (depth > 0) i++;
      }
      if (depth !== 0) continue;
      const spec = formula.slice(specStart, i);
      i++; // skip matching ]
      const resolved = resolveStructuredReference(
        '',
        spec,
        sheet,
        undefined,
        editingRow,
        sheet.id,
        () => evaluated,
        editingCol,
      );
      if (!('error' in resolved) && resolved.sheet.id === sheet.id) {
        highlights.push({
          ...resolved.range,
          color: getColor(`[${spec}]`),
        });
      }
      continue;
    }

    if (/[A-Za-z_$]/.test(ch)) {
      const start = i;
      while (i < formula.length && /[A-Za-z0-9_$.]/.test(formula[i])) i++;
      const ident = formula.slice(start, i);

      // Structured reference: TableName[...]
      if (i < formula.length && formula[i] === '[') {
        i++; // skip outer [
        const specStart = i;
        let depth = 1;
        while (i < formula.length && depth > 0) {
          const c = formula[i];
          if (c === "'" && i + 1 < formula.length && "[]#'@".includes(formula[i + 1])) {
            i += 2;
            continue;
          }
          if (c === '[') depth++;
          else if (c === ']') depth--;
          if (depth > 0) i++;
        }
        const spec = depth === 0 ? formula.slice(specStart, i) : '';
        if (depth === 0) i++; // skip matching ]
        const resolved = resolveStructuredReference(
          ident,
          spec,
          sheet,
          undefined,
          editingRow,
          sheet.id,
          () => evaluated,
        );
        if (!('error' in resolved) && resolved.sheet.id === sheet.id) {
          highlights.push({
            ...resolved.range,
            color: getColor(`${ident}[${spec}]`),
          });
        }
        continue;
      }

      // Skip function calls
      let look = i;
      while (look < formula.length && /\s/.test(formula[look])) look++;
      if (formula[look] === '(') continue;

      // Range ref A1:B5 or spill ref A1# or single ref A1
      const startRef = parseCellRef(ident);
      if (startRef) {
        if (formula[i] === '#') {
          i++;
          const anchorKey = cellKey(startRef.row, startRef.col);
          const spill = spillRanges[anchorKey];
          const color = getColor(`${ident}#`);
          if (spill) {
            highlights.push({
              minRow: spill.minRow,
              maxRow: spill.maxRow,
              minCol: spill.minCol,
              maxCol: spill.maxCol,
              color,
            });
          } else {
            highlights.push({
              minRow: startRef.row,
              maxRow: startRef.row,
              minCol: startRef.col,
              maxCol: startRef.col,
              color,
            });
          }
          continue;
        }
        if (formula[i] === ':') {
          const colonIdx = i;
          let j = i + 1;
          while (j < formula.length && /[A-Za-z0-9_$]/.test(formula[j])) j++;
          const endIdent = formula.slice(colonIdx + 1, j);
          const endRef = parseCellRef(endIdent);
          if (endRef) {
            i = j;
            highlights.push({
              minRow: Math.min(startRef.row, endRef.row),
              maxRow: Math.max(startRef.row, endRef.row),
              minCol: Math.min(startRef.col, endRef.col),
              maxCol: Math.max(startRef.col, endRef.col),
              color: getColor(`${ident}:${endIdent}`),
            });
            continue;
          }
        }
        highlights.push({
          minRow: startRef.row,
          maxRow: startRef.row,
          minCol: startRef.col,
          maxCol: startRef.col,
          color: getColor(ident),
        });
        continue;
      }

      const prevCh = start > 0 ? formula[start - 1] : '';
      if (prevCh === '!' || prevCh === '.') {
        continue;
      }

      // Bare table reference on the active sheet
      if (findTableByName(ident, sheet)) {
        const resolved = resolveStructuredReference(
          ident,
          '',
          sheet,
          undefined,
          editingRow,
          sheet.id,
          () => evaluated,
        );
        if (!('error' in resolved) && resolved.sheet.id === sheet.id) {
          highlights.push({
            ...resolved.range,
            color: getColor(ident),
          });
        }
        continue;
      }

      // Named range referencing the active sheet
      const namedRange = findNamedRangeByName(ident, workbook);
      if (namedRange && namedRange.sheetId === sheet.id) {
        highlights.push({
          ...namedRange.range,
          color: getColor(namedRange.name),
        });
      }
      continue;
    }

    i++;
  }
  return highlights;
}

interface SpreadsheetGridProps {
  sheet: SheetData;
  evaluated: Record<string, EvalValue>;
  spilledFrom: Record<string, string>;
  spillRanges: Record<string, SpillRangeInfo>;
  spillErrors: Record<string, string>;
  selection: SelectionRange;
  selectedCols?: number[];
  selectedRows?: number[];
  editingCell: CellAddress | null;
  editValue: string;
  pendingCaret: { pos: number; seq: number; target: 'cell' | 'bar' } | null;
  onSelect: (range: SelectionRange) => void;
  onSelectColumns?: (cols: number[], anchorCol: number) => void;
  onSelectRows?: (rows: number[], anchorRow: number) => void;
  onStartEdit: (addr: CellAddress, initialValue?: string) => void;
  onEditChange: (value: string) => void;
  onCellInputFocus: () => void;
  onCellCaretChange: (start: number, end: number) => void;
  onFormulaCellPointerDown: (addr: CellAddress, shiftKey: boolean) => void;
  onFormulaCellPointerDrag: (addr: CellAddress) => void;
  onFormulaCellPointerEnd: () => void;
  onCommitEdit: (move?: 'down' | 'up' | 'right' | 'left' | 'stay') => void;
  onCancelEdit: () => void;
  onEditKeyDown?: (e: React.KeyboardEvent<HTMLInputElement>) => boolean;
  onResizeCol: (col: number, width: number) => void;
  onResizeRow?: (row: number, height: number) => void;
  onFillRange: (source: NormalizedRange, target: NormalizedRange) => void;
  onMoveRange?: (source: NormalizedRange, destAnchor: CellAddress) => void;
  onMovePivot?: (pivotId: string, anchor: CellAddress) => void;
  onRequestExpandRows: () => void;
  onRequestExpandCols: () => void;
  autoFilter?: SheetAutoFilter;
  hiddenRows?: Set<number>;
  onOpenFilterMenu?: (col: number, anchorRect: DOMRect) => void;
  selectedChartId?: string | null;
  selectedChartRange?: NormalizedRange | null;
  selectedPivotRange?: NormalizedRange | null;
  onSelectChart?: (chartId: string | null) => void;
  onEditChart?: (chartId: string) => void;
  onDuplicateChart?: (chartId: string) => void;
  onDeleteChart?: (chartId: string) => void;
  onCommitChartLayout?: (chartId: string, layout: ChartLayout) => void;
  onCellContextMenu?: (e: React.MouseEvent, addr: CellAddress) => void;
  onColHeaderContextMenu?: (e: React.MouseEvent, col: number) => void;
  onRowHeaderContextMenu?: (e: React.MouseEvent, row: number) => void;
  onCornerContextMenu?: (e: React.MouseEvent) => void;
  onChartContextMenu?: (e: React.MouseEvent, chartId: string) => void;
  selectedTextBoxId?: string | null;
  editingTextBoxId?: string | null;
  onSelectTextBox?: (id: string | null) => void;
  onStartEditTextBox?: (id: string) => void;
  onStopEditTextBox?: () => void;
  onUpdateTextBox?: (id: string, next: DashboardTextBox) => void;
  onCopyTextBox?: (id: string) => void;
  onDuplicateTextBox?: (id: string) => void;
  onDeleteTextBox?: (id: string) => void;
  onCommitTextBoxLayout?: (id: string, layout: ChartLayout) => void;
  onTextBoxContextMenu?: (e: React.MouseEvent, id: string) => void;
  onQuickAddTableColumn?: (tableId: string) => void;
  onOpenTableFormatMenu?: (tableId: string, col: number, anchorRect: DOMRect) => void;
  dropdowns?: CellDropdown[];
  onOpenCellDropdown?: (addr: CellAddress, dropdownId: string, anchorRect: DOMRect) => void;
  comments?: Record<string, CellCommentThread>;
  onCommentCellEnter?: (addr: CellAddress, anchorRect: DOMRect) => void;
  onCommentCellLeave?: () => void;
  onEditLink?: (addr: CellAddress) => void;
  onRemoveLink?: (addr: CellAddress) => void;
  editSelectAllSeq?: number;
  /** Grid zoom percentage (50–200, default 100) */
  zoom?: number;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  /** When true, grid operates purely as a visual range/cell picker (no editing, fill handle, or chart drags) */
  isPickingRange?: boolean;
}

interface TouchDragState {
  mode:
    | 'longpress-pending'
    | 'longpress-select'
    | 'handle-start'
    | 'handle-end'
    | 'formula'
    | 'resize-col'
    | 'resize-row';
  startX: number;
  startY: number;
  lastX: number;
  lastY: number;
  timer: number | null;
  anchor: CellAddress;
  wasAlreadyActiveSingle?: boolean;
  col?: number;
  colStartW?: number;
  row?: number;
  rowStartH?: number;
  lastCellKey?: string;
  containerRect?: DOMRect | null;
}

const ROW_HEADER_WIDTH = 48;

function binarySearchOffset(offsets: number[], pos: number): number {
  const len = offsets.length;
  if (len === 0) return -1;
  if (pos <= 0) return 0;
  if (pos >= offsets[len - 1]) return len - 1;
  let lo = 0;
  let hi = len - 1;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (offsets[mid] <= pos) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = React.memo(({
  sheet,
  evaluated,
  spilledFrom,
  spillRanges,
  spillErrors,
  selection,
  selectedCols,
  selectedRows,
  editingCell,
  editValue,
  pendingCaret,
  onSelect,
  onSelectColumns,
  onSelectRows,
  onStartEdit,
  onEditChange,
  onCellInputFocus,
  onCellCaretChange,
  onFormulaCellPointerDown,
  onFormulaCellPointerDrag,
  onFormulaCellPointerEnd,
  onCommitEdit,
  onCancelEdit,
  onEditKeyDown,
  onResizeCol,
  onResizeRow,
  onFillRange,
  onMoveRange,
  onMovePivot,
  onRequestExpandRows,
  onRequestExpandCols,
  autoFilter,
  hiddenRows,
  onOpenFilterMenu,
  selectedChartId = null,
  selectedChartRange = null,
  selectedPivotRange = null,
  onSelectChart,
  onEditChart,
  onDuplicateChart,
  onDeleteChart,
  onCommitChartLayout,
  workbook,
  evalCache,
  isPickingRange = false,
  onCellContextMenu,
  onColHeaderContextMenu,
  onRowHeaderContextMenu,
  onCornerContextMenu,
  onChartContextMenu,
  selectedTextBoxId = null,
  editingTextBoxId = null,
  onSelectTextBox,
  onStartEditTextBox,
  onStopEditTextBox,
  onUpdateTextBox,
  onCopyTextBox,
  onDuplicateTextBox,
  onDeleteTextBox,
  onCommitTextBoxLayout,
  onTextBoxContextMenu,
  onQuickAddTableColumn,
  onOpenTableFormatMenu,
  dropdowns,
  onOpenCellDropdown,
  comments,
  onCommentCellEnter,
  onCommentCellLeave,
  onEditLink,
  onRemoveLink,
  editSelectAllSeq = 0,
  zoom = 100,
}) => {
  const dropdownById = useMemo(() => {
    const map = new Map<
      string,
      { dropdown: CellDropdown; optionsByLower: Map<string, CellDropdown['options'][number]> }
    >();
    if (!dropdowns) return map;
    for (const dd of dropdowns) {
      const optionsByLower = new Map<string, CellDropdown['options'][number]>();
      for (const opt of dd.options) {
        const key = opt.label.trim().toLowerCase();
        if (key && !optionsByLower.has(key)) optionsByLower.set(key, opt);
      }
      map.set(dd.id, { dropdown: dd, optionsByLower });
    }
    return map;
  }, [dropdowns]);
  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const [draggingSelect, setDraggingSelect] = useState(false);
  const [draggingFormulaRef, setDraggingFormulaRef] = useState(false);
  const [fillTarget, setFillTarget] = useState<NormalizedRange | null>(null);
  const [isDraggingFill, setIsDraggingFill] = useState(false);
  const [moveDrag, setMoveDrag] = useState<{
    kind: 'cells' | 'pivot';
    source: NormalizedRange;
    grabOffsetRow: number;
    grabOffsetCol: number;
    destAnchor: CellAddress;
    pivotId?: string;
    pivotName?: string;
  } | null>(null);
  const moveDragRef = useRef<{
    kind: 'cells' | 'pivot';
    source: NormalizedRange;
    grabOffsetRow: number;
    grabOffsetCol: number;
    destAnchor: CellAddress;
    pivotId?: string;
    pivotName?: string;
  } | null>(null);
  const [isTouchSelecting, setIsTouchSelecting] = useState(false);
  const [isTouch, setIsTouch] = useState<boolean>(() =>
    typeof window !== 'undefined' && typeof window.matchMedia === 'function'
      ? window.matchMedia('(pointer: coarse)').matches
      : false,
  );
  const resizingRef = useRef<{ col: number; startX: number; startW: number } | null>(null);
  const draggingColAnchorRef = useRef<number | null>(null);
  const suppressColClickUntilRef = useRef<number>(0);
  const resizingRowRef = useRef<{ row: number; startY: number; startH: number } | null>(null);
  const draggingRowAnchorRef = useRef<number | null>(null);
  const suppressRowClickUntilRef = useRef<number>(0);
  const suppressNextScrollRef = useRef<boolean>(false);
  const touchRef = useRef<TouchDragState | null>(null);
  const touchRafRef = useRef<number | null>(null);
  const touchLastFrameTimeRef = useRef<number>(0);
  const suppressMouseUntilRef = useRef<number>(0);
  const lastSelectAllSeqRef = useRef<number>(editSelectAllSeq);

  const isFormulaMode = editingCell !== null && editValue.startsWith('=');
  const refHighlights = useMemo(
    () =>
      isFormulaMode
        ? parseFormulaRefHighlights(
            editValue,
            spillRanges,
            sheet,
            editingCell?.row ?? -1,
            evaluated,
            editingCell?.col ?? -1,
            workbook,
          )
        : [],
    [
      isFormulaMode,
      editValue,
      spillRanges,
      sheet,
      editingCell?.row,
      editingCell?.col,
      evaluated,
      workbook,
    ],
  );

  // Detect coarse pointer (touch devices) reactively
  useEffect(() => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return;
    const mq = window.matchMedia('(pointer: coarse)');
    const onChange = (e: MediaQueryListEvent) => setIsTouch(e.matches);
    setIsTouch(mq.matches);
    if (mq.addEventListener) {
      mq.addEventListener('change', onChange);
      return () => mq.removeEventListener('change', onChange);
    }
    return undefined;
  }, []);

  // Highlight the full dynamic array spill boundary when the active cell is an anchor or spilled child
  const activeSpillRange = useMemo(() => {
    const activeKey = cellKey(selection.start.row, selection.start.col);
    if (spillRanges[activeKey]) return spillRanges[activeKey];
    const owner = spilledFrom[activeKey];
    if (owner && spillRanges[owner]) return spillRanges[owner];
    return null;
  }, [selection.start.row, selection.start.col, spillRanges, spilledFrom]);

  const norm = useMemo(() => normalizeRange(selection), [selection]);
  const selectedColSet = useMemo(
    () => (selectedCols && selectedCols.length > 0 ? new Set(selectedCols) : null),
    [selectedCols],
  );
  const selectedRowSet = useMemo(
    () => (selectedRows && selectedRows.length > 0 ? new Set(selectedRows) : null),
    [selectedRows],
  );
  const cols = useMemo(() => Array.from({ length: sheet.colCount }, (_, i) => i), [sheet.colCount]);
  const colLetters = useMemo(() => cols.map((c) => colIndexToLetter(c)), [cols]);
  const rows = useMemo(() => Array.from({ length: sheet.rowCount }, (_, i) => i), [sheet.rowCount]);
  const mergeLookup = useMemo(() => buildMergeLookup(sheet.merges), [sheet.merges]);
  const conditionalFormatMap = useMemo(
    () => evaluateConditionalFormats(sheet, evaluated, workbook, evalCache),
    [sheet, evaluated, workbook, evalCache],
  );
  const pivotBoundsList = useMemo(
    () => (sheet.pivots && sheet.pivots.length > 0 ? sheet.pivots.map(getPivotBounds) : []),
    [sheet.pivots],
  );

  const [copiedLinkUrl, setCopiedLinkUrl] = useState<string | null>(null);
  const [linkPopoverRect, setLinkPopoverRect] = useState<{
    top: number;
    left: number;
    placement: 'below' | 'above';
  } | null>(null);
  const copyTimerRef = useRef<number | null>(null);

  useEffect(() => {
    return () => {
      if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
    };
  }, []);

  const isSingleCellSelection =
    (selectedColSet === null || selectedColSet.size === 0) &&
    (selectedRowSet === null || selectedRowSet.size === 0) &&
    norm.minRow === norm.maxRow &&
    norm.minCol === norm.maxCol;

  const activeCellLink = useMemo(() => {
    if (!isSingleCellSelection || editingCell || isPickingRange || isFormulaMode) return null;
    const k = cellKey(selection.start.row, selection.start.col);
    const cell = sheet.cells[k];
    if (!cell) return null;
    const val = evaluated[k];
    const display = formatDisplayValue(val, cell.style);
    return resolveCellLink(cell, display, sheet, evaluated, workbook, evalCache);
  }, [
    isSingleCellSelection,
    editingCell,
    isPickingRange,
    isFormulaMode,
    selection.start.row,
    selection.start.col,
    sheet,
    evaluated,
    workbook,
    evalCache,
  ]);

  const showGridlines = sheet.showGridlines !== false;
  const showHeaders = sheet.showHeaders !== false;
  const rowHeaderW = showHeaders ? ROW_HEADER_WIDTH : 0;
  const headerH = showHeaders ? (isTouch ? 34 : 28) : 0;
  const zoomScale = Math.max(0.5, Math.min(2, zoom / 100));
  const defaultRowH = isTouch ? 36 : DEFAULT_ROW_HEIGHT;

  useEffect(() => {
    if (!activeCellLink) {
      setLinkPopoverRect(null);
      return;
    }
    const container = containerRef.current;
    if (!container) {
      setLinkPopoverRect(null);
      return;
    }
    const activeKey = cellKey(selection.start.row, selection.start.col);
    let rafId: number | null = null;
    const updatePosition = () => {
      rafId = null;
      const td = container.querySelector(`[data-cell="${activeKey}"]`) as HTMLElement | null;
      if (!td) {
        setLinkPopoverRect((prev) => (prev === null ? prev : null));
        return;
      }
      const cRect = container.getBoundingClientRect();
      const tRect = td.getBoundingClientRect();
      const visible =
        tRect.bottom > cRect.top + headerH * zoomScale &&
        tRect.top < cRect.bottom &&
        tRect.right > cRect.left + rowHeaderW * zoomScale &&
        tRect.left < cRect.right;
      if (!visible) {
        setLinkPopoverRect((prev) => (prev === null ? prev : null));
        return;
      }
      const popoverH = 38;
      const spaceBelow = window.innerHeight - tRect.bottom;
      const placement: 'below' | 'above' =
        spaceBelow < popoverH + 20 && tRect.top > popoverH + 20 ? 'above' : 'below';
      const top = placement === 'below' ? tRect.bottom + 4 : tRect.top - popoverH - 4;
      const maxLeft = Math.max(8, window.innerWidth - 316);
      const left = Math.min(Math.max(8, tRect.left), maxLeft);
      setLinkPopoverRect((prev) =>
        prev && prev.top === top && prev.left === left && prev.placement === placement
          ? prev
          : { top, left, placement },
      );
    };
    const scheduleUpdate = () => {
      if (rafId !== null) return;
      rafId = window.requestAnimationFrame(updatePosition);
    };

    updatePosition();
    container.addEventListener('scroll', scheduleUpdate, { passive: true });
    window.addEventListener('resize', scheduleUpdate);
    return () => {
      if (rafId !== null) window.cancelAnimationFrame(rafId);
      container.removeEventListener('scroll', scheduleUpdate);
      window.removeEventListener('resize', scheduleUpdate);
    };
  }, [activeCellLink, selection.start.row, selection.start.col, sheet.colWidths, sheet.rowHeights, headerH, rowHeaderW, zoomScale]);

  // Precomputed cumulative pixel offsets enable O(log N) layout-free touch hit-testing
  const colOffsets = useMemo(() => {
    const out: number[] = new Array(sheet.colCount);
    let acc = 0;
    for (let c = 0; c < sheet.colCount; c++) {
      acc += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
      out[c] = acc;
    }
    return out;
  }, [sheet.colCount, sheet.colWidths]);

  const { rowOffsets, visibleRowIndices } = useMemo(() => {
    const offsets: number[] = [];
    const indices: number[] = [];
    let acc = 0;
    for (let r = 0; r < sheet.rowCount; r++) {
      if (hiddenRows?.has(r)) continue;
      acc += sheet.rowHeights[r] ?? defaultRowH;
      offsets.push(acc);
      indices.push(r);
    }
    return { rowOffsets: offsets, visibleRowIndices: indices };
  }, [sheet.rowCount, sheet.rowHeights, hiddenRows, defaultRowH]);

  const frozenRows = Math.max(
    0,
    Math.min(Math.floor(sheet.frozenRows || 0), Math.max(0, sheet.rowCount - 1)),
  );
  const frozenCols = Math.max(
    0,
    Math.min(Math.floor(sheet.frozenCols || 0), Math.max(0, sheet.colCount - 1)),
  );

  const {
    frozenRowTops,
    totalFrozenRowHeight,
    lastVisibleFrozenRow,
    frozenVisibleRowHeights,
  } = useMemo(() => {
    const tops: Record<number, number> = {};
    const visHeights: { rowIdx: number; endY: number }[] = [];
    let acc = 0;
    let lastVis = -1;
    let visIdx = 0;
    for (let r = 0; r < sheet.rowCount; r++) {
      if (hiddenRows?.has(r)) continue;
      if (r >= frozenRows) break;
      tops[r] = headerH + acc;
      acc += sheet.rowHeights[r] ?? defaultRowH;
      visHeights.push({ rowIdx: visIdx, endY: acc });
      lastVis = r;
      visIdx++;
    }
    return {
      frozenRowTops: tops,
      totalFrozenRowHeight: acc,
      lastVisibleFrozenRow: lastVis,
      frozenVisibleRowHeights: visHeights,
    };
  }, [frozenRows, hiddenRows, headerH, sheet.rowCount, sheet.rowHeights, defaultRowH]);

  const { frozenColLefts, totalFrozenColWidth, frozenColEnds } = useMemo(() => {
    const lefts: Record<number, number> = {};
    const ends: number[] = [];
    let acc = 0;
    for (let c = 0; c < frozenCols; c++) {
      lefts[c] = rowHeaderW + acc;
      acc += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
      ends.push(acc);
    }
    return { frozenColLefts: lefts, totalFrozenColWidth: acc, frozenColEnds: ends };
  }, [frozenCols, sheet.colWidths, rowHeaderW]);

  const totalWidth =
    rowHeaderW + (colOffsets.length > 0 ? colOffsets[colOffsets.length - 1] : 0);

  // Keep latest callbacks/state/geometry accessible to global touch listeners without re-binding
  const latestRef = useRef({
    onSelect,
    onStartEdit,
    onFormulaCellPointerDrag,
    onFormulaCellPointerEnd,
    onResizeCol,
    onResizeRow,
    selection,
    norm,
    colOffsets,
    rowOffsets,
    visibleRowIndices,
    colLetters,
    headerH,
    rowHeaderW,
    zoomScale,
    frozenRows,
    frozenCols,
    totalFrozenRowHeight,
    totalFrozenColWidth,
    frozenVisibleRowHeights,
    frozenColEnds,
    isPickingRange,
  });
  latestRef.current = {
    onSelect,
    onStartEdit,
    onFormulaCellPointerDrag,
    onFormulaCellPointerEnd,
    onResizeCol,
    onResizeRow,
    selection,
    norm,
    colOffsets,
    rowOffsets,
    visibleRowIndices,
    colLetters,
    headerH,
    rowHeaderW,
    zoomScale,
    frozenRows,
    frozenCols,
    totalFrozenRowHeight,
    totalFrozenColWidth,
    frozenVisibleRowHeights,
    frozenColEnds,
    isPickingRange,
  };

  useEffect(() => {
    if (editingCell && inputRef.current) {
      const el = inputRef.current;
      el.focus();
      if (el.type === 'text' || el.type === 'search') {
        const len = el.value.length;
        if (lastSelectAllSeqRef.current !== editSelectAllSeq) {
          lastSelectAllSeqRef.current = editSelectAllSeq;
          el.setSelectionRange(0, len);
          onCellCaretChange(0, len);
        } else {
          el.setSelectionRange(len, len);
          onCellCaretChange(len, len);
        }
      } else {
        // Immediately pop open the native calendar/time picker on double-click / double-tap
        const pickerEl = el as HTMLInputElement & { showPicker?: () => void };
        if (typeof pickerEl.showPicker === 'function') {
          try {
            pickerEl.showPicker();
          } catch {
            // Browsers may block programmatic showPicker without a direct gesture — input stays focused
          }
        }
      }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editingCell]);

  // Restore focus and caret inside inline cell editor after clicking a formula reference
  useEffect(() => {
    if (pendingCaret && pendingCaret.target === 'cell' && inputRef.current) {
      const el = inputRef.current;
      el.focus();
      if (el.type === 'text' || el.type === 'search') {
        el.setSelectionRange(pendingCaret.pos, pendingCaret.pos);
      }
    }
  }, [pendingCaret]);

  // Keep active selection edge scrolled into view when navigating via keyboard
  useEffect(() => {
    if (touchRef.current) return; // avoid fighting touch drag auto-scroll
    if (suppressNextScrollRef.current) {
      suppressNextScrollRef.current = false;
      return;
    }
    if (!containerRef.current) return;
    const endMerge = findMergeAt(sheet.merges, selection.end.row, selection.end.col);
    const key = endMerge
      ? cellKey(endMerge.minRow, endMerge.minCol)
      : cellKey(selection.end.row, selection.end.col);
    const el = containerRef.current.querySelector(`[data-cell="${key}"]`) as HTMLElement | null;
    if (el) {
      el.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }, [selection.end.row, selection.end.col, sheet.merges]);

  const activePivotObj = useMemo<SheetPivotTable | null>(() => {
    if (!selectedPivotRange || !sheet.pivots || sheet.pivots.length === 0) return null;
    const exact = sheet.pivots.find((p) => {
      const b = getPivotBounds(p);
      return (
        b.minRow === selectedPivotRange.minRow &&
        b.minCol === selectedPivotRange.minCol &&
        b.maxRow === selectedPivotRange.maxRow &&
        b.maxCol === selectedPivotRange.maxCol
      );
    });
    return exact ?? findPivotAt(sheet.pivots, selectedPivotRange.minRow, selectedPivotRange.minCol) ?? null;
  }, [selectedPivotRange, sheet.pivots]);

  const movePreview = useMemo(() => {
    if (!moveDrag) return null;
    const h = moveDrag.source.maxRow - moveDrag.source.minRow + 1;
    const w = moveDrag.source.maxCol - moveDrag.source.minCol + 1;
    const maxAnchorRow = Math.max(0, sheet.rowCount - h);
    const maxAnchorCol = Math.max(0, sheet.colCount - w);
    const minRow = Math.max(0, Math.min(maxAnchorRow, moveDrag.destAnchor.row));
    const minCol = Math.max(0, Math.min(maxAnchorCol, moveDrag.destAnchor.col));
    const destRange: NormalizedRange = {
      minRow,
      maxRow: minRow + h - 1,
      minCol,
      maxCol: minCol + w - 1,
    };
    const isSameSpot =
      destRange.minRow === moveDrag.source.minRow &&
      destRange.minCol === moveDrag.source.minCol;

    let blockedReason: string | null = null;
    let willOverwrite = false;

    if (!isSameSpot) {
      if (moveDrag.kind === 'pivot' && moveDrag.pivotId) {
        const chk = checkPivotDestinationOverlap(
          sheet,
          { row: minRow, col: minCol },
          moveDrag.pivotId,
          destRange,
        );
        if (chk.overlapsPivot) {
          blockedReason = `Overlaps "${chk.overlapsPivot.name}"`;
        } else if (chk.hasExistingData) {
          willOverwrite = true;
        }
      } else if (moveDrag.kind === 'cells' && sheet.pivots && sheet.pivots.length > 0) {
        const hit = sheet.pivots.find((p) => rangesOverlap(destRange, getPivotBounds(p)));
        if (hit) {
          blockedReason = `Blocked: pivot "${hit.name}"`;
        }
      }
    }

    const startRef = `${colIndexToLetter(destRange.minCol)}${destRange.minRow + 1}`;
    const endRef = `${colIndexToLetter(destRange.maxCol)}${destRange.maxRow + 1}`;
    const rangeLabel = h === 1 && w === 1 ? startRef : `${startRef}:${endRef}`;
    const badgeText = blockedReason
      ? blockedReason
      : isSameSpot
        ? moveDrag.kind === 'pivot'
          ? `Drag to move "${moveDrag.pivotName || 'Pivot'}"`
          : rangeLabel
        : moveDrag.kind === 'pivot'
          ? willOverwrite
            ? `Move → ${startRef} (overwrites data)`
            : `Move pivot → ${startRef}`
          : `Move → ${rangeLabel}`;

    return {
      destRange,
      isSameSpot,
      blockedReason,
      willOverwrite,
      badgeText,
    };
  }, [moveDrag, sheet]);

  const updateMoveTargetCell = (r: number, c: number) => {
    const cur = moveDragRef.current;
    if (!cur) return;
    const h = cur.source.maxRow - cur.source.minRow + 1;
    const w = cur.source.maxCol - cur.source.minCol + 1;
    const maxAnchorRow = Math.max(0, sheet.rowCount - h);
    const maxAnchorCol = Math.max(0, sheet.colCount - w);
    const nextRow = Math.max(0, Math.min(maxAnchorRow, r - cur.grabOffsetRow));
    const nextCol = Math.max(0, Math.min(maxAnchorCol, c - cur.grabOffsetCol));
    if (nextRow === cur.destAnchor.row && nextCol === cur.destAnchor.col) return;
    const updated = { ...cur, destAnchor: { row: nextRow, col: nextCol } };
    moveDragRef.current = updated;
    setMoveDrag(updated);
  };

  useEffect(() => {
    const handlePointerUp = () => {
      const pendingMove = moveDragRef.current;
      if (pendingMove) {
        moveDragRef.current = null;
        setMoveDrag(null);
        const h = pendingMove.source.maxRow - pendingMove.source.minRow + 1;
        const w = pendingMove.source.maxCol - pendingMove.source.minCol + 1;
        const maxAnchorRow = Math.max(0, sheet.rowCount - h);
        const maxAnchorCol = Math.max(0, sheet.colCount - w);
        const destAnchor: CellAddress = {
          row: Math.max(0, Math.min(maxAnchorRow, pendingMove.destAnchor.row)),
          col: Math.max(0, Math.min(maxAnchorCol, pendingMove.destAnchor.col)),
        };
        const moved =
          destAnchor.row !== pendingMove.source.minRow ||
          destAnchor.col !== pendingMove.source.minCol;
        if (moved) {
          if (pendingMove.kind === 'pivot' && pendingMove.pivotId && onMovePivot) {
            onMovePivot(pendingMove.pivotId, destAnchor);
          } else if (pendingMove.kind === 'cells' && onMoveRange) {
            onMoveRange(pendingMove.source, destAnchor);
          }
        }
      }
      if (isDraggingFill && fillTarget) {
        onFillRange(norm, fillTarget);
      }
      if (draggingFormulaRef) {
        setDraggingFormulaRef(false);
        onFormulaCellPointerEnd();
      }
      setDraggingSelect(false);
      setIsDraggingFill(false);
      setFillTarget(null);
      draggingColAnchorRef.current = null;
      draggingRowAnchorRef.current = null;
      if (resizingRef.current) {
        suppressColClickUntilRef.current = Date.now() + 250;
        resizingRef.current = null;
      }
      if (resizingRowRef.current) {
        suppressRowClickUntilRef.current = Date.now() + 250;
        resizingRowRef.current = null;
      }
    };

    const handlePointerMove = (e: MouseEvent) => {
      const scale = latestRef.current.zoomScale;
      if (resizingRef.current) {
        const delta = (e.clientX - resizingRef.current.startX) / scale;
        const nextW = Math.max(56, Math.min(480, Math.round(resizingRef.current.startW + delta)));
        onResizeCol(resizingRef.current.col, nextW);
      } else if (resizingRowRef.current && onResizeRow) {
        const delta = (e.clientY - resizingRowRef.current.startY) / scale;
        const nextH = Math.max(20, Math.min(240, Math.round(resizingRowRef.current.startH + delta)));
        onResizeRow(resizingRowRef.current.row, nextH);
      } else if (moveDragRef.current && containerRef.current) {
        // Gentle edge auto-scroll while dragging cells or a pivot table
        const rect = containerRef.current.getBoundingClientRect();
        const edge = 36;
        const step = 18;
        if (e.clientY > rect.bottom - edge) containerRef.current.scrollTop += step;
        else if (e.clientY < rect.top + edge + headerH * scale) containerRef.current.scrollTop -= step;
        if (e.clientX > rect.right - edge) containerRef.current.scrollLeft += step;
        else if (e.clientX < rect.left + edge + latestRef.current.rowHeaderW * scale) {
          containerRef.current.scrollLeft -= step;
        }
      }
    };

    const handleDragEscape = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && moveDragRef.current) {
        e.preventDefault();
        e.stopPropagation();
        moveDragRef.current = null;
        setMoveDrag(null);
      }
    };

    window.addEventListener('mouseup', handlePointerUp);
    window.addEventListener('mousemove', handlePointerMove);
    window.addEventListener('keydown', handleDragEscape, true);
    return () => {
      window.removeEventListener('mouseup', handlePointerUp);
      window.removeEventListener('mousemove', handlePointerMove);
      window.removeEventListener('keydown', handleDragEscape, true);
    };
  }, [
    isDraggingFill,
    fillTarget,
    norm,
    sheet.rowCount,
    sheet.colCount,
    draggingFormulaRef,
    onFillRange,
    onMoveRange,
    onMovePivot,
    onResizeCol,
    onResizeRow,
    onFormulaCellPointerEnd,
    headerH,
  ]);

  // Global touch move/end/cancel handlers: zero-layout coordinate hit-testing + unified rAF loop for 60/120fps responsiveness
  useEffect(() => {
    const stopTouchRaf = () => {
      if (touchRafRef.current !== null) {
        window.cancelAnimationFrame(touchRafRef.current);
        touchRafRef.current = null;
      }
      touchLastFrameTimeRef.current = 0;
    };

    const coordsFromTouchPoint = (
      state: TouchDragState,
      clientX: number,
      clientY: number,
    ): CellAddress | null => {
      const container = containerRef.current;
      if (!container) return null;
      const rect = state.containerRect ?? container.getBoundingClientRect();
      state.containerRect = rect;
      const {
        colOffsets: cOff,
        rowOffsets: rOff,
        visibleRowIndices: vRows,
        headerH: hdrH,
        rowHeaderW: rHdrW,
        zoomScale: zScale,
        frozenRows: fRows,
        frozenCols: fCols,
        totalFrozenRowHeight: fRowH,
        totalFrozenColWidth: fColW,
        frozenVisibleRowHeights: fRowEnds,
        frozenColEnds: fColEnds,
      } = latestRef.current;
      if (cOff.length === 0 || rOff.length === 0) return null;

      // Respect sticky frozen columns if finger hovers over them
      const relX = (clientX - rect.left) / zScale - rHdrW;
      let col: number;
      if (fCols > 0 && relX >= 0 && relX < fColW) {
        col = binarySearchOffset(fColEnds, relX);
      } else {
        const gridX = relX + container.scrollLeft / zScale;
        col = binarySearchOffset(cOff, gridX);
      }

      // Respect sticky frozen rows if finger hovers over them
      const relY = (clientY - rect.top) / zScale - hdrH;
      let rowIdx: number;
      if (fRows > 0 && relY >= 0 && relY < fRowH && fRowEnds.length > 0) {
        const hit = fRowEnds.find((entry) => relY < entry.endY);
        rowIdx = hit ? hit.rowIdx : fRowEnds[fRowEnds.length - 1].rowIdx;
      } else {
        const gridY = relY + container.scrollTop / zScale;
        rowIdx = binarySearchOffset(rOff, gridY);
      }

      if (col < 0 || rowIdx < 0) return null;
      return { row: vRows[rowIdx], col };
    };

    const applyTouchCellAt = (state: TouchDragState, clientX: number, clientY: number) => {
      const coords = coordsFromTouchPoint(state, clientX, clientY);
      if (!coords) return;
      const colLetter = latestRef.current.colLetters[coords.col] ?? '';
      const k = `${colLetter}${coords.row + 1}`;
      if (k === state.lastCellKey) return;
      state.lastCellKey = k;

      if (state.mode === 'formula') {
        latestRef.current.onFormulaCellPointerDrag(coords);
      } else if (state.mode === 'handle-start') {
        latestRef.current.onSelect({ start: coords, end: state.anchor });
      } else {
        latestRef.current.onSelect({ start: state.anchor, end: coords });
      }
    };

    const stepTouchFrame = (now: number) => {
      touchRafRef.current = null;
      const state = touchRef.current;
      const container = containerRef.current;
      if (!state || !container) return;

      if (state.mode === 'resize-col' && state.col !== undefined && state.colStartW !== undefined) {
        const delta = (state.lastX - state.startX) / latestRef.current.zoomScale;
        const nextW = Math.max(56, Math.min(480, Math.round(state.colStartW + delta)));
        latestRef.current.onResizeCol(state.col, nextW);
        return;
      }

      if (state.mode === 'resize-row' && state.row !== undefined && state.rowStartH !== undefined) {
        const delta = (state.lastY - state.startY) / latestRef.current.zoomScale;
        const nextH = Math.max(20, Math.min(240, Math.round(state.rowStartH + delta)));
        latestRef.current.onResizeRow?.(state.row, nextH);
        return;
      }

      if (
        state.mode !== 'handle-start' &&
        state.mode !== 'handle-end' &&
        state.mode !== 'longpress-select' &&
        state.mode !== 'formula'
      ) {
        return;
      }

      // Compute smooth delta-time auto-scroll near viewport edges (no DOM query inside loop)
      const rect = state.containerRect ?? container.getBoundingClientRect();
      state.containerRect = rect;
      const edge = 44;
      const dt = touchLastFrameTimeRef.current > 0 ? Math.min(32, now - touchLastFrameTimeRef.current) : 16;
      const scale = dt / 16;
      let dx = 0;
      let dy = 0;
      if (state.lastX < rect.left + edge) {
        const depth = Math.min(edge, rect.left + edge - state.lastX);
        dx = -Math.max(3, Math.round((depth * 0.42 + (depth / edge) * 6) * scale));
      } else if (state.lastX > rect.right - edge) {
        const depth = Math.min(edge, state.lastX - (rect.right - edge));
        dx = Math.max(3, Math.round((depth * 0.42 + (depth / edge) * 6) * scale));
      }
      if (state.lastY < rect.top + edge) {
        const depth = Math.min(edge, rect.top + edge - state.lastY);
        dy = -Math.max(3, Math.round((depth * 0.42 + (depth / edge) * 6) * scale));
      } else if (state.lastY > rect.bottom - edge) {
        const depth = Math.min(edge, state.lastY - (rect.bottom - edge));
        dy = Math.max(3, Math.round((depth * 0.42 + (depth / edge) * 6) * scale));
      }

      if (dx !== 0 || dy !== 0) {
        const prevL = container.scrollLeft;
        const prevT = container.scrollTop;
        container.scrollLeft = prevL + dx;
        container.scrollTop = prevT + dy;
        applyTouchCellAt(state, state.lastX, state.lastY);
        if (container.scrollLeft !== prevL || container.scrollTop !== prevT) {
          touchLastFrameTimeRef.current = now;
          touchRafRef.current = window.requestAnimationFrame(stepTouchFrame);
          return;
        }
      } else {
        applyTouchCellAt(state, state.lastX, state.lastY);
      }

      touchLastFrameTimeRef.current = 0;
    };

    const scheduleTouchFrame = () => {
      if (touchRafRef.current !== null) return;
      touchRafRef.current = window.requestAnimationFrame(stepTouchFrame);
    };

    const clearTouchState = (state: TouchDragState | null) => {
      if (state?.timer !== null && state?.timer !== undefined) {
        window.clearTimeout(state.timer);
      }
      stopTouchRaf();
      touchRef.current = null;
      setIsTouchSelecting(false);
    };

    const handleTouchMove = (e: TouchEvent) => {
      const state = touchRef.current;
      if (!state) return;
      const touch = e.touches[0];
      if (!touch) return;
      state.lastX = touch.clientX;
      state.lastY = touch.clientY;

      if (state.mode === 'longpress-pending') {
        const dx = touch.clientX - state.startX;
        const dy = touch.clientY - state.startY;
        if (dx * dx + dy * dy > 64) {
          // User is scrolling — cancel long-press immediately so native scroll feels instant
          clearTouchState(state);
        }
        return;
      }

      e.preventDefault();
      scheduleTouchFrame();
    };

    const handleTouchEnd = (e: TouchEvent) => {
      const state = touchRef.current;
      if (!state) return;

      if (state.mode === 'longpress-pending') {
        const dx = state.lastX - state.startX;
        const dy = state.lastY - state.startY;
        const shouldStartEdit = state.wasAlreadyActiveSingle && dx * dx + dy * dy <= 64;
        const anchor = state.anchor;
        clearTouchState(state);
        if (shouldStartEdit && !latestRef.current.isPickingRange) {
          e.preventDefault();
          suppressMouseUntilRef.current = Date.now() + 500;
          latestRef.current.onStartEdit(anchor);
        }
        return;
      }

      // Flush final touch coordinate so very quick flick-selects never miss the last cell
      if (
        state.mode === 'handle-start' ||
        state.mode === 'handle-end' ||
        state.mode === 'longpress-select' ||
        state.mode === 'formula'
      ) {
        applyTouchCellAt(state, state.lastX, state.lastY);
      }

      const wasFormula = state.mode === 'formula';
      if (state.mode === 'resize-col') {
        suppressColClickUntilRef.current = Date.now() + 400;
      } else if (state.mode === 'resize-row') {
        suppressRowClickUntilRef.current = Date.now() + 400;
      }
      suppressMouseUntilRef.current = Date.now() + 500;
      clearTouchState(state);
      if (wasFormula) {
        latestRef.current.onFormulaCellPointerEnd();
      }
    };

    const handleTouchCancel = () => {
      const state = touchRef.current;
      if (!state) return;
      const wasFormula = state.mode === 'formula';
      clearTouchState(state);
      if (wasFormula) {
        latestRef.current.onFormulaCellPointerEnd();
      }
    };

    window.addEventListener('touchmove', handleTouchMove, { passive: false });
    window.addEventListener('touchend', handleTouchEnd);
    window.addEventListener('touchcancel', handleTouchCancel);
    return () => {
      window.removeEventListener('touchmove', handleTouchMove);
      window.removeEventListener('touchend', handleTouchEnd);
      window.removeEventListener('touchcancel', handleTouchCancel);
      clearTouchState(touchRef.current);
    };
  }, []);

  const getColWidth = (col: number) => sheet.colWidths[col] ?? DEFAULT_COL_WIDTH;
  const getRowHeight = (row: number) => sheet.rowHeights[row] ?? defaultRowH;

  const isCellSelected = (r: number, c: number) =>
    r >= norm.minRow && r <= norm.maxRow && c >= norm.minCol && c <= norm.maxCol;

  const isCellInFill = (r: number, c: number) => {
    if (!fillTarget) return false;
    return (
      r >= fillTarget.minRow &&
      r <= fillTarget.maxRow &&
      c >= fillTarget.minCol &&
      c <= fillTarget.maxCol &&
      !isCellSelected(r, c)
    );
  };

  const startTouchHandleDrag = (
    e: React.TouchEvent,
    mode: 'handle-start' | 'handle-end',
  ) => {
    const touch = e.touches[0];
    if (!touch) return;
    e.stopPropagation();
    e.preventDefault();
    const anchor =
      mode === 'handle-start'
        ? { row: norm.maxRow, col: norm.maxCol }
        : { row: norm.minRow, col: norm.minCol };
    const startKey =
      mode === 'handle-start'
        ? cellKey(norm.minRow, norm.minCol)
        : cellKey(norm.maxRow, norm.maxCol);
    touchRef.current = {
      mode,
      startX: touch.clientX,
      startY: touch.clientY,
      lastX: touch.clientX,
      lastY: touch.clientY,
      timer: null,
      anchor,
      lastCellKey: startKey,
      containerRect: containerRef.current?.getBoundingClientRect() ?? null,
    };
    setIsTouchSelecting(true);
    try {
      navigator.vibrate?.(8);
    } catch {
      // Ignore if unsupported
    }
  };

  const handleCellTouchStart = (e: React.TouchEvent, r: number, c: number) => {
    if (e.touches.length !== 1) return;
    const isEditingThis = editingCell && editingCell.row === r && editingCell.col === c;
    if (isEditingThis) return;

    const touch = e.touches[0];
    if (selectedChartId && onSelectChart) {
      onSelectChart(null);
    }
    if ((selectedTextBoxId || editingTextBoxId) && onSelectTextBox) {
      onSelectTextBox(null);
    }

    // Formula mode: immediately insert cell ref without blurring input and allow drag-to-range
    if (isFormulaMode) {
      e.preventDefault();
      suppressMouseUntilRef.current = Date.now() + 500;
      onFormulaCellPointerDown({ row: r, col: c }, false);
      touchRef.current = {
        mode: 'formula',
        startX: touch.clientX,
        startY: touch.clientY,
        lastX: touch.clientX,
        lastY: touch.clientY,
        timer: null,
        anchor: { row: r, col: c },
        lastCellKey: cellKey(r, c),
        containerRect: containerRef.current?.getBoundingClientRect() ?? null,
      };
      setIsTouchSelecting(true);
      return;
    }

    const isSingle = norm.minRow === norm.maxRow && norm.minCol === norm.maxCol;
    const wasAlreadyActiveSingle =
      !editingCell && isSingle && selection.start.row === r && selection.start.col === c;

    const timer = window.setTimeout(() => {
      const state = touchRef.current;
      if (!state || state.mode !== 'longpress-pending') return;
      state.mode = 'longpress-select';
      state.timer = null;
      state.lastCellKey = cellKey(r, c);
      state.containerRect = containerRef.current?.getBoundingClientRect() ?? null;
      setIsTouchSelecting(true);
      if (editingCell) {
        onCommitEdit('stay');
      }
      latestRef.current.onSelect({
        start: { row: r, col: c },
        end: { row: r, col: c },
      });
      try {
        navigator.vibrate?.(12);
      } catch {
        // Ignore if unsupported
      }
    }, 190);

    touchRef.current = {
      mode: 'longpress-pending',
      startX: touch.clientX,
      startY: touch.clientY,
      lastX: touch.clientX,
      lastY: touch.clientY,
      timer,
      anchor: { row: r, col: c },
      wasAlreadyActiveSingle,
      lastCellKey: cellKey(r, c),
      containerRect: containerRef.current?.getBoundingClientRect() ?? null,
    };
  };

  const handleCellMouseDown = (e: React.MouseEvent, r: number, c: number) => {
    if (e.button !== 0) return;
    if (Date.now() < suppressMouseUntilRef.current) return;
    const isEditingThis = editingCell && editingCell.row === r && editingCell.col === c;
    if (isEditingThis) return;

    // When editing a formula, clicking another cell inserts/updates its reference
    // without blurring the formula input or leaving edit mode.
    if (isFormulaMode) {
      e.preventDefault();
      onFormulaCellPointerDown({ row: r, col: c }, e.shiftKey);
      if (!e.shiftKey) {
        setDraggingFormulaRef(true);
      }
      return;
    }

    if (editingCell) {
      onCommitEdit('stay');
    }
    if (selectedChartId && onSelectChart) {
      onSelectChart(null);
    }
    if ((selectedTextBoxId || editingTextBoxId) && onSelectTextBox) {
      onSelectTextBox(null);
    }

    if (e.shiftKey) {
      e.preventDefault();
      onSelect({ start: selection.start, end: { row: r, col: c } });
    } else {
      const m = findMergeAt(sheet.merges, r, c);
      onSelect(
        m
          ? { start: { row: m.minRow, col: m.minCol }, end: { row: m.maxRow, col: m.maxCol } }
          : { start: { row: r, col: c }, end: { row: r, col: c } },
      );
      setDraggingSelect(true);
    }
  };

  const startMoveFromSelection = (e: React.MouseEvent, grabR: number, grabC: number) => {
    if (e.button !== 0 || isTouch || isPickingRange || isFormulaMode) return;
    e.stopPropagation();
    e.preventDefault();
    if (editingCell) {
      onCommitEdit('stay');
    }
    if (selectedChartId && onSelectChart) {
      onSelectChart(null);
    }
    if ((selectedTextBoxId || editingTextBoxId) && onSelectTextBox) {
      onSelectTextBox(null);
    }
    // If the selection overlaps a pivot table, move the entire pivot table safely
    const pivotAtSel =
      activePivotObj ??
      findPivotAt(sheet.pivots, grabR, grabC) ??
      findPivotAt(sheet.pivots, norm.minRow, norm.minCol);
    if (pivotAtSel && onMovePivot) {
      const pb = getPivotBounds(pivotAtSel);
      if (rangesOverlap(norm, pb)) {
        const next = {
          kind: 'pivot' as const,
          source: pb,
          grabOffsetRow: Math.max(0, Math.min(pb.maxRow - pb.minRow, grabR - pb.minRow)),
          grabOffsetCol: Math.max(0, Math.min(pb.maxCol - pb.minCol, grabC - pb.minCol)),
          destAnchor: { row: pb.minRow, col: pb.minCol },
          pivotId: pivotAtSel.id,
          pivotName: pivotAtSel.name,
        };
        moveDragRef.current = next;
        setMoveDrag(next);
        return;
      }
    }
    if (!onMoveRange) return;
    const next = {
      kind: 'cells' as const,
      source: norm,
      grabOffsetRow: Math.max(0, Math.min(norm.maxRow - norm.minRow, grabR - norm.minRow)),
      grabOffsetCol: Math.max(0, Math.min(norm.maxCol - norm.minCol, grabC - norm.minCol)),
      destAnchor: { row: norm.minRow, col: norm.minCol },
    };
    moveDragRef.current = next;
    setMoveDrag(next);
  };

  const startMovePivot = (
    e: React.MouseEvent,
    pivot: SheetPivotTable,
    grabR: number,
    grabC: number,
  ) => {
    if (e.button !== 0 || isTouch || isPickingRange || isFormulaMode || !onMovePivot) return;
    e.stopPropagation();
    e.preventDefault();
    if (editingCell) {
      onCommitEdit('stay');
    }
    if (selectedChartId && onSelectChart) {
      onSelectChart(null);
    }
    if ((selectedTextBoxId || editingTextBoxId) && onSelectTextBox) {
      onSelectTextBox(null);
    }
    const pb = getPivotBounds(pivot);
    const next = {
      kind: 'pivot' as const,
      source: pb,
      grabOffsetRow: Math.max(0, Math.min(pb.maxRow - pb.minRow, grabR - pb.minRow)),
      grabOffsetCol: Math.max(0, Math.min(pb.maxCol - pb.minCol, grabC - pb.minCol)),
      destAnchor: { row: pb.minRow, col: pb.minCol },
      pivotId: pivot.id,
      pivotName: pivot.name,
    };
    moveDragRef.current = next;
    setMoveDrag(next);
  };

  const handleCellMouseEnter = (r: number, c: number) => {
    if (moveDragRef.current) {
      updateMoveTargetCell(r, c);
    } else if (draggingFormulaRef) {
      onFormulaCellPointerDrag({ row: r, col: c });
    } else if (draggingSelect) {
      onSelect({ start: selection.start, end: { row: r, col: c } });
    } else if (isDraggingFill) {
      // Snap fill extension strictly vertical or horizontal from source range
      const dRowDown = r - norm.maxRow;
      const dRowUp = norm.minRow - r;
      const dColRight = c - norm.maxCol;
      const dColLeft = norm.minCol - c;
      const maxVert = Math.max(dRowDown, dRowUp, 0);
      const maxHoriz = Math.max(dColRight, dColLeft, 0);
      if (maxVert >= maxHoriz) {
        setFillTarget({
          minRow: Math.min(norm.minRow, r),
          maxRow: Math.max(norm.maxRow, r),
          minCol: norm.minCol,
          maxCol: norm.maxCol,
        });
      } else {
        setFillTarget({
          minRow: norm.minRow,
          maxRow: norm.maxRow,
          minCol: Math.min(norm.minCol, c),
          maxCol: Math.max(norm.maxCol, c),
        });
      }
    }
  };

  return (
    <div
      ref={containerRef}
      className={`relative flex-1 overflow-auto bg-white grid-scroll select-none ${
        moveDrag ? 'cursor-grabbing' : ''
      }`}
    >
      <div
        className="relative"
        style={{
          width: `${totalWidth}px`,
          ...(zoomScale !== 1 ? { zoom: zoomScale } : {}),
        }}
      >
      <table
        className="border-separate border-spacing-0 table-fixed"
        style={{ width: `${totalWidth}px` }}
      >
        <colgroup>
          {showHeaders && <col style={{ width: ROW_HEADER_WIDTH }} />}
          {cols.map((c) => (
            <col key={c} style={{ width: getColWidth(c) }} />
          ))}
        </colgroup>

        {showHeaders && (
        <thead className="sticky top-0 z-[26]">
          <tr>
            <th
              className="sticky left-0 z-40 w-12 border-b border-r border-slate-200 bg-slate-100 text-[11px] font-medium text-slate-400"
              style={{ height: headerH }}
              onClick={() => {
                if (
                  selection.end.row !== sheet.rowCount - 1 ||
                  selection.end.col !== sheet.colCount - 1
                ) {
                  suppressNextScrollRef.current = true;
                }
                onSelect({
                  start: { row: 0, col: 0 },
                  end: { row: sheet.rowCount - 1, col: sheet.colCount - 1 },
                });
              }}
              onContextMenu={(e) => {
                if (!onCornerContextMenu || isPickingRange) return;
                e.preventDefault();
                e.stopPropagation();
                onCornerContextMenu(e);
              }}
              title="Select all cells"
            />
            {cols.map((c) => {
              const colSelected = selectedColSet
                ? selectedColSet.has(c)
                : c >= norm.minCol && c <= norm.maxCol;
              const isFullColSel =
                selectedColSet !== null ||
                (norm.minRow === 0 && norm.maxRow === sheet.rowCount - 1);
              const isFrozenColHdr = c < frozenCols;
              const isLastFrozenColHdr = isFrozenColHdr && c === frozenCols - 1;
              return (
                <th
                  key={c}
                  className={`${
                    isFrozenColHdr ? 'sticky z-30' : 'relative'
                  } border-b border-r border-slate-200 text-center text-[11px] font-semibold cursor-pointer select-none ${
                    isTouchSelecting ? '' : 'transition-colors'
                  } ${
                    colSelected
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200/70'
                  }`}
                  style={{
                    height: headerH,
                    ...(isFrozenColHdr ? { left: frozenColLefts[c] } : {}),
                    ...(isLastFrozenColHdr
                      ? {
                          borderRightColor: 'var(--fs-freeze-border, #94A3B8)',
                          boxShadow: 'inset -1px 0 0 var(--fs-freeze-border, #94A3B8)',
                        }
                      : {}),
                  }}
                  onMouseDown={(e) => {
                    if (isTouch || e.button !== 0) return;
                    if (Date.now() < suppressColClickUntilRef.current) return;
                    e.preventDefault();
                    suppressNextScrollRef.current = true;
                    const mod = e.metaKey || e.ctrlKey;
                    if (mod && onSelectColumns) {
                      const base = selectedColSet
                        ? Array.from(selectedColSet)
                        : isFullColSel
                          ? Array.from(
                              { length: norm.maxCol - norm.minCol + 1 },
                              (_, i) => norm.minCol + i,
                            )
                          : [];
                      const next = new Set(base);
                      if (next.has(c)) {
                        if (next.size > 1) next.delete(c);
                      } else {
                        next.add(c);
                      }
                      const sorted = Array.from(next).sort((a, b) => a - b);
                      const anchor = next.has(c) ? c : sorted[sorted.length - 1];
                      onSelectColumns(sorted, anchor);
                      return;
                    }
                    if (e.shiftKey) {
                      const anchor = selection.start.col;
                      onSelect({
                        start: { row: 0, col: anchor },
                        end: { row: sheet.rowCount - 1, col: c },
                      });
                      return;
                    }
                    draggingColAnchorRef.current = c;
                    onSelect({
                      start: { row: 0, col: c },
                      end: { row: sheet.rowCount - 1, col: c },
                    });
                  }}
                  onMouseEnter={() => {
                    if (draggingColAnchorRef.current === null || resizingRef.current) return;
                    suppressNextScrollRef.current = true;
                    onSelect({
                      start: { row: 0, col: draggingColAnchorRef.current },
                      end: { row: sheet.rowCount - 1, col: c },
                    });
                  }}
                  onClick={() => {
                    if (!isTouch) return;
                    if (Date.now() < suppressColClickUntilRef.current) return;
                    if (selection.end.row !== sheet.rowCount - 1 || selection.end.col !== c) {
                      suppressNextScrollRef.current = true;
                    }
                    onSelect({
                      start: { row: 0, col: c },
                      end: { row: sheet.rowCount - 1, col: c },
                    });
                  }}
                  onContextMenu={(e) => {
                    if (!onColHeaderContextMenu || isPickingRange) return;
                    e.preventDefault();
                    e.stopPropagation();
                    suppressNextScrollRef.current = true;
                    onColHeaderContextMenu(e, c);
                  }}
                  title={`Click to select column ${colIndexToLetter(c)} · Drag or Shift+Click for range · Ctrl/Cmd+Click for multiple`}
                >
                  {colIndexToLetter(c)}
                  <span
                    className={`absolute top-0 bottom-0 cursor-col-resize hover:bg-[#0D6E52]/60 ${
                      isTouch ? '-right-2 w-4 touch-none z-10' : 'right-0 w-1.5'
                    }`}
                    onClick={(e) => {
                      e.stopPropagation();
                    }}
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      e.preventDefault();
                      suppressColClickUntilRef.current = Date.now() + 250;
                      resizingRef.current = {
                        col: c,
                        startX: e.clientX,
                        startW: getColWidth(c),
                      };
                    }}
                    onTouchStart={(e) => {
                      const touch = e.touches[0];
                      if (!touch) return;
                      e.stopPropagation();
                      suppressColClickUntilRef.current = Date.now() + 400;
                      touchRef.current = {
                        mode: 'resize-col',
                        startX: touch.clientX,
                        startY: touch.clientY,
                        lastX: touch.clientX,
                        lastY: touch.clientY,
                        timer: null,
                        anchor: { row: 0, col: c },
                        col: c,
                        colStartW: getColWidth(c),
                      };
                    }}
                  />
                </th>
              );
            })}
          </tr>
        </thead>
        )}

        <tbody>
          {rows.map((r) => {
            if (hiddenRows?.has(r)) return null;
            const rowSelected = selectedRowSet
              ? selectedRowSet.has(r)
              : r >= norm.minRow && r <= norm.maxRow;
            const isFullRowSel =
              selectedRowSet !== null ||
              (norm.minCol === 0 && norm.maxCol === sheet.colCount - 1);
            const rowH = getRowHeight(r);
            const isFrozenRow = r < frozenRows;
            const stickyTop = isFrozenRow ? frozenRowTops[r] : undefined;
            const isLastFrozenRowHdr = isFrozenRow && r === lastVisibleFrozenRow;
            const rowNum = r + 1;
            const rowTables =
              sheet.tables && sheet.tables.length > 0
                ? sheet.tables.filter((t) => r >= t.range.minRow && r <= t.range.maxRow)
                : null;
            const rowPivotBounds =
              pivotBoundsList.length > 0
                ? pivotBoundsList.filter((b) => r >= b.minRow && r <= b.maxRow)
                : null;
            const rowRefHighlights =
              refHighlights.length > 0
                ? refHighlights.filter((h) => r >= h.minRow && r <= h.maxRow)
                : null;

            return (
              <tr key={r} style={{ height: rowH }}>
                {/* Row Number Header */}
                {showHeaders && (
                <th
                  className={`sticky left-0 border-b border-r border-slate-200 text-center font-mono text-[11px] font-medium tabular-nums cursor-pointer select-none ${
                    isTouchSelecting ? '' : 'transition-colors'
                  } ${isFrozenRow ? 'z-[24]' : 'z-[19]'} ${
                    rowSelected
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-500 hover:bg-slate-200/70'
                  }`}
                  style={
                    isFrozenRow
                      ? {
                          top: stickyTop,
                          ...(isLastFrozenRowHdr
                            ? {
                                borderBottomColor: 'var(--fs-freeze-border, #94A3B8)',
                                boxShadow: 'inset 0 -1px 0 var(--fs-freeze-border, #94A3B8)',
                              }
                            : {}),
                        }
                      : undefined
                  }
                  onMouseDown={(e) => {
                    if (isTouch || e.button !== 0) return;
                    if (Date.now() < suppressRowClickUntilRef.current) return;
                    e.preventDefault();
                    const mod = e.metaKey || e.ctrlKey;
                    if (mod && onSelectRows) {
                      const base = selectedRowSet
                        ? Array.from(selectedRowSet)
                        : isFullRowSel
                          ? Array.from(
                              { length: norm.maxRow - norm.minRow + 1 },
                              (_, i) => norm.minRow + i,
                            )
                          : [];
                      const next = new Set(base);
                      if (next.has(r)) {
                        if (next.size > 1) next.delete(r);
                      } else {
                        next.add(r);
                      }
                      const sorted = Array.from(next).sort((a, b) => a - b);
                      const anchor = next.has(r) ? r : sorted[sorted.length - 1];
                      if (selection.end.row !== anchor || selection.end.col !== sheet.colCount - 1) {
                        suppressNextScrollRef.current = true;
                      }
                      onSelectRows(sorted, anchor);
                      return;
                    }
                    if (selection.end.row !== r || selection.end.col !== sheet.colCount - 1) {
                      suppressNextScrollRef.current = true;
                    }
                    if (e.shiftKey) {
                      const anchor = selection.start.row;
                      onSelect({
                        start: { row: anchor, col: 0 },
                        end: { row: r, col: sheet.colCount - 1 },
                      });
                      return;
                    }
                    draggingRowAnchorRef.current = r;
                    onSelect({
                      start: { row: r, col: 0 },
                      end: { row: r, col: sheet.colCount - 1 },
                    });
                  }}
                  onMouseEnter={() => {
                    if (draggingRowAnchorRef.current === null || resizingRowRef.current) return;
                    if (selection.end.row !== r || selection.end.col !== sheet.colCount - 1) {
                      suppressNextScrollRef.current = true;
                    }
                    onSelect({
                      start: { row: draggingRowAnchorRef.current, col: 0 },
                      end: { row: r, col: sheet.colCount - 1 },
                    });
                  }}
                  onClick={() => {
                    if (!isTouch) return;
                    if (Date.now() < suppressRowClickUntilRef.current) return;
                    if (selection.end.row !== r || selection.end.col !== sheet.colCount - 1) {
                      suppressNextScrollRef.current = true;
                    }
                    onSelect({
                      start: { row: r, col: 0 },
                      end: { row: r, col: sheet.colCount - 1 },
                    });
                  }}
                  onContextMenu={(e) => {
                    if (!onRowHeaderContextMenu || isPickingRange) return;
                    e.preventDefault();
                    e.stopPropagation();
                    suppressNextScrollRef.current = true;
                    onRowHeaderContextMenu(e, r);
                  }}
                  title={`Click to select row ${rowNum} · Drag or Shift+Click for range · Ctrl/Cmd+Click for multiple`}
                >
                  {rowNum}
                  {onResizeRow && (
                    <span
                      className={`absolute inset-x-0 cursor-row-resize hover:bg-[#0D6E52]/60 ${
                        isTouch ? '-bottom-2 h-4 touch-none z-10' : 'bottom-0 h-1.5'
                      }`}
                      onClick={(e) => {
                        e.stopPropagation();
                      }}
                      onMouseDown={(e) => {
                        e.stopPropagation();
                        e.preventDefault();
                        suppressRowClickUntilRef.current = Date.now() + 250;
                        resizingRowRef.current = {
                          row: r,
                          startY: e.clientY,
                          startH: getRowHeight(r),
                        };
                      }}
                      onTouchStart={(e) => {
                        const touch = e.touches[0];
                        if (!touch) return;
                        e.stopPropagation();
                        suppressRowClickUntilRef.current = Date.now() + 400;
                        touchRef.current = {
                          mode: 'resize-row',
                          startX: touch.clientX,
                          startY: touch.clientY,
                          lastX: touch.clientX,
                          lastY: touch.clientY,
                          timer: null,
                          anchor: { row: r, col: 0 },
                          row: r,
                          rowStartH: getRowHeight(r),
                        };
                      }}
                    />
                  )}
                </th>
                )}

                {cols.map((c) => {
                  const k = `${colLetters[c]}${rowNum}`;
                  // Skip cells covered by a merged region's top-left anchor
                  if (mergeLookup.covered.has(k)) {
                    // Edge case: if anchor row is hidden by filter, render a blank spacer cell so table columns stay aligned
                    const ownerMerge = mergeLookup.covered.get(k)!;
                    if (!hiddenRows?.has(ownerMerge.minRow)) return null;
                    return (
                      <td
                        key={c}
                        className={`border-b border-r ${
                          showGridlines ? 'border-slate-200' : 'border-transparent'
                        } bg-white px-2 py-0`}
                      />
                    );
                  }
                  const merge = mergeLookup.anchors.get(k);
                  const mergeEndRow = merge ? Math.min(sheet.rowCount - 1, merge.maxRow) : r;
                  const mergeEndCol = merge ? Math.min(sheet.colCount - 1, merge.maxCol) : c;
                  const colSpan = merge ? mergeEndCol - c + 1 : 1;
                  let rowSpan = 1;
                  if (merge && mergeEndRow > r) {
                    if (hiddenRows && hiddenRows.size > 0) {
                      rowSpan = 0;
                      for (let rr = r; rr <= mergeEndRow; rr++) {
                        if (!hiddenRows.has(rr)) rowSpan++;
                      }
                      rowSpan = Math.max(1, rowSpan);
                    } else {
                      rowSpan = mergeEndRow - r + 1;
                    }
                  }

                  const cell = sheet.cells[k];
                  const style = cell?.style;
                  const val = evaluated[k] ?? null;
                  const isErr = isErrorValue(val);
                  const isActive = selection.start.row === r && selection.start.col === c;
                  const isEditing =
                    editingCell !== null && editingCell.row === r && editingCell.col === c;
                  let inMultiColSel = false;
                  if (selectedColSet !== null) {
                    if (!merge) {
                      inMultiColSel = selectedColSet.has(c);
                    } else {
                      for (let colIdx = c; colIdx <= mergeEndCol; colIdx++) {
                        if (selectedColSet.has(colIdx)) {
                          inMultiColSel = true;
                          break;
                        }
                      }
                    }
                  }
                  let inMultiRowSel = false;
                  if (selectedRowSet !== null) {
                    if (!merge) {
                      inMultiRowSel = selectedRowSet.has(r);
                    } else {
                      for (let rowIdx = r; rowIdx <= mergeEndRow; rowIdx++) {
                        if (selectedRowSet.has(rowIdx)) {
                          inMultiRowSel = true;
                          break;
                        }
                      }
                    }
                  }
                  const selected =
                    inMultiColSel ||
                    inMultiRowSel ||
                    (merge
                      ? rangesOverlap(norm, {
                          minRow: r,
                          maxRow: mergeEndRow,
                          minCol: c,
                          maxCol: mergeEndCol,
                        })
                      : isCellSelected(r, c));
                  const inFill = isCellInFill(r, c);
                  const isRangeStartCorner = r === norm.minRow && c === norm.minCol && !editingCell;
                  const isRangeCorner =
                    mergeEndRow === norm.maxRow && mergeEndCol === norm.maxCol && !editingCell;
                  const isSingleMergedSelection =
                    merge !== undefined &&
                    !selectedColSet &&
                    !selectedRowSet &&
                    norm.minRow === r &&
                    norm.maxRow === mergeEndRow &&
                    norm.minCol === c &&
                    norm.maxCol === mergeEndCol;
                  const isMulti =
                    (selectedColSet !== null && selectedColSet.size > 1) ||
                    (selectedRowSet !== null && selectedRowSet.size > 1) ||
                    (!isSingleMergedSelection &&
                      (norm.minRow !== norm.maxRow || norm.minCol !== norm.maxCol));

                  const temporalFmt = isTemporalFormat(style?.numFormat)
                    ? style.numFormat
                    : undefined;
                  const align =
                    style?.align ??
                    (typeof val === 'number' || typeof val === 'boolean' || temporalFmt
                      ? 'right'
                      : 'left');

                  const textDecoration = [
                    style?.underline ? 'underline' : '',
                    style?.strikethrough ? 'line-through' : '',
                  ]
                    .filter(Boolean)
                    .join(' ');

                  const isSpillChild = k in spilledFrom;
                  const isSpillAnchor = k in spillRanges;
                  const spillErrMsg = spillErrors[k];
                  const inActiveSpill =
                    activeSpillRange !== null &&
                    r >= activeSpillRange.minRow &&
                    r <= activeSpillRange.maxRow &&
                    c >= activeSpillRange.minCol &&
                    c <= activeSpillRange.maxCol;

                  const isFilterHeaderCell =
                    autoFilter !== undefined &&
                    r === autoFilter.range.minRow &&
                    c >= autoFilter.range.minCol &&
                    c <= autoFilter.range.maxCol;
                  const isColumnFiltered =
                    isFilterHeaderCell && autoFilter !== undefined && c in autoFilter.columns;

                  // Distinct structured table styling (row-filtered lookup avoids scanning all tables per cell)
                  const cellTable =
                    rowTables && rowTables.length > 0
                      ? rowTables.find((t) => c >= t.range.minCol && c <= t.range.maxCol)
                      : undefined;
                  const tableTheme = cellTable ? getTableTheme(cellTable.style) : undefined;
                  const isTableHeaderCell = Boolean(
                    cellTable && cellTable.hasHeaders && r === cellTable.range.minRow,
                  );
                  const isTableCalcHeaderCell = Boolean(
                    isTableHeaderCell && cellTable && isTableColumnCalculated(cellTable, c),
                  );
                  const tableColFormat =
                    isTableHeaderCell && cellTable
                      ? getTableColumnFormat(cellTable, c)
                      : undefined;
                  const tableColDropdownId =
                    isTableHeaderCell && cellTable
                      ? getTableColumnDropdown(cellTable, c)
                      : undefined;
                  const tableColDropdown = tableColDropdownId
                    ? dropdownById.get(tableColDropdownId)?.dropdown
                    : undefined;
                  const isTableTotalsCell = Boolean(
                    cellTable && cellTable.showTotalsRow && r === cellTable.range.maxRow,
                  );
                  const isTableStripedRow = Boolean(
                    cellTable &&
                      !isTableHeaderCell &&
                      !isTableTotalsCell &&
                      cellTable.bandedRows !== false &&
                      (r - (cellTable.hasHeaders ? cellTable.range.minRow + 1 : cellTable.range.minRow)) % 2 === 1,
                  );
                  const isTableTopEdge = Boolean(cellTable && r === cellTable.range.minRow);
                  const isTableBottomEdge = Boolean(cellTable && mergeEndRow === cellTable.range.maxRow);
                  const isTableLeftEdge = Boolean(cellTable && c === cellTable.range.minCol);
                  const isTableRightEdge = Boolean(cellTable && mergeEndCol === cellTable.range.maxCol);
                  const isTableBottomRightCorner = isTableBottomEdge && isTableRightEdge;
                  const showTableAddColBtn = Boolean(
                    onQuickAddTableColumn &&
                      cellTable &&
                      cellTable.hasHeaders &&
                      r === cellTable.range.minRow &&
                      isTableRightEdge &&
                      selection.start.row === cellTable.range.minRow &&
                      selection.start.col >= cellTable.range.minCol &&
                      selection.start.col <= cellTable.range.maxCol &&
                      !isFormulaMode &&
                      !isPickingRange &&
                      !isEditing,
                  );
                  const isLastSheetCol = mergeEndCol === sheet.colCount - 1;

                  const tableDefaultBg = cellTable && tableTheme
                    ? isTableHeaderCell
                      ? isTableCalcHeaderCell
                        ? tableTheme.headerBorder
                        : tableTheme.headerBg
                      : isTableTotalsCell
                        ? `var(--fs-tbl-${tableTheme.id}-totals, ${tableTheme.totalsBg})`
                        : isTableStripedRow
                          ? `var(--fs-tbl-${tableTheme.id}-stripe, ${tableTheme.stripeBg})`
                          : 'var(--fs-cell-bg, #FFFFFF)'
                    : undefined;
                  const tableDefaultText = cellTable && tableTheme
                    ? isTableHeaderCell
                      ? tableTheme.headerText
                      : undefined
                    : undefined;

                  const isPivotCell = Boolean(
                    rowPivotBounds &&
                      rowPivotBounds.length > 0 &&
                      rowPivotBounds.some((b) => c >= b.minCol && c <= b.maxCol),
                  );
                  const cellBg = isPivotCell ? mapPivotBg(style?.bg) : style?.bg;
                  const cellColor = isPivotCell ? mapPivotText(style?.color) : style?.color;
                  const cellBorderTop = isPivotCell
                    ? mapPivotBorder(style?.borders?.top)
                    : style?.borders?.top;
                  const cellBorderRight = isPivotCell
                    ? mapPivotBorder(style?.borders?.right)
                    : style?.borders?.right;
                  const cellBorderBottom = isPivotCell
                    ? mapPivotBorder(style?.borders?.bottom)
                    : style?.borders?.bottom;
                  const cellBorderLeft = isPivotCell
                    ? mapPivotBorder(style?.borders?.left)
                    : style?.borders?.left;

                  const cf = conditionalFormatMap.get(k);
                  const effectiveBg = cf?.bg || cellBg || tableDefaultBg;
                  const resolvedBg =
                    (isActive && !isMulti) || isSingleMergedSelection
                      ? effectiveBg || 'var(--fs-cell-bg, #FFFFFF)'
                      : selected && !isEditing
                        ? cf?.bg || cellBg
                          ? cf?.bg || cellBg
                          : isTableHeaderCell && tableTheme
                            ? isTableCalcHeaderCell
                              ? tableTheme.headerBorder
                              : tableTheme.headerBg
                            : 'var(--fs-cell-sel-bg, #ECFDF5)'
                        : effectiveBg || 'var(--fs-cell-bg, #FFFFFF)';

                  const isFrozenCol = c < frozenCols;
                  const isLastFrozenRowBorder = isFrozenRow && mergeEndRow === lastVisibleFrozenRow;
                  const isLastFrozenColBorder = isFrozenCol && mergeEndCol === frozenCols - 1;
                  const freezeShadows: string[] = [];
                  if (isTableCalcHeaderCell) {
                    freezeShadows.push('inset 0 -2px 0 rgba(255,255,255,0.55)');
                  } else if (isLastFrozenRowBorder) {
                    freezeShadows.push('inset 0 -1px 0 var(--fs-freeze-border, #94A3B8)');
                  }
                  if (isLastFrozenColBorder) {
                    freezeShadows.push('inset -1px 0 0 var(--fs-freeze-border, #94A3B8)');
                  }

                  const hasExplicitBg = Boolean(cf?.bg || cellBg);
                  const tdStyle: React.CSSProperties = {
                    backgroundColor: resolvedBg,
                    backgroundImage:
                      isTableCalcHeaderCell && !hasExplicitBg
                        ? 'repeating-linear-gradient(-45deg, transparent, transparent 5px, rgba(255,255,255,0.09) 5px, rgba(255,255,255,0.09) 7px)'
                        : undefined,
                    boxShadow: freezeShadows.length > 0 ? freezeShadows.join(', ') : undefined,
                    color: isErr
                      ? isTableHeaderCell
                        ? '#FECACA'
                        : hasExplicitBg && !isPivotCell
                          ? '#DC2626'
                          : 'var(--fs-cell-err-text, #DC2626)'
                      : cf?.color ||
                        cellColor ||
                        tableDefaultText ||
                        (hasExplicitBg && !isPivotCell
                          ? '#0F172A'
                          : isSpillChild
                            ? 'var(--fs-cell-spill-text, #334155)'
                            : 'var(--fs-cell-text, #0F172A)'),
                    textAlign: align,
                    fontWeight:
                      cf?.bold !== undefined
                        ? cf.bold
                          ? 700
                          : 400
                        : style?.bold !== undefined
                          ? style.bold
                            ? 600
                            : 400
                          : isTableHeaderCell || isTableTotalsCell
                            ? 600
                            : 400,
                    fontStyle: cf?.italic ?? style?.italic ? 'italic' : 'normal',
                    textDecoration: textDecoration || undefined,
                    borderTopColor:
                      cellBorderTop ||
                      (isTableTopEdge && tableTheme
                        ? tableTheme.outerBorder
                        : isTableTotalsCell && tableTheme
                          ? tableTheme.totalsBorder
                          : undefined),
                    borderTopWidth:
                      cellBorderTop || isTableTopEdge || isTableTotalsCell ? '1px' : undefined,
                    borderRightColor: isLastFrozenColBorder
                      ? 'var(--fs-freeze-border, #94A3B8)'
                      : cellBorderRight ||
                        (isTableRightEdge && tableTheme ? tableTheme.outerBorder : undefined),
                    borderRightWidth:
                      cellBorderRight || isLastFrozenColBorder || isTableRightEdge
                        ? '1px'
                        : undefined,
                    borderBottomColor: isLastFrozenRowBorder
                      ? 'var(--fs-freeze-border, #94A3B8)'
                      : cellBorderBottom ||
                        (isTableBottomEdge && tableTheme
                          ? tableTheme.outerBorder
                          : isTableHeaderCell && tableTheme
                            ? tableTheme.headerBorder
                            : isFilterHeaderCell
                              ? 'rgba(13, 110, 82, 0.55)'
                              : undefined),
                    borderBottomWidth:
                      style?.borders?.bottom === '#0F172A'
                        ? '2px'
                        : cellBorderBottom ||
                            isLastFrozenRowBorder ||
                            isTableBottomEdge ||
                            isTableHeaderCell ||
                            isFilterHeaderCell
                          ? '1px'
                          : undefined,
                    borderLeftColor:
                      cellBorderLeft ||
                      (isTableLeftEdge && tableTheme ? tableTheme.outerBorder : undefined),
                    borderLeftWidth:
                      cellBorderLeft || isTableLeftEdge ? '1px' : undefined,
                    top: isFrozenRow ? stickyTop : undefined,
                    left: isFrozenCol ? frozenColLefts[c] : undefined,
                    scrollMarginTop:
                      !isFrozenRow && totalFrozenRowHeight > 0
                        ? headerH + totalFrozenRowHeight
                        : headerH,
                    scrollMarginLeft:
                      !isFrozenCol && totalFrozenColWidth > 0
                        ? rowHeaderW + totalFrozenColWidth
                        : rowHeaderW,
                  };

                  // Highlight outer edges of selection range cleanly (respecting merged bounds & non-contiguous columns/rows)
                  const selTop = selectedColSet
                    ? inMultiColSel && r === 0
                    : selectedRowSet
                      ? inMultiRowSel && !selectedRowSet.has(r - 1)
                      : selected && r === norm.minRow;
                  const selBottom = selectedColSet
                    ? inMultiColSel && mergeEndRow === sheet.rowCount - 1
                    : selectedRowSet
                      ? inMultiRowSel && !selectedRowSet.has(mergeEndRow + 1)
                      : selected && mergeEndRow === norm.maxRow;
                  const selLeft = selectedColSet
                    ? inMultiColSel && !selectedColSet.has(c - 1)
                    : selectedRowSet
                      ? inMultiRowSel && c === 0
                      : selected && c === norm.minCol;
                  const selRight = selectedColSet
                    ? inMultiColSel && !selectedColSet.has(mergeEndCol + 1)
                    : selectedRowSet
                      ? inMultiRowSel && mergeEndCol === sheet.colCount - 1
                      : selected && mergeEndCol === norm.maxCol;

                  // Highlight cells referenced inside the active formula (row-filtered lookup)
                  const matchedRef =
                    !isEditing && rowRefHighlights && rowRefHighlights.length > 0
                      ? rowRefHighlights.find((h) => c >= h.minCol && c <= h.maxCol)
                      : undefined;

                  // Highlight cells powering the currently selected floating chart
                  const inSelectedChartRange =
                    !isEditing &&
                    !isFormulaMode &&
                    selectedChartRange !== null &&
                    r <= selectedChartRange.maxRow &&
                    mergeEndRow >= selectedChartRange.minRow &&
                    c <= selectedChartRange.maxCol &&
                    mergeEndCol >= selectedChartRange.minCol;

                  // Subtle boundary outline for active/selected worksheet pivot table
                  const inSelectedPivotRange =
                    !isEditing &&
                    !isFormulaMode &&
                    selectedPivotRange !== null &&
                    r <= selectedPivotRange.maxRow &&
                    mergeEndRow >= selectedPivotRange.minRow &&
                    c <= selectedPivotRange.maxCol &&
                    mergeEndCol >= selectedPivotRange.minCol;

                  const display = formatDisplayValue(val, style);
                  const dropdownEntry =
                    cell?.dropdownId && !isTableHeaderCell
                      ? dropdownById.get(cell.dropdownId)
                      : undefined;
                  const cellDropdown = dropdownEntry?.dropdown;
                  const dropdownOpt =
                    dropdownEntry && !cell?.raw?.startsWith('=') && display !== ''
                      ? dropdownEntry.optionsByLower.get(display.trim().toLowerCase())
                      : undefined;
                  const dropdownPreset = dropdownOpt
                    ? getDropdownColorPreset(dropdownOpt.color)
                    : undefined;
                  const cellLink =
                    !isEditing &&
                    !isTableHeaderCell &&
                    !dropdownPreset &&
                    (cell?.link || cell?.raw || display)
                      ? resolveCellLink(cell, display, sheet, evaluated, workbook, evalCache)
                      : null;
                  const showDropdownTrigger = Boolean(
                    cellDropdown && onOpenCellDropdown && !isFilterHeaderCell && !isPickingRange,
                  );
                  const temporalHint =
                    temporalFmt && !cell?.raw?.startsWith('=')
                      ? temporalFmt === 'date'
                        ? 'Double-click to pick date'
                        : temporalFmt === 'time'
                          ? 'Double-click to pick time'
                          : temporalFmt === 'timestamp'
                            ? 'Double-click to pick timestamp'
                            : 'Double-click to pick date & time'
                      : undefined;
                  const cellTitle = spillErrMsg
                    ? `#SPILL! — ${spillErrMsg}`
                    : isSpillChild
                      ? `Spilled from ${spilledFrom[k]}`
                      : isTableCalcHeaderCell
                        ? `${display || colIndexToLetter(c)} — Calculated field (formula carries down automatically)`
                        : cellDropdown
                          ? `${cellDropdown.name}${display ? `: ${display}` : ''} — click arrow to choose`
                          : cellLink
                            ? `${cellLink.url} — click link to open`
                            : temporalHint;

                  const cellComment = comments?.[k];
                  const hasOpenComment = Boolean(cellComment && !cellComment.resolved && cellComment.messages.length > 0);
                  const hasResolvedComment = Boolean(cellComment && cellComment.resolved && cellComment.messages.length > 0);

                  return (
                    <td
                      key={c}
                      rowSpan={rowSpan > 1 ? rowSpan : undefined}
                      colSpan={colSpan > 1 ? colSpan : undefined}
                      data-cell={k}
                      data-cell-r={r}
                      data-cell-c={c}
                      title={cellComment ? undefined : cellTitle}
                      onMouseDown={(e) => handleCellMouseDown(e, r, c)}
                      onMouseEnter={(e) => {
                        handleCellMouseEnter(r, c);
                        if (cellComment && onCommentCellEnter && !isEditing && !isPickingRange) {
                          onCommentCellEnter(
                            { row: r, col: c },
                            e.currentTarget.getBoundingClientRect(),
                          );
                        }
                      }}
                      onMouseLeave={() => {
                        if (cellComment && onCommentCellLeave) {
                          onCommentCellLeave();
                        }
                      }}
                      onTouchStart={(e) => handleCellTouchStart(e, r, c)}
                      onContextMenu={(e) => {
                        if (!onCellContextMenu || isEditing || isPickingRange) return;
                        e.preventDefault();
                        e.stopPropagation();
                        onCellContextMenu(e, { row: r, col: c });
                      }}
                      onDoubleClick={(e) => {
                        if (isFormulaMode || isPickingRange) return;
                        if (
                          cellDropdown &&
                          onOpenCellDropdown &&
                          !cell?.raw?.startsWith('=') &&
                          !isTableHeaderCell
                        ) {
                          onOpenCellDropdown(
                            { row: r, col: c },
                            cellDropdown.id,
                            e.currentTarget.getBoundingClientRect(),
                          );
                          return;
                        }
                        onStartEdit({ row: r, col: c });
                      }}
                      style={tdStyle}
                      className={`relative border-b border-r ${
                        showGridlines ? 'border-slate-200' : 'border-transparent'
                      } px-2 py-0 text-[13px] leading-tight align-middle tabular-nums ${
                        isTableHeaderCell ? 'group/tblhdr' : ''
                      } ${
                        isEditing
                          ? isFrozenRow || isFrozenCol
                            ? 'sticky z-[25]'
                            : 'z-[25]'
                          : isFrozenRow && isFrozenCol
                            ? showTableAddColBtn
                              ? 'sticky z-[19]'
                              : 'sticky z-[18]'
                            : isFrozenRow
                              ? showTableAddColBtn
                                ? 'sticky z-[16]'
                                : 'sticky z-[15]'
                              : isFrozenCol
                                ? showTableAddColBtn
                                  ? 'sticky z-[14]'
                                  : 'sticky z-[12]'
                                : showTableAddColBtn
                                  ? 'z-[11]'
                                  : ''
                      } ${style?.wrap ? 'whitespace-normal break-words py-1' : 'whitespace-nowrap'} ${
                        isErr ? 'font-medium' : ''
                      } ${inFill ? 'bg-emerald-50/70' : ''} ${
                        isFormulaMode && !isEditing ? 'cursor-crosshair' : ''
                      }`}
                    >
                      {isEditing ? (
                        temporalFmt &&
                        !editValue.startsWith('=') &&
                        (editValue.trim() === '' ||
                          (!/^\d{1,4}$/.test(editValue.trim()) &&
                            parseDateOrTimestamp(editValue) !== null)) ? (
                          <input
                            ref={inputRef}
                            name="fs-cell-temporal"
                            autoComplete="off"
                            data-lpignore="true"
                            data-1p-ignore="true"
                            data-bwignore="true"
                            data-form-type="other"
                            type={
                              temporalFmt === 'date'
                                ? 'date'
                                : temporalFmt === 'time'
                                  ? 'time'
                                  : 'datetime-local'
                            }
                            step={
                              temporalFmt === 'timestamp' || temporalFmt === 'time'
                                ? 1
                                : undefined
                            }
                            value={toDateInputValue(editValue, temporalFmt)}
                            onFocus={onCellInputFocus}
                            onChange={(e) => {
                              onEditChange(fromDateInputValue(e.target.value, temporalFmt));
                            }}
                            onKeyDown={(e) => {
                              if (onEditKeyDown?.(e)) return;
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'up' : 'down');
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'left' : 'right');
                              } else if (e.key === 'Escape') {
                                e.preventDefault();
                                onCancelEdit();
                              }
                            }}
                            className="absolute inset-0 z-30 h-full w-full min-w-[140px] bg-white px-2 text-[16px] sm:text-[12px] text-slate-900 font-mono outline-2 outline-[#0D6E52] -outline-offset-2 select-text"
                          />
                        ) : (
                          <input
                            ref={inputRef}
                            type="text"
                            name="fs-cell-editor"
                            autoComplete="off"
                            autoCorrect="off"
                            autoCapitalize="none"
                            spellCheck={false}
                            data-lpignore="true"
                            data-1p-ignore="true"
                            data-bwignore="true"
                            data-form-type="other"
                            value={editValue}
                            enterKeyHint="done"
                            onFocus={onCellInputFocus}
                            onChange={(e) => {
                              onEditChange(e.target.value);
                              onCellCaretChange(
                                e.target.selectionStart ?? e.target.value.length,
                                e.target.selectionEnd ?? e.target.value.length,
                              );
                            }}
                            onSelect={(e) => {
                              const el = e.currentTarget;
                              onCellCaretChange(
                                el.selectionStart ?? el.value.length,
                                el.selectionEnd ?? el.value.length,
                              );
                            }}
                            onKeyDown={(e) => {
                              if (onEditKeyDown?.(e)) return;
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'up' : 'down');
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                onCommitEdit(e.shiftKey ? 'left' : 'right');
                              } else if (e.key === 'Escape') {
                                e.preventDefault();
                                onCancelEdit();
                              }
                            }}
                            className="absolute inset-0 z-30 h-full w-full bg-white px-2 text-[16px] sm:text-[13px] text-slate-900 font-mono outline-2 outline-[#0D6E52] -outline-offset-2 select-text"
                          />
                        )
                      ) : (
                        <>
                          {cf?.dataBar && (
                            <span
                              aria-hidden="true"
                              className="pointer-events-none absolute inset-[2px] z-0 overflow-hidden"
                            >
                              {cf.dataBar.axisPct !== undefined && (
                                <span
                                  className="absolute inset-y-0 w-px bg-slate-400/70"
                                  style={{ left: `${cf.dataBar.axisPct}%` }}
                                />
                              )}
                              <span
                                className="absolute inset-y-0 rounded-[2px]"
                                style={{
                                  left: `${cf.dataBar.leftPct}%`,
                                  width: `${cf.dataBar.widthPct}%`,
                                  background: cf.dataBar.gradient
                                    ? cf.dataBar.isNegative
                                      ? `linear-gradient(to left, ${cf.dataBar.color}CC, ${cf.dataBar.color}44)`
                                      : `linear-gradient(to right, ${cf.dataBar.color}CC, ${cf.dataBar.color}44)`
                                    : `${cf.dataBar.color}88`,
                                  border: `1px solid ${cf.dataBar.color}99`,
                                }}
                              />
                            </span>
                          )}
                          {isTableHeaderCell && cellTable && (tableColFormat || tableColDropdown || onOpenTableFormatMenu || isTableCalcHeaderCell) ? (
                            <span
                              className={`flex w-full min-w-0 items-center gap-1 overflow-hidden min-h-[1em] ${
                                align === 'right'
                                  ? 'justify-end'
                                  : align === 'center'
                                    ? 'justify-center'
                                    : 'justify-start'
                              } ${
                                isFilterHeaderCell
                                  ? showTableAddColBtn && isLastSheetCol
                                    ? 'pr-12'
                                    : 'pr-6'
                                  : showTableAddColBtn && isLastSheetCol
                                    ? 'pr-7'
                                    : ''
                              }`}
                            >
                              {onOpenTableFormatMenu ? (
                                <button
                                  type="button"
                                  data-table-format-btn={`${cellTable.id}:${c}`}
                                  aria-label={`Column settings for ${display || colIndexToLetter(c)}: ${getTableFormatMeta(tableColFormat).label}${tableColDropdown ? `, dropdown ${tableColDropdown.name}` : ''}`}
                                  title={
                                    tableColDropdown
                                      ? tableColFormat
                                        ? `Dropdown: ${tableColDropdown.name} · Format: ${getTableFormatMeta(tableColFormat).label} — click to change`
                                        : `Dropdown: ${tableColDropdown.name} — click to change`
                                      : tableColFormat
                                        ? `Format: ${getTableFormatMeta(tableColFormat).label} — click to change`
                                        : 'Format: Auto — click to set format or dropdown'
                                  }
                                  onMouseDown={(e) => {
                                    e.stopPropagation();
                                    e.preventDefault();
                                  }}
                                  onTouchStart={(e) => {
                                    e.stopPropagation();
                                  }}
                                  onDoubleClick={(e) => {
                                    e.stopPropagation();
                                  }}
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    if (isPickingRange) return;
                                    onOpenTableFormatMenu(
                                      cellTable.id,
                                      c,
                                      e.currentTarget.getBoundingClientRect(),
                                    );
                                  }}
                                  className={`inline-flex shrink-0 items-center justify-center gap-0.5 rounded-[4px] transition-all cursor-pointer ${
                                    tableColFormat || tableColDropdown
                                      ? style?.bg
                                        ? 'h-[17px] min-w-[17px] px-[2px] border border-current/30 bg-black/5 opacity-95 hover:bg-black/10'
                                        : 'h-[17px] min-w-[17px] px-[2px] bg-white/20 text-white ring-1 ring-inset ring-white/30 hover:bg-white/30'
                                      : style?.bg
                                        ? 'h-[17px] min-w-[17px] px-[2px] opacity-40 group-hover/tblhdr:opacity-85 hover:bg-black/10'
                                        : 'h-[17px] min-w-[17px] px-[2px] text-white/80 opacity-45 group-hover/tblhdr:opacity-100 hover:bg-white/20'
                                  }`}
                                >
                                  {tableColDropdown && (
                                    <ChevronDownSquare
                                      className="h-[10.5px] w-[10.5px]"
                                      strokeWidth={2.2}
                                    />
                                  )}
                                  {(tableColFormat || !tableColDropdown) && (
                                    <TableFormatIcon
                                      format={tableColFormat ?? 'auto'}
                                      className="h-[10.5px] w-[10.5px]"
                                    />
                                  )}
                                </button>
                              ) : tableColFormat || tableColDropdown ? (
                                <span
                                  className={`inline-flex shrink-0 items-center justify-center gap-0.5 rounded-[4px] ${
                                    style?.bg
                                      ? 'h-[17px] min-w-[17px] px-[2px] border border-current/30 opacity-90'
                                      : 'h-[17px] min-w-[17px] px-[2px] bg-white/20 text-white ring-1 ring-inset ring-white/30'
                                  }`}
                                  title={
                                    tableColDropdown
                                      ? tableColFormat
                                        ? `Dropdown: ${tableColDropdown.name} · Format: ${getTableFormatMeta(tableColFormat).label}`
                                        : `Dropdown: ${tableColDropdown.name}`
                                      : `Format: ${getTableFormatMeta(tableColFormat).label}`
                                  }
                                  aria-hidden="true"
                                >
                                  {tableColDropdown && (
                                    <ChevronDownSquare
                                      className="h-[10.5px] w-[10.5px]"
                                      strokeWidth={2.2}
                                    />
                                  )}
                                  {tableColFormat && (
                                    <TableFormatIcon
                                      format={tableColFormat}
                                      className="h-[10.5px] w-[10.5px]"
                                    />
                                  )}
                                </span>
                              ) : null}
                              {isTableCalcHeaderCell && (
                                <span
                                  className={`inline-flex shrink-0 items-center justify-center rounded-[3px] px-[3px] py-[1px] font-mono text-[9.5px] font-bold italic leading-none tracking-tight ${
                                    style?.bg
                                      ? 'border border-current/30 opacity-85'
                                      : 'bg-white/18 text-white ring-1 ring-inset ring-white/30'
                                  }`}
                                  aria-hidden="true"
                                >
                                  fx
                                </span>
                              )}
                              <span className="min-w-0 truncate">{display}</span>
                              {isTableCalcHeaderCell && (
                                <span className="sr-only"> (calculated field)</span>
                              )}
                            </span>
                          ) : (
                            <span
                              className={`relative z-[1] block w-full overflow-hidden text-ellipsis min-h-[1em] ${
                                isFilterHeaderCell
                                  ? showTableAddColBtn && isLastSheetCol
                                    ? 'pr-12'
                                    : 'pr-6'
                                  : showTableAddColBtn && isLastSheetCol
                                    ? 'pr-7'
                                    : showDropdownTrigger
                                      ? 'pr-5'
                                      : ''
                              }`}
                            >
                              {dropdownPreset && display !== '' ? (
                                <span
                                  className="inline-flex max-w-full items-center truncate rounded-full border px-2 py-[1px] text-[12px] font-medium leading-tight align-middle"
                                  style={{
                                    backgroundColor: dropdownPreset.bg,
                                    borderColor: dropdownPreset.border,
                                    color: dropdownPreset.text,
                                  }}
                                >
                                  {display}
                                </span>
                              ) : cellLink && display !== '' ? (
                                <a
                                  href={cellLink.url}
                                  target="_blank"
                                  rel="noopener noreferrer"
                                  onMouseDown={(e) => {
                                    if (!isPickingRange && !isFormulaMode) e.stopPropagation();
                                  }}
                                  onTouchStart={(e) => {
                                    if (!isPickingRange && !isFormulaMode) e.stopPropagation();
                                  }}
                                  onDoubleClick={(e) => {
                                    if (!isPickingRange && !isFormulaMode) e.stopPropagation();
                                  }}
                                  onClick={(e) => {
                                    if (isPickingRange || isFormulaMode) {
                                      e.preventDefault();
                                      return;
                                    }
                                    e.stopPropagation();
                                  }}
                                  className="inline max-w-full underline decoration-1 underline-offset-2 hover:opacity-80 cursor-pointer"
                                  style={{
                                    color:
                                      cf?.color ||
                                      cellColor ||
                                      'var(--fs-link-color, #0369a1)',
                                  }}
                                >
                                  {display}
                                </a>
                              ) : (
                                display
                              )}
                            </span>
                          )}
                          {showDropdownTrigger && cellDropdown && onOpenCellDropdown && (
                            <button
                              type="button"
                              data-cell-dropdown-btn={k}
                              aria-label={`Open ${cellDropdown.name} dropdown`}
                              title={`${cellDropdown.name} — choose option`}
                              onMouseDown={(e) => {
                                e.stopPropagation();
                                e.preventDefault();
                              }}
                              onTouchStart={(e) => {
                                e.stopPropagation();
                              }}
                              onDoubleClick={(e) => {
                                e.stopPropagation();
                              }}
                              onClick={(e) => {
                                e.stopPropagation();
                                const tdEl = e.currentTarget.closest('td');
                                const rect = (tdEl ?? e.currentTarget).getBoundingClientRect();
                                onOpenCellDropdown({ row: r, col: c }, cellDropdown.id, rect);
                              }}
                              className={`absolute right-0.5 top-1/2 -translate-y-1/2 z-[14] flex items-center justify-center rounded border transition-colors cursor-pointer ${
                                isTouch ? 'h-5 w-5' : 'h-[17px] w-[17px]'
                              } ${
                                isActive
                                  ? 'border-[#0D6E52]/35 bg-[#ECFDF5] text-[#0D6E52] hover:bg-[#D1FAE5]'
                                  : 'border-slate-200/90 bg-white/90 text-slate-400 hover:border-[#0D6E52]/40 hover:bg-[#ECFDF5] hover:text-[#0D6E52]'
                              }`}
                            >
                              <ChevronDown className="h-3 w-3" strokeWidth={2.3} />
                            </button>
                          )}
                          {showTableAddColBtn && cellTable && onQuickAddTableColumn && (
                            <button
                              type="button"
                              data-table-add-col={cellTable.id}
                              aria-label={`Add column to ${cellTable.name}`}
                              title={`Add column to ${cellTable.name}`}
                              onMouseDown={(e) => {
                                e.stopPropagation();
                                e.preventDefault();
                              }}
                              onTouchStart={(e) => {
                                e.stopPropagation();
                              }}
                              onDoubleClick={(e) => {
                                e.stopPropagation();
                              }}
                              onClick={(e) => {
                                e.stopPropagation();
                                onQuickAddTableColumn(cellTable.id);
                              }}
                              className={`absolute top-1/2 -translate-y-1/2 z-[18] flex items-center justify-center rounded-md border border-[#0D6E52]/50 bg-white text-[#0D6E52] shadow-sm transition-colors hover:border-[#0D6E52] hover:bg-[#ECFDF5] cursor-pointer ${
                                isTouch ? 'h-6 w-6' : 'h-[20px] w-[20px]'
                              } ${
                                isLastSheetCol
                                  ? isFilterHeaderCell
                                    ? 'right-7'
                                    : 'right-1'
                                  : isTouch
                                    ? '-right-[28px]'
                                    : '-right-[24px]'
                              }`}
                            >
                              <Plus className="h-3.5 w-3.5" strokeWidth={2.5} />
                            </button>
                          )}
                          {isFilterHeaderCell && onOpenFilterMenu && (
                            <button
                              type="button"
                              data-filter-btn={c}
                              aria-label={`Filter column ${colIndexToLetter(c)}`}
                              title={
                                isColumnFiltered
                                  ? `Filtered (${autoFilter.columns[c].length} selected) — click to adjust`
                                  : `Filter ${display || colIndexToLetter(c)}`
                              }
                              onMouseDown={(e) => {
                                e.stopPropagation();
                                e.preventDefault();
                              }}
                              onTouchStart={(e) => {
                                e.stopPropagation();
                              }}
                              onDoubleClick={(e) => {
                                e.stopPropagation();
                              }}
                              onClick={(e) => {
                                e.stopPropagation();
                                if (isPickingRange) return;
                                onOpenFilterMenu(c, e.currentTarget.getBoundingClientRect());
                              }}
                              className={`absolute right-1 top-1/2 -translate-y-1/2 z-[14] flex h-[18px] w-[18px] items-center justify-center rounded border transition-colors cursor-pointer ${
                                isColumnFiltered
                                  ? 'border-[#0D6E52]/40 bg-[#ECFDF5] text-[#0D6E52] hover:bg-[#D1FAE5]'
                                  : 'border-slate-300/80 bg-white/90 text-slate-500 hover:border-[#0D6E52]/40 hover:bg-[#ECFDF5] hover:text-[#0D6E52]'
                              }`}
                            >
                              {isColumnFiltered ? (
                                <Filter className="h-2.5 w-2.5" strokeWidth={2.5} />
                              ) : (
                                <ChevronDown className="h-3 w-3" strokeWidth={2.2} />
                              )}
                            </button>
                          )}
                        </>
                      )}

                      {/* Dynamic array spill range outline when active cell is inside it */}
                      {inActiveSpill && activeSpillRange && !isEditing && (
                        <>
                          {r === activeSpillRange.minRow && (
                            <span className="pointer-events-none absolute inset-x-0 top-0 h-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {r === activeSpillRange.maxRow && (
                            <span className="pointer-events-none absolute inset-x-0 bottom-0 h-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {c === activeSpillRange.minCol && (
                            <span className="pointer-events-none absolute inset-y-0 left-0 w-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {c === activeSpillRange.maxCol && (
                            <span className="pointer-events-none absolute inset-y-0 right-0 w-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                        </>
                      )}

                      {/* Subtle corner marker on the bottom-right cell of a structured table */}
                      {isTableBottomRightCorner && tableTheme && !isEditing && !isRangeCorner && (
                        <span
                          className="pointer-events-none absolute right-[1px] bottom-[1px] h-0 w-0 z-[10]"
                          style={{
                            borderLeft: '6px solid transparent',
                            borderBottom: `6px solid ${tableTheme.outerBorder}`,
                          }}
                          aria-hidden="true"
                        />
                      )}

                      {/* Subtle anchor dot indicator on cells that spill a dynamic array */}
                      {isSpillAnchor && !isEditing && !hasOpenComment && !hasResolvedComment && (
                        <span
                          className="pointer-events-none absolute right-[2px] top-[2px] h-1 w-1 rounded-full bg-[#0284C7]/70 z-[11]"
                          aria-hidden="true"
                        />
                      )}

                      {/* Corner indicator for cell comment threads (emerald = open, muted slate = resolved) */}
                      {(hasOpenComment || hasResolvedComment) && !isEditing && (
                        <span
                          className="pointer-events-none absolute right-0 top-0 h-0 w-0 z-[12]"
                          style={
                            hasOpenComment
                              ? {
                                  borderTop: '7px solid #0D6E52',
                                  borderLeft: '7px solid transparent',
                                }
                              : {
                                  borderTop: '6px solid rgba(100, 116, 139, 0.72)',
                                  borderLeft: '6px solid transparent',
                                }
                          }
                          aria-hidden="true"
                        />
                      )}

                      {/* Crisp selection box borders (dashed emerald tint while picking ranges) */}
                      {selected && !isEditing && (
                        isPickingRange ? (
                          <span
                            className="pointer-events-none absolute inset-0 z-[13]"
                            style={{
                              backgroundColor: 'rgba(13, 110, 82, 0.10)',
                              borderTop: selTop ? '2px dashed #0D6E52' : undefined,
                              borderBottom: selBottom ? '2px dashed #0D6E52' : undefined,
                              borderLeft: selLeft ? '2px dashed #0D6E52' : undefined,
                              borderRight: selRight ? '2px dashed #0D6E52' : undefined,
                            }}
                          />
                        ) : (
                          <>
                            {selTop && <span className="pointer-events-none absolute inset-x-0 top-0 h-[2px] bg-[#0D6E52] z-10" />}
                            {selBottom && <span className="pointer-events-none absolute inset-x-0 bottom-0 h-[2px] bg-[#0D6E52] z-10" />}
                            {selLeft && <span className="pointer-events-none absolute inset-y-0 left-0 w-[2px] bg-[#0D6E52] z-10" />}
                            {selRight && <span className="pointer-events-none absolute inset-y-0 right-0 w-[2px] bg-[#0D6E52] z-10" />}
                            {!isTouch &&
                              !isFormulaMode &&
                              !moveDrag &&
                              !selectedColSet &&
                              !selectedRowSet &&
                              (onMoveRange || onMovePivot) && (
                                <>
                                  {selTop && (
                                    <span
                                      onMouseDown={(e) => startMoveFromSelection(e, r, c)}
                                      className="absolute inset-x-[4px] -top-[3px] h-[6px] cursor-grab active:cursor-grabbing z-[15]"
                                      title="Drag border to move"
                                    />
                                  )}
                                  {selBottom && (
                                    <span
                                      onMouseDown={(e) => startMoveFromSelection(e, mergeEndRow, c)}
                                      className={`absolute -bottom-[3px] left-[4px] ${
                                        isRangeCorner ? 'right-[10px]' : 'right-[4px]'
                                      } h-[6px] cursor-grab active:cursor-grabbing z-[15]`}
                                      title="Drag border to move"
                                    />
                                  )}
                                  {selLeft && (
                                    <span
                                      onMouseDown={(e) => startMoveFromSelection(e, r, c)}
                                      className="absolute inset-y-[4px] -left-[3px] w-[6px] cursor-grab active:cursor-grabbing z-[15]"
                                      title="Drag border to move"
                                    />
                                  )}
                                  {selRight && (
                                    <span
                                      onMouseDown={(e) => startMoveFromSelection(e, r, mergeEndCol)}
                                      className={`absolute top-[4px] ${
                                        isRangeCorner ? 'bottom-[10px]' : 'bottom-[4px]'
                                      } -right-[3px] w-[5px] cursor-grab active:cursor-grabbing z-[15]`}
                                      title="Drag border to move"
                                    />
                                  )}
                                </>
                              )}
                          </>
                        )
                      )}

                      {/* Active Chart Source Range Highlight */}
                      {inSelectedChartRange && selectedChartRange && !matchedRef && (
                        <span
                          className="pointer-events-none absolute inset-0 z-[11]"
                          style={{
                            backgroundColor: 'rgba(13, 110, 82, 0.08)',
                            borderTop:
                              r === selectedChartRange.minRow
                                ? '2px dashed #0D6E52'
                                : undefined,
                            borderBottom:
                              mergeEndRow === selectedChartRange.maxRow
                                ? '2px dashed #0D6E52'
                                : undefined,
                            borderLeft:
                              c === selectedChartRange.minCol
                                ? '2px dashed #0D6E52'
                                : undefined,
                            borderRight:
                              mergeEndCol === selectedChartRange.maxCol
                                ? '2px dashed #0D6E52'
                                : undefined,
                          }}
                        />
                      )}

                      {/* Active Pivot Table Range Outline + Drag-to-Move Handle & Edges */}
                      {inSelectedPivotRange && selectedPivotRange && !matchedRef && !inSelectedChartRange && (
                        <>
                          <span
                            className="pointer-events-none absolute inset-0 z-[10]"
                            style={{
                              borderTop:
                                r === selectedPivotRange.minRow
                                  ? '1.5px dashed rgba(13, 110, 82, 0.65)'
                                  : undefined,
                              borderBottom:
                                mergeEndRow === selectedPivotRange.maxRow
                                  ? '1.5px dashed rgba(13, 110, 82, 0.65)'
                                  : undefined,
                              borderLeft:
                                c === selectedPivotRange.minCol
                                  ? '1.5px dashed rgba(13, 110, 82, 0.65)'
                                  : undefined,
                              borderRight:
                                mergeEndCol === selectedPivotRange.maxCol
                                  ? '1.5px dashed rgba(13, 110, 82, 0.65)'
                                  : undefined,
                            }}
                          />
                          {!isTouch &&
                            !isPickingRange &&
                            !isFormulaMode &&
                            !editingCell &&
                            !moveDrag &&
                            activePivotObj &&
                            onMovePivot && (
                              <>
                                {r === selectedPivotRange.minRow && (
                                  <span
                                    onMouseDown={(e) => startMovePivot(e, activePivotObj, r, c)}
                                    className="absolute inset-x-0 -top-[3px] h-[6px] cursor-grab active:cursor-grabbing z-[14]"
                                    title={`Drag to move "${activePivotObj.name}"`}
                                  />
                                )}
                                {mergeEndRow === selectedPivotRange.maxRow && (
                                  <span
                                    onMouseDown={(e) =>
                                      startMovePivot(e, activePivotObj, mergeEndRow, c)
                                    }
                                    className="absolute inset-x-0 -bottom-[3px] h-[6px] cursor-grab active:cursor-grabbing z-[14]"
                                    title={`Drag to move "${activePivotObj.name}"`}
                                  />
                                )}
                                {c === selectedPivotRange.minCol && (
                                  <span
                                    onMouseDown={(e) => startMovePivot(e, activePivotObj, r, c)}
                                    className="absolute inset-y-0 -left-[3px] w-[6px] cursor-grab active:cursor-grabbing z-[14]"
                                    title={`Drag to move "${activePivotObj.name}"`}
                                  />
                                )}
                                {mergeEndCol === selectedPivotRange.maxCol && (
                                  <span
                                    onMouseDown={(e) =>
                                      startMovePivot(e, activePivotObj, r, mergeEndCol)
                                    }
                                    className="absolute inset-y-0 -right-[3px] w-[6px] cursor-grab active:cursor-grabbing z-[14]"
                                    title={`Drag to move "${activePivotObj.name}"`}
                                  />
                                )}
                                {r === selectedPivotRange.minRow &&
                                  c === selectedPivotRange.minCol && (
                                    <span
                                      onMouseDown={(e) => startMovePivot(e, activePivotObj, r, c)}
                                      className={`absolute left-0 z-[22] inline-flex h-[18px] items-center gap-0.5 bg-[#0D6E52] px-1.5 text-[10px] font-semibold text-white shadow-sm cursor-grab active:cursor-grabbing select-none whitespace-nowrap hover:bg-[#0A5842] ${
                                        r === 0 || isFrozenRow
                                          ? 'top-0 rounded-br-md opacity-95'
                                          : '-top-[19px] rounded-t-md'
                                      }`}
                                      title={`Drag to move pivot table "${activePivotObj.name}"`}
                                      aria-label={`Drag to move pivot table ${activePivotObj.name}`}
                                    >
                                      <GripVertical className="h-3 w-3 shrink-0 opacity-85" />
                                      Move
                                    </span>
                                  )}
                              </>
                            )}
                        </>
                      )}

                      {/* Move Source Dim Overlay */}
                      {moveDrag &&
                        movePreview &&
                        !movePreview.isSameSpot &&
                        r <= moveDrag.source.maxRow &&
                        mergeEndRow >= moveDrag.source.minRow &&
                        c <= moveDrag.source.maxCol &&
                        mergeEndCol >= moveDrag.source.minCol &&
                        !(
                          r <= movePreview.destRange.maxRow &&
                          mergeEndRow >= movePreview.destRange.minRow &&
                          c <= movePreview.destRange.maxCol &&
                          mergeEndCol >= movePreview.destRange.minCol
                        ) && (
                          <span className="pointer-events-none absolute inset-0 bg-slate-500/15 z-[13]" />
                        )}

                      {/* Move Destination Ghost Outline + Live Badge */}
                      {moveDrag &&
                        movePreview &&
                        r <= movePreview.destRange.maxRow &&
                        mergeEndRow >= movePreview.destRange.minRow &&
                        c <= movePreview.destRange.maxCol &&
                        mergeEndCol >= movePreview.destRange.minCol && (() => {
                          const dr = movePreview.destRange;
                          const color = movePreview.blockedReason
                            ? '#DC2626'
                            : movePreview.willOverwrite
                              ? '#D97706'
                              : '#0D6E52';
                          const tint = movePreview.blockedReason
                            ? 'rgba(220, 38, 38, 0.12)'
                            : movePreview.willOverwrite
                              ? 'rgba(217, 119, 6, 0.12)'
                              : 'rgba(13, 110, 82, 0.12)';
                          return (
                            <>
                              <span
                                className="pointer-events-none absolute inset-0 z-[21]"
                                style={{
                                  backgroundColor: tint,
                                  borderTop: r === dr.minRow ? `2px dashed ${color}` : undefined,
                                  borderBottom:
                                    mergeEndRow === dr.maxRow ? `2px dashed ${color}` : undefined,
                                  borderLeft: c === dr.minCol ? `2px dashed ${color}` : undefined,
                                  borderRight:
                                    mergeEndCol === dr.maxCol ? `2px dashed ${color}` : undefined,
                                }}
                              />
                              {r === dr.minRow && c === dr.minCol && (
                                <span
                                  className={`pointer-events-none absolute left-0 z-[28] inline-flex h-[18px] items-center rounded px-1.5 text-[10px] font-semibold text-white shadow-md whitespace-nowrap ${
                                    r === 0 || isFrozenRow ? 'top-[2px] left-[2px]' : '-top-[21px]'
                                  }`}
                                  style={{ backgroundColor: color }}
                                >
                                  {movePreview.badgeText}
                                </span>
                              )}
                            </>
                          );
                        })()}

                      {/* Formula Reference Highlight Overlay */}
                      {matchedRef && (
                        <span
                          className="pointer-events-none absolute inset-0 z-[12]"
                          style={{
                            backgroundColor: `${matchedRef.color}14`,
                            borderTop:
                              r === matchedRef.minRow ? `2px dashed ${matchedRef.color}` : undefined,
                            borderBottom:
                              r === matchedRef.maxRow ? `2px dashed ${matchedRef.color}` : undefined,
                            borderLeft:
                              c === matchedRef.minCol ? `2px dashed ${matchedRef.color}` : undefined,
                            borderRight:
                              c === matchedRef.maxCol ? `2px dashed ${matchedRef.color}` : undefined,
                          }}
                        />
                      )}

                      {/* Range Fill Overlay Outline */}
                      {inFill && (
                        <span className="pointer-events-none absolute inset-0 border border-dashed border-[#0D6E52] z-10" />
                      )}

                      {/* Touch Selection Corner Handles (Generous 44px hit targets, zero transition lag) */}
                      {isTouch && !isFormulaMode && isRangeStartCorner && (
                        <span
                          onTouchStart={(e) => startTouchHandleDrag(e, 'handle-start')}
                          className="absolute -top-[22px] -left-[22px] z-[18] flex h-11 w-11 items-center justify-center touch-none"
                          aria-label="Drag to resize selection"
                        >
                          <span
                            className={`h-3.5 w-3.5 rounded-full border-2 border-white bg-[#0D6E52] shadow-sm ${
                              isTouchSelecting ? 'scale-125 ring-2 ring-[#0D6E52]/30' : ''
                            }`}
                          />
                        </span>
                      )}

                      {isTouch && !isFormulaMode && isRangeCorner && (
                        <span
                          onTouchStart={(e) => startTouchHandleDrag(e, 'handle-end')}
                          className="absolute -bottom-[22px] -right-[22px] z-[18] flex h-11 w-11 items-center justify-center touch-none"
                          aria-label="Drag to extend selection"
                        >
                          <span
                            className={`h-3.5 w-3.5 rounded-full border-2 border-white bg-[#0D6E52] shadow-sm ${
                              isTouchSelecting ? 'scale-125 ring-2 ring-[#0D6E52]/30' : ''
                            }`}
                          />
                        </span>
                      )}

                      {/* Desktop Fill Handle (Drag to fill, or double-click to auto-fill down) */}
                      {!isTouch && !isPickingRange && isRangeCorner && (
                        <span
                          onMouseDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            setIsDraggingFill(true);
                            setFillTarget(norm);
                          }}
                          onDoubleClick={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            setIsDraggingFill(false);
                            setFillTarget(null);

                            // Require at least one cell with content or formatting to fill from
                            let hasSourceData = false;
                            for (let sr = norm.minRow; sr <= norm.maxRow && !hasSourceData; sr++) {
                              for (let sc = norm.minCol; sc <= norm.maxCol && !hasSourceData; sc++) {
                                const srcCell = sheet.cells[cellKey(sr, sc)];
                                if (srcCell && (srcCell.raw.trim() !== '' || srcCell.style)) {
                                  hasSourceData = true;
                                }
                              }
                            }
                            if (!hasSourceData) return;

                            const isNonEmpty = (rr: number, cc: number): boolean => {
                              if (rr < 0 || cc < 0 || rr >= sheet.rowCount || cc >= sheet.colCount) {
                                return false;
                              }
                              const raw = sheet.cells[cellKey(rr, cc)]?.raw;
                              return raw !== undefined && raw.trim() !== '';
                            };

                            let endRow = norm.maxRow;

                            // 1) Inside a structured table's data rows, fill to the last data row
                            //    (never overwriting the Totals row or header row).
                            const containingTable = sheet.tables?.find(
                              (t) =>
                                norm.minCol >= t.range.minCol &&
                                norm.maxCol <= t.range.maxCol &&
                                norm.minRow >= t.range.minRow &&
                                norm.maxRow <= t.range.maxRow,
                            );
                            if (containingTable) {
                              const bounds = getTableDataBounds(containingTable);
                              if (
                                bounds.hasDataRows &&
                                norm.maxRow >= bounds.minRow &&
                                norm.maxRow < bounds.maxRow
                              ) {
                                endRow = bounds.maxRow;
                              }
                            }

                            // 2) Otherwise, match Excel / Google Sheets: scan contiguous data
                            //    immediately to the left first, then immediately to the right.
                            if (endRow <= norm.maxRow) {
                              const walkAdjacentCol = (adjCol: number): number => {
                                if (adjCol < 0 || adjCol >= sheet.colCount) return norm.maxRow;
                                let rr = norm.maxRow + 1;
                                while (rr < sheet.rowCount && isNonEmpty(rr, adjCol)) {
                                  rr++;
                                }
                                return rr - 1;
                              };

                              const leftEnd = walkAdjacentCol(norm.minCol - 1);
                              if (leftEnd > norm.maxRow) {
                                endRow = leftEnd;
                              } else {
                                const rightEnd = walkAdjacentCol(norm.maxCol + 1);
                                if (rightEnd > norm.maxRow) {
                                  endRow = rightEnd;
                                }
                              }
                            }

                            // 3) Stop before overwriting any non-empty cell in the vertical fill set
                            if (endRow > norm.maxRow) {
                              let clampedEnd = norm.maxRow;
                              for (let rr = norm.maxRow + 1; rr <= endRow; rr++) {
                                let blocked = false;
                                for (let cc = norm.minCol; cc <= norm.maxCol; cc++) {
                                  if (isNonEmpty(rr, cc)) {
                                    blocked = true;
                                    break;
                                  }
                                }
                                if (blocked) break;
                                clampedEnd = rr;
                              }
                              endRow = clampedEnd;
                            }

                            if (endRow > norm.maxRow) {
                              onFillRange(norm, {
                                minRow: norm.minRow,
                                maxRow: endRow,
                                minCol: norm.minCol,
                                maxCol: norm.maxCol,
                              });
                            }
                          }}
                          className="absolute -bottom-[4px] -right-[4px] z-20 h-[9px] w-[9px] cursor-crosshair border border-white bg-[#0D6E52] rounded-[1px]"
                          title="Drag to fill, or double-click to auto-fill down"
                        />
                      )}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>

      {/* Live Floating Charts Overlay (scrolls with the grid) */}
      {sheet.charts &&
        sheet.charts.length > 0 &&
        onSelectChart &&
        onEditChart &&
        onDuplicateChart &&
        onDeleteChart &&
        onCommitChartLayout && (
          <FloatingChartsLayer
            sheet={sheet}
            evaluated={evaluated}
            workbook={workbook}
            evalCache={evalCache}
            disabled={isPickingRange}
            zoom={zoomScale}
            selectedChartId={selectedChartId}
            onSelectChart={(id) => onSelectChart(id)}
            onEditChart={onEditChart}
            onDuplicateChart={onDuplicateChart}
            onDeleteChart={onDeleteChart}
            onCommitChartLayout={onCommitChartLayout}
            onChartContextMenu={onChartContextMenu}
          />
        )}

      {/* Live Floating Text Boxes Overlay (scrolls with the grid) */}
      {sheet.textBoxes &&
        sheet.textBoxes.length > 0 &&
        onSelectTextBox &&
        onStartEditTextBox &&
        onStopEditTextBox &&
        onUpdateTextBox &&
        onCopyTextBox &&
        onDuplicateTextBox &&
        onDeleteTextBox &&
        onCommitTextBoxLayout && (
          <FloatingTextBoxesLayer
            sheet={sheet}
            disabled={isPickingRange}
            zoom={zoomScale}
            selectedTextBoxId={selectedTextBoxId}
            editingTextBoxId={editingTextBoxId}
            onSelectTextBox={(id) => onSelectTextBox(id)}
            onStartEditTextBox={onStartEditTextBox}
            onStopEditTextBox={onStopEditTextBox}
            onUpdateTextBox={onUpdateTextBox}
            onCopyTextBox={onCopyTextBox}
            onDuplicateTextBox={onDuplicateTextBox}
            onDeleteTextBox={onDeleteTextBox}
            onCommitTextBoxLayout={onCommitTextBoxLayout}
            onTextBoxContextMenu={onTextBoxContextMenu}
          />
        )}
      </div>

      {activeCellLink && linkPopoverRect && (
        <div
          role="toolbar"
          aria-label="Cell link actions"
          style={{ top: linkPopoverRect.top, left: linkPopoverRect.left }}
          onMouseDown={(e) => e.stopPropagation()}
          onTouchStart={(e) => e.stopPropagation()}
          onClick={(e) => e.stopPropagation()}
          className="fixed z-40 flex max-w-[308px] items-center gap-1 rounded-lg border border-slate-200 bg-white px-2 py-1.5 shadow-lg"
        >
          <a
            href={activeCellLink.url}
            target="_blank"
            rel="noopener noreferrer"
            title={`Open ${activeCellLink.url}`}
            className="flex min-w-0 flex-1 items-center gap-1.5 rounded px-1 py-0.5 text-xs font-medium hover:bg-slate-100 hover:underline truncate"
            style={{ color: 'var(--fs-link-color, #0369a1)' }}
          >
            <ExternalLink className="h-3.5 w-3.5 shrink-0" />
            <span className="truncate">{activeCellLink.url}</span>
          </a>
          <div className="h-4 w-px bg-slate-200 shrink-0" />
          <button
            type="button"
            title={copiedLinkUrl === activeCellLink.url ? 'Copied' : 'Copy link'}
            aria-label="Copy link"
            onClick={() => {
              void navigator.clipboard?.writeText(activeCellLink.url).catch(() => {});
              setCopiedLinkUrl(activeCellLink.url);
              if (copyTimerRef.current !== null) window.clearTimeout(copyTimerRef.current);
              copyTimerRef.current = window.setTimeout(() => setCopiedLinkUrl(null), 1500);
            }}
            className="flex h-6 w-6 shrink-0 items-center justify-center rounded text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
          >
            {copiedLinkUrl === activeCellLink.url ? (
              <Check className="h-3.5 w-3.5 text-emerald-600" />
            ) : (
              <Copy className="h-3.5 w-3.5" />
            )}
          </button>
          {onEditLink && (
            <button
              type="button"
              title="Edit link"
              aria-label="Edit link"
              onClick={() => onEditLink(selection.start)}
              className="flex h-6 w-6 shrink-0 items-center justify-center rounded text-slate-600 hover:bg-slate-100 hover:text-slate-900 cursor-pointer"
            >
              <Pencil className="h-3.5 w-3.5" />
            </button>
          )}
          {onRemoveLink && activeCellLink.source !== 'auto' && (
            <button
              type="button"
              title="Remove link"
              aria-label="Remove link"
              onClick={() => onRemoveLink(selection.start)}
              className="flex h-6 w-6 shrink-0 items-center justify-center rounded text-slate-600 hover:bg-red-50 hover:text-red-600 cursor-pointer"
            >
              <Unlink className="h-3.5 w-3.5" />
            </button>
          )}
        </div>
      )}

      {/* Subtle expand controls at bottom of sheet */}
      <div className="sticky left-0 flex items-center gap-3 px-4 py-3 text-xs text-slate-500 border-t border-slate-100 bg-slate-50/70">
        <button
          type="button"
          onClick={onRequestExpandRows}
          className="rounded-md border border-slate-200 bg-white px-3 py-2 sm:px-2.5 sm:py-1 font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
        >
          + 25 rows
        </button>
        <button
          type="button"
          onClick={onRequestExpandCols}
          className="rounded-md border border-slate-200 bg-white px-3 py-2 sm:px-2.5 sm:py-1 font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
        >
          + 5 columns
        </button>
        <span className="text-slate-400">
          {sheet.rowCount} rows · {sheet.colCount} columns
        </span>
      </div>
    </div>
  );
});
SpreadsheetGrid.displayName = 'SpreadsheetGrid';
