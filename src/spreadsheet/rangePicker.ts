import { formatRangeA1 } from './tableUtils';
import type {
  DashboardCellRange,
  DashboardKpi,
  NormalizedRange,
  SheetChart,
  SheetPivotTable,
} from './types';

export type RangePickKind = 'range' | 'cell';

export type RangePickTarget =
  | 'pivot-source'
  | 'pivot-dest'
  | 'sheet-chart'
  | 'dash-chart'
  | 'dash-cell-range'
  | 'dash-kpi'
  | 'named-range'
  | 'conditional-format-range'
  | 'conditional-format-ref';

export interface PivotModalDraftSnapshot {
  mode: 'create' | 'change-source' | 'move' | 'copy';
  editingPivot: SheetPivotTable | null;
  editingPivotSheetId?: string | null;
  defaultTableId?: string | null;
  name: string;
  sourceKind: 'table' | 'range';
  selectedTableId: string;
  selectedSheetId: string;
  rangeInput: string;
  hasHeaders: boolean;
  destSheetId: string;
  anchorInput: string;
  hideDestination?: boolean;
  /** For dashboard-owned pivot modal restore */
  dashSlotIndex?: number | null;
  dashWidgetId?: string | null;
}

export type ChartPickField =
  | { kind: 'data-range' }
  | { kind: 'x-axis' }
  | { kind: 'series'; seriesId: string };

export interface SheetChartDraftSnapshot {
  editingChartId: string | null;
  draft: SheetChart;
  rangeText: string;
  sourceSheetId: string;
  chartPickField?: ChartPickField;
}

export interface DashChartDraftSnapshot {
  mode: 'create' | 'edit';
  slotIndex: number | null;
  widgetId: string | null;
  sourceKind: 'table' | 'range';
  selectedTableId: string;
  sourceSheetId: string;
  rangeText: string;
  draft: SheetChart;
  chartPickField?: ChartPickField;
}

export interface DashCellRangeDraftSnapshot {
  mode: 'create' | 'edit';
  slotIndex: number | null;
  widgetId: string | null;
  sourceKind: 'table' | 'range';
  selectedTableId: string;
  sourceSheetId: string;
  rangeText: string;
  title: string;
  titleEdited: boolean;
  showGridlines: boolean;
  showGridHeaders: boolean;
  fitWidth: boolean;
  initialCellRange?: DashboardCellRange | null;
}

export interface DashKpiDraftSnapshot {
  mode: 'create' | 'edit';
  slotIndex: number | null;
  widgetId: string | null;
  field: 'metric' | 'submetric';
  kpi: DashboardKpi;
  metricRangeText: string;
  submetricRangeText: string;
  initialKpi?: DashboardKpi | null;
}

export interface NamedRangeDraftSnapshot {
  mode: 'create' | 'edit';
  editingId: string | null;
  name: string;
  sheetId: string;
  rangeText: string;
  comment: string;
}

export interface ConditionalFormatDraftSnapshot {
  mode: 'create' | 'edit';
  editingId: string | null;
  rule: import('./types').ConditionalFormatRule;
  rangeText: string;
  refText: string;
}

export type RangePickDraftSnapshot =
  | { target: 'pivot-source' | 'pivot-dest'; data: PivotModalDraftSnapshot }
  | { target: 'sheet-chart'; data: SheetChartDraftSnapshot }
  | { target: 'dash-chart'; data: DashChartDraftSnapshot }
  | { target: 'dash-cell-range'; data: DashCellRangeDraftSnapshot }
  | { target: 'dash-kpi'; data: DashKpiDraftSnapshot }
  | { target: 'named-range'; data: NamedRangeDraftSnapshot }
  | {
      target: 'conditional-format-range' | 'conditional-format-ref';
      data: ConditionalFormatDraftSnapshot;
    };

export interface RangePickSession {
  target: RangePickTarget;
  kind: RangePickKind;
  label: string;
  /** Sheet/dashboard tab ID to return to on confirm or cancel */
  originSheetId: string;
  /** Active dashboard Insight page ID to restore if origin is a dashboard */
  originInsightId?: string | null;
  /** Live picked sheet ID (always a non-dashboard data sheet) */
  pickedSheetId: string;
  /** Live picked range (clamped to top-left cell on confirm when kind === 'cell') */
  pickedRange: NormalizedRange;
  /** Unsaved modal form draft preserved across sheet switches */
  snapshot: RangePickDraftSnapshot;
  /** For chart picks, identifies whether the user is picking the main range, X-axis, or a series row */
  chartPickField?: ChartPickField;
}

export function normalizePickedRange(
  range: NormalizedRange,
  kind: RangePickKind,
): NormalizedRange {
  const minRow = Math.max(0, Math.min(range.minRow, range.maxRow));
  const maxRow = Math.max(0, Math.max(range.minRow, range.maxRow));
  const minCol = Math.max(0, Math.min(range.minCol, range.maxCol));
  const maxCol = Math.max(0, Math.max(range.minCol, range.maxCol));
  if (kind === 'cell') {
    return { minRow, maxRow: minRow, minCol, maxCol: minCol };
  }
  return { minRow, maxRow, minCol, maxCol };
}

export function formatSheetRefPrefix(sheetName: string): string {
  const clean = sheetName.trim() || 'Sheet';
  if (/^[A-Za-z0-9_]+$/.test(clean)) return `${clean}!`;
  return `'${clean.replace(/'/g, "''")}'!`;
}

export function formatPickReference(
  sheetName: string,
  range: NormalizedRange,
  kind: RangePickKind,
): string {
  const norm = normalizePickedRange(range, kind);
  return `${formatSheetRefPrefix(sheetName)}${formatRangeA1(norm)}`;
}
