import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BarChart3,
  ChevronLeft,
  ChevronRight,
  Columns2,
  Download,
  ExternalLink,
  FilePlus2,
  Filter,
  Gauge,
  Grid3x3,
  GripVertical,
  LayoutDashboard,
  LayoutGrid,
  Lock,
  Maximize2,
  Minimize2,
  Move,
  PanelLeftClose,
  PanelLeftOpen,
  Pencil,
  Plus,
  Presentation,
  Rows2,
  SlidersHorizontal,
  TableProperties,
  Type,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  collectChartReferencedSheetIds,
  extractChartDataset,
} from '../spreadsheet/chartUtils';
import {
  cloneCanvasPlacements,
  compactCanvasZIndices,
  defaultCanvasSizeForKind,
  ensureCanvasPlacements,
  findOpenCanvasPlacement,
  nextMaxZIndex,
} from '../spreadsheet/dashboardCanvas';
import {
  applyDashboardFiltersToChart,
  applyDashboardFiltersToKpi,
  applyDashboardFiltersToPivot,
  collectDashboardUsedTableIds,
  getDashboardFilterSummaryForTableIds,
  getHiddenRowsForFilteredTable,
} from '../spreadsheet/dashboardFilterUtils';
import { evaluateSheetWithSpills } from '../spreadsheet/formulaEngine';
import {
  computePivotTable,
  createPivotId,
  pivotResultToMatrix,
  type PivotComputationResult,
} from '../spreadsheet/pivotTableUtils';
import { getAllWorkbookTables } from '../spreadsheet/tableUtils';
import type {
  DashCellRangeDraftSnapshot,
  DashChartDraftSnapshot,
  DashKpiDraftSnapshot,
  PivotModalDraftSnapshot,
  RangePickDraftSnapshot,
  RangePickKind,
} from '../spreadsheet/rangePicker';
import type {
  DashboardCanvasPlacement,
  DashboardCellRange,
  DashboardConfig,
  DashboardInsight,
  DashboardKpi,
  DashboardLayoutMode,
  DashboardTableFilter,
  DashboardTextBox,
  DashboardWidgetRef,
  EvalValue,
  NormalizedRange,
  PivotSource,
  SheetChart,
  SheetData,
  SheetPivotTable,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartRenderer } from './ChartRenderer';
import { DashboardCanvasStage, type CanvasCardRenderCtx } from './DashboardCanvasStage';
import { DashboardCellRangeCard } from './DashboardCellRangeCard';
import { DashboardCellRangeModal } from './DashboardCellRangeModal';
import { DashboardChartModal } from './DashboardChartModal';
import { DashboardExportModal } from './DashboardExportModal';
import { DashboardAddFilterButton, DashboardFilterBar } from './DashboardFilterBar';
import { DashboardInsightPager } from './DashboardInsightPager';
import { DashboardKpiCard } from './DashboardKpiCard';
import { DashboardKpiModal } from './DashboardKpiModal';
import {
  DashboardTextBoxCard,
  createDefaultDashboardTextBox,
} from './DashboardTextBoxCard';
import { PivotEditorDrawer } from './PivotEditorDrawer';
import { PivotTableModal } from './PivotTableModal';

interface DashboardViewProps {
  sheet: SheetData;
  dashboard: DashboardConfig;
  workbook: WorkbookData;
  isProtected?: boolean;
  protectedLabel?: string;
  onRequestUnlock?: () => void;
  pendingRestore?: RangePickDraftSnapshot | null;
  onClearPendingRestore?: () => void;
  onStartRangePick?: (
    target: 'pivot-source' | 'dash-chart' | 'dash-cell-range' | 'dash-kpi',
    kind: RangePickKind,
    label: string,
    initialSheetId: string,
    initialRange: NormalizedRange,
    snapshot: RangePickDraftSnapshot,
    originInsightId: string | null,
  ) => void;
  onUpdateDashboard: (updater: (prev: DashboardConfig) => DashboardConfig) => void;
  onJumpToWidget: (ref: DashboardWidgetRef) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
  onNotify?: (message: string, tone?: 'ok' | 'err') => void;
}

interface LibraryItem {
  key: string;
  ref: DashboardWidgetRef;
  title: string;
  sheetName: string;
  subtitle: string;
}

const DRAG_WIDGET_MIME = 'application/x-foliosheets-widget';
const DRAG_SLOT_MIME = 'application/x-foliosheets-slot';

function slotCountForLayout(layout: DashboardLayoutMode): number {
  if (layout === '2x2') return 4;
  if (layout === 'canvas') return 0; // unlimited dynamic slots
  return 2;
}

function widgetRefKey(ref: DashboardWidgetRef): string {
  switch (ref.kind) {
    case 'chart':
      return `chart:${ref.sheetId}:${ref.chartId}`;
    case 'pivot':
      return `pivot:${ref.sheetId}:${ref.pivotId}`;
    case 'inline-chart':
      return `inline-chart:${ref.id}`;
    case 'inline-pivot':
      return `inline-pivot:${ref.id}`;
    case 'text-box':
      return `text-box:${ref.id}`;
    case 'cell-range':
      return `cell-range:${ref.id}`;
    case 'kpi':
      return `kpi:${ref.id}`;
  }
}

function createInlineWidgetId(prefix: string): string {
  return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

function normalizeSlots(
  slots: (DashboardWidgetRef | null)[],
  minLen = 4,
): (DashboardWidgetRef | null)[] {
  const out = [...slots];
  while (out.length < minLen) out.push(null);
  return out;
}

function deepClone<T>(value: T): T {
  if (typeof structuredClone === 'function') {
    return structuredClone(value);
  }
  return JSON.parse(JSON.stringify(value)) as T;
}

function cloneWidgetRef(ref: DashboardWidgetRef): DashboardWidgetRef {
  switch (ref.kind) {
    case 'inline-chart':
      return {
        kind: 'inline-chart',
        id: createInlineWidgetId('dchart'),
        sourceSheetId: ref.sourceSheetId,
        sourceTableId: ref.sourceTableId,
        chart: deepClone(ref.chart),
      };
    case 'inline-pivot': {
      const clonedPivot = deepClone(ref.pivot);
      clonedPivot.id = createPivotId();
      return {
        kind: 'inline-pivot',
        id: createInlineWidgetId('dpivot'),
        pivot: clonedPivot,
      };
    }
    case 'text-box':
      return {
        kind: 'text-box',
        id: createInlineWidgetId('dtext'),
        textBox: deepClone(ref.textBox),
      };
    case 'cell-range':
      return {
        kind: 'cell-range',
        id: createInlineWidgetId('drange'),
        cellRange: deepClone(ref.cellRange),
      };
    case 'kpi':
      return {
        kind: 'kpi',
        id: createInlineWidgetId('dkpi'),
        kpi: deepClone(ref.kpi),
      };
    case 'chart':
    case 'pivot':
      return { ...ref };
  }
}

function isValidLayout(layout: unknown): layout is DashboardLayoutMode {
  return (
    layout === '2-vertical' ||
    layout === '2-horizontal' ||
    layout === '2x2' ||
    layout === 'canvas'
  );
}

function normalizeDashboardInsights(dashboard: DashboardConfig): {
  insights: DashboardInsight[];
  activeInsightId: string;
} {
  const raw = dashboard.insights;
  if (raw && raw.length > 0) {
    const insights = raw.map((ins, idx) => {
      const placements = cloneCanvasPlacements(ins.placements);
      return {
        id: ins.id || `insight-${idx + 1}`,
        name: ins.name.trim() || `Insight ${idx + 1}`,
        layout: isValidLayout(ins.layout) ? ins.layout : '2x2',
        slots: normalizeSlots(ins.slots, 4),
        ...(placements ? { placements } : {}),
      };
    });
    const activeInsightId = insights.some((ins) => ins.id === dashboard.activeInsightId)
      ? (dashboard.activeInsightId as string)
      : insights[0].id;
    return { insights, activeInsightId };
  }
  const fallbackId = dashboard.activeInsightId || 'insight-1';
  const fallbackPlacements = cloneCanvasPlacements(dashboard.placements);
  return {
    insights: [
      {
        id: fallbackId,
        name: 'Insight 1',
        layout: isValidLayout(dashboard.layout) ? dashboard.layout : '2x2',
        slots: normalizeSlots(dashboard.slots, 4),
        ...(fallbackPlacements ? { placements: fallbackPlacements } : {}),
      },
    ],
    activeInsightId: fallbackId,
  };
}

function buildNextDashboardConfig(
  insights: DashboardInsight[],
  activeInsightId: string,
  filters?: DashboardTableFilter[],
): DashboardConfig {
  const safeActive =
    insights.find((ins) => ins.id === activeInsightId) ?? insights[0];
  const placements = cloneCanvasPlacements(safeActive.placements);
  return {
    layout: safeActive.layout,
    slots: normalizeSlots(safeActive.slots, 4),
    ...(placements ? { placements } : {}),
    insights,
    activeInsightId: safeActive.id,
    ...(filters && filters.length > 0 ? { filters } : {}),
  };
}

function nextInsightName(insights: DashboardInsight[]): string {
  const taken = new Set(insights.map((ins) => ins.name.trim().toLowerCase()));
  let n = 1;
  while (taken.has(`insight ${n}`)) n += 1;
  return `Insight ${n}`;
}

function exportPivotCsv(result: PivotComputationResult, name: string) {
  const matrix = pivotResultToMatrix(result);
  const csv = matrix
    .map((row) =>
      row
        .map((cell) => {
          const str = String(cell ?? '');
          if (/[",\n\r]/.test(str)) {
            return `"${str.replace(/"/g, '""')}"`;
          }
          return str;
        })
        .join(','),
    )
    .join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeName = (name.trim() || 'pivot-table')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '');
  a.href = url;
  a.download = `${safeName || 'pivot-table'}.csv`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const EMPTY_EVAL: Record<string, EvalValue> = {};
const EMPTY_DASH_FILTERS: DashboardTableFilter[] = [];

const DashboardChartCardBody = React.memo<{
  chart: SheetChart;
  sheet: SheetData;
  evalValues: Record<string, EvalValue>;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
}>(({ chart, sheet, evalValues, workbook, evalCache }) => {
  const dataset = useMemo(
    () => extractChartDataset(sheet, evalValues, chart, workbook, evalCache),
    [sheet, evalValues, chart, workbook, evalCache],
  );
  return (
    <div className="h-full w-full min-h-0">
      <ChartRenderer chart={chart} dataset={dataset} compact />
    </div>
  );
});

const DashboardPivotCardBody = React.memo<{
  pivot: SheetPivotTable;
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
  isInline?: boolean;
  onConfigure?: () => void;
}>(({ pivot, workbook, evalCache, isInline = false, onConfigure }) => {
  const result = useMemo(
    () => computePivotTable(pivot, workbook, evalCache),
    [pivot, workbook, evalCache],
  );

  if (result.source.isMissing) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-red-600">
        <AlertTriangle className="h-5 w-5 mb-1.5 opacity-80" />
        <p className="font-medium">Source data missing</p>
        <p className="text-[11px] text-slate-500 mt-0.5">
          {result.source.missingReason ?? 'Update the pivot table source.'}
        </p>
        {isInline && onConfigure && (
          <button
            type="button"
            onClick={onConfigure}
            className="mt-2.5 inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
          >
            <SlidersHorizontal className="h-3 w-3" />
            Configure pivot
          </button>
        )}
      </div>
    );
  }

  if (!result.hasAnyConfig) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
        <TableProperties className="h-6 w-6 mb-1.5 text-slate-300" />
        <p className="font-medium text-slate-700">Pivot table not configured</p>
        <p className="text-[11px] mt-0.5">
          {isInline
            ? 'Add rows, columns, filters, or values to populate this card.'
            : 'Open this pivot on its sheet to add rows, columns, or values.'}
        </p>
        {isInline && onConfigure && (
          <button
            type="button"
            onClick={onConfigure}
            className="mt-2.5 inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#0A5842] cursor-pointer"
          >
            <SlidersHorizontal className="h-3 w-3" />
            Configure pivot
          </button>
        )}
      </div>
    );
  }

  if (result.dataRows.length === 0) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
        No matching rows for current filters.
      </div>
    );
  }

  const rowLabelColCount = Math.max(
    result.activeRowFields.length,
    result.dataRows.length > 0 && result.activeColFields.length === 0 && result.activeValues.length > 0
      ? 1
      : 0,
  );
  const rowHeaders =
    result.activeRowFields.length > 0
      ? result.activeRowFields
      : rowLabelColCount === 1
        ? ['Summary']
        : [];
  const colHeaderDepth = result.colHeaderRows.length;

  return (
    <div className="h-full w-full overflow-auto">
      <table className="w-full border-collapse text-[11px]">
        <thead className="sticky top-0 z-10">
          {colHeaderDepth > 0 ? (
            result.colHeaderRows.map((hRow, level) => (
              <tr key={level}>
                {level === 0 &&
                  rowHeaders.map((rh, ri) => (
                    <th
                      key={`rh-${ri}`}
                      rowSpan={colHeaderDepth}
                      className="border-b-2 border-r border-[#0D6E52] bg-[#ECFDF5] px-2.5 py-1.5 text-left font-bold text-[#065F46] whitespace-nowrap align-bottom"
                    >
                      {rh}
                    </th>
                  ))}
                {hRow.map((cell, ci) => (
                  <th
                    key={ci}
                    colSpan={cell.colSpan}
                    className={`border-b px-2.5 py-1.5 font-semibold whitespace-nowrap ${
                      level === colHeaderDepth - 1
                        ? 'border-b-2 border-[#0D6E52]'
                        : 'border-slate-200'
                    } ${cell.colSpan > 1 ? 'text-center' : 'text-right'} ${
                      cell.isTotal
                        ? 'bg-slate-100 text-slate-800 border-l border-slate-300'
                        : 'bg-[#ECFDF5] text-[#065F46] border-l border-slate-200/70'
                    }`}
                  >
                    {cell.label}
                  </th>
                ))}
              </tr>
            ))
          ) : (
            <tr>
              {rowHeaders.map((rh, ri) => (
                <th
                  key={`rh-only-${ri}`}
                  className="border-b-2 border-r border-[#0D6E52] bg-[#ECFDF5] px-2.5 py-1.5 text-left font-bold text-[#065F46] whitespace-nowrap"
                >
                  {rh}
                </th>
              ))}
            </tr>
          )}
        </thead>
        <tbody>
          {result.dataRows.map((row, ri) => (
            <tr key={row.key} className={ri % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'}>
              {rowLabelColCount > 0 &&
                row.rowValues.map((rv, ci) => (
                  <td
                    key={`rl-${ci}`}
                    className={`border-b border-r border-slate-200 px-2.5 py-1 font-medium text-slate-800 whitespace-nowrap ${
                      rv === '(Blank)' ? 'italic text-slate-400' : ''
                    }`}
                  >
                    {rv}
                  </td>
                ))}
              {row.displayValues.map((dv, vi) => {
                const isTotalCol = result.colDescriptors[vi]?.isTotalCol;
                return (
                  <td
                    key={vi}
                    className={`border-b border-slate-200 px-2.5 py-1 text-right font-mono tabular-nums whitespace-nowrap ${
                      isTotalCol
                        ? 'border-l border-slate-300 bg-slate-100/80 font-semibold text-slate-900'
                        : 'border-l border-slate-100 text-slate-700'
                    }`}
                  >
                    {dv}
                  </td>
                );
              })}
            </tr>
          ))}
          {result.grandTotalRow && (
            <tr className="bg-slate-100 font-semibold text-slate-900">
              {rowLabelColCount > 0 &&
                result.grandTotalRow.rowValues.map((rv, ci) => (
                  <td
                    key={`gt-rl-${ci}`}
                    className="border-t-2 border-r border-slate-400 px-2.5 py-1.5 whitespace-nowrap"
                  >
                    {rv}
                  </td>
                ))}
              {result.grandTotalRow.displayValues.map((dv, vi) => {
                const isTotalCol = result.colDescriptors[vi]?.isTotalCol;
                return (
                  <td
                    key={`gt-v-${vi}`}
                    className={`border-t-2 border-slate-400 px-2.5 py-1.5 text-right font-mono tabular-nums whitespace-nowrap ${
                      isTotalCol
                        ? 'border-l border-slate-300 bg-slate-200'
                        : 'border-l border-slate-200'
                    }`}
                  >
                    {dv}
                  </td>
                );
              })}
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
});

type ResolvedWidget =
  | {
      ok: true;
      kind: 'chart';
      isInline: boolean;
      inlineId?: string;
      sourceTableId?: string;
      sheet: SheetData;
      chart: SheetChart;
      dashFilterSummary?: DashboardTableFilter[];
    }
  | {
      ok: true;
      kind: 'pivot';
      isInline: boolean;
      inlineId?: string;
      sheet: SheetData;
      pivot: SheetPivotTable;
      dashFilterSummary?: DashboardTableFilter[];
    }
  | {
      ok: true;
      kind: 'text-box';
      isInline: true;
      inlineId: string;
      textBox: DashboardTextBox;
      dashFilterSummary?: DashboardTableFilter[];
    }
  | {
      ok: true;
      kind: 'cell-range';
      isInline: true;
      inlineId: string;
      sheet: SheetData;
      cellRange: DashboardCellRange;
      hiddenRows?: Set<number>;
      dashFilterSummary?: DashboardTableFilter[];
    }
  | {
      ok: true;
      kind: 'kpi';
      isInline: true;
      inlineId: string;
      sheet: SheetData | null;
      kpi: DashboardKpi;
      dashFilterSummary?: DashboardTableFilter[];
    }
  | { ok: false; label: string };

export const DashboardView: React.FC<DashboardViewProps> = ({
  sheet,
  dashboard,
  workbook,
  isProtected = false,
  protectedLabel,
  onRequestUnlock,
  pendingRestore = null,
  onClearPendingRestore,
  onStartRangePick,
  onUpdateDashboard,
  onJumpToWidget,
  onSaveTableMetric,
  onNotify,
}) => {
  const [libraryOpen, setLibraryOpen] = useState(true);
  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [presenting, setPresenting] = useState(false);
  const isReadOnly = presenting || isProtected;
  const [showPresentationFilters, setShowPresentationFilters] = useState(false);
  const [isBrowserFullscreen, setIsBrowserFullscreen] = useState(false);
  const presentationRootRef = useRef<HTMLDivElement>(null);
  const didEnterFullscreenRef = useRef(false);
  const [dragOverSlot, setDragOverSlot] = useState<number | null>(null);
  const [draggingFromSlot, setDraggingFromSlot] = useState<number | null>(null);
  const [pickerSlotIndex, setPickerSlotIndex] = useState<number | null>(null);
  const pickerRef = useRef<HTMLDivElement>(null);

  // Dashboard-owned chart create/edit modal
  const [chartModal, setChartModal] = useState<{
    open: boolean;
    mode: 'create' | 'edit';
    targetSlotIdx: number | null;
    inlineId?: string;
    sourceSheetId?: string;
    sourceTableId?: string;
    chart?: SheetChart;
  } | null>(null);

  // Dashboard-owned pivot create/change-source modal
  const [pivotModal, setPivotModal] = useState<{
    open: boolean;
    mode: 'create' | 'change-source';
    targetSlotIdx: number | null;
    inlineId?: string;
    editingPivot?: SheetPivotTable;
  } | null>(null);

  // Dashboard-owned cell-range create/edit modal
  const [cellRangeModal, setCellRangeModal] = useState<{
    open: boolean;
    mode: 'create' | 'edit';
    targetSlotIdx: number | null;
    inlineId?: string;
    cellRange?: DashboardCellRange;
  } | null>(null);

  // Dashboard-owned KPI create/edit modal
  const [kpiModal, setKpiModal] = useState<{
    open: boolean;
    mode: 'create' | 'edit';
    targetSlotIdx: number | null;
    inlineId?: string;
    kpi?: DashboardKpi;
  } | null>(null);

  // Currently open right-side PivotEditorDrawer (tracked by inline widget ID so dragging/swapping slots stays attached!)
  const [editingInlinePivotId, setEditingInlinePivotId] = useState<string | null>(null);
  const [editingTextBoxId, setEditingTextBoxId] = useState<string | null>(null);
  const [justAddedFilterKey, setJustAddedFilterKey] = useState<string | null>(null);

  const dashboardFilters = dashboard.filters ?? EMPTY_DASH_FILTERS;

  const { insights, activeInsightId: storedActiveInsightId } = useMemo(
    () => normalizeDashboardInsights(dashboard),
    [dashboard],
  );
  const [viewedInsightId, setViewedInsightId] = useState<string | null>(null);
  const activeInsightId =
    isProtected && viewedInsightId && insights.some((ins) => ins.id === viewedInsightId)
      ? viewedInsightId
      : storedActiveInsightId;
  const activeInsightIdx = Math.max(
    0,
    insights.findIndex((ins) => ins.id === activeInsightId),
  );
  const activeInsight = insights[activeInsightIdx] ?? insights[0];

  const [restoredChartDraft, setRestoredChartDraft] = useState<DashChartDraftSnapshot | null>(null);
  const [restoredPivotDraft, setRestoredPivotDraft] = useState<PivotModalDraftSnapshot | null>(null);
  const [restoredCellRangeDraft, setRestoredCellRangeDraft] = useState<DashCellRangeDraftSnapshot | null>(null);
  const [restoredKpiDraft, setRestoredKpiDraft] = useState<DashKpiDraftSnapshot | null>(null);

  // Reset local viewed insight when switching dashboard tab or protection state
  useEffect(() => {
    setViewedInsightId(null);
  }, [sheet.id, isProtected]);

  // Reset dashboard-local UI state when switching to a different dashboard tab, Insight page, or entering protection lock
  useEffect(() => {
    setChartModal(null);
    setPivotModal(null);
    setCellRangeModal(null);
    setKpiModal(null);
    setRestoredChartDraft(null);
    setRestoredPivotDraft(null);
    setRestoredCellRangeDraft(null);
    setRestoredKpiDraft(null);
    setEditingInlinePivotId(null);
    setEditingTextBoxId(null);
    setPickerSlotIndex(null);
    setDragOverSlot(null);
    setDraggingFromSlot(null);
    setJustAddedFilterKey(null);
  }, [sheet.id, activeInsightId, isProtected]);

  // Restore modal with picked range/cell when returning from visual workbook picking
  useEffect(() => {
    if (!pendingRestore || isProtected) return;
    if (pendingRestore.target === 'dash-chart') {
      const data = pendingRestore.data;
      setRestoredChartDraft(data);
      setChartModal({
        open: true,
        mode: data.mode,
        targetSlotIdx: data.slotIndex,
        inlineId: data.widgetId ?? undefined,
        sourceSheetId: data.sourceSheetId,
        sourceTableId: data.sourceKind === 'table' ? data.selectedTableId || undefined : undefined,
        chart: data.draft,
      });
    } else if (pendingRestore.target === 'dash-cell-range') {
      const data = pendingRestore.data;
      setRestoredCellRangeDraft(data);
      setCellRangeModal({
        open: true,
        mode: data.mode,
        targetSlotIdx: data.slotIndex,
        inlineId: data.widgetId ?? undefined,
        cellRange: data.initialCellRange ?? undefined,
      });
    } else if (pendingRestore.target === 'dash-kpi') {
      const data = pendingRestore.data;
      setRestoredKpiDraft(data);
      setKpiModal({
        open: true,
        mode: data.mode,
        targetSlotIdx: data.slotIndex,
        inlineId: data.widgetId ?? undefined,
        kpi: data.initialKpi ?? data.kpi,
      });
    } else if (pendingRestore.target === 'pivot-source') {
      const data = pendingRestore.data;
      setRestoredPivotDraft(data);
      setPivotModal({
        open: true,
        mode: data.mode === 'change-source' ? 'change-source' : 'create',
        targetSlotIdx: data.dashSlotIndex ?? null,
        inlineId: data.dashWidgetId ?? undefined,
        editingPivot: data.editingPivot ?? undefined,
      });
    }
  }, [pendingRestore]);

  useEffect(() => {
    setExportModalOpen(false);
    setPresenting(false);
    setShowPresentationFilters(false);
    didEnterFullscreenRef.current = false;
    if (document.fullscreenElement && document.fullscreenElement === presentationRootRef.current) {
      document.exitFullscreen().catch(() => {});
    }
  }, [sheet.id]);

  // Keep fullscreen button state in sync with browser fullscreen transitions
  useEffect(() => {
    const onFullscreenChange = () => {
      const fsEl = document.fullscreenElement;
      const active = Boolean(fsEl && fsEl === presentationRootRef.current);
      setIsBrowserFullscreen(active);
      if (active) {
        didEnterFullscreenRef.current = true;
      } else if (didEnterFullscreenRef.current) {
        didEnterFullscreenRef.current = false;
        setPresenting(false);
        setShowPresentationFilters(false);
      }
    };
    document.addEventListener('fullscreenchange', onFullscreenChange);
    return () => document.removeEventListener('fullscreenchange', onFullscreenChange);
  }, []);

  // Let responsive charts re-measure cleanly after switching between edit and fullscreen views
  useEffect(() => {
    const t = window.setTimeout(() => {
      window.dispatchEvent(new Event('resize'));
    }, 60);
    return () => window.clearTimeout(t);
  }, [presenting, isBrowserFullscreen, activeInsightId]);

  const enterPresentation = () => {
    setChartModal(null);
    setPivotModal(null);
    setCellRangeModal(null);
    setKpiModal(null);
    setExportModalOpen(false);
    setEditingInlinePivotId(null);
    setEditingTextBoxId(null);
    setPickerSlotIndex(null);
    setDragOverSlot(null);
    setDraggingFromSlot(null);
    setShowPresentationFilters(false);
    setPresenting(true);
    didEnterFullscreenRef.current = false;
    window.requestAnimationFrame(() => {
      const el = presentationRootRef.current;
      if (el && typeof el.requestFullscreen === 'function' && document.fullscreenEnabled) {
        el.requestFullscreen().catch(() => {
          // Silently stay in full-viewport overlay if browser/iframe blocks fullscreen
        });
      }
    });
  };

  const exitPresentation = () => {
    didEnterFullscreenRef.current = false;
    setPresenting(false);
    setShowPresentationFilters(false);
    if (document.fullscreenElement === presentationRootRef.current) {
      document.exitFullscreen().catch(() => {});
    }
  };

  const toggleBrowserFullscreen = () => {
    const el = presentationRootRef.current;
    if (!el) return;
    if (document.fullscreenElement === el) {
      didEnterFullscreenRef.current = false;
      document.exitFullscreen().catch(() => {});
    } else if (typeof el.requestFullscreen === 'function' && document.fullscreenEnabled) {
      el.requestFullscreen().catch(() => {});
    }
  };

  // Slide keyboard navigation while presenting
  useEffect(() => {
    if (!presenting) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      const tag = target?.tagName?.toLowerCase();
      const isEditable =
        tag === 'input' ||
        tag === 'textarea' ||
        tag === 'select' ||
        Boolean(target?.isContentEditable);

      if (e.key === 'Escape') {
        e.preventDefault();
        exitPresentation();
        return;
      }
      if (isEditable) return;

      if (e.key === 'ArrowRight' || e.key === 'PageDown') {
        if (activeInsightIdx < insights.length - 1) {
          e.preventDefault();
          const next = insights[activeInsightIdx + 1];
          onUpdateDashboard((prev) => {
            const normalized = normalizeDashboardInsights(prev);
            return buildNextDashboardConfig(normalized.insights, next.id, prev.filters);
          });
        }
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        if (activeInsightIdx > 0) {
          e.preventDefault();
          const prevIns = insights[activeInsightIdx - 1];
          onUpdateDashboard((prev) => {
            const normalized = normalizeDashboardInsights(prev);
            return buildNextDashboardConfig(normalized.insights, prevIns.id, prev.filters);
          });
        }
      } else if (e.key === ' ' && tag !== 'button') {
        if (activeInsightIdx < insights.length - 1) {
          e.preventDefault();
          const next = insights[activeInsightIdx + 1];
          onUpdateDashboard((prev) => {
            const normalized = normalizeDashboardInsights(prev);
            return buildNextDashboardConfig(normalized.insights, next.id, prev.filters);
          });
        }
      } else if (e.key === 'Home') {
        if (activeInsightIdx > 0) {
          e.preventDefault();
          const first = insights[0];
          onUpdateDashboard((prev) => {
            const normalized = normalizeDashboardInsights(prev);
            return buildNextDashboardConfig(normalized.insights, first.id, prev.filters);
          });
        }
      } else if (e.key === 'End') {
        if (activeInsightIdx < insights.length - 1) {
          e.preventDefault();
          const last = insights[insights.length - 1];
          onUpdateDashboard((prev) => {
            const normalized = normalizeDashboardInsights(prev);
            return buildNextDashboardConfig(normalized.insights, last.id, prev.filters);
          });
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [presenting, activeInsightIdx, insights, onUpdateDashboard]);

  useEffect(() => {
    if (pickerSlotIndex === null) return;
    const onDocDown = (e: MouseEvent) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target as Node)) {
        setPickerSlotIndex(null);
      }
    };
    document.addEventListener('mousedown', onDocDown);
    return () => document.removeEventListener('mousedown', onDocDown);
  }, [pickerSlotIndex]);

  // Stably memoize non-dashboard sheets and a data-only workbook view so dashboard-only
  // edits (moving/resizing Canvas cards, typing text boxes, switching/renaming Insights)
  // never bust React.memo on KPI/Chart/Pivot cards or re-scan all tables and library items.
  const dataSheetsRef = useRef<SheetData[]>([]);
  const dataSheets = useMemo(() => {
    const filtered = workbook.sheets.filter((s) => !s.dashboard);
    const prev = dataSheetsRef.current;
    if (
      prev.length === filtered.length &&
      filtered.every((s, idx) => s === prev[idx])
    ) {
      return prev;
    }
    dataSheetsRef.current = filtered;
    return filtered;
  }, [workbook.sheets]);

  const dataWorkbook = useMemo<WorkbookData>(
    () => ({
      format: workbook.format,
      version: workbook.version,
      sheets: dataSheets,
      activeSheetId: dataSheets[0]?.id ?? workbook.activeSheetId,
      updatedAt: workbook.updatedAt,
      ...(workbook.dropdowns ? { dropdowns: workbook.dropdowns } : {}),
      ...(workbook.namedRanges ? { namedRanges: workbook.namedRanges } : {}),
    }),
    [
      workbook.format,
      workbook.version,
      workbook.activeSheetId,
      workbook.dropdowns,
      workbook.namedRanges,
      dataSheets,
    ],
  );

  const allTables = useMemo(
    () => getAllWorkbookTables(dataWorkbook),
    [dataWorkbook],
  );

  const usedTableIds = useMemo(() => {
    const allSlots = insights.flatMap((ins) => ins.slots);
    return collectDashboardUsedTableIds(allSlots, dataWorkbook);
  }, [insights, dataWorkbook]);

  // Evaluate all referenced non-dashboard sheets (including sheets referenced by inline dashboard charts/pivots).
  // Cache against data-sheet snapshots so dashboard-only edits (e.g. typing in a text box, renaming/reordering Insights)
  // never trigger expensive formula recalculations across unrelated worksheets.
  const evalCacheRef = useRef<{
    namedRanges: WorkbookData['namedRanges'];
    deps: Array<{
      id: string;
      name: string;
      rowCount: number;
      colCount: number;
      cells: SheetData['cells'];
      tables: SheetData['tables'];
      merges: SheetData['merges'];
    }>;
    cache: Map<string, Record<string, EvalValue>>;
  } | null>(null);

  const evalCache = useMemo(() => {
    const needed = new Set<string>();
    const includeAll =
      Boolean(chartModal?.open) ||
      Boolean(cellRangeModal?.open) ||
      Boolean(kpiModal?.open) ||
      exportModalOpen;
    if (includeAll) {
      for (const s of dataSheets) needed.add(s.id);
    } else {
      for (const s of dataSheets) {
        if ((s.charts && s.charts.length > 0) || (s.pivots && s.pivots.length > 0)) {
          needed.add(s.id);
        }
      }
      for (const slot of activeInsight.slots) {
        if (!slot) continue;
        if (slot.kind === 'chart' || slot.kind === 'pivot') {
          needed.add(slot.sheetId);
          if (slot.kind === 'chart') {
            const targetSheet = dataSheets.find((s) => s.id === slot.sheetId);
            const matchedChart = targetSheet?.charts?.find((c) => c.id === slot.chartId);
            if (matchedChart) {
              for (const sid of collectChartReferencedSheetIds(matchedChart, dataWorkbook)) {
                needed.add(sid);
              }
            }
          }
        } else if (slot.kind === 'inline-chart') {
          needed.add(slot.sourceSheetId);
          for (const sid of collectChartReferencedSheetIds(slot.chart, dataWorkbook)) {
            needed.add(sid);
          }
        } else if (slot.kind === 'inline-pivot') {
          needed.add(slot.pivot.source.sheetId);
        } else if (slot.kind === 'cell-range') {
          needed.add(slot.cellRange.sourceSheetId);
        } else if (slot.kind === 'kpi') {
          needed.add(slot.kpi.metric.sourceSheetId);
          if (slot.kpi.metric.sourceTableId) {
            const owner = dataSheets.find((s) =>
              s.tables?.some((t) => t.id === slot.kpi.metric.sourceTableId),
            );
            if (owner) needed.add(owner.id);
          }
          if (slot.kpi.showSubmetric && slot.kpi.submetric) {
            needed.add(slot.kpi.submetric.sourceSheetId);
            if (slot.kpi.submetric.sourceTableId) {
              const subOwner = dataSheets.find((s) =>
                s.tables?.some((t) => t.id === slot.kpi.submetric?.sourceTableId),
              );
              if (subOwner) needed.add(subOwner.id);
            }
          }
        }
      }
      for (const flt of dashboardFilters) {
        if (flt.tableSheetId) needed.add(flt.tableSheetId);
        const owner = dataSheets.find((s) => s.tables?.some((t) => t.id === flt.tableId));
        if (owner) needed.add(owner.id);
      }
    }

    const prev = evalCacheRef.current;
    const dataUnchanged =
      prev !== null &&
      prev.namedRanges === dataWorkbook.namedRanges &&
      prev.deps.length === dataSheets.length &&
      dataSheets.every((s, idx) => {
        const p = prev.deps[idx];
        return (
          p.id === s.id &&
          p.name === s.name &&
          p.rowCount === s.rowCount &&
          p.colCount === s.colCount &&
          p.cells === s.cells &&
          p.tables === s.tables &&
          p.merges === s.merges
        );
      });

    const cache = dataUnchanged ? new Map(prev.cache) : new Map<string, Record<string, EvalValue>>();
    let changed = !dataUnchanged;
    for (const s of dataSheets) {
      if (needed.has(s.id) && !cache.has(s.id)) {
        cache.set(s.id, evaluateSheetWithSpills(s, dataWorkbook).values);
        changed = true;
      }
    }

    if (!changed && prev) {
      return prev.cache;
    }

    evalCacheRef.current = {
      namedRanges: dataWorkbook.namedRanges,
      deps: dataSheets.map((s) => ({
        id: s.id,
        name: s.name,
        rowCount: s.rowCount,
        colCount: s.colCount,
        cells: s.cells,
        tables: s.tables,
        merges: s.merges,
      })),
      cache,
    };
    return cache;
  }, [
    dataWorkbook,
    dataSheets,
    activeInsight.slots,
    dashboardFilters,
    chartModal?.open,
    cellRangeModal?.open,
    kpiModal?.open,
    exportModalOpen,
  ]);

  // Build live object catalog (existing charts + pivot tables on worksheets)
  const library = useMemo<LibraryItem[]>(() => {
    const items: LibraryItem[] = [];
    for (const s of dataSheets) {
      for (const ch of s.charts ?? []) {
        items.push({
          key: `chart:${s.id}:${ch.id}`,
          ref: { kind: 'chart', sheetId: s.id, chartId: ch.id },
          title: ch.title.trim() || 'Untitled chart',
          sheetName: s.name,
          subtitle: `${ch.type.charAt(0).toUpperCase()}${ch.type.slice(1)} chart`,
        });
      }
      for (const p of s.pivots ?? []) {
        items.push({
          key: `pivot:${s.id}:${p.id}`,
          ref: { kind: 'pivot', sheetId: s.id, pivotId: p.id },
          title: p.name.trim() || 'Pivot Table',
          sheetName: s.name,
          subtitle: p.source.kind === 'table' ? 'Pivot (table-linked)' : 'Pivot (range-linked)',
        });
      }
    }
    return items;
  }, [dataSheets]);

  const isCanvas = activeInsight.layout === 'canvas';
  const visibleCount = slotCountForLayout(activeInsight.layout);
  const paddedSlots = useMemo(
    () =>
      isCanvas
        ? normalizeSlots(activeInsight.slots, Math.max(4, activeInsight.slots.length))
        : normalizeSlots(activeInsight.slots, Math.max(4, visibleCount)),
    [activeInsight.slots, isCanvas, visibleCount],
  );
  const visibleSlots = useMemo(
    () => (isCanvas ? paddedSlots : paddedSlots.slice(0, visibleCount)),
    [isCanvas, paddedSlots, visibleCount],
  );
  const canvasPlacements = useMemo(
    () =>
      isCanvas
        ? ensureCanvasPlacements(paddedSlots, activeInsight.placements, 'canvas')
        : {},
    [isCanvas, paddedSlots, activeInsight.placements],
  );
  const placedKeys = useMemo(
    () =>
      new Set(
        visibleSlots.filter((s): s is DashboardWidgetRef => s !== null).map(widgetRefKey),
      ),
    [visibleSlots],
  );

  // Resolve the inline pivot currently open in PivotEditorDrawer (if any)
  const activeInlinePivotEntry = useMemo(() => {
    if (!editingInlinePivotId) return null;
    for (let i = 0; i < paddedSlots.length; i++) {
      const s = paddedSlots[i];
      if (s && s.kind === 'inline-pivot' && s.id === editingInlinePivotId) {
        return { slotIdx: i, ref: s };
      }
    }
    return null;
  }, [editingInlinePivotId, paddedSlots]);

  const handleAddDashboardFilter = (entry: {
    tableId: string;
    tableSheetId: string;
    tableName: string;
    field: string;
  }) => {
    const key = `${entry.tableId}::${entry.field.toLowerCase()}`;
    setJustAddedFilterKey(key);
    onUpdateDashboard((prev) => {
      const current = prev.filters ?? [];
      if (
        current.some(
          (f) => f.tableId === entry.tableId && f.field.toLowerCase() === entry.field.toLowerCase(),
        )
      ) {
        return prev;
      }
      return {
        ...prev,
        filters: [...current, { ...entry, allowedValues: null }],
      };
    });
  };

  const handleChangeDashboardFilter = (index: number, allowedValues: string[] | null) => {
    onUpdateDashboard((prev) => {
      const current = prev.filters ?? [];
      if (index < 0 || index >= current.length) return prev;
      return {
        ...prev,
        filters: current.map((f, i) => (i === index ? { ...f, allowedValues } : f)),
      };
    });
  };

  const handleRemoveDashboardFilter = (index: number) => {
    onUpdateDashboard((prev) => {
      const current = prev.filters ?? [];
      const removed = current[index];
      if (removed) {
        const key = `${removed.tableId}::${removed.field.toLowerCase()}`;
        setJustAddedFilterKey((cur) => (cur === key ? null : cur));
      }
      const next = current.filter((_, i) => i !== index);
      if (next.length === 0) {
        const { filters: _omit, ...rest } = prev;
        return rest;
      }
      return { ...prev, filters: next };
    });
  };

  const handleResetAllDashboardFilters = () => {
    onUpdateDashboard((prev) => {
      const current = prev.filters ?? [];
      if (current.length === 0) return prev;
      return {
        ...prev,
        filters: current.map((f) => ({ ...f, allowedValues: null })),
      };
    });
  };

  const updateActiveInsight = (
    updater: (current: DashboardInsight) => DashboardInsight,
  ) => {
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      const nextInsights = normalized.insights.map((ins) =>
        ins.id === normalized.activeInsightId ? updater(ins) : ins,
      );
      return buildNextDashboardConfig(nextInsights, normalized.activeInsightId, prev.filters);
    });
  };

  const handleSelectInsight = (id: string) => {
    if (id === activeInsightId) return;
    if (isProtected) {
      if (insights.some((ins) => ins.id === id)) {
        setViewedInsightId(id);
      }
      return;
    }
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      if (!normalized.insights.some((ins) => ins.id === id)) return prev;
      return buildNextDashboardConfig(normalized.insights, id, prev.filters);
    });
  };

  const handleAddInsight = () => {
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      const newInsight: DashboardInsight = {
        id: createInlineWidgetId('insight'),
        name: nextInsightName(normalized.insights),
        layout: '2-vertical',
        slots: [null, null, null, null],
      };
      return buildNextDashboardConfig(
        [...normalized.insights, newInsight],
        newInsight.id,
        prev.filters,
      );
    });
  };

  const handleRenameInsight = (id: string, nextName: string) => {
    const trimmed = nextName.trim();
    if (!trimmed) return;
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      const nextInsights = normalized.insights.map((ins) =>
        ins.id === id ? { ...ins, name: trimmed } : ins,
      );
      return buildNextDashboardConfig(nextInsights, normalized.activeInsightId, prev.filters);
    });
  };

  const handleReorderInsight = (fromIdx: number, toIdx: number) => {
    if (fromIdx === toIdx) return;
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      const nextInsights = [...normalized.insights];
      if (
        fromIdx < 0 ||
        fromIdx >= nextInsights.length ||
        toIdx < 0 ||
        toIdx >= nextInsights.length
      ) {
        return prev;
      }
      const [moved] = nextInsights.splice(fromIdx, 1);
      nextInsights.splice(toIdx, 0, moved);
      return buildNextDashboardConfig(nextInsights, normalized.activeInsightId, prev.filters);
    });
  };

  const handleDuplicateInsight = (id: string) => {
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      const srcIdx = normalized.insights.findIndex((ins) => ins.id === id);
      if (srcIdx < 0) return prev;
      const src = normalized.insights[srcIdx];
      const existingNames = new Set(
        normalized.insights.map((ins) => ins.name.trim().toLowerCase()),
      );
      let copyName = `${src.name} Copy`;
      if (existingNames.has(copyName.toLowerCase())) {
        let n = 2;
        while (existingNames.has(`${src.name} Copy ${n}`.toLowerCase())) n += 1;
        copyName = `${src.name} Copy ${n}`;
      }
      const duplicatedPlacements = cloneCanvasPlacements(src.placements);
      const duplicated: DashboardInsight = {
        id: createInlineWidgetId('insight'),
        name: copyName,
        layout: src.layout,
        slots: normalizeSlots(src.slots, Math.max(4, src.slots.length)).map((slot) =>
          slot ? cloneWidgetRef(slot) : null,
        ),
        ...(duplicatedPlacements ? { placements: duplicatedPlacements } : {}),
      };
      const nextInsights = [...normalized.insights];
      nextInsights.splice(srcIdx + 1, 0, duplicated);
      return buildNextDashboardConfig(nextInsights, duplicated.id, prev.filters);
    });
  };

  const handleDeleteInsight = (id: string) => {
    onUpdateDashboard((prev) => {
      const normalized = normalizeDashboardInsights(prev);
      if (normalized.insights.length <= 1) return prev;
      const removeIdx = normalized.insights.findIndex((ins) => ins.id === id);
      if (removeIdx < 0) return prev;
      const nextInsights = normalized.insights.filter((ins) => ins.id !== id);
      const nextActiveId =
        normalized.activeInsightId === id
          ? nextInsights[Math.min(removeIdx, nextInsights.length - 1)].id
          : normalized.activeInsightId;
      return buildNextDashboardConfig(nextInsights, nextActiveId, prev.filters);
    });
  };

  const setLayout = (layout: DashboardLayoutMode) => {
    updateActiveInsight((cur) => {
      const slots = normalizeSlots(cur.slots, Math.max(4, cur.slots.length));
      if (layout === 'canvas') {
        const placements = ensureCanvasPlacements(slots, cur.placements, cur.layout);
        return {
          ...cur,
          layout,
          slots,
          placements,
        };
      }
      return {
        ...cur,
        layout,
        slots,
      };
    });
  };

  const assignWidgetToSlot = (
    slotIdx: number,
    ref: DashboardWidgetRef,
    explicitPlacement?: DashboardCanvasPlacement,
  ) => {
    updateActiveInsight((cur) => {
      const next = normalizeSlots(cur.slots, Math.max(4, slotIdx + 1, cur.slots.length));
      next[slotIdx] = ref;
      if (cur.layout === 'canvas') {
        const nextPlacements = ensureCanvasPlacements(cur.slots, cur.placements, 'canvas');
        if (explicitPlacement) {
          nextPlacements[String(slotIdx)] = explicitPlacement;
        } else if (!nextPlacements[String(slotIdx)]) {
          const { w, h } = defaultCanvasSizeForKind(ref.kind);
          nextPlacements[String(slotIdx)] = findOpenCanvasPlacement(next, nextPlacements, w, h);
        }
        return { ...cur, slots: next, placements: nextPlacements };
      }
      return { ...cur, slots: next };
    });
    setPickerSlotIndex(null);
  };

  const pickTargetSlotIndex = (preferredIdx: number | null): number => {
    if (isCanvas) {
      if (preferredIdx !== null && preferredIdx >= 0) {
        return preferredIdx;
      }
      const openIdx = paddedSlots.findIndex((s) => s === null);
      return openIdx >= 0 ? openIdx : paddedSlots.length;
    }
    if (preferredIdx !== null && preferredIdx >= 0 && preferredIdx < visibleCount) {
      return preferredIdx;
    }
    const openIdx = visibleSlots.findIndex((s) => s === null);
    return openIdx >= 0 ? openIdx : visibleCount - 1;
  };

  const clearSlot = (slotIdx: number) => {
    const target = paddedSlots[slotIdx];
    if (target && target.kind === 'inline-pivot' && target.id === editingInlinePivotId) {
      setEditingInlinePivotId(null);
    }
    if (target && target.kind === 'text-box' && target.id === editingTextBoxId) {
      setEditingTextBoxId(null);
    }
    updateActiveInsight((cur) => {
      const next = normalizeSlots(cur.slots, Math.max(4, slotIdx + 1, cur.slots.length));
      next[slotIdx] = null;
      if (cur.placements) {
        const nextPlacements = { ...cur.placements };
        delete nextPlacements[String(slotIdx)];
        return {
          ...cur,
          slots: next,
          placements: Object.keys(nextPlacements).length > 0 ? nextPlacements : undefined,
        };
      }
      return { ...cur, slots: next };
    });
  };

  const swapSlots = (fromIdx: number, toIdx: number) => {
    if (fromIdx === toIdx) return;
    updateActiveInsight((cur) => {
      const next = normalizeSlots(cur.slots, Math.max(4, fromIdx + 1, toIdx + 1, cur.slots.length));
      const tmp = next[fromIdx];
      next[fromIdx] = next[toIdx];
      next[toIdx] = tmp;
      return { ...cur, slots: next };
    });
  };

  const addToNextOpenSlot = (ref: DashboardWidgetRef) => {
    assignWidgetToSlot(pickTargetSlotIndex(null), ref);
  };

  const handleCommitCanvasPlacement = (
    slotIdx: number,
    nextPlacement: DashboardCanvasPlacement,
  ) => {
    updateActiveInsight((cur) => {
      if (cur.layout !== 'canvas') return cur;
      const nextPlacements = ensureCanvasPlacements(cur.slots, cur.placements, 'canvas');
      const key = String(slotIdx);
      const prev = nextPlacements[key];
      const moved =
        !prev || prev.x !== nextPlacement.x || prev.y !== nextPlacement.y;
      const othersMaxZ = Object.entries(nextPlacements).reduce(
        (m, [k, p]) => (k !== key && p.zIndex > m ? p.zIndex : m),
        0,
      );
      const isAlreadyOnTop = prev !== undefined && prev.zIndex > othersMaxZ;
      nextPlacements[key] = {
        ...nextPlacement,
        zIndex: moved && !isAlreadyOnTop ? othersMaxZ + 1 : nextPlacement.zIndex,
      };
      const maxZ = nextMaxZIndex(nextPlacements) - 1;
      const finalPlacements =
        maxZ > 50 ? compactCanvasZIndices(nextPlacements) : nextPlacements;
      return { ...cur, placements: finalPlacements };
    });
  };

  const handleBringForward = (slotIdx: number) => {
    updateActiveInsight((cur) => {
      if (cur.layout !== 'canvas') return cur;
      const nextPlacements = ensureCanvasPlacements(cur.slots, cur.placements, 'canvas');
      const existing = nextPlacements[String(slotIdx)];
      if (!existing) return cur;
      nextPlacements[String(slotIdx)] = {
        ...existing,
        zIndex: nextMaxZIndex(nextPlacements),
      };
      return { ...cur, placements: compactCanvasZIndices(nextPlacements) };
    });
  };

  const handleSendBack = (slotIdx: number) => {
    updateActiveInsight((cur) => {
      if (cur.layout !== 'canvas') return cur;
      const nextPlacements = ensureCanvasPlacements(cur.slots, cur.placements, 'canvas');
      const existing = nextPlacements[String(slotIdx)];
      if (!existing) return cur;
      nextPlacements[String(slotIdx)] = { ...existing, zIndex: 0 };
      return { ...cur, placements: compactCanvasZIndices(nextPlacements) };
    });
  };

  const handleDropLibraryWidgetOnCanvas = (
    ref: DashboardWidgetRef,
    x: number,
    y: number,
  ) => {
    updateActiveInsight((cur) => {
      const slots = normalizeSlots(cur.slots, Math.max(4, cur.slots.length));
      const openIdx = slots.findIndex((s) => s === null);
      const targetIdx = openIdx >= 0 ? openIdx : slots.length;
      if (targetIdx >= slots.length) slots.push(null);
      slots[targetIdx] = ref;
      const nextPlacements = ensureCanvasPlacements(cur.slots, cur.placements, cur.layout);
      const { w, h } = defaultCanvasSizeForKind(ref.kind);
      nextPlacements[String(targetIdx)] = {
        x: Math.max(0, Math.round(x)),
        y: Math.max(0, Math.round(y)),
        w,
        h,
        zIndex: nextMaxZIndex(nextPlacements),
      };
      return {
        ...cur,
        layout: 'canvas',
        slots,
        placements: compactCanvasZIndices(nextPlacements),
      };
    });
  };

  const openCreateChart = (slotIdx: number | null) => {
    setPickerSlotIndex(null);
    setChartModal({
      open: true,
      mode: 'create',
      targetSlotIdx: slotIdx,
    });
  };

  const openEditInlineChart = (
    ref: Extract<DashboardWidgetRef, { kind: 'inline-chart' }>,
    slotIdx: number,
  ) => {
    setChartModal({
      open: true,
      mode: 'edit',
      targetSlotIdx: slotIdx,
      inlineId: ref.id,
      sourceSheetId: ref.sourceSheetId,
      sourceTableId: ref.sourceTableId,
      chart: ref.chart,
    });
  };

  const handleSaveInlineChart = (
    sourceSheetId: string,
    chart: SheetChart,
    sourceTableId?: string,
  ) => {
    if (!chartModal) return;
    if (chartModal.mode === 'edit' && chartModal.inlineId) {
      const targetId = chartModal.inlineId;
      updateActiveInsight((cur) => ({
        ...cur,
        slots: normalizeSlots(cur.slots, 4).map((s) =>
          s && s.kind === 'inline-chart' && s.id === targetId
            ? { ...s, sourceSheetId, sourceTableId, chart }
            : s,
        ),
      }));
    } else {
      const targetIdx = pickTargetSlotIndex(chartModal.targetSlotIdx);
      assignWidgetToSlot(targetIdx, {
        kind: 'inline-chart',
        id: createInlineWidgetId('dchart'),
        sourceSheetId,
        sourceTableId,
        chart,
      });
    }
  };

  const openCreatePivot = (slotIdx: number | null) => {
    setPickerSlotIndex(null);
    setPivotModal({
      open: true,
      mode: 'create',
      targetSlotIdx: slotIdx,
    });
  };

  const handleCreateInlinePivot = (name: string, source: PivotSource) => {
    if (!pivotModal) return;
    const inlineId = createInlineWidgetId('dpivot');
    const pivot: SheetPivotTable = {
      id: createPivotId(),
      name,
      anchor: { row: 0, col: 0 },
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
    const targetIdx = pickTargetSlotIndex(pivotModal.targetSlotIdx);
    assignWidgetToSlot(targetIdx, {
      kind: 'inline-pivot',
      id: inlineId,
      pivot,
    });
    setEditingInlinePivotId(inlineId);
  };

  const handleUpdateInlinePivot = (
    _pivotId: string,
    updater: (prev: SheetPivotTable) => SheetPivotTable,
  ) => {
    if (!editingInlinePivotId) return;
    const targetId = editingInlinePivotId;
    updateActiveInsight((cur) => ({
      ...cur,
      slots: normalizeSlots(cur.slots, 4).map((s) =>
        s && s.kind === 'inline-pivot' && s.id === targetId
          ? { ...s, pivot: updater(s.pivot) }
          : s,
      ),
    }));
  };

  const handleChangeInlinePivotSource = (_pivotId: string, source: PivotSource) => {
    if (!pivotModal?.inlineId) return;
    const targetId = pivotModal.inlineId;
    updateActiveInsight((cur) => ({
      ...cur,
      slots: normalizeSlots(cur.slots, 4).map((s) =>
        s && s.kind === 'inline-pivot' && s.id === targetId
          ? { ...s, pivot: { ...s.pivot, source } }
          : s,
      ),
    }));
  };

  const handleDeleteInlinePivot = () => {
    if (!editingInlinePivotId) return;
    const targetId = editingInlinePivotId;
    setEditingInlinePivotId(null);
    updateActiveInsight((cur) => {
      const slots = normalizeSlots(cur.slots, Math.max(4, cur.slots.length));
      const nextPlacements = cur.placements ? { ...cur.placements } : undefined;
      const nextSlots = slots.map((s, idx) => {
        if (s && s.kind === 'inline-pivot' && s.id === targetId) {
          if (nextPlacements) delete nextPlacements[String(idx)];
          return null;
        }
        return s;
      });
      return {
        ...cur,
        slots: nextSlots,
        ...(nextPlacements && Object.keys(nextPlacements).length > 0
          ? { placements: nextPlacements }
          : { placements: undefined }),
      };
    });
  };

  const openCreateTextBox = (slotIdx: number | null) => {
    setPickerSlotIndex(null);
    const id = createInlineWidgetId('dtext');
    const targetIdx = pickTargetSlotIndex(slotIdx);
    assignWidgetToSlot(targetIdx, {
      kind: 'text-box',
      id,
      textBox: createDefaultDashboardTextBox(),
    });
    setEditingTextBoxId(id);
  };

  const handleUpdateTextBox = (id: string, nextTextBox: DashboardTextBox) => {
    updateActiveInsight((cur) => ({
      ...cur,
      slots: normalizeSlots(cur.slots, 4).map((s) =>
        s && s.kind === 'text-box' && s.id === id ? { ...s, textBox: nextTextBox } : s,
      ),
    }));
  };

  const openCreateCellRange = (slotIdx: number | null) => {
    setPickerSlotIndex(null);
    setCellRangeModal({
      open: true,
      mode: 'create',
      targetSlotIdx: slotIdx,
    });
  };

  const openEditCellRange = (
    ref: Extract<DashboardWidgetRef, { kind: 'cell-range' }>,
    slotIdx: number,
  ) => {
    setCellRangeModal({
      open: true,
      mode: 'edit',
      targetSlotIdx: slotIdx,
      inlineId: ref.id,
      cellRange: ref.cellRange,
    });
  };

  const handleSaveCellRange = (cellRange: DashboardCellRange) => {
    if (!cellRangeModal) return;
    if (cellRangeModal.mode === 'edit' && cellRangeModal.inlineId) {
      const targetId = cellRangeModal.inlineId;
      updateActiveInsight((cur) => ({
        ...cur,
        slots: normalizeSlots(cur.slots, 4).map((s) =>
          s && s.kind === 'cell-range' && s.id === targetId ? { ...s, cellRange } : s,
        ),
      }));
    } else {
      const targetIdx = pickTargetSlotIndex(cellRangeModal.targetSlotIdx);
      assignWidgetToSlot(targetIdx, {
        kind: 'cell-range',
        id: createInlineWidgetId('drange'),
        cellRange,
      });
    }
  };

  const openCreateKpi = (slotIdx: number | null) => {
    setPickerSlotIndex(null);
    setKpiModal({
      open: true,
      mode: 'create',
      targetSlotIdx: slotIdx,
    });
  };

  const openEditKpi = (
    ref: Extract<DashboardWidgetRef, { kind: 'kpi' }>,
    slotIdx: number,
  ) => {
    setKpiModal({
      open: true,
      mode: 'edit',
      targetSlotIdx: slotIdx,
      inlineId: ref.id,
      kpi: ref.kpi,
    });
  };

  const handleSaveKpi = (kpi: DashboardKpi) => {
    if (!kpiModal) return;
    if (kpiModal.mode === 'edit' && kpiModal.inlineId) {
      const targetId = kpiModal.inlineId;
      updateActiveInsight((cur) => ({
        ...cur,
        slots: normalizeSlots(cur.slots, 4).map((s) =>
          s && s.kind === 'kpi' && s.id === targetId ? { ...s, kpi } : s,
        ),
      }));
    } else {
      const targetIdx = pickTargetSlotIndex(kpiModal.targetSlotIdx);
      assignWidgetToSlot(targetIdx, {
        kind: 'kpi',
        id: createInlineWidgetId('dkpi'),
        kpi,
      });
    }
  };

  const resolveWidget = (ref: DashboardWidgetRef): ResolvedWidget => {
    if (ref.kind === 'text-box') {
      return {
        ok: true,
        kind: 'text-box',
        isInline: true,
        inlineId: ref.id,
        textBox: ref.textBox,
      };
    }

    if (ref.kind === 'kpi') {
      const sourceSheet =
        workbook.sheets.find((s) => s.id === ref.kpi.metric.sourceSheetId) ??
        (ref.kpi.metric.sourceTableId
          ? dataSheets.find((s) =>
              s.tables?.some((t) => t.id === ref.kpi.metric.sourceTableId),
            )
          : undefined) ??
        null;
      const effectiveKpi = applyDashboardFiltersToKpi(ref.kpi, dashboardFilters);
      const dashFilterSummary = getDashboardFilterSummaryForTableIds(dashboardFilters, [
        ref.kpi.metric.sourceKind === 'table' ? ref.kpi.metric.sourceTableId : undefined,
        ref.kpi.showSubmetric && ref.kpi.submetric?.sourceKind === 'table'
          ? ref.kpi.submetric.sourceTableId
          : undefined,
      ]);
      return {
        ok: true,
        kind: 'kpi',
        isInline: true,
        inlineId: ref.id,
        sheet: sourceSheet,
        kpi: effectiveKpi,
        dashFilterSummary,
      };
    }

    if (ref.kind === 'cell-range') {
      const sourceSheet =
        workbook.sheets.find((s) => s.id === ref.cellRange.sourceSheetId) ??
        dataSheets.find((s) => s.tables?.some((t) => t.id === ref.cellRange.sourceTableId));
      if (!sourceSheet) return { ok: false, label: 'Source sheet was deleted.' };
      const liveTable = ref.cellRange.sourceTableId
        ? sourceSheet.tables?.find((t) => t.id === ref.cellRange.sourceTableId)
        : undefined;
      const effectiveCellRange: DashboardCellRange = liveTable
        ? { ...ref.cellRange, range: { ...liveTable.range } }
        : ref.cellRange;
      const hiddenRows = liveTable
        ? getHiddenRowsForFilteredTable(
            sourceSheet,
            liveTable,
            dashboardFilters,
            evalCache.get(sourceSheet.id),
          )
        : undefined;
      const dashFilterSummary = getDashboardFilterSummaryForTableIds(dashboardFilters, [
        liveTable?.id,
      ]);
      return {
        ok: true,
        kind: 'cell-range',
        isInline: true,
        inlineId: ref.id,
        sheet: sourceSheet,
        cellRange: effectiveCellRange,
        hiddenRows,
        dashFilterSummary,
      };
    }

    if (ref.kind === 'inline-chart') {
      const sourceSheet =
        workbook.sheets.find((s) => s.id === ref.sourceSheetId) ??
        dataSheets.find((s) => s.tables?.some((t) => t.id === ref.sourceTableId));
      if (!sourceSheet) return { ok: false, label: 'Source sheet was deleted.' };
      // If linked to a structured table, auto-expand the chart range to match the live table!
      const liveTable = ref.sourceTableId
        ? sourceSheet.tables?.find((t) => t.id === ref.sourceTableId)
        : undefined;
      const baseChart = liveTable
        ? { ...ref.chart, range: { ...liveTable.range }, firstRowHeader: true }
        : ref.chart;
      const effectiveChart = applyDashboardFiltersToChart(baseChart, dashboardFilters);
      const dashFilterSummary =
        baseChart.dataMode === 'table-aggregate'
          ? getDashboardFilterSummaryForTableIds(dashboardFilters, [
              baseChart.tableAggregate?.tableId,
            ])
          : [];
      return {
        ok: true,
        kind: 'chart',
        isInline: true,
        inlineId: ref.id,
        sourceTableId: ref.sourceTableId,
        sheet: sourceSheet,
        chart: effectiveChart,
        dashFilterSummary,
      };
    }

    if (ref.kind === 'inline-pivot') {
      const srcSheet =
        workbook.sheets.find((s) => s.id === ref.pivot.source.sheetId) ?? dataSheets[0] ?? sheet;
      const effectivePivot = applyDashboardFiltersToPivot(ref.pivot, dashboardFilters);
      const dashFilterSummary =
        ref.pivot.source.kind === 'table'
          ? getDashboardFilterSummaryForTableIds(dashboardFilters, [ref.pivot.source.tableId])
          : [];
      return {
        ok: true,
        kind: 'pivot',
        isInline: true,
        inlineId: ref.id,
        sheet: srcSheet,
        pivot: effectivePivot,
        dashFilterSummary,
      };
    }

    const ownerSheet = workbook.sheets.find((s) => s.id === ref.sheetId);
    if (ref.kind === 'chart') {
      const chart =
        ownerSheet?.charts?.find((c) => c.id === ref.chartId) ??
        workbook.sheets.flatMap((s) => s.charts ?? []).find((c) => c.id === ref.chartId);
      const actualSheet =
        ownerSheet && ownerSheet.charts?.some((c) => c.id === ref.chartId)
          ? ownerSheet
          : workbook.sheets.find((s) => s.charts?.some((c) => c.id === ref.chartId));
      if (!chart || !actualSheet) return { ok: false, label: 'Chart was deleted or moved.' };
      const effectiveChart = applyDashboardFiltersToChart(chart, dashboardFilters);
      const dashFilterSummary =
        chart.dataMode === 'table-aggregate'
          ? getDashboardFilterSummaryForTableIds(dashboardFilters, [
              chart.tableAggregate?.tableId,
            ])
          : [];
      return {
        ok: true,
        kind: 'chart',
        isInline: false,
        sheet: actualSheet,
        chart: effectiveChart,
        dashFilterSummary,
      };
    }
    const pivot =
      ownerSheet?.pivots?.find((p) => p.id === ref.pivotId) ??
      workbook.sheets.flatMap((s) => s.pivots ?? []).find((p) => p.id === ref.pivotId);
    const actualSheet =
      ownerSheet && ownerSheet.pivots?.some((p) => p.id === ref.pivotId)
        ? ownerSheet
        : workbook.sheets.find((s) => s.pivots?.some((p) => p.id === ref.pivotId));
    if (!pivot || !actualSheet) return { ok: false, label: 'Pivot table was deleted.' };
    const effectivePivot = applyDashboardFiltersToPivot(pivot, dashboardFilters);
    const dashFilterSummary =
      pivot.source.kind === 'table'
        ? getDashboardFilterSummaryForTableIds(dashboardFilters, [pivot.source.tableId])
        : [];
    return {
      ok: true,
      kind: 'pivot',
      isInline: false,
      sheet: actualSheet,
      pivot: effectivePivot,
      dashFilterSummary,
    };
  };

  const gridClass =
    activeInsight.layout === '2-vertical'
      ? 'grid-cols-1 md:grid-cols-2 grid-rows-2 md:grid-rows-1'
      : activeInsight.layout === '2-horizontal'
        ? 'grid-cols-1 grid-rows-2'
        : 'grid-cols-1 md:grid-cols-2 grid-rows-4 md:grid-rows-2';

  const handleLibraryDragStart = (e: React.DragEvent, ref: DashboardWidgetRef) => {
    setDraggingFromSlot(null);
    e.dataTransfer.effectAllowed = 'copy';
    e.dataTransfer.setData(DRAG_WIDGET_MIME, JSON.stringify(ref));
    e.dataTransfer.setData('text/plain', widgetRefKey(ref));
  };

  const handleSlotDragStart = (e: React.DragEvent, slotIdx: number) => {
    setDraggingFromSlot(slotIdx);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData(DRAG_SLOT_MIME, String(slotIdx));
    e.dataTransfer.setData('text/plain', `slot:${slotIdx}`);
  };

  const handleSlotDragOver = (e: React.DragEvent, slotIdx: number) => {
    if (
      e.dataTransfer.types.includes(DRAG_WIDGET_MIME) ||
      e.dataTransfer.types.includes(DRAG_SLOT_MIME)
    ) {
      e.preventDefault();
      e.dataTransfer.dropEffect = e.dataTransfer.types.includes(DRAG_SLOT_MIME) ? 'move' : 'copy';
      if (dragOverSlot !== slotIdx) setDragOverSlot(slotIdx);
    }
  };

  const handleSlotDrop = (e: React.DragEvent, slotIdx: number) => {
    e.preventDefault();
    setDragOverSlot(null);
    const slotRaw = e.dataTransfer.getData(DRAG_SLOT_MIME);
    if (slotRaw !== '') {
      const fromIdx = Number(slotRaw);
      if (Number.isInteger(fromIdx) && fromIdx >= 0) {
        swapSlots(fromIdx, slotIdx);
      }
      setDraggingFromSlot(null);
      return;
    }
    const widgetRaw = e.dataTransfer.getData(DRAG_WIDGET_MIME);
    if (widgetRaw) {
      try {
        const ref = JSON.parse(widgetRaw) as DashboardWidgetRef;
        if (
          ref &&
          (ref.kind === 'chart' ||
            ref.kind === 'pivot' ||
            ref.kind === 'inline-chart' ||
            ref.kind === 'inline-pivot' ||
            ref.kind === 'text-box' ||
            ref.kind === 'cell-range' ||
            ref.kind === 'kpi')
        ) {
          assignWidgetToSlot(slotIdx, ref);
        }
      } catch {
        // Ignore malformed drop payload
      }
    }
  };

  const chartsList = library.filter((i) => i.ref.kind === 'chart');
  const pivotsList = library.filter((i) => i.ref.kind === 'pivot');
  const filledCount = visibleSlots.filter(Boolean).length;
  const fallbackDataSheet = dataSheets[0] ?? sheet;

  const canPrevSlide = activeInsightIdx > 0;
  const canNextSlide = activeInsightIdx < insights.length - 1;
  const narrowedFilterCount = dashboardFilters.filter((f) => f.allowedValues !== null).length;
  const canUseBrowserFullscreen =
    typeof document !== 'undefined' && Boolean(document.fullscreenEnabled);

  return (
    <div
      ref={presentationRootRef}
      className={
        presenting
          ? 'fixed inset-0 z-50 flex flex-col bg-slate-100 overflow-hidden'
          : 'flex flex-1 min-h-0 flex-col bg-slate-50 overflow-hidden'
      }
    >
      {presenting ? (
        <>
          {/* Minimal Presentation Slide Header */}
          <div className="flex h-12 shrink-0 items-center justify-between gap-3 border-b border-slate-200 bg-white px-4 shadow-xs">
            <div className="flex items-center gap-2.5 min-w-0">
              <div className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
                <Presentation className="h-4 w-4" />
              </div>
              <div className="flex items-baseline gap-2 min-w-0">
                <span className="truncate text-sm font-semibold text-slate-900">
                  {activeInsight.name}
                </span>
                <span className="hidden sm:inline truncate text-xs text-slate-400">
                  {sheet.name}
                </span>
              </div>
            </div>

            <div className="flex items-center gap-1.5 shrink-0">
              {dashboardFilters.length > 0 && (
                <button
                  type="button"
                  onClick={() => setShowPresentationFilters((v) => !v)}
                  className={`inline-flex h-8 items-center gap-1.5 rounded-md border px-2.5 text-xs font-semibold cursor-pointer whitespace-nowrap transition-colors ${
                    showPresentationFilters || narrowedFilterCount > 0
                      ? 'border-[#0D6E52]/50 bg-[#ECFDF5] text-[#065F46]'
                      : 'border-slate-200 bg-white text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46]'
                  }`}
                  title="Show or hide dashboard filters"
                  aria-pressed={showPresentationFilters}
                >
                  <Filter className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Filters</span>
                  {narrowedFilterCount > 0 && (
                    <span className="inline-flex h-4 min-w-[16px] items-center justify-center rounded-full bg-[#0D6E52] px-1 text-[10px] font-bold text-white tabular-nums">
                      {narrowedFilterCount}
                    </span>
                  )}
                </button>
              )}

              {canUseBrowserFullscreen && (
                <button
                  type="button"
                  onClick={toggleBrowserFullscreen}
                  className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                  title={isBrowserFullscreen ? 'Exit fullscreen' : 'Enter fullscreen'}
                  aria-label={isBrowserFullscreen ? 'Exit fullscreen' : 'Enter fullscreen'}
                >
                  {isBrowserFullscreen ? (
                    <Minimize2 className="h-3.5 w-3.5" />
                  ) : (
                    <Maximize2 className="h-3.5 w-3.5" />
                  )}
                </button>
              )}

              <button
                type="button"
                onClick={exitPresentation}
                className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-100 hover:text-slate-900 cursor-pointer whitespace-nowrap"
                title="Exit presentation mode (Esc)"
              >
                <X className="h-3.5 w-3.5" />
                <span>Exit</span>
              </button>
            </div>
          </div>

          {/* Optional Read-Only Filter Bar during Presentation */}
          {showPresentationFilters && dashboardFilters.length > 0 && (
            <DashboardFilterBar
              filters={dashboardFilters}
              allTables={allTables}
              usedTableIds={usedTableIds}
              workbook={workbook}
              evalCache={evalCache}
              justAddedKey={null}
              readOnly
              onChangeFilter={handleChangeDashboardFilter}
              onRemoveFilter={handleRemoveDashboardFilter}
              onAddFilter={handleAddDashboardFilter}
              onResetAll={handleResetAllDashboardFilters}
            />
          )}
        </>
      ) : (
        <>
          {/* Dashboard Top Bar */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-3.5 py-2 shrink-0">
            <div className="flex items-center gap-2.5 min-w-0">
              {!isProtected && (
                <button
                  type="button"
                  onClick={() => setLibraryOpen((o) => !o)}
                  className="inline-flex h-8 w-8 sm:h-7 sm:w-7 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer shrink-0"
                  title={libraryOpen ? 'Hide object library' : 'Show object library'}
                  aria-label={libraryOpen ? 'Hide object library' : 'Show object library'}
                >
                  {libraryOpen ? (
                    <PanelLeftClose className="h-3.5 w-3.5" />
                  ) : (
                    <PanelLeftOpen className="h-3.5 w-3.5" />
                  )}
                </button>
              )}
              <div className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
                <LayoutDashboard className="h-4 w-4" />
              </div>
              <div className="min-w-0">
                <h2 className="truncate text-sm font-semibold text-slate-900 leading-tight">
                  {sheet.name}
                </h2>
                <p className="truncate text-[10px] text-slate-500 leading-tight">
                  {isCanvas
                    ? `${filledCount} ${filledCount === 1 ? 'card' : 'cards'} on canvas`
                    : `${filledCount} of ${visibleCount} grid spaces filled`}{' '}
                  · Insight {activeInsightIdx + 1} of {insights.length} · auto-updates live
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0 max-w-full">
              {isProtected ? (
                <button
                  type="button"
                  onClick={onRequestUnlock}
                  className="inline-flex h-7 items-center gap-1.5 rounded-md border border-amber-300 bg-amber-50 px-2.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 cursor-pointer whitespace-nowrap"
                  title={
                    protectedLabel
                      ? `Protected (${protectedLabel}) — click to unlock`
                      : 'Protected — click to unlock'
                  }
                >
                  <Lock className="h-3.5 w-3.5" />
                  <span>Protected · Unlock</span>
                </button>
              ) : (
                <>
              {/* Direct Create Actions */}
              <div className="inline-flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => openCreateChart(null)}
                  disabled={dataSheets.length === 0}
                  className="inline-flex h-7 items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                  title="Create a new chart directly on this dashboard"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <BarChart3 className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Chart</span>
                </button>
                <button
                  type="button"
                  onClick={() => openCreatePivot(null)}
                  disabled={dataSheets.length === 0}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-[#0D6E52] bg-[#ECFDF5] px-2.5 text-xs font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                  title="Create a new pivot table directly on this dashboard"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <TableProperties className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Pivot</span>
                </button>
                <button
                  type="button"
                  onClick={() => openCreateKpi(null)}
                  disabled={dataSheets.length === 0}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-[#0D6E52] bg-white px-2.5 text-xs font-semibold text-[#065F46] hover:bg-[#ECFDF5] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                  title="Create a KPI metric card from a cell range or structured table"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <Gauge className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">KPI</span>
                </button>
                <button
                  type="button"
                  onClick={() => openCreateCellRange(null)}
                  disabled={dataSheets.length === 0}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                  title="Display a formatted cell range from any worksheet"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <Grid3x3 className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Range</span>
                </button>
                <button
                  type="button"
                  onClick={() => openCreateTextBox(null)}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
                  title="Add a formatted text box to this dashboard"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <Type className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Text box</span>
                </button>
                <button
                  type="button"
                  onClick={handleAddInsight}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
                  title="Add a new Insight page to this dashboard tab"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <FilePlus2 className="h-3.5 w-3.5" />
                  <span className="hidden sm:inline">Insight</span>
                </button>
                {dashboardFilters.length === 0 && (
                  <DashboardAddFilterButton
                    allTables={allTables}
                    usedTableIds={usedTableIds}
                    existingFilters={dashboardFilters}
                    evalCache={evalCache}
                    label="Filter"
                    align="right"
                    onAddFilter={handleAddDashboardFilter}
                  />
                )}
              </div>

              <span className="hidden sm:inline-block h-5 w-px bg-slate-200" aria-hidden="true" />

              {/* Layout Mode Switcher */}
              <div
                className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-100 p-0.5 shrink-0"
                role="group"
                aria-label="Dashboard grid layout"
              >
                {(
                  [
                    { id: '2-vertical', label: '2 Vertical', Icon: Columns2 },
                    { id: '2-horizontal', label: '2 Horizontal', Icon: Rows2 },
                    { id: '2x2', label: '2×2 Grid', Icon: LayoutGrid },
                    { id: 'canvas', label: 'Canvas', Icon: Move },
                  ] as const
                ).map(({ id, label, Icon }) => {
                  const active = activeInsight.layout === id;
                  return (
                    <button
                      key={id}
                      type="button"
                      onClick={() => setLayout(id)}
                      className={`inline-flex h-7 items-center gap-1.5 rounded-md px-2.5 text-xs font-medium transition-colors cursor-pointer whitespace-nowrap ${
                        active
                          ? 'bg-white text-[#065F46] shadow-sm border border-slate-200'
                          : 'text-slate-600 hover:text-slate-900 border border-transparent'
                      }`}
                      aria-pressed={active}
                      title={`Switch layout to ${label}`}
                    >
                      <Icon className="h-3.5 w-3.5" />
                      <span className="hidden sm:inline">{label}</span>
                    </button>
                  );
                })}
              </div>
                </>
              )}

              <button
                type="button"
                onClick={enterPresentation}
                className="inline-flex h-7 items-center gap-1.5 rounded-md bg-[#0D6E52] px-2.5 text-xs font-semibold text-white hover:bg-[#0A5842] cursor-pointer whitespace-nowrap"
                title="Present dashboard pages full screen as slides"
              >
                <Presentation className="h-3.5 w-3.5" />
                <span className="hidden sm:inline">Present</span>
              </button>

              <button
                type="button"
                onClick={() => setExportModalOpen(true)}
                className="inline-flex h-7 items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer whitespace-nowrap"
                title="Export selected Insight pages to PDF or images"
              >
                <Download className="h-3.5 w-3.5" />
                <span className="hidden sm:inline">Export</span>
              </button>
            </div>
          </div>

          {/* Insight Pager Bar */}
          <DashboardInsightPager
            insights={insights}
            activeInsightId={activeInsightId}
            readOnly={isReadOnly}
            onSelectInsight={handleSelectInsight}
            onAddInsight={handleAddInsight}
            onRenameInsight={handleRenameInsight}
            onReorderInsight={handleReorderInsight}
            onDuplicateInsight={handleDuplicateInsight}
            onDeleteInsight={handleDeleteInsight}
          />

          {/* Dashboard-wide Table Filter Bar (visible once at least one filter is added) */}
          <DashboardFilterBar
            filters={dashboardFilters}
            allTables={allTables}
            usedTableIds={usedTableIds}
            workbook={workbook}
            evalCache={evalCache}
            justAddedKey={justAddedFilterKey}
            readOnly={isReadOnly}
            onChangeFilter={handleChangeDashboardFilter}
            onRemoveFilter={handleRemoveDashboardFilter}
            onAddFilter={handleAddDashboardFilter}
            onResetAll={handleResetAllDashboardFilters}
          />
        </>
      )}

      {/* Main Split: Object Library + Snap Grid + Optional Inline Pivot Editor */}
      <div className="flex flex-1 min-h-0 overflow-hidden relative">
        {!isReadOnly && libraryOpen && (
          <aside className="w-64 max-w-[85vw] shrink-0 border-r border-slate-200 bg-white flex flex-col min-h-0 overflow-hidden absolute inset-y-0 left-0 z-20 shadow-xl md:static md:shadow-none">
            <div className="flex items-center justify-between border-b border-slate-200 px-3 py-2.5 shrink-0">
              <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Objects ({library.length})
              </span>
              <button
                type="button"
                onClick={() => setLibraryOpen(false)}
                className="rounded p-0.5 text-slate-400 hover:text-slate-700 cursor-pointer md:hidden"
                aria-label="Close library"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {/* Create Directly in Dashboard */}
            <div className="grid grid-cols-2 gap-1.5 border-b border-slate-200 bg-slate-50 p-2.5 shrink-0">
              <button
                type="button"
                onClick={() => openCreateChart(null)}
                disabled={dataSheets.length === 0}
                className="inline-flex items-center justify-center gap-1 rounded-md bg-[#0D6E52] px-2 py-1.5 text-[11px] font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 cursor-pointer"
              >
                <Plus className="h-3 w-3" />
                Chart
              </button>
              <button
                type="button"
                onClick={() => openCreatePivot(null)}
                disabled={dataSheets.length === 0}
                className="inline-flex items-center justify-center gap-1 rounded-md border border-[#0D6E52] bg-[#ECFDF5] px-2 py-1.5 text-[11px] font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 cursor-pointer"
              >
                <Plus className="h-3 w-3" />
                Pivot
              </button>
              <button
                type="button"
                onClick={() => openCreateCellRange(null)}
                disabled={dataSheets.length === 0}
                className="inline-flex items-center justify-center gap-1 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-[11px] font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 cursor-pointer"
              >
                <Plus className="h-3 w-3" />
                Range
              </button>
              <button
                type="button"
                onClick={() => openCreateTextBox(null)}
                className="inline-flex items-center justify-center gap-1 rounded-md border border-slate-300 bg-white px-2 py-1.5 text-[11px] font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
              >
                <Plus className="h-3 w-3" />
                Text box
              </button>
            </div>

            <div className="flex-1 min-h-0 overflow-y-auto p-2.5 space-y-4">
              {library.length === 0 ? (
                <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50 px-3 py-5 text-center text-xs text-slate-500">
                  Create a chart or pivot table right here with the buttons above, or make one on a
                  worksheet and drag it in.
                </div>
              ) : (
                <>
                  {/* Charts */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-1.5 px-1 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                      <BarChart3 className="h-3 w-3" />
                      Worksheet Charts ({chartsList.length})
                    </div>
                    {chartsList.length === 0 ? (
                      <div className="px-2 py-1.5 text-[11px] text-slate-400">
                        No worksheet charts
                      </div>
                    ) : (
                      chartsList.map((item) => {
                        const placed = placedKeys.has(item.key);
                        return (
                          <div
                            key={item.key}
                            draggable
                            onDragStart={(e) => handleLibraryDragStart(e, item.ref)}
                            onClick={() => addToNextOpenSlot(item.ref)}
                            className="group flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 hover:border-[#0D6E52] hover:bg-[#ECFDF5]/60 cursor-grab active:cursor-grabbing transition-colors"
                            title="Drag onto a grid slot, or click to add"
                          >
                            <GripVertical className="h-3.5 w-3.5 text-slate-300 group-hover:text-[#0D6E52] shrink-0" />
                            <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                            <div className="min-w-0 flex-1">
                              <div className="truncate text-xs font-semibold text-slate-800">
                                {item.title}
                              </div>
                              <div className="truncate text-[10px] text-slate-500">
                                {item.sheetName} · {item.subtitle}
                              </div>
                            </div>
                            {placed && (
                              <span
                                className="h-1.5 w-1.5 rounded-full bg-[#0D6E52] shrink-0"
                                title="Placed on this dashboard"
                              />
                            )}
                          </div>
                        );
                      })
                    )}
                  </div>

                  {/* Pivot Tables */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-1.5 px-1 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                      <TableProperties className="h-3 w-3" />
                      Worksheet Pivots ({pivotsList.length})
                    </div>
                    {pivotsList.length === 0 ? (
                      <div className="px-2 py-1.5 text-[11px] text-slate-400">
                        No worksheet pivot tables
                      </div>
                    ) : (
                      pivotsList.map((item) => {
                        const placed = placedKeys.has(item.key);
                        return (
                          <div
                            key={item.key}
                            draggable
                            onDragStart={(e) => handleLibraryDragStart(e, item.ref)}
                            onClick={() => addToNextOpenSlot(item.ref)}
                            className="group flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 hover:border-[#0D6E52] hover:bg-[#ECFDF5]/60 cursor-grab active:cursor-grabbing transition-colors"
                            title="Drag onto a grid slot, or click to add"
                          >
                            <GripVertical className="h-3.5 w-3.5 text-slate-300 group-hover:text-[#0D6E52] shrink-0" />
                            <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                            <div className="min-w-0 flex-1">
                              <div className="truncate text-xs font-semibold text-slate-800">
                                {item.title}
                              </div>
                              <div className="truncate text-[10px] text-slate-500">
                                {item.sheetName} · {item.subtitle}
                              </div>
                            </div>
                            {placed && (
                              <span
                                className="h-1.5 w-1.5 rounded-full bg-[#0D6E52] shrink-0"
                                title="Placed on this dashboard"
                              />
                            )}
                          </div>
                        );
                      })
                    )}
                  </div>
                </>
              )}
              <p className="px-1 text-[10px] text-slate-400 leading-snug">
                {isCanvas
                  ? 'Drag items anywhere onto the canvas, resize from corners, and overlap freely.'
                  : 'Drag items into any grid slot, or drag between slots to swap positions.'}
              </p>
            </div>
          </aside>
        )}

        {/* Snap Grid Canvas */}
        {presenting && insights.length > 1 && (
          <>
            <button
              type="button"
              disabled={!canPrevSlide}
              onClick={() => canPrevSlide && handleSelectInsight(insights[activeInsightIdx - 1].id)}
              aria-label="Previous slide"
              title="Previous slide (←)"
              className="absolute left-2.5 top-1/2 -translate-y-1/2 z-20 inline-flex h-10 w-10 items-center justify-center rounded-full border border-slate-200/90 bg-white/90 text-slate-700 shadow-md backdrop-blur-xs transition-all hover:bg-white hover:border-[#0D6E52] hover:text-[#065F46] hover:scale-105 disabled:opacity-25 disabled:pointer-events-none cursor-pointer"
            >
              <ChevronLeft className="h-5 w-5" />
            </button>
            <button
              type="button"
              disabled={!canNextSlide}
              onClick={() => canNextSlide && handleSelectInsight(insights[activeInsightIdx + 1].id)}
              aria-label="Next slide"
              title="Next slide (→)"
              className="absolute right-2.5 top-1/2 -translate-y-1/2 z-20 inline-flex h-10 w-10 items-center justify-center rounded-full border border-slate-200/90 bg-white/90 text-slate-700 shadow-md backdrop-blur-xs transition-all hover:bg-white hover:border-[#0D6E52] hover:text-[#065F46] hover:scale-105 disabled:opacity-25 disabled:pointer-events-none cursor-pointer"
            >
              <ChevronRight className="h-5 w-5" />
            </button>
          </>
        )}

        {isReadOnly && filledCount === 0 ? (
          <div className="flex flex-1 min-h-0 flex-col items-center justify-center p-10 text-center">
            {isProtected && !presenting ? (
              <Lock className="h-10 w-10 text-amber-300 mb-3" />
            ) : (
              <Presentation className="h-10 w-10 text-slate-300 mb-3" />
            )}
            <p className="text-base font-semibold text-slate-700">{activeInsight.name}</p>
            <p className="text-xs text-slate-500 mt-1">
              This insight page has no cards yet.
            </p>
          </div>
        ) : isCanvas ? (
          <DashboardCanvasStage
            insightId={activeInsightId}
            insightName={activeInsight.name}
            slots={paddedSlots}
            placements={canvasPlacements}
            presenting={isReadOnly}
            hasDataSheets={dataSheets.length > 0}
            hasLibraryItems={library.length > 0}
            dragWidgetMime={DRAG_WIDGET_MIME}
            isCardLocked={(ref) =>
              !isReadOnly && ref.kind === 'text-box' && ref.id === editingTextBoxId
            }
            onCommitPlacement={handleCommitCanvasPlacement}
            onBringForward={handleBringForward}
            onSendBack={handleSendBack}
            onDropLibraryWidget={handleDropLibraryWidgetOnCanvas}
            onQuickCreate={(kind) => {
              if (kind === 'chart') openCreateChart(null);
              else if (kind === 'pivot') openCreatePivot(null);
              else if (kind === 'kpi') openCreateKpi(null);
              else if (kind === 'cell-range') openCreateCellRange(null);
              else openCreateTextBox(null);
            }}
            onCardClick={(_slotIdx, slotRef) => {
              if (
                !isReadOnly &&
                editingInlinePivotId !== null &&
                slotRef.kind === 'inline-pivot' &&
                editingInlinePivotId !== slotRef.id
              ) {
                setEditingInlinePivotId(slotRef.id);
              }
            }}
            renderCard={(ctx: CanvasCardRenderCtx) => {
              const { slotIdx, slotRef, isDragging, isResizing, isOverlapping, dragHandleProps, onBringForward: bringUp, onSendBack: sendDown } = ctx;
              const resolved = resolveWidget(slotRef);
              const isEditingThisPivot =
                !isReadOnly &&
                resolved.ok &&
                resolved.kind === 'pivot' &&
                resolved.isInline &&
                resolved.inlineId === editingInlinePivotId;
              const isEditingThisTextBox =
                !isReadOnly &&
                resolved.ok &&
                resolved.kind === 'text-box' &&
                resolved.inlineId === editingTextBoxId;

              return (
                <div
                  className={`flex h-full w-full min-h-0 flex-col rounded-xl border bg-white overflow-hidden transition-colors ${
                    isDragging || isResizing
                      ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/30'
                      : isEditingThisPivot || isEditingThisTextBox
                        ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/25'
                        : 'border-slate-200 shadow-xs'
                  }`}
                >
                  {/* Canvas Card Header (pointer drag handle) */}
                  <div
                    onPointerDown={
                      isReadOnly || isEditingThisTextBox ? undefined : dragHandleProps.onPointerDown
                    }
                    className={`flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 shrink-0 ${
                      isReadOnly || isEditingThisTextBox
                        ? ''
                        : isDragging
                          ? 'cursor-grabbing'
                          : 'cursor-grab'
                    }`}
                  >
                    <div className="flex items-center gap-1.5 min-w-0">
                      {!isReadOnly && (
                        <GripVertical className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                      )}
                      {slotRef.kind === 'chart' || slotRef.kind === 'inline-chart' ? (
                        <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                      ) : slotRef.kind === 'text-box' ? (
                        <Type className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                      ) : slotRef.kind === 'cell-range' ? (
                        <Grid3x3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                      ) : slotRef.kind === 'kpi' ? (
                        <Gauge className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                      ) : (
                        <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                      )}
                      <span className="truncate text-xs font-semibold text-slate-900">
                        {resolved.ok
                          ? resolved.kind === 'chart'
                            ? resolved.chart.title.trim() || 'Untitled chart'
                            : resolved.kind === 'text-box'
                              ? resolved.textBox.title.trim() || 'Text box'
                              : resolved.kind === 'cell-range'
                                ? resolved.cellRange.title.trim() || 'Cell range'
                                : resolved.kind === 'kpi'
                                  ? resolved.kpi.title.trim() || 'Key Metric'
                                  : resolved.pivot.name
                          : 'Missing object'}
                      </span>
                      {!isReadOnly && resolved.ok && resolved.kind !== 'text-box' && resolved.sheet && (
                        <span
                          className={`hidden sm:inline-block rounded px-1.5 py-0.5 text-[10px] font-medium shrink-0 ${
                            resolved.isInline
                              ? 'bg-[#ECFDF5] text-[#065F46]'
                              : 'bg-slate-200/70 text-slate-600'
                          }`}
                        >
                          {resolved.sheet.name}
                        </span>
                      )}
                      {resolved.ok &&
                        resolved.dashFilterSummary &&
                        resolved.dashFilterSummary.length > 0 && (
                          <span
                            className="inline-flex items-center gap-0.5 text-[10px] font-semibold text-[#065F46] shrink-0"
                            title={`Filtered by dashboard: ${resolved.dashFilterSummary
                              .map((f) => `${f.tableName}.${f.field}`)
                              .join(', ')}`}
                          >
                            <Filter className="h-3 w-3" />
                            {resolved.dashFilterSummary.length}
                          </span>
                        )}
                    </div>
                    {!isReadOnly && (
                      <div className="flex items-center gap-0.5 shrink-0">
                        {isOverlapping && (
                          <>
                            <button
                              type="button"
                              onClick={bringUp}
                              className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer"
                              title="Bring to front"
                              aria-label="Bring to front"
                            >
                              <ArrowUp className="h-3 w-3" />
                            </button>
                            <button
                              type="button"
                              onClick={sendDown}
                              className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-slate-800 cursor-pointer"
                              title="Send to back"
                              aria-label="Send to back"
                            >
                              <ArrowDown className="h-3 w-3" />
                            </button>
                          </>
                        )}
                        {resolved.ok &&
                          resolved.isInline &&
                          resolved.kind === 'chart' &&
                          slotRef.kind === 'inline-chart' && (
                            <button
                              type="button"
                              onClick={() => openEditInlineChart(slotRef, slotIdx)}
                              className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                              title="Edit chart"
                              aria-label="Edit chart"
                            >
                              <Pencil className="h-3.5 w-3.5" />
                            </button>
                          )}
                        {resolved.ok &&
                          resolved.isInline &&
                          resolved.kind === 'pivot' &&
                          slotRef.kind === 'inline-pivot' && (
                            <button
                              type="button"
                              onClick={() =>
                                setEditingInlinePivotId((cur) =>
                                  cur === slotRef.id ? null : slotRef.id,
                                )
                              }
                              className={`rounded p-1 cursor-pointer ${
                                isEditingThisPivot
                                  ? 'bg-[#ECFDF5] text-[#065F46]'
                                  : 'text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                              }`}
                              title="Edit pivot table"
                              aria-label="Edit pivot table"
                            >
                              <SlidersHorizontal className="h-3.5 w-3.5" />
                            </button>
                          )}
                        {resolved.ok &&
                          resolved.kind === 'text-box' &&
                          slotRef.kind === 'text-box' && (
                            <button
                              type="button"
                              onClick={() =>
                                setEditingTextBoxId((cur) =>
                                  cur === slotRef.id ? null : slotRef.id,
                                )
                              }
                              className={`rounded p-1 cursor-pointer ${
                                isEditingThisTextBox
                                  ? 'bg-[#ECFDF5] text-[#065F46]'
                                  : 'text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                              }`}
                              title={isEditingThisTextBox ? 'Finish editing text' : 'Edit text box'}
                              aria-label={isEditingThisTextBox ? 'Finish editing text' : 'Edit text box'}
                            >
                              <Pencil className="h-3.5 w-3.5" />
                            </button>
                          )}
                        {resolved.ok &&
                          resolved.kind === 'cell-range' &&
                          slotRef.kind === 'cell-range' && (
                            <button
                              type="button"
                              onClick={() => openEditCellRange(slotRef, slotIdx)}
                              className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                              title="Edit cell range"
                              aria-label="Edit cell range"
                            >
                              <Pencil className="h-3.5 w-3.5" />
                            </button>
                          )}
                        {resolved.ok &&
                          resolved.kind === 'kpi' &&
                          slotRef.kind === 'kpi' && (
                            <button
                              type="button"
                              onClick={() => openEditKpi(slotRef, slotIdx)}
                              className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                              title="Edit KPI card"
                              aria-label="Edit KPI card"
                            >
                              <Pencil className="h-3.5 w-3.5" />
                            </button>
                          )}
                        {resolved.ok && resolved.kind !== 'text-box' && resolved.sheet && (
                          <button
                            type="button"
                            onClick={() => onJumpToWidget(slotRef)}
                            className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-[#065F46] cursor-pointer"
                            title={`Go to source on ${resolved.sheet.name}`}
                            aria-label={`Go to source on ${resolved.sheet.name}`}
                          >
                            <ExternalLink className="h-3.5 w-3.5" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => clearSlot(slotIdx)}
                          className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                          title="Remove from canvas"
                          aria-label="Remove from canvas"
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      </div>
                    )}
                  </div>

                  {/* Live Widget Card Body */}
                  <div
                    className={`flex-1 min-h-0 flex flex-col overflow-hidden ${
                      resolved.ok &&
                      (resolved.kind === 'text-box' ||
                        resolved.kind === 'cell-range' ||
                        resolved.kind === 'kpi')
                        ? ''
                        : 'p-2'
                    }`}
                  >
                    {!resolved.ok ? (
                      <div className="flex h-full flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
                        <AlertTriangle className="h-6 w-6 text-amber-400 mb-1.5" />
                        <p className="font-medium text-slate-700">{resolved.label}</p>
                        {!isReadOnly && (
                          <button
                            type="button"
                            onClick={() => clearSlot(slotIdx)}
                            className="mt-2 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                          >
                            Remove card
                          </button>
                        )}
                      </div>
                    ) : resolved.kind === 'text-box' ? (
                      <DashboardTextBoxCard
                        textBox={resolved.textBox}
                        isEditing={isEditingThisTextBox}
                        readOnly={isReadOnly}
                        onStartEdit={() => setEditingTextBoxId(resolved.inlineId)}
                        onStopEdit={() =>
                          setEditingTextBoxId((cur) => (cur === resolved.inlineId ? null : cur))
                        }
                        onChange={(next) => handleUpdateTextBox(resolved.inlineId, next)}
                      />
                    ) : resolved.kind === 'cell-range' ? (
                      <DashboardCellRangeCard
                        sheet={resolved.sheet}
                        cellRange={resolved.cellRange}
                        evalValues={evalCache.get(resolved.sheet.id) ?? EMPTY_EVAL}
                        hiddenRows={resolved.hiddenRows}
                      />
                    ) : resolved.kind === 'kpi' ? (
                      <DashboardKpiCard
                        kpi={resolved.kpi}
                        workbook={dataWorkbook}
                        evalCache={evalCache}
                      />
                    ) : resolved.kind === 'chart' ? (
                      <DashboardChartCardBody
                        chart={resolved.chart}
                        sheet={resolved.sheet}
                        evalValues={evalCache.get(resolved.sheet.id) ?? EMPTY_EVAL}
                        workbook={dataWorkbook}
                        evalCache={evalCache}
                      />
                    ) : (
                      <DashboardPivotCardBody
                        pivot={resolved.pivot}
                        workbook={dataWorkbook}
                        evalCache={evalCache}
                        isInline={resolved.isInline}
                        onConfigure={
                          !isReadOnly && resolved.isInline && slotRef.kind === 'inline-pivot'
                            ? () => setEditingInlinePivotId(slotRef.id)
                            : undefined
                        }
                      />
                    )}
                  </div>
                </div>
              );
            }}
          />
        ) : (
        <div
          className={`grid flex-1 min-h-0 min-w-0 overflow-auto ${
            presenting
              ? `gap-4 py-4 ${insights.length > 1 ? 'px-14 md:px-16' : 'px-5 md:px-6'}`
              : 'gap-3 p-3'
          } ${gridClass}`}
        >
          {visibleSlots.map((slotRef, idx) => {
            const isOver = dragOverSlot === idx;
            const isDragging = draggingFromSlot === idx;

            if (!slotRef) {
              if (isReadOnly) {
                return <div key={`${activeInsightId}:empty-slide:${idx}`} aria-hidden="true" />;
              }
              return (
                <div
                  key={`${activeInsightId}:empty:${idx}`}
                  onDragOver={(e) => handleSlotDragOver(e, idx)}
                  onDragLeave={() => {
                    if (dragOverSlot === idx) setDragOverSlot(null);
                  }}
                  onDrop={(e) => handleSlotDrop(e, idx)}
                  className={`relative flex min-h-[220px] flex-col items-center justify-center rounded-xl border-2 border-dashed p-5 text-center transition-colors ${
                    isOver
                      ? 'border-[#0D6E52] bg-[#ECFDF5] ring-4 ring-[#0D6E52]/15'
                      : 'border-slate-300 bg-white/65 hover:border-slate-400'
                  }`}
                >
                  <LayoutGrid
                    className={`h-7 w-7 mb-2 ${isOver ? 'text-[#0D6E52]' : 'text-slate-300'}`}
                  />
                  <p
                    className={`text-xs font-semibold ${isOver ? 'text-[#065F46]' : 'text-slate-600'}`}
                  >
                    {isOver ? 'Drop to snap into slot' : 'Add a chart, pivot table, or text box'}
                  </p>
                  <p className="text-[11px] text-slate-400 mt-0.5">
                    Slot {idx + 1} · create here or drag from library
                  </p>

                  <div className="mt-3 flex flex-wrap items-center justify-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => openCreateChart(idx)}
                      disabled={dataSheets.length === 0}
                      className="inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 cursor-pointer"
                    >
                      <BarChart3 className="h-3 w-3" />
                      New chart
                    </button>
                    <button
                      type="button"
                      onClick={() => openCreatePivot(idx)}
                      disabled={dataSheets.length === 0}
                      className="inline-flex items-center gap-1 rounded-md border border-[#0D6E52] bg-[#ECFDF5] px-2.5 py-1.5 text-[11px] font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 cursor-pointer"
                    >
                      <TableProperties className="h-3 w-3" />
                      New pivot
                    </button>
                    <button
                      type="button"
                      onClick={() => openCreateKpi(idx)}
                      disabled={dataSheets.length === 0}
                      className="inline-flex items-center gap-1 rounded-md border border-[#0D6E52] bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#065F46] hover:bg-[#ECFDF5] disabled:opacity-45 cursor-pointer"
                    >
                      <Gauge className="h-3 w-3" />
                      KPI card
                    </button>
                    <button
                      type="button"
                      onClick={() => openCreateCellRange(idx)}
                      disabled={dataSheets.length === 0}
                      className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-45 cursor-pointer"
                    >
                      <Grid3x3 className="h-3 w-3" />
                      Cell range
                    </button>
                    <button
                      type="button"
                      onClick={() => openCreateTextBox(idx)}
                      className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                    >
                      <Type className="h-3 w-3" />
                      Text box
                    </button>

                    {library.length > 0 && (
                      <div
                        className="relative"
                        ref={pickerSlotIndex === idx ? pickerRef : undefined}
                      >
                        <button
                          type="button"
                          onClick={() =>
                            setPickerSlotIndex((cur) => (cur === idx ? null : idx))
                          }
                          className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                        >
                          <Plus className="h-3 w-3" />
                          Add existing
                        </button>

                        {pickerSlotIndex === idx && (
                          <div className="absolute left-1/2 -translate-x-1/2 top-full mt-1.5 z-30 w-56 rounded-lg border border-slate-200 bg-white p-1.5 shadow-xl text-left max-h-56 overflow-y-auto">
                            {library.map((item) => (
                              <button
                                key={item.key}
                                type="button"
                                onClick={() => assignWidgetToSlot(idx, item.ref)}
                                className="flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                              >
                                {item.ref.kind === 'chart' ? (
                                  <BarChart3 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                                ) : (
                                  <TableProperties className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                                )}
                                <div className="min-w-0">
                                  <div className="truncate font-medium">{item.title}</div>
                                  <div className="truncate text-[10px] text-slate-400">
                                    {item.sheetName}
                                  </div>
                                </div>
                              </button>
                            ))}
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                </div>
              );
            }

            const resolved = resolveWidget(slotRef);
            const isEditingThisPivot =
              !isReadOnly &&
              resolved.ok &&
              resolved.kind === 'pivot' &&
              resolved.isInline &&
              resolved.inlineId === editingInlinePivotId;
            const isEditingThisTextBox =
              !isReadOnly &&
              resolved.ok &&
              resolved.kind === 'text-box' &&
              resolved.inlineId === editingTextBoxId;

            return (
              <div
                key={`${activeInsightId}:${widgetRefKey(slotRef)}:${idx}`}
                draggable={!isReadOnly && !isEditingThisTextBox}
                onDragStart={(e) => {
                  if (isReadOnly || isEditingThisTextBox) {
                    e.preventDefault();
                    return;
                  }
                  handleSlotDragStart(e, idx);
                }}
                onDragEnd={() => {
                  setDraggingFromSlot(null);
                  setDragOverSlot(null);
                }}
                onDragOver={(e) => {
                  if (!isReadOnly) handleSlotDragOver(e, idx);
                }}
                onDragLeave={() => {
                  if (!isReadOnly && dragOverSlot === idx) setDragOverSlot(null);
                }}
                onDrop={(e) => {
                  if (!isReadOnly) handleSlotDrop(e, idx);
                }}
                onClick={() => {
                  if (
                    !isReadOnly &&
                    editingInlinePivotId !== null &&
                    slotRef.kind === 'inline-pivot' &&
                    resolved.ok &&
                    resolved.isInline &&
                    editingInlinePivotId !== slotRef.id
                  ) {
                    setEditingInlinePivotId(slotRef.id);
                  }
                }}
                className={`flex min-h-[220px] flex-col rounded-xl border bg-white shadow-sm overflow-hidden transition-all ${
                  isOver && !isReadOnly
                    ? 'border-[#0D6E52] ring-4 ring-[#0D6E52]/20'
                    : isEditingThisPivot || isEditingThisTextBox
                      ? 'border-[#0D6E52] ring-2 ring-[#0D6E52]/25'
                      : 'border-slate-200'
                } ${isDragging && !isReadOnly ? 'opacity-50' : ''}`}
              >
                {/* Widget Card Header */}
                <div
                  className={`flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-2 shrink-0 ${
                    isReadOnly || isEditingThisTextBox ? '' : 'cursor-grab active:cursor-grabbing'
                  }`}
                >
                  <div className="flex items-center gap-1.5 min-w-0">
                    {!isReadOnly && (
                      <GripVertical className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                    )}
                    {slotRef.kind === 'chart' || slotRef.kind === 'inline-chart' ? (
                      <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    ) : slotRef.kind === 'text-box' ? (
                      <Type className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    ) : slotRef.kind === 'cell-range' ? (
                      <Grid3x3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    ) : slotRef.kind === 'kpi' ? (
                      <Gauge className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    ) : (
                      <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    )}
                    <span className="truncate text-xs font-semibold text-slate-900">
                      {resolved.ok
                        ? resolved.kind === 'chart'
                          ? resolved.chart.title.trim() || 'Untitled chart'
                          : resolved.kind === 'text-box'
                            ? resolved.textBox.title.trim() || 'Text box'
                            : resolved.kind === 'cell-range'
                              ? resolved.cellRange.title.trim() || 'Cell range'
                              : resolved.kind === 'kpi'
                                ? resolved.kpi.title.trim() || 'Key Metric'
                                : resolved.pivot.name
                        : 'Missing object'}
                    </span>
                    {!isReadOnly && resolved.ok && resolved.kind !== 'text-box' && resolved.sheet && (
                      <span
                        className={`hidden sm:inline-block rounded px-1.5 py-0.5 text-[10px] font-medium shrink-0 ${
                          resolved.isInline
                            ? 'bg-[#ECFDF5] text-[#065F46]'
                            : 'bg-slate-200/70 text-slate-600'
                        }`}
                        title={
                          resolved.isInline
                            ? `Dashboard-owned · source: ${resolved.sheet.name}`
                            : `Linked from ${resolved.sheet.name}`
                        }
                      >
                        {resolved.sheet.name}
                      </span>
                    )}
                    {resolved.ok &&
                      resolved.dashFilterSummary &&
                      resolved.dashFilterSummary.length > 0 && (
                        <span
                          className="inline-flex items-center gap-0.5 text-[10px] font-semibold text-[#065F46] shrink-0"
                          title={`Filtered by dashboard: ${resolved.dashFilterSummary
                            .map((f) => `${f.tableName}.${f.field}`)
                            .join(', ')}`}
                        >
                          <Filter className="h-3 w-3" />
                          {resolved.dashFilterSummary.length}
                        </span>
                      )}
                  </div>
                  {!isReadOnly && (
                  <div className="flex items-center gap-1 shrink-0">
                    {resolved.ok &&
                      resolved.isInline &&
                      resolved.kind === 'chart' &&
                      slotRef.kind === 'inline-chart' && (
                        <button
                          type="button"
                          onClick={() => openEditInlineChart(slotRef, idx)}
                          className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                          title="Edit chart"
                          aria-label="Edit chart"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                      )}
                    {resolved.ok &&
                      resolved.isInline &&
                      resolved.kind === 'pivot' &&
                      slotRef.kind === 'inline-pivot' && (
                        <button
                          type="button"
                          onClick={() =>
                            setEditingInlinePivotId((cur) =>
                              cur === slotRef.id ? null : slotRef.id,
                            )
                          }
                          className={`rounded p-1 cursor-pointer ${
                            isEditingThisPivot
                              ? 'bg-[#ECFDF5] text-[#065F46]'
                              : 'text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                          }`}
                          title="Edit pivot table"
                          aria-label="Edit pivot table"
                        >
                          <SlidersHorizontal className="h-3.5 w-3.5" />
                        </button>
                      )}
                    {resolved.ok &&
                      resolved.kind === 'text-box' &&
                      slotRef.kind === 'text-box' && (
                        <button
                          type="button"
                          onClick={() =>
                            setEditingTextBoxId((cur) =>
                              cur === slotRef.id ? null : slotRef.id,
                            )
                          }
                          className={`rounded p-1 cursor-pointer ${
                            isEditingThisTextBox
                              ? 'bg-[#ECFDF5] text-[#065F46]'
                              : 'text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                          }`}
                          title={isEditingThisTextBox ? 'Finish editing text' : 'Edit text box'}
                          aria-label={isEditingThisTextBox ? 'Finish editing text' : 'Edit text box'}
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                      )}
                    {resolved.ok &&
                      resolved.kind === 'cell-range' &&
                      slotRef.kind === 'cell-range' && (
                        <button
                          type="button"
                          onClick={() => openEditCellRange(slotRef, idx)}
                          className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                          title="Edit cell range"
                          aria-label="Edit cell range"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                      )}
                    {resolved.ok &&
                      resolved.kind === 'kpi' &&
                      slotRef.kind === 'kpi' && (
                        <button
                          type="button"
                          onClick={() => openEditKpi(slotRef, idx)}
                          className="rounded p-1 text-slate-500 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                          title="Edit KPI card"
                          aria-label="Edit KPI card"
                        >
                          <Pencil className="h-3.5 w-3.5" />
                        </button>
                      )}
                    {resolved.ok && resolved.kind !== 'text-box' && resolved.sheet && (
                      <button
                        type="button"
                        onClick={() => onJumpToWidget(slotRef)}
                        className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-[#065F46] cursor-pointer"
                        title={`Go to source on ${resolved.sheet.name}`}
                        aria-label={`Go to source on ${resolved.sheet.name}`}
                      >
                        <ExternalLink className="h-3.5 w-3.5" />
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => clearSlot(idx)}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                      title="Remove from slot"
                      aria-label="Remove from slot"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                  )}
                </div>

                {/* Live Widget Card Body */}
                <div
                  className={`flex-1 min-h-0 flex flex-col overflow-hidden ${
                    resolved.ok &&
                    (resolved.kind === 'text-box' ||
                      resolved.kind === 'cell-range' ||
                      resolved.kind === 'kpi')
                      ? ''
                      : 'p-2'
                  }`}
                >
                  {!resolved.ok ? (
                    <div className="flex h-full flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
                      <AlertTriangle className="h-6 w-6 text-amber-400 mb-1.5" />
                      <p className="font-medium text-slate-700">{resolved.label}</p>
                      {!isReadOnly && (
                        <button
                          type="button"
                          onClick={() => clearSlot(idx)}
                          className="mt-2 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                        >
                          Clear slot
                        </button>
                      )}
                    </div>
                  ) : resolved.kind === 'text-box' ? (
                    <DashboardTextBoxCard
                      textBox={resolved.textBox}
                      isEditing={isEditingThisTextBox}
                      readOnly={isReadOnly}
                      onStartEdit={() => setEditingTextBoxId(resolved.inlineId)}
                      onStopEdit={() =>
                        setEditingTextBoxId((cur) => (cur === resolved.inlineId ? null : cur))
                      }
                      onChange={(next) => handleUpdateTextBox(resolved.inlineId, next)}
                    />
                  ) : resolved.kind === 'cell-range' ? (
                    <DashboardCellRangeCard
                      sheet={resolved.sheet}
                      cellRange={resolved.cellRange}
                      evalValues={evalCache.get(resolved.sheet.id) ?? EMPTY_EVAL}
                      hiddenRows={resolved.hiddenRows}
                    />
                  ) : resolved.kind === 'kpi' ? (
                    <DashboardKpiCard
                      kpi={resolved.kpi}
                      workbook={dataWorkbook}
                      evalCache={evalCache}
                    />
                  ) : resolved.kind === 'chart' ? (
                    <DashboardChartCardBody
                      chart={resolved.chart}
                      sheet={resolved.sheet}
                      evalValues={evalCache.get(resolved.sheet.id) ?? EMPTY_EVAL}
                      workbook={dataWorkbook}
                      evalCache={evalCache}
                    />
                  ) : (
                    <DashboardPivotCardBody
                      pivot={resolved.pivot}
                      workbook={dataWorkbook}
                      evalCache={evalCache}
                      isInline={resolved.isInline}
                      onConfigure={
                        !isReadOnly && resolved.isInline && slotRef.kind === 'inline-pivot'
                          ? () => setEditingInlinePivotId(slotRef.id)
                          : undefined
                      }
                    />
                  )}
                </div>
              </div>
            );
          })}
        </div>
        )}

        {/* Right-side Pivot Editor Drawer for dashboard-owned pivot tables */}
        {!isReadOnly && activeInlinePivotEntry && (
          <PivotEditorDrawer
            pivot={activeInlinePivotEntry.ref.pivot}
            ownerSheet={sheet}
            workbook={workbook}
            isDashboardInline
            onUpdatePivot={handleUpdateInlinePivot}
            onOpenChangeSource={(p) =>
              setPivotModal({
                open: true,
                mode: 'change-source',
                targetSlotIdx: activeInlinePivotEntry.slotIdx,
                inlineId: activeInlinePivotEntry.ref.id,
                editingPivot: p,
              })
            }
            onGoToSource={() => onJumpToWidget(activeInlinePivotEntry.ref)}
            onExportCsv={exportPivotCsv}
            onDeletePivot={handleDeleteInlinePivot}
            onSaveTableMetric={onSaveTableMetric}
            onClose={() => setEditingInlinePivotId(null)}
          />
        )}
      </div>

      {/* Bottom Slide Navigation Bar in Presentation Mode */}
      {presenting && (
        <div className="flex h-12 shrink-0 items-center justify-between gap-3 border-t border-slate-200 bg-white px-4">
          <button
            type="button"
            disabled={!canPrevSlide}
            onClick={() => canPrevSlide && handleSelectInsight(insights[activeInsightIdx - 1].id)}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-35 disabled:pointer-events-none cursor-pointer whitespace-nowrap shrink-0"
          >
            <ChevronLeft className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">Previous</span>
          </button>

          <div
            className="flex items-center gap-1.5 overflow-x-auto no-scrollbar max-w-full px-1"
            role="tablist"
            aria-label="Presentation slides"
          >
            {insights.map((ins, idx) => {
              const active = ins.id === activeInsightId;
              return (
                <button
                  key={ins.id}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => handleSelectInsight(ins.id)}
                  title={`${idx + 1}. ${ins.name}`}
                  className={`inline-flex h-7 shrink-0 items-center gap-1.5 rounded-md border px-2.5 text-xs transition-colors cursor-pointer whitespace-nowrap max-w-[180px] ${
                    active
                      ? 'border-[#0D6E52] bg-[#0D6E52] font-semibold text-white'
                      : 'border-slate-200 bg-slate-50 font-medium text-slate-600 hover:border-[#0D6E52]/50 hover:bg-[#ECFDF5] hover:text-[#065F46]'
                  }`}
                >
                  <span className={`tabular-nums text-[10px] ${active ? 'text-emerald-100' : 'text-slate-400'}`}>
                    {idx + 1}
                  </span>
                  <span className="truncate">{ins.name}</span>
                </button>
              );
            })}
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <span className="hidden md:inline text-xs font-medium text-slate-500 tabular-nums whitespace-nowrap">
              Slide {activeInsightIdx + 1} of {insights.length}
            </span>
            <button
              type="button"
              disabled={!canNextSlide}
              onClick={() => canNextSlide && handleSelectInsight(insights[activeInsightIdx + 1].id)}
              className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-white px-3 text-xs font-semibold text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] disabled:opacity-35 disabled:pointer-events-none cursor-pointer whitespace-nowrap"
            >
              <span className="hidden sm:inline">Next</span>
              <ChevronRight className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Dashboard-owned Chart Modal */}
      <DashboardChartModal
        open={Boolean(chartModal?.open)}
        mode={chartModal?.mode ?? 'create'}
        workbook={workbook}
        evalCache={evalCache}
        initialSourceSheetId={chartModal?.sourceSheetId}
        initialSourceTableId={chartModal?.sourceTableId}
        initialChart={chartModal?.chart}
        restoredDraft={restoredChartDraft}
        onStartRangePick={
          onStartRangePick && chartModal
            ? (initialSheetId, initialRange, partial) => {
                const fullSnapshot: DashChartDraftSnapshot = {
                  ...partial,
                  mode: chartModal.mode,
                  slotIndex: chartModal.targetSlotIdx,
                  widgetId: chartModal.inlineId ?? null,
                };
                const pickLabel =
                  partial.chartPickField?.kind === 'x-axis'
                    ? 'Pick X-axis label range'
                    : partial.chartPickField?.kind === 'series'
                      ? 'Pick series values range'
                      : 'Pick chart data range';
                setChartModal(null);
                setRestoredChartDraft(null);
                onStartRangePick(
                  'dash-chart',
                  'range',
                  pickLabel,
                  initialSheetId,
                  initialRange,
                  { target: 'dash-chart', data: fullSnapshot },
                  activeInsightId ?? null,
                );
              }
            : undefined
        }
        onSave={handleSaveInlineChart}
        onSaveTableMetric={onSaveTableMetric}
        onClose={() => {
          setChartModal(null);
          setRestoredChartDraft(null);
          onClearPendingRestore?.();
        }}
      />

      {/* Dashboard-owned Pivot Source Modal */}
      <PivotTableModal
        open={Boolean(pivotModal?.open)}
        mode={pivotModal?.mode ?? 'create'}
        workbook={workbook}
        activeSheet={fallbackDataSheet}
        defaultRange={null}
        defaultSelection={null}
        editingPivot={pivotModal?.editingPivot ?? null}
        hideDestination
        restoredDraft={restoredPivotDraft}
        onStartRangePick={
          onStartRangePick && pivotModal
            ? (_target, kind, label, initialSheetId, initialRange, snapshot) => {
                const fullSnapshot: PivotModalDraftSnapshot = {
                  ...snapshot,
                  hideDestination: true,
                  dashSlotIndex: pivotModal.targetSlotIdx,
                  dashWidgetId: pivotModal.inlineId ?? null,
                };
                setPivotModal(null);
                setRestoredPivotDraft(null);
                onStartRangePick(
                  'pivot-source',
                  kind,
                  label,
                  initialSheetId,
                  initialRange,
                  { target: 'pivot-source', data: fullSnapshot },
                  activeInsightId ?? null,
                );
              }
            : undefined
        }
        onClose={() => {
          setPivotModal(null);
          setRestoredPivotDraft(null);
          onClearPendingRestore?.();
        }}
        onCreatePivot={handleCreateInlinePivot}
        onChangeSource={handleChangeInlinePivotSource}
        onMovePivot={() => {}}
      />

      {/* Dashboard-owned Cell Range Modal */}
      <DashboardCellRangeModal
        open={Boolean(cellRangeModal?.open)}
        mode={cellRangeModal?.mode ?? 'create'}
        workbook={workbook}
        evalCache={evalCache}
        initialCellRange={cellRangeModal?.cellRange}
        restoredDraft={restoredCellRangeDraft}
        onStartRangePick={
          onStartRangePick && cellRangeModal
            ? (initialSheetId, initialRange, partial) => {
                const fullSnapshot: DashCellRangeDraftSnapshot = {
                  ...partial,
                  mode: cellRangeModal.mode,
                  slotIndex: cellRangeModal.targetSlotIdx,
                  widgetId: cellRangeModal.inlineId ?? null,
                  initialCellRange: cellRangeModal.cellRange ?? null,
                };
                setCellRangeModal(null);
                setRestoredCellRangeDraft(null);
                onStartRangePick(
                  'dash-cell-range',
                  'range',
                  'Pick cell range to display',
                  initialSheetId,
                  initialRange,
                  { target: 'dash-cell-range', data: fullSnapshot },
                  activeInsightId ?? null,
                );
              }
            : undefined
        }
        onSave={handleSaveCellRange}
        onClose={() => {
          setCellRangeModal(null);
          setRestoredCellRangeDraft(null);
          onClearPendingRestore?.();
        }}
      />

      {/* Dashboard-owned KPI Modal */}
      <DashboardKpiModal
        open={Boolean(kpiModal?.open)}
        mode={kpiModal?.mode ?? 'create'}
        workbook={workbook}
        evalCache={evalCache}
        initialKpi={kpiModal?.kpi ?? null}
        restoredDraft={restoredKpiDraft}
        onStartRangePick={
          onStartRangePick && kpiModal
            ? (initialSheetId, initialRange, field, partial) => {
                const fullSnapshot: DashKpiDraftSnapshot = {
                  ...partial,
                  mode: kpiModal.mode,
                  slotIndex: kpiModal.targetSlotIdx,
                  widgetId: kpiModal.inlineId ?? null,
                };
                setKpiModal(null);
                setRestoredKpiDraft(null);
                onStartRangePick(
                  'dash-kpi',
                  'range',
                  field === 'submetric'
                    ? 'Pick submetric cells'
                    : 'Pick primary KPI metric cells',
                  initialSheetId,
                  initialRange,
                  { target: 'dash-kpi', data: fullSnapshot },
                  activeInsightId ?? null,
                );
              }
            : undefined
        }
        onSave={handleSaveKpi}
        onSaveTableMetric={onSaveTableMetric}
        onClose={() => {
          setKpiModal(null);
          setRestoredKpiDraft(null);
          onClearPendingRestore?.();
        }}
      />

      {/* Dashboard Export Modal (Landscape PDF or individual PNG/JPG images) */}
      <DashboardExportModal
        open={exportModalOpen}
        dashboardName={sheet.name}
        insights={insights}
        resolveWidget={resolveWidget}
        renderChartBody={(chart, srcSheet) => (
          <DashboardChartCardBody
            chart={chart}
            sheet={srcSheet}
            evalValues={evalCache.get(srcSheet.id) ?? EMPTY_EVAL}
            workbook={workbook}
            evalCache={evalCache}
          />
        )}
        renderPivotBody={(pivot) => (
          <DashboardPivotCardBody
            pivot={pivot}
            workbook={workbook}
            evalCache={evalCache}
          />
        )}
        renderCellRangeBody={(srcSheet, cellRange, hiddenRows) => (
          <DashboardCellRangeCard
            sheet={srcSheet}
            cellRange={cellRange}
            evalValues={evalCache.get(srcSheet.id) ?? EMPTY_EVAL}
            hiddenRows={hiddenRows}
          />
        )}
        renderKpiBody={(kpi) => (
          <DashboardKpiCard kpi={kpi} workbook={workbook} evalCache={evalCache} />
        )}
        onClose={() => setExportModalOpen(false)}
        onComplete={(message) => onNotify?.(message, 'ok')}
      />
    </div>
  );
};
