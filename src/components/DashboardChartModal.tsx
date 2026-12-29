import {
  Activity,
  BarChart2,
  BarChart3,
  Check,
  Crosshair,
  Grid3x3,
  Layers,
  PieChart,
  Table2,
  TrendingUp,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useState } from 'react';
import { ChartYAxisBounds } from './ChartXAxisBounds';
import {
  ACCENT_SWATCHES,
  CHART_PALETTES,
  collectChartReferencedSheetIds,
  createChartSeriesId,
  createDefaultChart,
  createDefaultTableAggregateConfig,
  defaultSeriesRenderType,
  deriveSeriesFromQuickRange,
  extractChartDataset,
  getPaletteColors,
  parseChartRangeString,
} from '../spreadsheet/chartUtils';
import { evaluateSheetWithSpills } from '../spreadsheet/formulaEngine';
import type { ChartPickField, DashChartDraftSnapshot } from '../spreadsheet/rangePicker';
import { formatRangeA1, getAllWorkbookTables, getTableDataBounds } from '../spreadsheet/tableUtils';
import type {
  ChartType,
  EvalValue,
  NormalizedRange,
  SheetChart,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartRenderer } from './ChartRenderer';
import { ChartSeriesBuilder } from './ChartSeriesBuilder';

interface DashboardChartModalProps {
  open: boolean;
  mode: 'create' | 'edit';
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
  initialSourceSheetId?: string;
  initialSourceTableId?: string;
  initialChart?: SheetChart | null;
  restoredDraft?: DashChartDraftSnapshot | null;
  onStartRangePick?: (
    initialSheetId: string,
    initialRange: NormalizedRange,
    snapshot: Omit<DashChartDraftSnapshot, 'mode' | 'slotIndex' | 'widgetId'>,
  ) => void;
  onSave: (sourceSheetId: string, chart: SheetChart, sourceTableId?: string) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
  onClose: () => void;
}

const CHART_TYPES: Array<{ id: ChartType; label: string; icon: React.ReactNode }> = [
  { id: 'column', label: 'Column', icon: <BarChart3 className="h-4 w-4" /> },
  { id: 'bar', label: 'Bar', icon: <BarChart2 className="h-4 w-4 rotate-90" /> },
  {
    id: 'stacked-bar',
    label: 'Stack Bar',
    icon: (
      <svg className="h-4 w-4" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <rect x="2" y="2.5" width="5.5" height="2.8" rx="0.6" fill="currentColor" />
        <rect x="8.3" y="2.5" width="5.7" height="2.8" rx="0.6" fill="currentColor" opacity="0.5" />
        <rect x="2" y="6.6" width="7.2" height="2.8" rx="0.6" fill="currentColor" />
        <rect x="10" y="6.6" width="2.8" height="2.8" rx="0.6" fill="currentColor" opacity="0.5" />
        <rect x="2" y="10.7" width="4" height="2.8" rx="0.6" fill="currentColor" />
        <rect x="6.8" y="10.7" width="5.2" height="2.8" rx="0.6" fill="currentColor" opacity="0.5" />
      </svg>
    ),
  },
  { id: 'line', label: 'Line', icon: <TrendingUp className="h-4 w-4" /> },
  { id: 'area', label: 'Area', icon: <Activity className="h-4 w-4" /> },
  { id: 'pie', label: 'Pie', icon: <PieChart className="h-4 w-4" /> },
  { id: 'combo', label: 'Combo', icon: <Layers className="h-4 w-4" /> },
];

export const DashboardChartModal: React.FC<DashboardChartModalProps> = ({
  open,
  mode,
  workbook,
  evalCache,
  initialSourceSheetId,
  initialSourceTableId,
  initialChart,
  restoredDraft = null,
  onStartRangePick,
  onSave,
  onSaveTableMetric,
  onClose,
}) => {
  const dataSheets = useMemo(
    () => workbook.sheets.filter((s) => !s.dashboard),
    [workbook.sheets],
  );
  const allTables = useMemo(
    () => getAllWorkbookTables(workbook).filter((t) => !t.sheet.dashboard),
    [workbook],
  );

  const [sourceKind, setSourceKind] = useState<'table' | 'range'>('table');
  const [selectedTableId, setSelectedTableId] = useState<string>('');
  const [sourceSheetId, setSourceSheetId] = useState<string>('');
  const [rangeText, setRangeText] = useState<string>('A1:C10');
  const [rangeError, setRangeError] = useState<string | null>(null);
  const [draft, setDraft] = useState<SheetChart>(() =>
    createDefaultChart({ minRow: 0, maxRow: 9, minCol: 0, maxCol: 2 }, 1),
  );

  const wasOpenRef = React.useRef(false);
  const initKeyRef = React.useRef<string>('');
  const lastRestoredRef = React.useRef<DashChartDraftSnapshot | null>(null);

  // Initialize form only when modal opens or switches to a different chart target
  useEffect(() => {
    if (!open) {
      wasOpenRef.current = false;
      initKeyRef.current = '';
      lastRestoredRef.current = null;
      return;
    }
    const restoredChanged = Boolean(restoredDraft && restoredDraft !== lastRestoredRef.current);
    const nextKey = `${mode}:${initialChart?.id ?? ''}:${initialSourceSheetId ?? ''}:${initialSourceTableId ?? ''}`;
    if (wasOpenRef.current && initKeyRef.current === nextKey && !restoredChanged) {
      return;
    }
    wasOpenRef.current = true;
    initKeyRef.current = nextKey;
    lastRestoredRef.current = restoredDraft;
    setRangeError(null);

    if (restoredDraft) {
      setSourceKind(restoredDraft.sourceKind);
      setSelectedTableId(restoredDraft.selectedTableId);
      setSourceSheetId(restoredDraft.sourceSheetId);
      setRangeText(restoredDraft.rangeText);
      setDraft({ ...restoredDraft.draft, range: { ...restoredDraft.draft.range } });
      return;
    }

    if (mode === 'edit' && initialChart) {
      const matchedTable = initialSourceTableId
        ? allTables.find((t) => t.table.id === initialSourceTableId)
        : undefined;
      const fallbackSheet =
        dataSheets.find((s) => s.id === initialSourceSheetId) ?? dataSheets[0];

      setDraft({ ...initialChart, range: { ...initialChart.range } });
      if (matchedTable) {
        setSourceKind('table');
        setSelectedTableId(matchedTable.table.id);
        setSourceSheetId(matchedTable.sheet.id);
        setRangeText(formatRangeA1(matchedTable.table.range));
      } else {
        setSourceKind('range');
        setSelectedTableId(allTables[0]?.table.id ?? '');
        setSourceSheetId(fallbackSheet?.id ?? '');
        setRangeText(formatRangeA1(initialChart.range));
      }
      return;
    }

    // Create mode
    const firstTable = allTables[0];
    const firstSheet = dataSheets[0];
    if (firstTable) {
      const chart = createDefaultChart({ ...firstTable.table.range }, 1);
      chart.title = `${firstTable.table.name} Chart`;
      setSourceKind('table');
      setSelectedTableId(firstTable.table.id);
      setSourceSheetId(firstTable.sheet.id);
      setRangeText(formatRangeA1(firstTable.table.range));
      setDraft(chart);
    } else {
      const defaultRange: NormalizedRange = { minRow: 0, maxRow: 9, minCol: 0, maxCol: 2 };
      const chart = createDefaultChart(defaultRange, 1);
      setSourceKind('range');
      setSelectedTableId('');
      setSourceSheetId(firstSheet?.id ?? '');
      setRangeText(formatRangeA1(defaultRange));
      setDraft(chart);
    }
  }, [open, mode, initialChart, initialSourceSheetId, initialSourceTableId, restoredDraft, allTables, dataSheets]);

  const handleStartPick = (
    field: ChartPickField = { kind: 'data-range' },
    overrideSheetId?: string,
    overrideRange?: NormalizedRange,
  ) => {
    if (!onStartRangePick || dataSheets.length === 0) return;
    const targetSheet =
      (overrideSheetId ? dataSheets.find((s) => s.id === overrideSheetId) : undefined) ??
      (sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId)?.sheet ?? dataSheets[0]
        : dataSheets.find((s) => s.id === sourceSheetId) ?? dataSheets[0]);
    const tableRange =
      field.kind === 'data-range' && sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId)?.table.range
        : undefined;
    const initialRange =
      overrideRange ??
      tableRange ??
      parseChartRangeString(rangeText, targetSheet.rowCount, targetSheet.colCount) ??
      draft.range;
    onStartRangePick(targetSheet.id, initialRange, {
      sourceKind: field.kind === 'data-range' ? 'range' : sourceKind,
      selectedTableId,
      sourceSheetId: sourceSheetId || targetSheet.id,
      rangeText,
      draft:
        field.kind === 'data-range'
          ? { ...draft, range: { ...initialRange } }
          : { ...draft, range: { ...draft.range } },
      chartPickField: field,
    });
  };

  // Escape closes modal
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => document.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose]);

  const activeTableEntry = useMemo(
    () =>
      sourceKind === 'table'
        ? allTables.find((t) => t.table.id === selectedTableId) ?? null
        : null,
    [sourceKind, allTables, selectedTableId],
  );

  const effectiveSheet = useMemo(() => {
    if (activeTableEntry) return activeTableEntry.sheet;
    return dataSheets.find((s) => s.id === sourceSheetId) ?? dataSheets[0] ?? null;
  }, [activeTableEntry, dataSheets, sourceSheetId]);

  const effectiveChart = useMemo<SheetChart>(() => {
    if (activeTableEntry && draft.dataMode !== 'table-aggregate' && draft.dataMode !== 'series') {
      return {
        ...draft,
        range: { ...activeTableEntry.table.range },
        firstRowHeader: true,
      };
    }
    return draft;
  }, [draft, activeTableEntry]);

  const neededSheetIdsKey = useMemo(() => {
    const needed = new Set<string>(collectChartReferencedSheetIds(effectiveChart, workbook));
    if (effectiveSheet?.id) needed.add(effectiveSheet.id);
    return Array.from(needed).sort().join('|');
  }, [
    effectiveSheet?.id,
    effectiveChart.sourceSheetId,
    effectiveChart.xAxisRange?.sourceSheetId,
    effectiveChart.seriesConfigs,
    effectiveChart.tableAggregate?.tableSheetId,
    effectiveChart.tableAggregate?.tableId,
    workbook,
  ]);

  const mergedEvalCache = useMemo(() => {
    const neededIds = neededSheetIdsKey ? neededSheetIdsKey.split('|') : [];
    const missingIds = neededIds.filter((sid) => !evalCache.has(sid));
    if (missingIds.length === 0) {
      return evalCache;
    }
    const map = new Map<string, Record<string, EvalValue>>();
    evalCache.forEach((val, key) => map.set(key, val));
    for (const sid of missingIds) {
      const target = workbook.sheets.find((s) => s.id === sid);
      if (target) {
        map.set(sid, evaluateSheetWithSpills(target, workbook).values);
      }
    }
    return map;
  }, [evalCache, workbook, neededSheetIdsKey]);

  const dataset = useMemo(() => {
    if (!effectiveSheet) {
      return {
        categories: [],
        series: [],
        minValue: 0,
        maxValue: 0,
        leftMinValue: 0,
        leftMaxValue: 0,
        rightMinValue: 0,
        rightMaxValue: 0,
        hasLeftAxis: false,
        hasRightAxis: false,
        hasData: false,
      };
    }
    return extractChartDataset(
      effectiveSheet,
      mergedEvalCache.get(effectiveSheet.id) ?? {},
      effectiveChart,
      workbook,
      mergedEvalCache,
    );
  }, [effectiveSheet, mergedEvalCache, effectiveChart, workbook]);

  if (!open) return null;

  const isSingleSeriesCartesian = effectiveChart.type !== 'pie' && dataset.series.length <= 1;
  const hasValidSource =
    effectiveChart.dataMode === 'table-aggregate'
      ? Boolean(
          effectiveChart.tableAggregate &&
            effectiveChart.tableAggregate.tableId &&
            effectiveChart.tableAggregate.xAxisField &&
            effectiveChart.tableAggregate.values.length > 0,
        )
      : effectiveSheet !== null &&
        (effectiveChart.dataMode === 'series'
          ? (effectiveChart.seriesConfigs?.length ?? 0) > 0
          : sourceKind === 'table'
            ? activeTableEntry !== null
            : !rangeError);

  const handleSwitchToCustom = () => {
    if (!effectiveSheet) return;
    const baseChart: SheetChart =
      effectiveChart.dataMode === 'series'
        ? effectiveChart
        : {
            ...effectiveChart,
            sourceSheetId: effectiveSheet.id,
          };
    const hasExistingCustomRanges = (baseChart.seriesConfigs ?? []).some((sc) => Boolean(sc.range));
    if (hasExistingCustomRanges) {
      setSourceKind('range');
      setSourceSheetId(effectiveSheet.id);
      setDraft({ ...baseChart, dataMode: 'series' });
      return;
    }
    const seeded = deriveSeriesFromQuickRange(
      effectiveSheet,
      mergedEvalCache.get(effectiveSheet.id) ?? {},
      baseChart,
      workbook,
      mergedEvalCache,
    );
    setSourceKind('range');
    setSourceSheetId(effectiveSheet.id);
    setRangeText(formatRangeA1(baseChart.range));
    if (seeded.seriesConfigs.length > 0) {
      setDraft({
        ...baseChart,
        dataMode: 'series',
        xAxisRange: seeded.xAxisRange,
        seriesConfigs: seeded.seriesConfigs,
      });
    } else {
      const colors = getPaletteColors(baseChart.palette, undefined, 1);
      setDraft({
        ...baseChart,
        dataMode: 'series',
        seriesConfigs: [
          {
            id: createChartSeriesId(),
            sourceSheetId: effectiveSheet.id,
            range: { ...baseChart.range },
            hasHeader: baseChart.firstRowHeader,
            renderType: defaultSeriesRenderType(baseChart.type, 0),
            yAxis: 'left',
            color: colors[0],
          },
        ],
      });
    }
  };

  const handleSwitchToTableAggregate = () => {
    setDraft((prev) => {
      if (prev.dataMode === 'table-aggregate') return prev;
      if (prev.tableAggregate) {
        return { ...prev, dataMode: 'table-aggregate' };
      }
      const seeded = createDefaultTableAggregateConfig(
        workbook,
        effectiveSheet ?? undefined,
        activeTableEntry?.table.id,
        mergedEvalCache,
      );
      return {
        ...prev,
        dataMode: 'table-aggregate',
        ...(seeded ? { tableAggregate: seeded } : {}),
      };
    });
  };

  const handleRangeChange = (nextText: string) => {
    setRangeText(nextText);
    if (!effectiveSheet) {
      setRangeError('Create a worksheet tab first');
      return;
    }
    const parsed = parseChartRangeString(
      nextText,
      effectiveSheet.rowCount,
      effectiveSheet.colCount,
    );
    if (parsed) {
      setRangeError(null);
      setDraft((prev) => ({ ...prev, range: parsed }));
    } else {
      setRangeError('Use a valid range like A1:C10');
    }
  };

  const handleSheetChange = (nextSheetId: string) => {
    setSourceSheetId(nextSheetId);
    const nextSheet = dataSheets.find((s) => s.id === nextSheetId);
    if (!nextSheet) return;
    const parsed = parseChartRangeString(rangeText, nextSheet.rowCount, nextSheet.colCount);
    if (parsed) {
      setRangeError(null);
      setDraft((prev) => ({ ...prev, range: parsed }));
    }
  };

  const handleSubmit = () => {
    if (!effectiveSheet || !hasValidSource) return;
    if (effectiveChart.dataMode === 'table-aggregate' && effectiveChart.tableAggregate) {
      const ownerEntry = allTables.find(
        (t) => t.table.id === effectiveChart.tableAggregate!.tableId,
      );
      const tableSheetId =
        ownerEntry?.sheet.id ?? effectiveChart.tableAggregate.tableSheetId ?? effectiveSheet.id;
      const syncedChart: SheetChart =
        ownerEntry &&
        (effectiveChart.tableAggregate.tableSheetId !== ownerEntry.sheet.id ||
          effectiveChart.tableAggregate.tableName !== ownerEntry.table.name)
          ? {
              ...effectiveChart,
              tableAggregate: {
                ...effectiveChart.tableAggregate,
                tableSheetId: ownerEntry.sheet.id,
                tableName: ownerEntry.table.name,
              },
            }
          : effectiveChart;
      onSave(tableSheetId, syncedChart, effectiveChart.tableAggregate.tableId);
      onClose();
      return;
    }
    const isCustom = effectiveChart.dataMode === 'series';
    onSave(
      effectiveSheet.id,
      effectiveChart,
      !isCustom && sourceKind === 'table' ? activeTableEntry?.table.id : undefined,
    );
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="dashboard-chart-modal-title"
        className="flex h-[90vh] sm:h-[84vh] max-h-[780px] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <BarChart3 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="dashboard-chart-modal-title"
                className="text-sm font-semibold text-slate-900"
              >
                {mode === 'create' ? 'New Dashboard Chart' : 'Edit Dashboard Chart'}
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                Lives directly on this dashboard — nothing is added to your worksheets.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close chart modal"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex flex-1 min-h-0 flex-col lg:flex-row overflow-y-auto lg:overflow-hidden">
          {/* Live Preview */}
          <div className="flex-1 min-h-[260px] lg:min-h-0 flex flex-col bg-slate-50/50 p-4 sm:p-5">
            <div className="flex-1 rounded-xl border border-slate-200 bg-white p-3 sm:p-4 shadow-xs flex items-center justify-center min-h-[220px]">
              {effectiveSheet ? (
                <ChartRenderer chart={effectiveChart} dataset={dataset} />
              ) : (
                <p className="text-xs text-slate-500">
                  Add a worksheet tab with data to preview your chart.
                </p>
              )}
            </div>
            <div className="mt-2.5 flex items-center justify-between gap-2 text-xs text-slate-500">
              <span className="truncate">
                {effectiveChart.dataMode === 'table-aggregate'
                  ? `Source: Table ${effectiveChart.tableAggregate?.tableName ?? '—'} (calculated)`
                  : effectiveSheet
                    ? effectiveChart.dataMode === 'series'
                      ? `Source: Custom series (${effectiveChart.seriesConfigs?.length ?? 0})`
                      : sourceKind === 'table' && activeTableEntry
                        ? `Source: ${activeTableEntry.table.name} (${effectiveSheet.name}) · auto-expands`
                        : `Source: ${effectiveSheet.name}!${formatRangeA1(effectiveChart.range)}`
                    : 'No source sheet available'}
              </span>
              <span className="tabular-nums shrink-0">
                {dataset.hasData
                  ? `${dataset.categories.length} categories · ${dataset.series.length} series`
                  : 'Waiting for numeric data'}
              </span>
            </div>
          </div>

          {/* Options Sidebar */}
          <div className="w-full lg:w-[348px] shrink-0 border-t lg:border-t-0 lg:border-l border-slate-200 bg-white p-4 lg:overflow-y-auto space-y-4 grid-scroll">
            {/* Source & Series Builder */}
            <section className="space-y-2.5">
              <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                Data &amp; series
              </label>
              <ChartSeriesBuilder
                draft={effectiveChart}
                dataset={dataset}
                dataSheets={dataSheets}
                defaultSheet={effectiveSheet ?? dataSheets[0]}
                workbook={workbook}
                evalCache={mergedEvalCache}
                onChange={(updater) =>
                  setDraft((prev) =>
                    updater(
                      activeTableEntry &&
                        prev.dataMode !== 'table-aggregate' &&
                        prev.dataMode !== 'series'
                        ? { ...prev, range: { ...activeTableEntry.table.range }, firstRowHeader: true }
                        : prev,
                    ),
                  )
                }
                onSwitchToCustom={handleSwitchToCustom}
                onSwitchToTableAggregate={handleSwitchToTableAggregate}
                onSaveTableMetric={onSaveTableMetric}
                onPickField={
                  onStartRangePick && dataSheets.length > 0
                    ? (field, targetSheetId, initialRange) =>
                        handleStartPick(field, targetSheetId, initialRange)
                    : undefined
                }
                quickSourceContent={
                  <div className="space-y-2.5 rounded-lg border border-slate-200 bg-slate-50 p-3">
                    <div className="grid grid-cols-2 gap-1.5">
                      <button
                        type="button"
                        disabled={allTables.length === 0}
                        onClick={() => {
                          setSourceKind('table');
                          setRangeError(null);
                          if (!selectedTableId && allTables.length > 0) {
                            setSelectedTableId(allTables[0].table.id);
                            setSourceSheetId(allTables[0].sheet.id);
                          }
                        }}
                        className={`flex items-center justify-center gap-1.5 rounded-md border px-2 py-1.5 text-[11px] font-semibold transition-colors ${
                          sourceKind === 'table'
                            ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                            : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                        } ${allTables.length === 0 ? 'opacity-50 cursor-not-allowed' : 'cursor-pointer'}`}
                      >
                        <Table2 className="h-3.5 w-3.5" />
                        Table
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setSourceKind('range');
                          if (effectiveSheet) {
                            setSourceSheetId(effectiveSheet.id);
                            setRangeText(formatRangeA1(effectiveChart.range));
                          }
                        }}
                        className={`flex items-center justify-center gap-1.5 rounded-md border px-2 py-1.5 text-[11px] font-semibold transition-colors cursor-pointer ${
                          sourceKind === 'range'
                            ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                            : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50'
                        }`}
                      >
                        <Grid3x3 className="h-3.5 w-3.5" />
                        Cell range
                      </button>
                    </div>

                    {sourceKind === 'table' ? (
                      allTables.length === 0 ? (
                        <p className="text-[11px] text-slate-500">
                          No structured tables yet. Switch to Cell range.
                        </p>
                      ) : (
                        <div className="space-y-1 max-h-32 overflow-y-auto pr-0.5">
                          {allTables.map(({ table, sheet }) => {
                            const bounds = getTableDataBounds(table);
                            const rowCount = bounds.hasDataRows ? bounds.maxRow - bounds.minRow + 1 : 0;
                            const selected = table.id === selectedTableId;
                            return (
                              <button
                                key={table.id}
                                type="button"
                                onClick={() => {
                                  setSelectedTableId(table.id);
                                  setSourceSheetId(sheet.id);
                                  setRangeError(null);
                                  if (
                                    mode === 'create' &&
                                    (!draft.title.trim() ||
                                      draft.title.endsWith(' Chart') ||
                                      draft.title.startsWith('Chart '))
                                  ) {
                                    setDraft((prev) => ({
                                      ...prev,
                                      title: `${table.name} Chart`,
                                    }));
                                  }
                                }}
                                className={`flex w-full items-center justify-between rounded-md border px-2.5 py-1.5 text-left transition-colors cursor-pointer ${
                                  selected
                                    ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                                }`}
                              >
                                <div className="min-w-0">
                                  <div className="truncate text-xs font-semibold">{table.name}</div>
                                  <div className="truncate text-[10px] opacity-75">
                                    {sheet.name} · {rowCount} rows
                                  </div>
                                </div>
                                {selected && <Check className="h-3.5 w-3.5 shrink-0 ml-1.5" />}
                              </button>
                            );
                          })}
                        </div>
                      )
                    ) : (
                      <div className="space-y-2">
                        <div>
                          <label className="block text-[11px] font-medium text-slate-600 mb-1">
                            Worksheet
                          </label>
                          <select
                            value={sourceSheetId}
                            onChange={(e) => handleSheetChange(e.target.value)}
                            className="w-full rounded-md border border-slate-200 bg-white px-2 py-1.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                          >
                            {dataSheets.map((s) => (
                              <option key={s.id} value={s.id}>
                                {s.name}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="block text-[11px] font-medium text-slate-600">
                              Cell range (A1)
                            </label>
                            {onStartRangePick && dataSheets.length > 0 && (
                              <button
                                type="button"
                                onClick={() => handleStartPick({ kind: 'data-range' })}
                                className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer whitespace-nowrap"
                              >
                                <Crosshair className="h-3 w-3" />
                                Pick on sheet
                              </button>
                            )}
                          </div>
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              value={rangeText}
                              onChange={(e) => handleRangeChange(e.target.value)}
                              placeholder="A1:C10"
                              className={`min-w-0 flex-1 rounded-md border bg-white px-2 py-1.5 font-mono text-xs text-slate-900 focus:outline-none ${
                                rangeError
                                  ? 'border-red-400 focus:border-red-500'
                                  : 'border-slate-200 focus:border-[#0D6E52]'
                              }`}
                            />
                            {onStartRangePick && dataSheets.length > 0 && (
                              <button
                                type="button"
                                onClick={() => handleStartPick({ kind: 'data-range' })}
                                className="inline-flex h-[30px] w-[30px] shrink-0 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer transition-colors"
                                title="Select range on sheet"
                                aria-label="Select range on sheet"
                              >
                                <Crosshair className="h-3.5 w-3.5" />
                              </button>
                            )}
                          </div>
                          {rangeError && (
                            <p className="mt-1 text-[10px] text-red-600">{rangeError}</p>
                          )}
                        </div>
                        <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={draft.firstRowHeader}
                            onChange={(e) =>
                              setDraft((prev) => ({ ...prev, firstRowHeader: e.target.checked }))
                            }
                            className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                          />
                          <span>Use first row as headers</span>
                        </label>
                      </div>
                    )}
                  </div>
                }
              />
            </section>

            {/* Chart Type */}
            <section>
              <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-2">
                Chart type
              </label>
              <div className="grid grid-cols-4 gap-1.5">
                {CHART_TYPES.map((ct) => {
                  const active = draft.type === ct.id;
                  return (
                    <button
                      key={ct.id}
                      type="button"
                      onClick={() => setDraft((prev) => ({ ...prev, type: ct.id }))}
                      className={`flex flex-col items-center justify-center gap-1 rounded-lg border py-2 text-[11px] font-medium transition-colors cursor-pointer whitespace-nowrap ${
                        active
                          ? 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                          : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      {ct.icon}
                      <span>{ct.label}</span>
                    </button>
                  );
                })}
              </div>
              {draft.type === 'pie' && (
                <label className="mt-2 flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={Boolean(draft.donut)}
                    onChange={(e) => setDraft((prev) => ({ ...prev, donut: e.target.checked }))}
                    className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                  />
                  <span>Donut style</span>
                </label>
              )}
            </section>

            {/* Title */}
            <section>
              <label
                htmlFor="dash-chart-title"
                className="block text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-1.5"
              >
                Title
              </label>
              <input
                id="dash-chart-title"
                type="text"
                value={draft.title}
                onChange={(e) => setDraft((prev) => ({ ...prev, title: e.target.value }))}
                placeholder="Chart title"
                className="w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2.5 py-1.5 text-base sm:text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-[#0D6E52]/15"
              />
            </section>

            {/* Colors */}
            <section>
              <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-2">
                Colors
              </label>
              <div className="grid grid-cols-2 gap-1.5">
                {CHART_PALETTES.map((pal) => {
                  const active = draft.palette === pal.id && !draft.accentColor;
                  return (
                    <button
                      key={pal.id}
                      type="button"
                      onClick={() =>
                        setDraft((prev) => ({
                          ...prev,
                          palette: pal.id,
                          accentColor: undefined,
                        }))
                      }
                      className={`flex flex-col gap-1 rounded-lg border px-2 py-1.5 text-left transition-colors cursor-pointer ${
                        active
                          ? 'border-[#0D6E52] bg-[#ECFDF5]/60'
                          : 'border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      <span className="text-[11px] font-medium text-slate-700">{pal.label}</span>
                      <div className="flex items-center gap-1">
                        {pal.colors.slice(0, 5).map((col) => (
                          <span
                            key={col}
                            className="h-3 w-3 rounded-sm border border-black/5"
                            style={{ backgroundColor: col }}
                          />
                        ))}
                      </div>
                    </button>
                  );
                })}
              </div>

              {isSingleSeriesCartesian && (
                <div className="mt-2.5">
                  <span className="block text-[11px] text-slate-500 mb-1.5">
                    Single-series color
                  </span>
                  <div className="flex flex-wrap items-center gap-1.5">
                    {ACCENT_SWATCHES.map((hex) => {
                      const active = draft.accentColor === hex;
                      return (
                        <button
                          key={hex}
                          type="button"
                          onClick={() => setDraft((prev) => ({ ...prev, accentColor: hex }))}
                          aria-label={`Color ${hex}`}
                          className={`h-6 w-6 rounded-full border-2 transition-transform cursor-pointer ${
                            active
                              ? 'border-slate-900 scale-110'
                              : 'border-white ring-1 ring-slate-200'
                          }`}
                          style={{ backgroundColor: hex }}
                        />
                      );
                    })}
                  </div>
                </div>
              )}
            </section>

            {/* Axis Labels */}
            {draft.type !== 'pie' && (
              <section className="grid grid-cols-2 gap-2">
                <div>
                  <label
                    htmlFor="dash-chart-xlabel"
                    className="block text-[11px] font-medium text-slate-500 mb-1"
                  >
                    X-axis label
                  </label>
                  <input
                    id="dash-chart-xlabel"
                    type="text"
                    value={draft.xLabel ?? ''}
                    onChange={(e) => setDraft((prev) => ({ ...prev, xLabel: e.target.value }))}
                    placeholder="Optional"
                    className="w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2 py-1 text-base sm:text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white"
                  />
                </div>
                {draft.type !== 'bar' && draft.type !== 'stacked-bar' && (
                  <div>
                    <label
                      htmlFor="dash-chart-ylabel"
                      className="block text-[11px] font-medium text-slate-500 mb-1"
                    >
                      {dataset.hasRightAxis ? 'Left Y-axis label' : 'Y-axis label'}
                    </label>
                    <input
                      id="dash-chart-ylabel"
                      type="text"
                      value={draft.yLabel ?? ''}
                      onChange={(e) => setDraft((prev) => ({ ...prev, yLabel: e.target.value }))}
                      placeholder="Optional"
                      className="w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2 py-1 text-base sm:text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white"
                    />
                  </div>
                )}
                {draft.type !== 'bar' && draft.type !== 'stacked-bar' && dataset.hasRightAxis && (
                  <div className="col-span-2">
                    <label
                      htmlFor="dash-chart-yright-label"
                      className="block text-[11px] font-medium text-slate-500 mb-1"
                    >
                      Right Y-axis label
                    </label>
                    <input
                      id="dash-chart-yright-label"
                      type="text"
                      value={draft.yRightLabel ?? ''}
                      onChange={(e) =>
                        setDraft((prev) => ({ ...prev, yRightLabel: e.target.value }))
                      }
                      placeholder="Optional"
                      className="w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2 py-1 text-base sm:text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white"
                    />
                  </div>
                )}
                {draft.type !== 'bar' && draft.type !== 'stacked-bar' && (
                  <ChartYAxisBounds
                    draft={draft}
                    hasRightAxis={dataset.hasRightAxis}
                    onChange={setDraft}
                    idPrefix="dash-chart"
                  />
                )}
              </section>
            )}

            {/* Display Toggles */}
            <section className="space-y-1.5 border-t border-slate-100 pt-3">
              <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={draft.showLegend}
                  onChange={(e) =>
                    setDraft((prev) => ({ ...prev, showLegend: e.target.checked }))
                  }
                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                />
                <span>Show legend</span>
              </label>
              {draft.type !== 'pie' && (
                <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draft.showGridlines}
                    onChange={(e) =>
                      setDraft((prev) => ({ ...prev, showGridlines: e.target.checked }))
                    }
                    className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                  />
                  <span>Show gridlines</span>
                </label>
              )}
              <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={draft.showValues}
                  onChange={(e) =>
                    setDraft((prev) => ({ ...prev, showValues: e.target.checked }))
                  }
                  className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
                />
                <span>Show value labels</span>
              </label>
            </section>
          </div>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={!hasValidSource}
            onClick={handleSubmit}
            className="rounded-lg bg-[#0D6E52] px-4 py-2 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
          >
            {mode === 'create' ? 'Add Chart to Dashboard' : 'Save Changes'}
          </button>
        </div>
      </div>
    </div>
  );
};
