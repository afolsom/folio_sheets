import {
  Activity,
  BarChart2,
  BarChart3,
  Crosshair,
  Download,
  Layers,
  PieChart,
  Plus,
  Trash2,
  TrendingUp,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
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
import { evaluateSheetWithSpills, formatRangeLabel } from '../spreadsheet/formulaEngine';
import type { ChartPickField, SheetChartDraftSnapshot } from '../spreadsheet/rangePicker';
import type {
  ChartType,
  EvalValue,
  NormalizedRange,
  SheetChart,
  SheetData,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartRenderer } from './ChartRenderer';
import { ChartSeriesBuilder } from './ChartSeriesBuilder';

interface ChartsModalProps {
  open: boolean;
  sheet: SheetData;
  evaluated: Record<string, EvalValue>;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  /** Initial range derived from current selection (or auto-expanded region) */
  defaultRange: NormalizedRange;
  /** Optional chart ID to pre-select when opening from a floating card's Edit action */
  initialChartId?: string | null;
  /** Optional restored draft snapshot after returning from visual range picking */
  restoredDraft?: SheetChartDraftSnapshot | null;
  /** Launch visual floating range picker on the live workbook grid */
  onStartRangePick?: (
    initialSheetId: string,
    initialRange: NormalizedRange,
    snapshot: SheetChartDraftSnapshot,
  ) => void;
  onSaveChart: (chart: SheetChart) => void;
  onDeleteChart: (chartId: string) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
  onClose: () => void;
}

const EMPTY_EVAL: Record<string, EvalValue> = {};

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

export const ChartsModal: React.FC<ChartsModalProps> = ({
  open,
  sheet,
  evaluated,
  workbook,
  evalCache,
  defaultRange,
  initialChartId = null,
  restoredDraft = null,
  onStartRangePick,
  onSaveChart,
  onDeleteChart,
  onSaveTableMetric,
  onClose,
}) => {
  const dataSheets = useMemo(
    () => (workbook ? workbook.sheets.filter((s) => !s.dashboard) : [sheet]),
    [workbook, sheet],
  );
  const savedCharts = sheet.charts ?? [];
  const [draft, setDraft] = useState<SheetChart>(() => {
    if (initialChartId) {
      const matched = savedCharts.find((c) => c.id === initialChartId);
      if (matched) return matched;
    }
    return savedCharts.length > 0 ? savedCharts[0] : createDefaultChart(defaultRange, 1);
  });
  const [rangeText, setRangeText] = useState(() =>
    formatRangeLabel({
      start: { row: draft.range.minRow, col: draft.range.minCol },
      end: { row: draft.range.maxRow, col: draft.range.maxCol },
    }),
  );
  const [rangeError, setRangeError] = useState<string | null>(null);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const svgRef = useRef<SVGSVGElement | null>(null);

  // Sync draft when opening modal
  useEffect(() => {
    if (!open) return;
    if (restoredDraft) {
      setDraft(restoredDraft.draft);
      setRangeText(restoredDraft.rangeText);
      setRangeError(null);
      setConfirmDelete(false);
      return;
    }
    const matched = initialChartId
      ? savedCharts.find((c) => c.id === initialChartId)
      : undefined;
    const initial =
      matched ?? (savedCharts.length > 0 ? savedCharts[0] : createDefaultChart(defaultRange, 1));
    setDraft(initial);
    setRangeText(
      formatRangeLabel({
        start: { row: initial.range.minRow, col: initial.range.minCol },
        end: { row: initial.range.maxRow, col: initial.range.maxCol },
      }),
    );
    setRangeError(null);
    setConfirmDelete(false);
  }, [open, sheet.id, initialChartId, restoredDraft]);

  // Close on Escape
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

  const effectiveSourceSheet = useMemo(() => {
    if (draft.sourceSheetId) {
      const matched = dataSheets.find((s) => s.id === draft.sourceSheetId);
      if (matched) return matched;
    }
    return sheet;
  }, [draft.sourceSheetId, dataSheets, sheet]);

  const effectiveSourceEval =
    effectiveSourceSheet.id === sheet.id
      ? evaluated
      : (evalCache?.get(effectiveSourceSheet.id) ?? EMPTY_EVAL);

  // Only recompute merged cache when referenced external sheet IDs actually change
  const neededSheetIdsKey = useMemo(() => {
    return collectChartReferencedSheetIds(draft, workbook, sheet.id).sort().join('|');
  }, [
    draft.sourceSheetId,
    draft.xAxisRange?.sourceSheetId,
    draft.seriesConfigs,
    draft.tableAggregate?.tableSheetId,
    draft.tableAggregate?.tableId,
    workbook,
    sheet.id,
  ]);

  const mergedEvalCache = useMemo(() => {
    if (!workbook) return evalCache;
    const neededIds = neededSheetIdsKey ? neededSheetIdsKey.split('|') : [];
    const missingIds = neededIds.filter((sid) => !evalCache?.has(sid));
    if (missingIds.length === 0 && evalCache?.get(sheet.id) === evaluated) {
      return evalCache;
    }
    const map = new Map<string, Record<string, EvalValue>>();
    if (evalCache) {
      evalCache.forEach((val, key) => map.set(key, val));
    }
    map.set(sheet.id, evaluated);
    for (const sid of missingIds) {
      const target = workbook.sheets.find((s) => s.id === sid);
      if (target) {
        map.set(sid, evaluateSheetWithSpills(target, workbook).values);
      }
    }
    return map;
  }, [evalCache, sheet.id, evaluated, workbook, neededSheetIdsKey]);

  const dataset = useMemo(
    () =>
      extractChartDataset(
        effectiveSourceSheet,
        effectiveSourceEval,
        draft,
        workbook,
        mergedEvalCache,
      ),
    [effectiveSourceSheet, effectiveSourceEval, draft, workbook, mergedEvalCache],
  );

  if (!open) return null;

  const isExistingSaved = savedCharts.some((c) => c.id === draft.id);
  const isSingleSeriesCartesian = draft.type !== 'pie' && dataset.series.length <= 1;

  const selectChart = (c: SheetChart) => {
    setDraft(c);
    setRangeText(
      formatRangeLabel({
        start: { row: c.range.minRow, col: c.range.minCol },
        end: { row: c.range.maxRow, col: c.range.maxCol },
      }),
    );
    setRangeError(null);
    setConfirmDelete(false);
  };

  const handleNewChart = () => {
    const next = createDefaultChart(defaultRange, savedCharts.length + 1);
    selectChart(next);
  };

  const handleRangeChange = (nextText: string) => {
    setRangeText(nextText);
    const parsed = parseChartRangeString(
      nextText,
      effectiveSourceSheet.rowCount,
      effectiveSourceSheet.colCount,
    );
    if (parsed) {
      setRangeError(null);
      setDraft((prev) => ({ ...prev, range: parsed }));
    } else {
      setRangeError('Use a valid range like A1:C10');
    }
  };

  const handleUseSelection = () => {
    setRangeError(null);
    setDraft((prev) => ({ ...prev, sourceSheetId: undefined, range: defaultRange }));
    setRangeText(
      formatRangeLabel({
        start: { row: defaultRange.minRow, col: defaultRange.minCol },
        end: { row: defaultRange.maxRow, col: defaultRange.maxCol },
      }),
    );
  };

  const handleStartPick = (
    field: ChartPickField = { kind: 'data-range' },
    overrideSheetId?: string,
    overrideRange?: NormalizedRange,
  ) => {
    if (!onStartRangePick) return;
    const targetSheetId = overrideSheetId ?? effectiveSourceSheet.id;
    const parsed =
      overrideRange ??
      parseChartRangeString(
        rangeText,
        effectiveSourceSheet.rowCount,
        effectiveSourceSheet.colCount,
      ) ??
      draft.range;
    onStartRangePick(targetSheetId, parsed, {
      editingChartId: isExistingSaved ? draft.id : null,
      draft,
      rangeText,
      sourceSheetId: effectiveSourceSheet.id,
      chartPickField: field,
    });
  };

  const handleSwitchToCustom = () => {
    setDraft((prev) => {
      if (prev.dataMode === 'series') return prev;
      const hasExistingCustomRanges = (prev.seriesConfigs ?? []).some((sc) => Boolean(sc.range));
      if (hasExistingCustomRanges) {
        return { ...prev, dataMode: 'series' };
      }
      const seeded = deriveSeriesFromQuickRange(
        effectiveSourceSheet,
        effectiveSourceEval,
        prev,
        workbook,
        mergedEvalCache,
      );
      if (seeded.seriesConfigs.length > 0) {
        return {
          ...prev,
          dataMode: 'series',
          xAxisRange: seeded.xAxisRange,
          seriesConfigs: seeded.seriesConfigs,
        };
      }
      const colors = getPaletteColors(prev.palette, undefined, 1);
      return {
        ...prev,
        dataMode: 'series',
        seriesConfigs: [
          {
            id: createChartSeriesId(),
            ...(prev.sourceSheetId ? { sourceSheetId: prev.sourceSheetId } : {}),
            range: { ...prev.range },
            hasHeader: prev.firstRowHeader,
            renderType: defaultSeriesRenderType(prev.type, 0),
            yAxis: 'left',
            color: colors[0],
          },
        ],
      };
    });
  };

  const handleSwitchToTableAggregate = () => {
    setDraft((prev) => {
      if (prev.dataMode === 'table-aggregate') return prev;
      if (prev.tableAggregate) {
        return { ...prev, dataMode: 'table-aggregate' };
      }
      const seeded = workbook
        ? createDefaultTableAggregateConfig(
            workbook,
            effectiveSourceSheet,
            undefined,
            mergedEvalCache,
            effectiveSourceEval,
          )
        : null;
      return {
        ...prev,
        dataMode: 'table-aggregate',
        ...(seeded ? { tableAggregate: seeded } : {}),
      };
    });
  };

  const handleDownloadSvg = () => {
    if (!svgRef.current) return;
    const serializer = new XMLSerializer();
    const rawSvg = serializer.serializeToString(svgRef.current);
    const blob = new Blob([rawSvg], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const safeName = (draft.title.trim() || 'chart')
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-|-$/g, '');
    a.href = url;
    a.download = `${safeName || 'chart'}.svg`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="charts-modal-title"
        className="flex h-[90vh] sm:h-[84vh] max-h-[760px] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <BarChart3 className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 id="charts-modal-title" className="text-sm font-semibold text-slate-900">
                Charts &amp; Graphs
              </h2>
              <p className="text-[11px] text-slate-500 truncate">
                Live-linked to “{sheet.name}”
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleNewChart}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">New chart</span>
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
              aria-label="Close charts"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Saved charts strip (when multiple or at least 1 saved) */}
        {savedCharts.length > 0 && (
          <div className="flex items-center gap-1.5 overflow-x-auto border-b border-slate-200 bg-white px-4 py-2 shrink-0 grid-scroll">
            <span className="text-[11px] font-medium text-slate-400 mr-1 shrink-0">Saved:</span>
            {savedCharts.map((c) => {
              const active = c.id === draft.id;
              return (
                <button
                  key={c.id}
                  type="button"
                  onClick={() => selectChart(c)}
                  className={`shrink-0 rounded-md px-2.5 py-1 text-xs font-medium transition-colors cursor-pointer ${
                    active
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                  }`}
                >
                  {c.title || 'Untitled chart'}
                </button>
              );
            })}
            {!isExistingSaved && (
              <span className="shrink-0 rounded-md border border-dashed border-[#0D6E52]/50 bg-[#ECFDF5]/60 px-2.5 py-1 text-xs font-medium text-[#0D6E52]">
                {draft.title || 'New chart'} (unsaved)
              </span>
            )}
          </div>
        )}

        {/* Main Split Body */}
        <div className="flex flex-1 min-h-0 flex-col lg:flex-row overflow-y-auto lg:overflow-hidden">
          {/* Live Chart Preview */}
          <div className="flex-1 min-h-[280px] lg:min-h-0 flex flex-col bg-slate-50/50 p-4 sm:p-5">
            <div className="flex-1 rounded-xl border border-slate-200 bg-white p-3 sm:p-4 shadow-xs flex items-center justify-center min-h-[240px]">
              <ChartRenderer chart={draft} dataset={dataset} svgRef={svgRef} />
            </div>

            <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
              <span className="tabular-nums">
                {dataset.hasData
                  ? `${dataset.categories.length} categories · ${dataset.series.length} ${dataset.series.length === 1 ? 'series' : 'series'}`
                  : 'Waiting for numeric data'}
              </span>
              <button
                type="button"
                disabled={!dataset.hasData}
                onClick={handleDownloadSvg}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
              >
                <Download className="h-3.5 w-3.5" />
                Download SVG
              </button>
            </div>
          </div>

          {/* Editor Sidebar */}
          <div className="w-full lg:w-[348px] shrink-0 border-t lg:border-t-0 lg:border-l border-slate-200 bg-white p-4 lg:overflow-y-auto space-y-4 grid-scroll">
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
                htmlFor="chart-title-input"
                className="block text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-1.5"
              >
                Title
              </label>
              <input
                id="chart-title-input"
                type="text"
                value={draft.title}
                onChange={(e) => setDraft((prev) => ({ ...prev, title: e.target.value }))}
                placeholder="Chart title"
                className="w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2.5 py-1.5 text-base sm:text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-[#0D6E52]/15"
              />
            </section>

            {/* Data Range & Series Builder */}
            <section>
              <label className="block text-[11px] font-semibold uppercase tracking-wider text-slate-400 mb-1.5">
                Data &amp; series
              </label>
              <ChartSeriesBuilder
                draft={draft}
                dataset={dataset}
                dataSheets={dataSheets}
                defaultSheet={effectiveSourceSheet}
                workbook={workbook}
                evalCache={mergedEvalCache}
                evaluated={evaluated}
                onChange={(updater) => setDraft(updater)}
                onSwitchToCustom={handleSwitchToCustom}
                onSwitchToTableAggregate={handleSwitchToTableAggregate}
                onSaveTableMetric={onSaveTableMetric}
                onPickField={
                  onStartRangePick
                    ? (field, targetSheetId, initialRange) =>
                        handleStartPick(field, targetSheetId, initialRange)
                    : undefined
                }
                quickSourceContent={
                  <div>
                    <div className="flex items-center justify-between mb-1.5">
                      <label
                        htmlFor="chart-range-input"
                        className="text-[11px] font-medium text-slate-500"
                      >
                        Data range
                      </label>
                      <div className="flex items-center gap-2">
                        {onStartRangePick && (
                          <button
                            type="button"
                            onClick={() => handleStartPick({ kind: 'data-range' })}
                            className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0D6E52] hover:underline cursor-pointer whitespace-nowrap"
                          >
                            <Crosshair className="h-3 w-3" />
                            Pick on sheet
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={handleUseSelection}
                          className="text-[11px] font-medium text-slate-500 hover:text-[#0D6E52] hover:underline cursor-pointer whitespace-nowrap"
                        >
                          Use selection
                        </button>
                      </div>
                    </div>
                    {dataSheets.length > 1 && (
                      <select
                        aria-label="Chart source sheet"
                        value={effectiveSourceSheet.id}
                        onChange={(e) => {
                          const nextId = e.target.value;
                          setDraft((prev) => ({
                            ...prev,
                            sourceSheetId: nextId === sheet.id ? undefined : nextId,
                          }));
                          setRangeError(null);
                        }}
                        className="mb-1.5 w-full rounded-lg border border-slate-200 bg-slate-50/70 px-2.5 py-1.5 text-xs text-slate-900 outline-none focus:border-[#0D6E52] focus:bg-white"
                      >
                        {dataSheets.map((s) => (
                          <option key={s.id} value={s.id}>
                            {s.name}
                          </option>
                        ))}
                      </select>
                    )}
                    <div className="flex items-center gap-1.5">
                      <input
                        id="chart-range-input"
                        type="text"
                        value={rangeText}
                        onChange={(e) => handleRangeChange(e.target.value)}
                        placeholder="A1:C10"
                        className={`min-w-0 flex-1 rounded-lg border bg-slate-50/70 px-2.5 py-1.5 font-mono text-base sm:text-xs text-slate-900 outline-none focus:bg-white focus:ring-2 ${
                          rangeError
                            ? 'border-red-400 focus:border-red-500 focus:ring-red-200'
                            : 'border-slate-200 focus:border-[#0D6E52] focus:ring-[#0D6E52]/15'
                        }`}
                      />
                      {onStartRangePick && (
                        <button
                          type="button"
                          onClick={() => handleStartPick({ kind: 'data-range' })}
                          className="inline-flex h-[34px] w-[34px] sm:h-[30px] sm:w-[30px] shrink-0 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#0D6E52] cursor-pointer transition-colors"
                          title="Select data range on sheet"
                          aria-label="Select data range on sheet"
                        >
                          <Crosshair className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </div>
                    {rangeError && <p className="mt-1 text-[11px] text-red-600">{rangeError}</p>}
                    <label className="mt-2 flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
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
                }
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
                  <span className="block text-[11px] text-slate-500 mb-1.5">Single-series color</span>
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
                            active ? 'border-slate-900 scale-110' : 'border-white ring-1 ring-slate-200'
                          }`}
                          style={{ backgroundColor: hex }}
                        />
                      );
                    })}
                  </div>
                </div>
              )}
            </section>

            {/* Axis labels (for cartesian charts) */}
            {draft.type !== 'pie' && (
              <section className="grid grid-cols-2 gap-2">
                <div>
                  <label
                    htmlFor="chart-xlabel"
                    className="block text-[11px] font-medium text-slate-500 mb-1"
                  >
                    X-axis label
                  </label>
                  <input
                    id="chart-xlabel"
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
                      htmlFor="chart-ylabel"
                      className="block text-[11px] font-medium text-slate-500 mb-1"
                    >
                      {dataset.hasRightAxis ? 'Left Y-axis label' : 'Y-axis label'}
                    </label>
                    <input
                      id="chart-ylabel"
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
                      htmlFor="chart-yright-label"
                      className="block text-[11px] font-medium text-slate-500 mb-1"
                    >
                      Right Y-axis label
                    </label>
                    <input
                      id="chart-yright-label"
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
                    idPrefix="chart"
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

            {/* Footer Actions */}
            <div className="flex items-center justify-between gap-2 border-t border-slate-200 pt-3">
              {isExistingSaved ? (
                confirmDelete ? (
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        onDeleteChart(draft.id);
                        setConfirmDelete(false);
                        const remaining = savedCharts.filter((c) => c.id !== draft.id);
                        selectChart(
                          remaining[0] ?? createDefaultChart(defaultRange, 1),
                        );
                      }}
                      className="rounded-md bg-red-600 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-red-700 cursor-pointer"
                    >
                      Confirm
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDelete(false)}
                      className="rounded-md px-2 py-1.5 text-xs text-slate-600 hover:bg-slate-100 cursor-pointer"
                    >
                      Cancel
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmDelete(true)}
                    className="inline-flex items-center gap-1 rounded-md px-2 py-1.5 text-xs font-medium text-red-600 hover:bg-red-50 cursor-pointer"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                    Delete
                  </button>
                )
              ) : (
                <span />
              )}

              <button
                type="button"
                disabled={
                  draft.dataMode === 'series'
                    ? false
                    : draft.dataMode === 'table-aggregate'
                      ? !(
                          draft.tableAggregate &&
                          draft.tableAggregate.tableId &&
                          draft.tableAggregate.xAxisField &&
                          draft.tableAggregate.values.length > 0
                        )
                      : Boolean(rangeError)
                }
                onClick={() => {
                  onSaveChart(draft);
                  onClose();
                }}
                className="rounded-lg bg-[#0D6E52] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#09533E] disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
              >
                {isExistingSaved ? 'Save changes' : 'Save & insert on sheet'}
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
