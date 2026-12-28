import {
  ArrowLeftRight,
  Crosshair,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import React, { useEffect, useState } from 'react';
import {
  ACCENT_SWATCHES,
  type ChartDataset,
  createChartSeriesId,
  defaultSeriesRenderType,
  getPaletteColors,
  parseChartRangeString,
} from '../spreadsheet/chartUtils';
import type { ChartPickField } from '../spreadsheet/rangePicker';
import { formatRangeA1 } from '../spreadsheet/tableUtils';
import type {
  ChartAxisSide,
  ChartSeriesConfig,
  ChartSeriesRenderType,
  EvalValue,
  NormalizedRange,
  SheetChart,
  SheetData,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartTableAggregateBuilder } from './ChartTableAggregateBuilder';

interface ChartSeriesBuilderProps {
  draft: SheetChart;
  dataset: ChartDataset;
  dataSheets: SheetData[];
  defaultSheet: SheetData;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  evaluated?: Record<string, EvalValue>;
  /** Content rendered inside Quick range mode (e.g. Table/Range selector) */
  quickSourceContent: React.ReactNode;
  onChange: (updater: (prev: SheetChart) => SheetChart) => void;
  onSwitchToCustom: () => void;
  onSwitchToTableAggregate?: () => void;
  onPickField?: (
    field: ChartPickField,
    targetSheetId: string,
    initialRange: NormalizedRange,
  ) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
}

const RENDER_TYPES: Array<{ id: ChartSeriesRenderType; label: string }> = [
  { id: 'column', label: 'Column' },
  { id: 'line', label: 'Line' },
  { id: 'area', label: 'Area' },
];

export const ChartSeriesBuilder: React.FC<ChartSeriesBuilderProps> = ({
  draft,
  dataset,
  dataSheets,
  defaultSheet,
  workbook,
  evalCache,
  evaluated,
  quickSourceContent,
  onChange,
  onSwitchToCustom,
  onSwitchToTableAggregate,
  onPickField,
  onSaveTableMetric,
}) => {
  const mode: 'range' | 'series' | 'table-aggregate' =
    draft.dataMode === 'series'
      ? 'series'
      : draft.dataMode === 'table-aggregate'
        ? 'table-aggregate'
        : 'range';
  const isCustomMode = mode === 'series';
  const isCombo = draft.type === 'combo';
  const showPerSeriesStyle = isCombo;

  // Keep raw text buffers so users can type partial A1 refs without losing cursor/text
  const [xRangeText, setXRangeText] = useState<string>(() =>
    draft.xAxisRange?.range ? formatRangeA1(draft.xAxisRange.range) : '',
  );
  const [xRangeError, setXRangeError] = useState<string | null>(null);
  const [seriesRangeTexts, setSeriesRangeTexts] = useState<Record<string, string>>({});
  const [seriesRangeErrors, setSeriesRangeErrors] = useState<Record<string, string | null>>({});
  const [openSwatchKey, setOpenSwatchKey] = useState<string | null>(null);

  const xRangeKey = draft.xAxisRange?.range ? formatRangeA1(draft.xAxisRange.range) : '';
  useEffect(() => {
    setXRangeText(xRangeKey);
    setXRangeError(null);
  }, [xRangeKey, isCustomMode]);

  const seriesSignature = (draft.seriesConfigs ?? [])
    .map((sc) => `${sc.id}:${sc.range ? formatRangeA1(sc.range) : ''}`)
    .join('|');

  useEffect(() => {
    const next: Record<string, string> = {};
    for (const sc of draft.seriesConfigs ?? []) {
      next[sc.id] = sc.range ? formatRangeA1(sc.range) : '';
    }
    setSeriesRangeTexts(next);
    setSeriesRangeErrors({});
  }, [seriesSignature, isCustomMode]);

  const resolveSheet = (sheetId?: string): SheetData =>
    (sheetId ? dataSheets.find((s) => s.id === sheetId) : undefined) ?? defaultSheet;

  const handleXRangeTextChange = (next: string) => {
    setXRangeText(next);
    const trimmed = next.trim();
    if (!trimmed) {
      setXRangeError(null);
      onChange((prev) => ({ ...prev, xAxisRange: undefined }));
      return;
    }
    const targetSheet = resolveSheet(draft.xAxisRange?.sourceSheetId);
    const parsed = parseChartRangeString(trimmed, targetSheet.rowCount, targetSheet.colCount);
    if (parsed) {
      setXRangeError(null);
      onChange((prev) => ({
        ...prev,
        xAxisRange: {
          ...(prev.xAxisRange?.sourceSheetId ? { sourceSheetId: prev.xAxisRange.sourceSheetId } : {}),
          range: parsed,
          hasHeader: prev.xAxisRange?.hasHeader ?? true,
        },
      }));
    } else {
      setXRangeError('Use a valid range like A1:A10');
    }
  };

  const handleSeriesRangeTextChange = (cfg: ChartSeriesConfig, next: string) => {
    setSeriesRangeTexts((prev) => ({ ...prev, [cfg.id]: next }));
    const trimmed = next.trim();
    if (!trimmed) {
      setSeriesRangeErrors((prev) => ({ ...prev, [cfg.id]: null }));
      onChange((prev) => ({
        ...prev,
        seriesConfigs: (prev.seriesConfigs ?? []).map((sc) =>
          sc.id === cfg.id ? { ...sc, range: undefined } : sc,
        ),
      }));
      return;
    }
    const targetSheet = resolveSheet(cfg.sourceSheetId);
    const parsed = parseChartRangeString(trimmed, targetSheet.rowCount, targetSheet.colCount);
    if (parsed) {
      setSeriesRangeErrors((prev) => ({ ...prev, [cfg.id]: null }));
      onChange((prev) => ({
        ...prev,
        seriesConfigs: (prev.seriesConfigs ?? []).map((sc) =>
          sc.id === cfg.id ? { ...sc, range: parsed } : sc,
        ),
      }));
    } else {
      setSeriesRangeErrors((prev) => ({ ...prev, [cfg.id]: 'Invalid range (e.g. B1:B10)' }));
    }
  };

  const updateQuickSeriesOverride = (
    index: number,
    patch: Partial<ChartSeriesConfig>,
  ) => {
    onChange((prev) => {
      const count = Math.max(dataset.series.length, index + 1);
      const existing = [...(prev.seriesConfigs ?? [])];
      while (existing.length < count) {
        const idx = existing.length;
        existing.push({
          id: createChartSeriesId(),
          renderType: defaultSeriesRenderType(prev.type, idx),
          yAxis: 'left',
        });
      }
      existing[index] = { ...existing[index], ...patch };
      return { ...prev, seriesConfigs: existing };
    });
  };

  const updateCustomSeries = (seriesId: string, patch: Partial<ChartSeriesConfig>) => {
    onChange((prev) => ({
      ...prev,
      seriesConfigs: (prev.seriesConfigs ?? []).map((sc) =>
        sc.id === seriesId ? { ...sc, ...patch } : sc,
      ),
    }));
  };

  const handleAddSeries = () => {
    onChange((prev) => {
      const list = [...(prev.seriesConfigs ?? [])];
      const nextIdx = list.length;
      const paletteColors = getPaletteColors(prev.palette, undefined, nextIdx + 1);
      const lastRange = list[nextIdx - 1]?.range ?? prev.xAxisRange?.range;
      const fallbackSheetId = list[nextIdx - 1]?.sourceSheetId ?? prev.sourceSheetId;
      let nextRange: NormalizedRange | undefined;
      if (lastRange) {
        const targetSheet = resolveSheet(fallbackSheetId);
        if (lastRange.minCol === lastRange.maxCol && lastRange.maxCol + 1 < targetSheet.colCount) {
          nextRange = {
            minRow: lastRange.minRow,
            maxRow: lastRange.maxRow,
            minCol: lastRange.maxCol + 1,
            maxCol: lastRange.maxCol + 1,
          };
        } else if (lastRange.minRow === lastRange.maxRow && lastRange.maxRow + 1 < targetSheet.rowCount) {
          nextRange = {
            minRow: lastRange.maxRow + 1,
            maxRow: lastRange.maxRow + 1,
            minCol: lastRange.minCol,
            maxCol: lastRange.maxCol,
          };
        }
      }
      list.push({
        id: createChartSeriesId(),
        ...(fallbackSheetId ? { sourceSheetId: fallbackSheetId } : {}),
        ...(nextRange ? { range: nextRange } : {}),
        hasHeader: true,
        renderType: defaultSeriesRenderType(prev.type, nextIdx),
        yAxis: 'left',
        color: paletteColors[nextIdx % paletteColors.length],
      });
      return { ...prev, dataMode: 'series', seriesConfigs: list };
    });
  };

  const handleRemoveSeries = (seriesId: string) => {
    onChange((prev) => ({
      ...prev,
      seriesConfigs: (prev.seriesConfigs ?? []).filter((sc) => sc.id !== seriesId),
    }));
  };

  const renderAxisToggle = (
    currentAxis: ChartAxisSide,
    onSelect: (axis: ChartAxisSide) => void,
  ) => (
    <div
      className="inline-flex rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900/60 p-0.5 shrink-0"
      role="group"
      aria-label="Y-axis side"
    >
      {(['left', 'right'] as const).map((side) => {
        const active = currentAxis === side;
        return (
          <button
            key={side}
            type="button"
            onClick={() => onSelect(side)}
            className={`rounded px-1.5 py-0.5 text-[10px] font-medium whitespace-nowrap cursor-pointer transition-colors ${
              active
                ? 'bg-[#0D6E52] text-white'
                : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
            }`}
            title={side === 'left' ? 'Primary left Y-axis' : 'Secondary right Y-axis'}
          >
            {side === 'left' ? 'Left' : 'Right'}
          </button>
        );
      })}
    </div>
  );

  const renderTypeSelect = (
    currentType: ChartSeriesRenderType,
    onSelect: (next: ChartSeriesRenderType) => void,
  ) => (
    <select
      aria-label="Series visual type"
      value={currentType}
      onChange={(e) => onSelect(e.target.value as ChartSeriesRenderType)}
      className="rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-1.5 py-0.5 text-[11px] font-medium text-slate-700 dark:text-slate-200 outline-none focus:border-[#0D6E52] shrink-0"
    >
      {RENDER_TYPES.map((rt) => (
        <option key={rt.id} value={rt.id}>
          {rt.label}
        </option>
      ))}
    </select>
  );

  const renderColorSwatchStrip = (
    selectedColor: string | undefined,
    onPick: (hex: string) => void,
  ) => (
    <div className="mt-1.5 flex flex-wrap items-center gap-1.5 pt-1.5 border-t border-slate-100 dark:border-slate-700/70">
      {ACCENT_SWATCHES.map((hex) => {
        const active = selectedColor?.toLowerCase() === hex.toLowerCase();
        return (
          <button
            key={hex}
            type="button"
            onClick={() => {
              onPick(hex);
              setOpenSwatchKey(null);
            }}
            aria-label={`Set series color ${hex}`}
            className={`h-5 w-5 rounded-full border-2 cursor-pointer transition-transform ${
              active
                ? 'border-slate-900 dark:border-white scale-110'
                : 'border-white dark:border-slate-800 ring-1 ring-slate-200 dark:ring-slate-600'
            }`}
            style={{ backgroundColor: hex }}
          />
        );
      })}
    </div>
  );

  const customSeriesList = draft.seriesConfigs ?? [];

  return (
    <div className="space-y-3">
      {/* Data Mode Segmented Toggle */}
      <div
        className="grid grid-cols-3 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-100/80 dark:bg-slate-800/70 p-0.5"
        role="tablist"
        aria-label="Chart data input mode"
      >
        <button
          type="button"
          role="tab"
          aria-selected={mode === 'range'}
          onClick={() => onChange((prev) => ({ ...prev, dataMode: 'range' }))}
          className={`rounded-md py-1 text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
            mode === 'range'
              ? 'bg-white dark:bg-slate-900 text-[#0D6E52] dark:text-emerald-400 shadow-xs'
              : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
          }`}
        >
          Quick range
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={mode === 'series'}
          onClick={onSwitchToCustom}
          className={`rounded-md py-1 text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
            mode === 'series'
              ? 'bg-white dark:bg-slate-900 text-[#0D6E52] dark:text-emerald-400 shadow-xs'
              : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
          }`}
        >
          Custom series
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={mode === 'table-aggregate'}
          onClick={() => {
            if (onSwitchToTableAggregate) {
              onSwitchToTableAggregate();
            } else {
              onChange((prev) => ({ ...prev, dataMode: 'table-aggregate' }));
            }
          }}
          className={`rounded-md py-1 text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
            mode === 'table-aggregate'
              ? 'bg-white dark:bg-slate-900 text-[#0D6E52] dark:text-emerald-400 shadow-xs'
              : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
          }`}
        >
          Table
        </button>
      </div>

      {/* QUICK RANGE MODE */}
      {mode === 'range' && (
        <div className="space-y-2.5">
          {quickSourceContent}

          {draft.type !== 'pie' && (
            <button
              type="button"
              onClick={() =>
                onChange((prev) => ({
                  ...prev,
                  switchRowsCols: !prev.switchRowsCols,
                }))
              }
              className={`flex w-full items-center justify-between gap-2 rounded-lg border px-2.5 py-1.5 text-xs font-medium transition-colors cursor-pointer ${
                draft.switchRowsCols
                  ? 'border-[#0D6E52] bg-[#ECFDF5] dark:bg-emerald-950/50 text-[#065F46] dark:text-emerald-300'
                  : 'border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800/60 text-slate-700 dark:text-slate-200 hover:border-slate-300 dark:hover:border-slate-600'
              }`}
            >
              <span className="inline-flex items-center gap-1.5 whitespace-nowrap">
                <ArrowLeftRight className="h-3.5 w-3.5 shrink-0" />
                Switch rows / columns
              </span>
              <span className="text-[10px] font-mono tabular-nums opacity-75 whitespace-nowrap">
                {draft.switchRowsCols ? 'Rows = series' : 'Cols = series'}
              </span>
            </button>
          )}

          {/* Per-series Combo controls inside Quick range mode */}
          {showPerSeriesStyle && dataset.series.length > 0 && (
            <div className="space-y-1.5 rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/40 p-2.5">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                  Combo series
                </span>
                <span className="text-[10px] font-mono tabular-nums text-slate-400">
                  {dataset.series.length} detected
                </span>
              </div>
              <div className="space-y-1.5">
                {dataset.series.map((s, idx) => {
                  const swatchKey = `quick-${idx}`;
                  const swatchOpen = openSwatchKey === swatchKey;
                  return (
                    <div
                      key={`${s.name}-${idx}`}
                      className="rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900/70 px-2 py-1.5"
                    >
                      <div className="flex items-center gap-1.5 min-w-0">
                        <button
                          type="button"
                          onClick={() => setOpenSwatchKey(swatchOpen ? null : swatchKey)}
                          className="h-3.5 w-3.5 rounded-full shrink-0 border border-black/10 cursor-pointer"
                          style={{ backgroundColor: s.color }}
                          title="Change series color"
                          aria-label={`Change color for ${s.name}`}
                        />
                        <span className="min-w-0 flex-1 truncate text-xs font-medium text-slate-800 dark:text-slate-200">
                          {s.name}
                        </span>
                      </div>
                      <div className="mt-1.5 flex items-center justify-between gap-1.5">
                        {renderTypeSelect(s.renderType, (rt) =>
                          updateQuickSeriesOverride(idx, { renderType: rt }),
                        )}
                        {renderAxisToggle(s.yAxis, (axis) =>
                          updateQuickSeriesOverride(idx, { yAxis: axis }),
                        )}
                      </div>
                      {swatchOpen &&
                        renderColorSwatchStrip(s.color, (hex) =>
                          updateQuickSeriesOverride(idx, { color: hex }),
                        )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      )}

      {/* CUSTOM SERIES MODE */}
      {isCustomMode && (
        <div className="space-y-3">
          {/* X-Axis Labels Range */}
          <section className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/40 p-2.5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                X-axis labels
              </span>
              <div className="flex items-center gap-2 shrink-0">
                {onPickField && (
                  <button
                    type="button"
                    onClick={() => {
                      const targetSheet = resolveSheet(draft.xAxisRange?.sourceSheetId);
                      const initialRange =
                        draft.xAxisRange?.range ?? {
                          minRow: draft.range.minRow,
                          maxRow: draft.range.maxRow,
                          minCol: draft.range.minCol,
                          maxCol: draft.range.minCol,
                        };
                      onPickField({ kind: 'x-axis' }, targetSheet.id, initialRange);
                    }}
                    className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0D6E52] dark:text-emerald-400 hover:underline cursor-pointer whitespace-nowrap"
                  >
                    <Crosshair className="h-3 w-3" />
                    Pick
                  </button>
                )}
                {draft.xAxisRange && (
                  <button
                    type="button"
                    onClick={() => {
                      setXRangeText('');
                      setXRangeError(null);
                      onChange((prev) => ({ ...prev, xAxisRange: undefined }));
                    }}
                    className="text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 cursor-pointer"
                    title="Clear X-axis range"
                    aria-label="Clear X-axis range"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            </div>

            {dataSheets.length > 1 && (
              <select
                aria-label="X-axis source sheet"
                value={resolveSheet(draft.xAxisRange?.sourceSheetId).id}
                onChange={(e) => {
                  const nextId = e.target.value;
                  onChange((prev) => ({
                    ...prev,
                    xAxisRange: prev.xAxisRange
                      ? { ...prev.xAxisRange, sourceSheetId: nextId }
                      : {
                          sourceSheetId: nextId,
                          range: {
                            minRow: prev.range.minRow,
                            maxRow: prev.range.maxRow,
                            minCol: prev.range.minCol,
                            maxCol: prev.range.minCol,
                          },
                          hasHeader: true,
                        },
                  }));
                }}
                className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1 text-xs text-slate-800 dark:text-slate-200 outline-none focus:border-[#0D6E52]"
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
                type="text"
                value={xRangeText}
                onChange={(e) => handleXRangeTextChange(e.target.value)}
                placeholder="Optional (e.g. A1:A12)"
                className={`min-w-0 flex-1 rounded-md border bg-white dark:bg-slate-900 px-2 py-1 font-mono text-xs text-slate-900 dark:text-slate-100 outline-none ${
                  xRangeError
                    ? 'border-red-400 focus:border-red-500'
                    : 'border-slate-200 dark:border-slate-700 focus:border-[#0D6E52]'
                }`}
              />
              {onPickField && (
                <button
                  type="button"
                  onClick={() => {
                    const targetSheet = resolveSheet(draft.xAxisRange?.sourceSheetId);
                    const initialRange =
                      draft.xAxisRange?.range ?? {
                        minRow: draft.range.minRow,
                        maxRow: draft.range.maxRow,
                        minCol: draft.range.minCol,
                        maxCol: draft.range.minCol,
                      };
                    onPickField({ kind: 'x-axis' }, targetSheet.id, initialRange);
                  }}
                  className="inline-flex h-[26px] w-[26px] shrink-0 items-center justify-center rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                  title="Pick X-axis range on sheet"
                  aria-label="Pick X-axis range on sheet"
                >
                  <Crosshair className="h-3.5 w-3.5" />
                </button>
              )}
            </div>
            {xRangeError && <p className="text-[10px] text-red-600">{xRangeError}</p>}

            <label className="flex items-center gap-2 text-[11px] text-slate-600 dark:text-slate-300 cursor-pointer">
              <input
                type="checkbox"
                checked={draft.xAxisRange?.hasHeader ?? true}
                onChange={(e) => {
                  const checked = e.target.checked;
                  onChange((prev) =>
                    prev.xAxisRange
                      ? { ...prev, xAxisRange: { ...prev.xAxisRange, hasHeader: checked } }
                      : prev,
                  );
                }}
                disabled={!draft.xAxisRange}
                className="h-3 w-3 rounded border-slate-300 accent-[#0D6E52]"
              />
              <span>First cell is header</span>
            </label>
          </section>

          {/* Y-Axis Series List */}
          <section className="space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 dark:text-slate-400">
                Y-axis series
              </span>
              <button
                type="button"
                onClick={handleAddSeries}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-2 py-1 text-[11px] font-medium text-[#0D6E52] dark:text-emerald-400 hover:border-[#0D6E52] cursor-pointer whitespace-nowrap"
              >
                <Plus className="h-3 w-3" />
                Add series
              </button>
            </div>

            {customSeriesList.length === 0 ? (
              <div className="rounded-lg border border-dashed border-slate-200 dark:border-slate-700 p-3 text-center text-[11px] text-slate-500">
                No series yet. Click &ldquo;Add series&rdquo; to pick Y-axis values.
              </div>
            ) : (
              <div className="space-y-2">
                {customSeriesList.map((cfg, idx) => {
                  const paletteColors = getPaletteColors(
                    draft.palette,
                    undefined,
                    Math.max(1, customSeriesList.length),
                  );
                  const color = cfg.color || paletteColors[idx % paletteColors.length];
                  const swatchKey = `custom-${cfg.id}`;
                  const swatchOpen = openSwatchKey === swatchKey;
                  const targetSheet = resolveSheet(cfg.sourceSheetId);
                  const textVal =
                    seriesRangeTexts[cfg.id] ?? (cfg.range ? formatRangeA1(cfg.range) : '');
                  const err = seriesRangeErrors[cfg.id] ?? null;

                  return (
                    <div
                      key={cfg.id}
                      className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900/60 p-2.5 space-y-2"
                    >
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => setOpenSwatchKey(swatchOpen ? null : swatchKey)}
                          className="h-3.5 w-3.5 rounded-full shrink-0 border border-black/10 cursor-pointer"
                          style={{ backgroundColor: color }}
                          title="Change series color"
                          aria-label={`Change color for series ${idx + 1}`}
                        />
                        <input
                          type="text"
                          value={cfg.name ?? ''}
                          onChange={(e) => updateCustomSeries(cfg.id, { name: e.target.value })}
                          placeholder={dataset.series[idx]?.name || `Series ${idx + 1}`}
                          className="min-w-0 flex-1 rounded border border-transparent hover:border-slate-200 dark:hover:border-slate-700 focus:border-[#0D6E52] bg-transparent px-1 py-0.5 text-xs font-medium text-slate-900 dark:text-slate-100 outline-none"
                        />
                        <button
                          type="button"
                          onClick={() => handleRemoveSeries(cfg.id)}
                          disabled={customSeriesList.length <= 1}
                          className="rounded p-1 text-slate-400 hover:bg-red-50 dark:hover:bg-red-950/40 hover:text-red-600 disabled:opacity-30 cursor-pointer disabled:cursor-not-allowed shrink-0"
                          title="Remove series"
                          aria-label={`Remove series ${idx + 1}`}
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </div>

                      {swatchOpen &&
                        renderColorSwatchStrip(color, (hex) =>
                          updateCustomSeries(cfg.id, { color: hex }),
                        )}

                      {dataSheets.length > 1 && (
                        <select
                          aria-label={`Series ${idx + 1} source sheet`}
                          value={targetSheet.id}
                          onChange={(e) =>
                            updateCustomSeries(cfg.id, { sourceSheetId: e.target.value })
                          }
                          className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800 px-2 py-1 text-[11px] text-slate-800 dark:text-slate-200 outline-none focus:border-[#0D6E52]"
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
                          type="text"
                          value={textVal}
                          onChange={(e) => handleSeriesRangeTextChange(cfg, e.target.value)}
                          placeholder="Values range (e.g. B1:B12)"
                          className={`min-w-0 flex-1 rounded-md border bg-slate-50/70 dark:bg-slate-800 px-2 py-1 font-mono text-xs text-slate-900 dark:text-slate-100 outline-none focus:bg-white dark:focus:bg-slate-900 ${
                            err
                              ? 'border-red-400 focus:border-red-500'
                              : 'border-slate-200 dark:border-slate-700 focus:border-[#0D6E52]'
                          }`}
                        />
                        {onPickField && (
                          <button
                            type="button"
                            onClick={() => {
                              const initialRange =
                                cfg.range ?? draft.xAxisRange?.range ?? draft.range;
                              onPickField({ kind: 'series', seriesId: cfg.id }, targetSheet.id, initialRange);
                            }}
                            className="inline-flex h-[26px] w-[26px] shrink-0 items-center justify-center rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
                            title={`Pick values range for series ${idx + 1}`}
                            aria-label={`Pick values range for series ${idx + 1}`}
                          >
                            <Crosshair className="h-3.5 w-3.5" />
                          </button>
                        )}
                      </div>
                      {err && <p className="text-[10px] text-red-600">{err}</p>}

                      <div className="flex items-center justify-between gap-2 pt-0.5">
                        <label className="flex items-center gap-1.5 text-[11px] text-slate-600 dark:text-slate-300 cursor-pointer whitespace-nowrap">
                          <input
                            type="checkbox"
                            checked={cfg.hasHeader ?? true}
                            onChange={(e) =>
                              updateCustomSeries(cfg.id, { hasHeader: e.target.checked })
                            }
                            className="h-3 w-3 rounded border-slate-300 accent-[#0D6E52]"
                          />
                          <span>First cell is header</span>
                        </label>
                      </div>

                      {showPerSeriesStyle && (
                        <div className="flex items-center justify-between gap-1.5 pt-1 border-t border-slate-100 dark:border-slate-800">
                          {renderTypeSelect(
                            cfg.renderType ?? defaultSeriesRenderType(draft.type, idx),
                            (rt) => updateCustomSeries(cfg.id, { renderType: rt }),
                          )}
                          {renderAxisToggle(cfg.yAxis ?? 'left', (axis) =>
                            updateCustomSeries(cfg.id, { yAxis: axis }),
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        </div>
      )}

      {/* TABLE AGGREGATE / CALCULATED FIELDS MODE */}
      {mode === 'table-aggregate' && (
        <ChartTableAggregateBuilder
          draft={draft}
          workbook={workbook}
          defaultSheet={defaultSheet}
          evalCache={evalCache}
          evaluated={evaluated}
          onChange={onChange}
          onSaveTableMetric={onSaveTableMetric}
        />
      )}

      <div className="space-y-1.5 pt-0.5">
        <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer">
          <input
            type="checkbox"
            checked={Boolean(draft.includeBlankX)}
            onChange={(e) =>
              onChange((prev) => ({
                ...prev,
                includeBlankX: e.target.checked,
              }))
            }
            className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
          />
          <span>Include blank X-axis cells</span>
        </label>
        <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer">
          <input
            type="checkbox"
            checked={Boolean(draft.includeBlankSeries)}
            onChange={(e) =>
              onChange((prev) => ({
                ...prev,
                includeBlankSeries: e.target.checked,
              }))
            }
            className="h-3.5 w-3.5 rounded border-slate-300 accent-[#0D6E52]"
          />
          <span>Include blank series headers</span>
        </label>
      </div>
    </div>
  );
};
