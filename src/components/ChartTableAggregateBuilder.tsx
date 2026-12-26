import { BookmarkPlus, Calculator, Plus, Table2, Trash2, Unlink } from 'lucide-react';
import React, { useMemo, useState } from 'react';
import {
  ACCENT_SWATCHES,
  defaultSeriesRenderType,
  getPaletteColors,
} from '../spreadsheet/chartUtils';
import { formatPivotFieldToken, validatePivotFormula } from '../spreadsheet/pivotFormula';
import {
  PIVOT_AGG_OPTIONS,
  PIVOT_SHOW_AS_OPTIONS,
  createPivotValueId,
  createTableMetricId,
  getDefaultValueLabel,
  getPivotFilterOptions,
  resolvePivotSource,
  resolvePivotValueField,
} from '../spreadsheet/pivotTableUtils';
import { getAllWorkbookTables, getTableColumnFields } from '../spreadsheet/tableUtils';
import { PivotFilterSection } from './PivotFilterSection';
import type {
  ChartAxisSide,
  ChartSeriesRenderType,
  ChartTableAggregateConfig,
  ChartTableValueConfig,
  EvalValue,
  PivotAggFn,
  PivotFilterField,
  PivotRowSort,
  PivotShowAs,
  SheetChart,
  SheetData,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';

const EMPTY_FILTERS: PivotFilterField[] = [];

interface ChartTableAggregateBuilderProps {
  draft: SheetChart;
  workbook?: WorkbookData;
  defaultSheet: SheetData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  evaluated?: Record<string, EvalValue>;
  onChange: (updater: (prev: SheetChart) => SheetChart) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
}

const RENDER_TYPES: Array<{ id: ChartSeriesRenderType; label: string }> = [
  { id: 'column', label: 'Column' },
  { id: 'line', label: 'Line' },
  { id: 'area', label: 'Area' },
];

const SORT_OPTIONS: Array<{ value: PivotRowSort; label: string }> = [
  { value: 'value_desc', label: 'Value high → low' },
  { value: 'value_asc', label: 'Value low → high' },
  { value: 'asc', label: 'X-axis A → Z' },
  { value: 'desc', label: 'X-axis Z → A' },
];

const TOP_N_OPTIONS: Array<{ value: number; label: string }> = [
  { value: 0, label: 'All' },
  { value: 5, label: 'Top 5' },
  { value: 10, label: 'Top 10' },
  { value: 15, label: 'Top 15' },
  { value: 20, label: 'Top 20' },
];

export const ChartTableAggregateBuilder: React.FC<ChartTableAggregateBuilderProps> = ({
  draft,
  workbook,
  defaultSheet,
  evalCache,
  evaluated,
  onChange,
  onSaveTableMetric,
}) => {
  const [openSwatchId, setOpenSwatchId] = useState<string | null>(null);
  const isCombo = draft.type === 'combo';
  const cfg = draft.tableAggregate;

  const allTables = useMemo(
    () => (workbook ? getAllWorkbookTables(workbook).filter((t) => !t.sheet.dashboard) : []),
    [workbook],
  );

  const activeTableEntry = useMemo(() => {
    if (!cfg) return allTables[0] ?? null;
    return allTables.find((t) => t.table.id === cfg.tableId) ?? allTables[0] ?? null;
  }, [allTables, cfg]);

  const tableFields = useMemo(() => {
    if (!activeTableEntry) return [] as string[];
    const sheetEval =
      activeTableEntry.sheet.id === defaultSheet.id && evaluated
        ? evaluated
        : evalCache?.get(activeTableEntry.sheet.id) ?? {};
    return getTableColumnFields(activeTableEntry.table, activeTableEntry.sheet, sheetEval)
      .map((f) => f.name)
      .filter(Boolean);
  }, [activeTableEntry, defaultSheet.id, evaluated, evalCache]);

  const activeFilters = cfg?.filters ?? EMPTY_FILTERS;
  const filterOptions = useMemo(() => {
    if (!workbook || !activeTableEntry || activeFilters.length === 0) {
      return {} as Record<string, string[]>;
    }
    const cache =
      evaluated && evalCache?.get(defaultSheet.id) !== evaluated
        ? (() => {
            const next = new Map(evalCache ?? []);
            next.set(defaultSheet.id, evaluated);
            return next;
          })()
        : evalCache;
    const source = resolvePivotSource(
      {
        kind: 'table',
        sheetId: activeTableEntry.sheet.id,
        tableId: activeTableEntry.table.id,
        tableName: activeTableEntry.table.name,
      },
      workbook,
      cache,
    );
    return getPivotFilterOptions(
      source,
      activeFilters.map((f) => f.field),
    ).filterOptions;
  }, [workbook, activeTableEntry, activeFilters, defaultSheet.id, evaluated, evalCache]);

  const updateAgg = (updater: (prev: ChartTableAggregateConfig) => ChartTableAggregateConfig) => {
    onChange((prev) => {
      if (!prev.tableAggregate) return prev;
      return {
        ...prev,
        dataMode: 'table-aggregate',
        tableAggregate: updater(prev.tableAggregate),
      };
    });
  };

  const handleSelectTable = (tableId: string) => {
    const nextEntry = allTables.find((t) => t.table.id === tableId);
    if (!nextEntry) return;
    const sheetEval =
      nextEntry.sheet.id === defaultSheet.id && evaluated
        ? evaluated
        : evalCache?.get(nextEntry.sheet.id) ?? {};
    const fields = getTableColumnFields(nextEntry.table, nextEntry.sheet, sheetEval)
      .map((f) => f.name)
      .filter(Boolean);
    const xAxisField = fields[0] ?? '';
    const defaultValueField = fields[1] ?? fields[0] ?? '';
    onChange((prev) => ({
      ...prev,
      dataMode: 'table-aggregate',
      tableAggregate: {
        tableSheetId: nextEntry.sheet.id,
        tableId: nextEntry.table.id,
        tableName: nextEntry.table.name,
        xAxisField,
        values: defaultValueField
          ? [
              {
                id: createPivotValueId(),
                kind: 'field',
                field: defaultValueField,
                agg: 'sum',
                renderType: defaultSeriesRenderType(prev.type, 0),
                yAxis: 'left',
              },
            ]
          : [],
        sortRows: prev.tableAggregate?.sortRows ?? 'value_desc',
        ...(prev.tableAggregate?.topN ? { topN: prev.tableAggregate.topN } : {}),
      },
    }));
  };

  const handleAddFieldValue = () => {
    if (tableFields.length === 0) return;
    const usedFields = new Set(
      (cfg?.values ?? []).filter((v) => v.kind !== 'calculated').map((v) => v.field),
    );
    const nextField =
      tableFields.find((f) => f !== cfg?.xAxisField && !usedFields.has(f)) ??
      tableFields.find((f) => f !== cfg?.xAxisField) ??
      tableFields[0];
    updateAgg((prev) => {
      const idx = prev.values.length;
      const colors = getPaletteColors(draft.palette, undefined, idx + 1);
      return {
        ...prev,
        values: [
          ...prev.values,
          {
            id: createPivotValueId(),
            kind: 'field',
            field: nextField,
            agg: 'sum',
            renderType: defaultSeriesRenderType(draft.type, idx),
            yAxis: 'left',
            color: colors[idx % colors.length],
          },
        ],
      };
    });
  };

  const handleAddCalculatedField = () => {
    const sampleA = tableFields[1] ?? tableFields[0] ?? 'Revenue';
    const sampleB = tableFields[2] ?? sampleA;
    const formula =
      sampleA !== sampleB
        ? `${formatPivotFieldToken(sampleA)} - ${formatPivotFieldToken(sampleB)}`
        : `${formatPivotFieldToken(sampleA)} * 1`;
    updateAgg((prev) => {
      const idx = prev.values.length;
      const colors = getPaletteColors(draft.palette, undefined, idx + 1);
      return {
        ...prev,
        values: [
          ...prev.values,
          {
            id: createPivotValueId(),
            kind: 'calculated',
            field: `Calc ${idx + 1}`,
            agg: 'sum',
            label: `Calc ${idx + 1}`,
            formula,
            renderType: isCombo ? 'line' : defaultSeriesRenderType(draft.type, idx),
            yAxis: 'left',
            color: colors[idx % colors.length],
          },
        ],
      };
    });
  };

  const handleAddSavedMetric = (metric: TableMetric) => {
    updateAgg((prev) => {
      const idx = prev.values.length;
      const colors = getPaletteColors(draft.palette, undefined, idx + 1);
      return {
        ...prev,
        values: [
          ...prev.values,
          {
            id: createPivotValueId(),
            metricId: metric.id,
            kind: 'calculated',
            field: metric.name,
            agg: 'sum',
            label: metric.name,
            formula: metric.formula,
            numFormat: metric.numFormat ?? 'auto',
            ...(metric.errorFallback ? { errorFallback: metric.errorFallback } : {}),
            renderType: isCombo ? 'line' : defaultSeriesRenderType(draft.type, idx),
            yAxis: 'left',
            color: colors[idx % colors.length],
          },
        ],
      };
    });
  };

  const handleSaveInlineAsMetric = (val: ChartTableValueConfig) => {
    if (!activeTableEntry || !onSaveTableMetric) return;
    const trimmedName = (val.label ?? '').trim() || `Metric ${valuesList.length}`;
    const trimmedFormula = (val.formula ?? '').trim();
    if (!trimmedFormula) return;
    const validation = formulaValidations.get(val.id);
    if (validation && !validation.ok) return;
    const metricId = createTableMetricId();
    onSaveTableMetric(activeTableEntry.sheet.id, activeTableEntry.table.id, {
      id: metricId,
      name: trimmedName,
      formula: trimmedFormula,
      numFormat: val.numFormat ?? 'auto',
      ...(val.errorFallback ? { errorFallback: val.errorFallback } : {}),
    });
    updateValue(val.id, {
      metricId,
      field: trimmedName,
      label: trimmedName,
      formula: trimmedFormula,
    });
  };

  const updateValue = (id: string, patch: Partial<ChartTableValueConfig>) => {
    updateAgg((prev) => ({
      ...prev,
      values: prev.values.map((v) => (v.id === id ? { ...v, ...patch } : v)),
    }));
  };

  const removeValue = (id: string) => {
    updateAgg((prev) => ({
      ...prev,
      values: prev.values.filter((v) => v.id !== id),
    }));
  };

  const appendFieldToFormula = (val: ChartTableValueConfig, fieldName: string) => {
    const token = formatPivotFieldToken(fieldName);
    const cur = val.formula ?? '';
    const needsSpace = cur.length > 0 && !/[\s(+\-*/^,=<>]$/.test(cur);
    updateValue(val.id, { formula: `${cur}${needsSpace ? ' ' : ''}${token}` });
  };

  if (allTables.length === 0) {
    return (
      <div className="rounded-lg border border-dashed border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/40 px-3 py-5 text-center">
        <Table2 className="mx-auto mb-1.5 h-5 w-5 text-slate-400" />
        <p className="text-xs font-medium text-slate-700 dark:text-slate-200">
          No structured tables yet
        </p>
        <p className="mt-0.5 text-[11px] text-slate-500 dark:text-slate-400">
          Convert a data range into a Table first to group X-axis fields and calculate chart values.
        </p>
      </div>
    );
  }

  const valuesList = cfg?.values ?? [];
  const hasSplit = Boolean(cfg?.seriesField);
  const tableMissing = Boolean(cfg && !allTables.some((t) => t.table.id === cfg.tableId));
  const savedMetrics = tableMissing ? [] : (activeTableEntry?.table.metrics ?? []);

  const paletteColors = useMemo(
    () => getPaletteColors(draft.palette, undefined, Math.max(1, valuesList.length)),
    [draft.palette, valuesList.length],
  );

  const formulaValidations = useMemo(() => {
    const map = new Map<string, ReturnType<typeof validatePivotFormula>>();
    for (const rawVal of valuesList) {
      const val = resolvePivotValueField(rawVal, tableMissing ? null : activeTableEntry?.table);
      if (val.kind === 'calculated') {
        map.set(rawVal.id, validatePivotFormula(val.formula ?? '', tableFields));
      }
    }
    return map;
  }, [valuesList, tableFields, tableMissing, activeTableEntry?.table]);

  return (
    <div className="space-y-3">
      {/* Structured Table Selector */}
      <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/50 p-2.5 space-y-2">
        <div>
          <label
            htmlFor="chart-agg-table"
            className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-300"
          >
            Source table
          </label>
          <select
            id="chart-agg-table"
            value={tableMissing ? cfg!.tableId : (activeTableEntry?.table.id ?? '')}
            onChange={(e) => handleSelectTable(e.target.value)}
            className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1.5 text-xs text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
          >
            {tableMissing && cfg && (
              <option value={cfg.tableId}>
                {cfg.tableName || 'Deleted table'} (missing)
              </option>
            )}
            {allTables.map((entry) => (
              <option key={entry.table.id} value={entry.table.id}>
                {entry.table.name} ({entry.sheet.name})
              </option>
            ))}
          </select>
          {tableMissing && activeTableEntry && (
            <div className="mt-1 flex items-center justify-between gap-2 text-[10px] text-amber-700">
              <span>Original table was removed.</span>
              <button
                type="button"
                onClick={() => handleSelectTable(activeTableEntry.table.id)}
                className="font-semibold underline hover:text-amber-900 cursor-pointer whitespace-nowrap"
              >
                Use {activeTableEntry.table.name}
              </button>
            </div>
          )}
        </div>

        <div className="grid grid-cols-2 gap-2">
          <div>
            <label
              htmlFor="chart-agg-xaxis"
              className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-300"
            >
              X-axis field
            </label>
            <select
              id="chart-agg-xaxis"
              value={cfg?.xAxisField ?? ''}
              onChange={(e) => updateAgg((prev) => ({ ...prev, xAxisField: e.target.value }))}
              className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1 text-xs text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
            >
              {!tableFields.includes(cfg?.xAxisField ?? '') && cfg?.xAxisField && (
                <option value={cfg.xAxisField}>{cfg.xAxisField} (missing)</option>
              )}
              {tableFields.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label
              htmlFor="chart-agg-series"
              className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-300"
            >
              Series split <span className="font-normal text-slate-400">(opt.)</span>
            </label>
            <select
              id="chart-agg-series"
              value={cfg?.seriesField ?? ''}
              onChange={(e) =>
                updateAgg((prev) => ({
                  ...prev,
                  seriesField: e.target.value || undefined,
                }))
              }
              className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1 text-xs text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
            >
              <option value="">None</option>
              {cfg?.seriesField && !tableFields.includes(cfg.seriesField) && (
                <option value={cfg.seriesField}>{cfg.seriesField} (missing)</option>
              )}
              {tableFields.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-2">
          <div>
            <label
              htmlFor="chart-agg-sort"
              className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-300"
            >
              Sort X-axis
            </label>
            <select
              id="chart-agg-sort"
              value={cfg?.sortRows ?? 'value_desc'}
              onChange={(e) =>
                updateAgg((prev) => ({ ...prev, sortRows: e.target.value as PivotRowSort }))
              }
              className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1 text-[11px] text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
            >
              {SORT_OPTIONS.map((o) => (
                <option key={o.value} value={o.value}>
                  {o.label}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label
              htmlFor="chart-agg-topn"
              className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-300"
            >
              Show categories
            </label>
            <select
              id="chart-agg-topn"
              value={cfg?.topN ?? 0}
              onChange={(e) =>
                updateAgg((prev) => ({
                  ...prev,
                  topN: Number(e.target.value) || undefined,
                }))
              }
              className="w-full rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 px-2 py-1 text-[11px] text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
            >
              {TOP_N_OPTIONS.map((o) => (
                <option key={o.value} value={o.value}>
                  {o.label}
                </option>
              ))}
            </select>
          </div>
        </div>
      </div>

      {/* Calculated Values Section */}
      <section className="space-y-2">
        <div className="flex items-center justify-between gap-2">
          <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
            Values ({valuesList.length})
          </span>
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={handleAddFieldValue}
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-2 py-0.5 text-[11px] font-medium text-slate-700 dark:text-slate-200 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer whitespace-nowrap"
            >
              <Plus className="h-3 w-3" />
              Field
            </button>
            <button
              type="button"
              onClick={handleAddCalculatedField}
              className="inline-flex items-center gap-1 rounded-md border border-[#0D6E52]/35 bg-[#ECFDF5] dark:bg-emerald-950/40 px-2 py-0.5 text-[11px] font-medium text-[#065F46] dark:text-emerald-300 hover:bg-[#D1FAE5] cursor-pointer whitespace-nowrap"
            >
              <Calculator className="h-3 w-3" />
              Formula
            </button>
          </div>
        </div>

        {savedMetrics.length > 0 && (
          <div className="rounded-md border border-[#0D6E52]/20 bg-[#ECFDF5]/60 p-2 space-y-1">
            <span className="block text-[10px] font-semibold uppercase tracking-wide text-[#065F46]">
              Saved metrics · {activeTableEntry?.table.name}
            </span>
            <div className="flex flex-wrap gap-1">
              {savedMetrics.map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => handleAddSavedMetric(m)}
                  className="inline-flex items-center gap-1 rounded border border-[#0D6E52]/30 bg-white px-1.5 py-0.5 text-[10px] font-medium text-[#065F46] hover:bg-[#D1FAE5] cursor-pointer"
                  title={`Add metric: ${m.formula}`}
                >
                  <Plus className="h-2.5 w-2.5" />
                  {m.name}
                </button>
              ))}
            </div>
          </div>
        )}

        {valuesList.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-200 dark:border-slate-700 px-3 py-4 text-center text-[11px] text-slate-500">
            Add a field or calculated formula to plot chart values.
          </div>
        ) : (
          <div className="space-y-2">
            {valuesList.map((rawVal, idx) => {
              const resolvedVal = resolvePivotValueField(
                rawVal,
                tableMissing ? null : activeTableEntry?.table,
              );
              const val: ChartTableValueConfig = {
                ...rawVal,
                kind: resolvedVal.kind,
                field: resolvedVal.field,
                label: resolvedVal.label,
                formula: resolvedVal.formula,
                numFormat: resolvedVal.numFormat,
                errorFallback: resolvedVal.errorFallback,
              };
              const isCalc = val.kind === 'calculated';
              const isLinkedMetric = Boolean(
                val.metricId && savedMetrics.some((m) => m.id === val.metricId),
              );
              const color = val.color || paletteColors[idx % paletteColors.length];
              const swatchOpen = openSwatchId === val.id;
              const formulaValidation = isCalc ? (formulaValidations.get(val.id) ?? null) : null;

              return (
                <div
                  key={val.id}
                  className="rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900/60 p-2.5 space-y-2"
                >
                  <div className="flex items-center gap-1.5">
                    {!hasSplit && (
                      <button
                        type="button"
                        onClick={() => setOpenSwatchId(swatchOpen ? null : val.id)}
                        className="h-3.5 w-3.5 rounded-full shrink-0 border border-black/10 cursor-pointer"
                        style={{ backgroundColor: color }}
                        title="Change series color"
                        aria-label={`Change color for value ${idx + 1}`}
                      />
                    )}
                    {isCalc && (
                      <Calculator className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                    )}
                    {isLinkedMetric ? (
                      <div className="min-w-0 flex-1 flex items-center gap-1.5 px-1 py-0.5">
                        <span className="truncate text-xs font-semibold text-slate-900 dark:text-slate-100">
                          {val.label || val.field}
                        </span>
                        <span className="shrink-0 text-[9px] font-semibold uppercase tracking-wide text-[#065F46]">
                          metric
                        </span>
                      </div>
                    ) : (
                      <input
                        type="text"
                        value={val.label ?? ''}
                        onChange={(e) => updateValue(val.id, { label: e.target.value })}
                        placeholder={getDefaultValueLabel(val)}
                        className="min-w-0 flex-1 rounded border border-transparent hover:border-slate-200 dark:hover:border-slate-700 focus:border-[#0D6E52] bg-transparent px-1 py-0.5 text-xs font-medium text-slate-900 dark:text-slate-100 outline-none"
                      />
                    )}
                    {isLinkedMetric && (
                      <button
                        type="button"
                        onClick={() =>
                          updateValue(val.id, {
                            metricId: undefined,
                            label: val.label,
                            formula: val.formula,
                            numFormat: val.numFormat,
                            errorFallback: val.errorFallback,
                          })
                        }
                        className="rounded p-1 text-slate-400 hover:bg-amber-50 hover:text-amber-700 cursor-pointer shrink-0"
                        title="Detach from saved metric to edit inline"
                        aria-label={`Detach metric ${val.label || val.field}`}
                      >
                        <Unlink className="h-3 w-3" />
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => removeValue(val.id)}
                      disabled={valuesList.length <= 1}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 dark:hover:bg-red-950/40 hover:text-red-600 disabled:opacity-30 cursor-pointer disabled:cursor-not-allowed shrink-0"
                      title="Remove value"
                      aria-label={`Remove value ${idx + 1}`}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>

                  {!hasSplit && swatchOpen && (
                    <div className="flex flex-wrap items-center gap-1.5 pt-1.5 border-t border-slate-100 dark:border-slate-700/70">
                      {ACCENT_SWATCHES.map((hex) => {
                        const active = color.toLowerCase() === hex.toLowerCase();
                        return (
                          <button
                            key={hex}
                            type="button"
                            onClick={() => {
                              updateValue(val.id, { color: hex });
                              setOpenSwatchId(null);
                            }}
                            aria-label={`Set color ${hex}`}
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
                  )}

                  {isCalc ? (
                    isLinkedMetric ? (
                      <div className="space-y-1">
                        <div
                          className="rounded-md border border-slate-200/80 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800/60 px-2 py-1 font-mono text-[10px] text-slate-600 dark:text-slate-300 truncate"
                          title={val.formula ?? ''}
                        >
                          {val.formula}
                        </div>
                        {formulaValidation && !formulaValidation.ok && (
                          <p className="text-[10px] text-rose-600">{formulaValidation.error}</p>
                        )}
                      </div>
                    ) : (
                      <div className="space-y-1.5">
                        <input
                          type="text"
                          value={val.formula ?? ''}
                          onChange={(e) => updateValue(val.id, { formula: e.target.value })}
                          placeholder="e.g. ([Revenue] - [Cost]) / [Revenue]"
                          className={`w-full rounded-md border bg-slate-50/70 dark:bg-slate-800 px-2 py-1.5 font-mono text-[11px] text-slate-900 dark:text-slate-100 outline-none focus:bg-white dark:focus:bg-slate-900 ${
                            formulaValidation && !formulaValidation.ok
                              ? 'border-rose-400 focus:border-rose-500'
                              : 'border-slate-200 dark:border-slate-700 focus:border-[#0D6E52]'
                          }`}
                        />
                        {formulaValidation && !formulaValidation.ok && (
                          <p className="text-[10px] text-rose-600">{formulaValidation.error}</p>
                        )}
                        {tableFields.length > 0 && (
                          <div className="flex max-h-24 flex-wrap items-center gap-1 overflow-y-auto pr-0.5">
                            {tableFields.map((f) => (
                              <button
                                key={f}
                                type="button"
                                onClick={() => appendFieldToFormula(val, f)}
                                className="rounded border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800 px-1.5 py-0.5 font-mono text-[10px] text-slate-600 dark:text-slate-300 hover:border-[#0D6E52] hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                                title={`Insert ${formatPivotFieldToken(f)}`}
                              >
                                {f}
                              </button>
                            ))}
                          </div>
                        )}
                        {onSaveTableMetric && !tableMissing && activeTableEntry && (
                          <button
                            type="button"
                            disabled={
                              !(val.formula ?? '').trim() ||
                              Boolean(formulaValidation && !formulaValidation.ok)
                            }
                            onClick={() => handleSaveInlineAsMetric(val)}
                            className="inline-flex items-center gap-1 text-[10px] font-medium text-[#0D6E52] hover:underline disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
                          >
                            <BookmarkPlus className="h-3 w-3" />
                            Save as table metric on {activeTableEntry.table.name}
                          </button>
                        )}
                      </div>
                    )
                  ) : (
                    <div className="grid grid-cols-2 gap-1.5">
                      <select
                        aria-label={`Value ${idx + 1} field`}
                        value={val.field}
                        onChange={(e) => updateValue(val.id, { field: e.target.value })}
                        className="rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800 px-1.5 py-1 text-[11px] text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
                      >
                        {!tableFields.includes(val.field) && val.field && (
                          <option value={val.field}>{val.field} (missing)</option>
                        )}
                        {tableFields.map((f) => (
                          <option key={f} value={f}>
                            {f}
                          </option>
                        ))}
                      </select>
                      <select
                        aria-label={`Value ${idx + 1} aggregation`}
                        value={val.agg}
                        onChange={(e) =>
                          updateValue(val.id, { agg: e.target.value as PivotAggFn })
                        }
                        className="rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50/70 dark:bg-slate-800 px-1.5 py-1 text-[11px] text-slate-900 dark:text-slate-100 outline-none focus:border-[#0D6E52]"
                      >
                        {PIVOT_AGG_OPTIONS.map((o) => (
                          <option key={o.value} value={o.value}>
                            {o.label}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}

                  <div className="flex items-center justify-between gap-1.5 pt-1 border-t border-slate-100 dark:border-slate-800">
                    <select
                      aria-label={`Value ${idx + 1} display mode`}
                      value={val.showAs ?? 'value'}
                      onChange={(e) =>
                        updateValue(val.id, { showAs: e.target.value as PivotShowAs })
                      }
                      className="min-w-0 flex-1 rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-1.5 py-0.5 text-[10px] text-slate-700 dark:text-slate-200 outline-none focus:border-[#0D6E52]"
                    >
                      {PIVOT_SHOW_AS_OPTIONS.map((o) => (
                        <option key={o.value} value={o.value}>
                          {o.label}
                        </option>
                      ))}
                    </select>

                    {isCombo && (
                      <>
                        <select
                          aria-label={`Value ${idx + 1} visual type`}
                          value={val.renderType ?? defaultSeriesRenderType(draft.type, idx)}
                          onChange={(e) =>
                            updateValue(val.id, {
                              renderType: e.target.value as ChartSeriesRenderType,
                            })
                          }
                          className="rounded-md border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 px-1.5 py-0.5 text-[10px] font-medium text-slate-700 dark:text-slate-200 outline-none focus:border-[#0D6E52] shrink-0"
                        >
                          {RENDER_TYPES.map((rt) => (
                            <option key={rt.id} value={rt.id}>
                              {rt.label}
                            </option>
                          ))}
                        </select>
                        <div
                          className="inline-flex rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-900/60 p-0.5 shrink-0"
                          role="group"
                          aria-label="Y-axis side"
                        >
                          {(['left', 'right'] as const).map((side) => {
                            const active = (val.yAxis ?? 'left') === side;
                            return (
                              <button
                                key={side}
                                type="button"
                                onClick={() => updateValue(val.id, { yAxis: side as ChartAxisSide })}
                                className={`rounded px-1.5 py-0.5 text-[10px] font-medium cursor-pointer transition-colors ${
                                  active
                                    ? 'bg-[#0D6E52] text-white'
                                    : 'text-slate-600 dark:text-slate-400 hover:text-slate-900'
                                }`}
                              >
                                {side === 'left' ? 'L' : 'R'}
                              </button>
                            );
                          })}
                        </div>
                      </>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </section>

      {/* Filters Section */}
      {!tableMissing && activeTableEntry && (
        <PivotFilterSection
          fields={tableFields}
          filters={activeFilters}
          filterOptions={filterOptions}
          emptyText="Filter table rows before aggregating chart values."
          onChange={(next) =>
            updateAgg((prev) => ({
              ...prev,
              filters: next.length > 0 ? next : undefined,
            }))
          }
        />
      )}
    </div>
  );
};
