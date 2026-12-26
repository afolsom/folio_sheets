import {
  AlignCenter,
  AlignLeft,
  BookmarkPlus,
  Calculator,
  Check,
  Crosshair,
  Gauge,
  Table2,
  Unlink,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  KPI_ACCENT_LIST,
  KPI_FORMATS,
  KPI_FUNCTIONS,
  computeKpiMetric,
  createDefaultKpi,
  createDefaultKpiMetric,
  createPivotValueFromLegacyKpi,
  mapKpiFormatToNumberFormat,
  mapNumberFormatToKpiFormat,
} from '../spreadsheet/kpiUtils';
import { formatPivotFieldToken } from '../spreadsheet/pivotFormula';
import {
  PIVOT_AGG_OPTIONS,
  createPivotValueId,
  createTableMetricId,
  createValueFieldFromMetric,
  getPivotFilterOptions,
  previewCalculatedPivotFormula,
  resolvePivotSource,
  resolvePivotValueField,
} from '../spreadsheet/pivotTableUtils';
import type { DashKpiDraftSnapshot } from '../spreadsheet/rangePicker';
import {
  formatRangeA1,
  getAllWorkbookTables,
  getTableColumnFields,
  parseA1RangeInput,
  type ResolvedTableLocation,
} from '../spreadsheet/tableUtils';
import type {
  DashboardKpi,
  DashboardKpiAlign,
  DashboardKpiFunction,
  DashboardKpiMetricConfig,
  DashboardKpiNumberFormat,
  EvalValue,
  NormalizedRange,
  PivotAggFn,
  PivotFilterField,
  PivotValueField,
  SheetData,
  TableMetric,
  WorkbookData,
} from '../spreadsheet/types';
import { DashboardKpiCard } from './DashboardKpiCard';
import { PivotFilterSection } from './PivotFilterSection';

const EMPTY_FILTERS: PivotFilterField[] = [];

interface DashboardKpiModalProps {
  open: boolean;
  mode: 'create' | 'edit';
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
  initialKpi?: DashboardKpi | null;
  restoredDraft?: DashKpiDraftSnapshot | null;
  onStartRangePick?: (
    initialSheetId: string,
    initialRange: NormalizedRange,
    field: 'metric' | 'submetric',
    snapshot: Omit<DashKpiDraftSnapshot, 'mode' | 'slotIndex' | 'widgetId'>,
  ) => void;
  onSave: (kpi: DashboardKpi) => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
  onClose: () => void;
}

interface MetricEditorSectionProps {
  heading: string;
  config: DashboardKpiMetricConfig;
  rangeText: string;
  rangeError: string | null;
  workbook: WorkbookData;
  dataSheets: SheetData[];
  allTables: ResolvedTableLocation[];
  evalCache: Map<string, Record<string, EvalValue>>;
  onChangeConfig: (next: DashboardKpiMetricConfig) => void;
  onChangeRangeText: (nextText: string) => void;
  onPickRange?: () => void;
  onSaveTableMetric?: (sheetId: string, tableId: string, metric: TableMetric) => void;
}

const MetricEditorSection: React.FC<MetricEditorSectionProps> = ({
  heading,
  config,
  rangeText,
  rangeError,
  workbook,
  dataSheets,
  allTables,
  evalCache,
  onChangeConfig,
  onChangeRangeText,
  onPickRange,
  onSaveTableMetric,
}) => {
  const formulaRef = useRef<HTMLTextAreaElement>(null);

  const activeTableEntry = useMemo(
    () =>
      config.sourceKind === 'table'
        ? allTables.find((t) => t.table.id === config.sourceTableId) ?? null
        : null,
    [config.sourceKind, config.sourceTableId, allTables],
  );
  const tableMissing = Boolean(
    config.sourceKind === 'table' && config.sourceTableId && !activeTableEntry,
  );

  const tableColumns = useMemo(() => {
    if (!activeTableEntry) return [];
    return getTableColumnFields(
      activeTableEntry.table,
      activeTableEntry.sheet,
      evalCache.get(activeTableEntry.sheet.id),
    );
  }, [activeTableEntry, evalCache]);

  const savedMetrics = activeTableEntry?.table.metrics ?? [];

  const effectiveTableValue = useMemo<PivotValueField>(() => {
    if (config.tableValue) {
      return resolvePivotValueField(
        config.tableValue,
        tableMissing ? null : activeTableEntry?.table,
      );
    }
    return createPivotValueFromLegacyKpi(
      config,
      activeTableEntry?.table ?? null,
      activeTableEntry?.sheet ?? null,
      activeTableEntry ? evalCache.get(activeTableEntry.sheet.id) : undefined,
    );
  }, [config, activeTableEntry, tableMissing, evalCache]);

  const isCalcMode = effectiveTableValue.kind === 'calculated';
  const isLinkedMetric = Boolean(
    isCalcMode &&
      effectiveTableValue.metricId &&
      savedMetrics.some((m) => m.id === effectiveTableValue.metricId),
  );

  const activeFilters = config.filters ?? EMPTY_FILTERS;
  const hasFilters = activeFilters.length > 0;

  const resolvedSource = useMemo(() => {
    if (!activeTableEntry || config.sourceKind !== 'table' || (!isCalcMode && !hasFilters)) {
      return null;
    }
    return resolvePivotSource(
      {
        kind: 'table',
        sheetId: activeTableEntry.sheet.id,
        tableId: activeTableEntry.table.id,
        tableName: activeTableEntry.table.name,
      },
      workbook,
      evalCache,
    );
  }, [activeTableEntry, config.sourceKind, isCalcMode, hasFilters, workbook, evalCache]);

  const filterOptions = useMemo(() => {
    if (!resolvedSource || !hasFilters) return {} as Record<string, string[]>;
    return getPivotFilterOptions(
      resolvedSource,
      activeFilters.map((f) => f.field),
    ).filterOptions;
  }, [resolvedSource, hasFilters, activeFilters]);

  const formulaPreview = useMemo(() => {
    if (config.sourceKind !== 'table' || !isCalcMode || !resolvedSource) return null;
    const rawFormula = effectiveTableValue.formula?.trim() ?? '';
    if (!rawFormula) return null;
    return previewCalculatedPivotFormula(
      rawFormula,
      resolvedSource,
      activeFilters,
      effectiveTableValue.numFormat ?? mapKpiFormatToNumberFormat(config.format),
      effectiveTableValue.errorFallback ?? '',
    );
  }, [
    config.sourceKind,
    config.format,
    isCalcMode,
    resolvedSource,
    activeFilters,
    effectiveTableValue.formula,
    effectiveTableValue.numFormat,
    effectiveTableValue.errorFallback,
  ]);

  const updateTableValue = (patch: Partial<PivotValueField>) => {
    onChangeConfig({
      ...config,
      tableValue: {
        ...effectiveTableValue,
        ...patch,
      },
    });
  };

  const switchSourceKind = (nextKind: 'table' | 'range') => {
    if (nextKind === 'table' && allTables.length > 0) {
      const target = activeTableEntry ?? allTables[0];
      const nextTv =
        config.tableValue ??
        createPivotValueFromLegacyKpi(
          config,
          target.table,
          target.sheet,
          evalCache.get(target.sheet.id),
        );
      onChangeConfig({
        ...config,
        sourceKind: 'table',
        sourceSheetId: target.sheet.id,
        sourceTableId: target.table.id,
        tableValue: nextTv,
        range: { ...target.table.range },
      });
      onChangeRangeText(formatRangeA1(target.table.range));
    } else {
      onChangeConfig({
        ...config,
        sourceKind: 'range',
        sourceTableId: undefined,
        tableColumnIndex: undefined,
        tableValue: undefined,
        filters: undefined,
      });
    }
  };

  const handleSelectTable = (nextTableId: string) => {
    const hit = allTables.find((t) => t.table.id === nextTableId);
    if (!hit) return;
    const hitFields = getTableColumnFields(
      hit.table,
      hit.sheet,
      evalCache.get(hit.sheet.id),
    );
    const nextTv: PivotValueField =
      config.tableValue?.kind === 'calculated' && !config.tableValue.metricId
        ? config.tableValue
        : {
            id: config.tableValue?.id ?? createPivotValueId(),
            kind: 'field',
            field: hitFields[0]?.name ?? '',
            agg: config.tableValue?.agg ?? 'sum',
            showAs: 'value',
            numFormat: mapKpiFormatToNumberFormat(config.format),
          };
    onChangeConfig({
      ...config,
      sourceKind: 'table',
      sourceSheetId: hit.sheet.id,
      sourceTableId: hit.table.id,
      tableColumnIndex: undefined,
      tableValue: nextTv,
      filters: undefined,
      range: { ...hit.table.range },
    });
    onChangeRangeText(formatRangeA1(hit.table.range));
  };

  const handleSwitchTableValueMode = (mode: 'field' | 'calculated') => {
    if (mode === 'field') {
      const defaultField =
        tableColumns.find((c) => c.name === effectiveTableValue.field)?.name ??
        tableColumns[0]?.name ??
        '';
      onChangeConfig({
        ...config,
        tableValue: {
          id: effectiveTableValue.id,
          kind: 'field',
          field: defaultField,
          agg: effectiveTableValue.agg ?? 'sum',
          showAs: 'value',
          numFormat: mapKpiFormatToNumberFormat(config.format),
        },
      });
    } else {
      onChangeConfig({
        ...config,
        tableValue: {
          id: effectiveTableValue.id,
          kind: 'calculated',
          field: effectiveTableValue.label || '',
          label: effectiveTableValue.label || '',
          agg: 'sum',
          showAs: 'value',
          formula: effectiveTableValue.formula ?? '',
          numFormat: mapKpiFormatToNumberFormat(config.format),
          errorFallback: effectiveTableValue.errorFallback ?? '',
        },
      });
    }
  };

  const handleApplySavedMetric = (metric: TableMetric) => {
    const vf = createValueFieldFromMetric(metric);
    onChangeConfig({
      ...config,
      format:
        metric.numFormat && metric.numFormat !== 'auto'
          ? mapNumberFormatToKpiFormat(metric.numFormat)
          : config.format,
      tableValue: vf,
    });
  };

  const handleInsertFormulaToken = (token: string) => {
    const current = effectiveTableValue.formula ?? '';
    const el = formulaRef.current;
    const start = el ? (el.selectionStart ?? current.length) : current.length;
    const end = el ? (el.selectionEnd ?? current.length) : current.length;
    const next = current.slice(0, start) + token + current.slice(end);
    updateTableValue({ formula: next });
    const caret = start + token.length;
    window.requestAnimationFrame(() => {
      if (formulaRef.current) {
        formulaRef.current.focus();
        formulaRef.current.setSelectionRange(caret, caret);
      }
    });
  };

  const handleSaveInlineAsMetric = () => {
    if (!onSaveTableMetric || !activeTableEntry) return;
    const metricName = (effectiveTableValue.label || effectiveTableValue.field || '').trim();
    const metricFormula = (effectiveTableValue.formula ?? '').trim();
    if (!metricName || !metricFormula) return;
    if (formulaPreview && !formulaPreview.valid) return;
    const newId = createTableMetricId();
    const numFormat = mapKpiFormatToNumberFormat(config.format);
    const errorFallback = effectiveTableValue.errorFallback?.trim() || undefined;
    const metric: TableMetric = {
      id: newId,
      name: metricName,
      formula: metricFormula,
      numFormat,
      ...(errorFallback ? { errorFallback } : {}),
    };
    onSaveTableMetric(activeTableEntry.sheet.id, activeTableEntry.table.id, metric);
    onChangeConfig({
      ...config,
      tableValue: {
        ...effectiveTableValue,
        metricId: newId,
        kind: 'calculated',
        field: metricName,
        label: metricName,
        formula: metricFormula,
        numFormat,
        errorFallback: errorFallback ?? '',
      },
    });
  };

  const canSaveAsMetric = Boolean(
    onSaveTableMetric &&
      activeTableEntry &&
      isCalcMode &&
      !isLinkedMetric &&
      (effectiveTableValue.label || effectiveTableValue.field || '').trim() &&
      (effectiveTableValue.formula ?? '').trim() &&
      (!formulaPreview || formulaPreview.valid),
  );

  return (
    <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5">
      <div className="flex items-center justify-between gap-2">
        <span className="text-[11px] font-bold uppercase tracking-wider text-slate-600">
          {heading}
        </span>
      </div>

      {/* Label */}
      <div className="space-y-1">
        <label className="block text-[10px] font-semibold text-slate-500">
          Label <span className="font-normal text-slate-400">(optional)</span>
        </label>
        <input
          type="text"
          value={config.label ?? ''}
          onChange={(e) => onChangeConfig({ ...config, label: e.target.value })}
          placeholder={heading === 'Primary metric' ? 'e.g. Total Revenue' : 'e.g. Avg Order'}
          className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
        />
      </div>

      {/* Source toggle */}
      <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-0.5">
        <button
          type="button"
          onClick={() => switchSourceKind('range')}
          className={`flex items-center justify-center gap-1 rounded-md py-1 text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
            config.sourceKind === 'range'
              ? 'bg-white text-[#065F46] shadow-xs'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          Cell range
        </button>
        <button
          type="button"
          onClick={() => switchSourceKind('table')}
          disabled={allTables.length === 0}
          className={`flex items-center justify-center gap-1 rounded-md py-1 text-[11px] font-semibold cursor-pointer whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed ${
            config.sourceKind === 'table'
              ? 'bg-white text-[#065F46] shadow-xs'
              : 'text-slate-600 hover:text-slate-900'
          }`}
        >
          <Table2 className="h-3 w-3 shrink-0" />
          Table
        </button>
      </div>

      {config.sourceKind === 'table' && (allTables.length > 0 || tableMissing) ? (
        <div className="space-y-2">
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Structured table
            </label>
            <select
              value={config.sourceTableId ?? allTables[0]?.table.id ?? ''}
              onChange={(e) => handleSelectTable(e.target.value)}
              className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            >
              {tableMissing && (
                <option value={config.sourceTableId}>Deleted table (missing)</option>
              )}
              {allTables.map((t) => (
                <option key={t.table.id} value={t.table.id}>
                  {t.table.name} ({t.sheet.name})
                </option>
              ))}
            </select>
          </div>

          {tableMissing && allTables.length > 0 && (
            <button
              type="button"
              onClick={() => handleSelectTable(allTables[0].table.id)}
              className="w-full rounded-md border border-amber-300 bg-amber-50 px-2 py-1 text-[10px] font-semibold text-amber-800 hover:bg-amber-100 cursor-pointer"
            >
              Switch to {allTables[0].table.name}
            </button>
          )}

          {savedMetrics.length > 0 && (
            <div className="rounded-md border border-[#0D6E52]/20 bg-[#ECFDF5]/60 p-2 space-y-1">
              <span className="block text-[10px] font-semibold uppercase tracking-wide text-[#065F46]">
                Saved metrics
              </span>
              <div className="flex flex-wrap gap-1">
                {savedMetrics.map((m) => {
                  const active = isLinkedMetric && effectiveTableValue.metricId === m.id;
                  return (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => handleApplySavedMetric(m)}
                      className={`inline-flex items-center gap-1 rounded border px-1.5 py-0.5 text-[10px] font-medium cursor-pointer ${
                        active
                          ? 'border-[#0D6E52] bg-[#0D6E52] text-white'
                          : 'border-[#0D6E52]/30 bg-white text-[#065F46] hover:bg-[#D1FAE5]'
                      }`}
                      title={m.formula}
                    >
                      <Calculator className="h-2.5 w-2.5 shrink-0" />
                      {m.name}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Field vs Calculated Formula toggle */}
          <div className="grid grid-cols-2 gap-1 rounded-lg bg-slate-100 p-0.5">
            <button
              type="button"
              onClick={() => handleSwitchTableValueMode('field')}
              className={`rounded-md py-1 text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                !isCalcMode
                  ? 'bg-white text-[#065F46] shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Field aggregate
            </button>
            <button
              type="button"
              onClick={() => handleSwitchTableValueMode('calculated')}
              className={`inline-flex items-center justify-center gap-1 rounded-md py-1 text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                isCalcMode
                  ? 'bg-white text-[#065F46] shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Calculator className="h-3 w-3 shrink-0" />
              Formula
            </button>
          </div>

          {!isCalcMode ? (
            <div className="grid grid-cols-2 gap-2">
              <div className="space-y-1">
                <label className="block text-[10px] font-semibold text-slate-500">
                  Field
                </label>
                <select
                  value={effectiveTableValue.field}
                  onChange={(e) => updateTableValue({ field: e.target.value })}
                  className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                >
                  {effectiveTableValue.field &&
                    !tableColumns.some((c) => c.name === effectiveTableValue.field) && (
                      <option value={effectiveTableValue.field}>
                        {effectiveTableValue.field} (missing)
                      </option>
                    )}
                  {tableColumns.map((col) => (
                    <option key={col.index} value={col.name}>
                      {col.name}
                    </option>
                  ))}
                </select>
              </div>
              <div className="space-y-1">
                <label className="block text-[10px] font-semibold text-slate-500">
                  Aggregate
                </label>
                <select
                  value={effectiveTableValue.agg}
                  onChange={(e) => updateTableValue({ agg: e.target.value as PivotAggFn })}
                  className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                >
                  {PIVOT_AGG_OPTIONS.map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </div>
            </div>
          ) : isLinkedMetric ? (
            <div className="rounded-lg border border-[#0D6E52]/25 bg-[#ECFDF5]/40 p-2 space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <div className="min-w-0 flex items-center gap-1.5">
                  <Calculator className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                  <span className="truncate text-xs font-semibold text-slate-900">
                    {effectiveTableValue.label || effectiveTableValue.field}
                  </span>
                  <span className="shrink-0 text-[9px] font-semibold uppercase tracking-wide text-[#065F46]">
                    metric
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    onChangeConfig({
                      ...config,
                      tableValue: {
                        ...effectiveTableValue,
                        metricId: undefined,
                      },
                    })
                  }
                  className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-medium text-slate-600 hover:bg-amber-50 hover:text-amber-700 cursor-pointer shrink-0"
                  title="Detach from saved metric to edit inline"
                >
                  <Unlink className="h-3 w-3" />
                  Unlink
                </button>
              </div>
              <p
                className="truncate font-mono text-[11px] text-slate-600"
                title={effectiveTableValue.formula}
              >
                {effectiveTableValue.formula}
              </p>
            </div>
          ) : (
            <div className="space-y-2 rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
              <div className="space-y-1">
                <label className="block text-[10px] font-semibold text-slate-500">
                  Metric name
                </label>
                <input
                  type="text"
                  value={effectiveTableValue.label ?? ''}
                  onChange={(e) =>
                    updateTableValue({ label: e.target.value, field: e.target.value })
                  }
                  placeholder="e.g. Gross Margin"
                  className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>

              {tableColumns.length > 0 && (
                <div className="space-y-1">
                  <span className="block text-[10px] font-semibold text-slate-500">
                    Insert field
                  </span>
                  <div className="flex flex-wrap gap-1 max-h-20 overflow-y-auto">
                    {tableColumns.map((col) => (
                      <button
                        key={col.index}
                        type="button"
                        onClick={() => handleInsertFormulaToken(formatPivotFieldToken(col.name))}
                        className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10px] text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                      >
                        {col.name}
                      </button>
                    ))}
                  </div>
                </div>
              )}

              <div className="space-y-1">
                <label className="block text-[10px] font-semibold text-slate-500">
                  Formula
                </label>
                <textarea
                  ref={formulaRef}
                  rows={2}
                  value={effectiveTableValue.formula ?? ''}
                  onChange={(e) => updateTableValue({ formula: e.target.value })}
                  placeholder="(SUM([Revenue]) - SUM([Cost])) / SUM([Revenue])"
                  className="w-full rounded-md border border-slate-300 bg-white px-2 py-1.5 font-mono text-[11px] text-slate-900 focus:border-[#0D6E52] focus:outline-none resize-y"
                />
                {formulaPreview && (
                  <p
                    className={`text-[10px] ${
                      formulaPreview.valid ? 'text-[#065F46]' : 'text-red-600'
                    }`}
                  >
                    {formulaPreview.valid
                      ? `Result preview: ${formulaPreview.previewText || '—'}${
                          formulaPreview.isFallback ? ' (fallback)' : ''
                        }`
                      : formulaPreview.error}
                  </p>
                )}
              </div>

              <div className="flex items-center gap-2">
                <label className="text-[10px] font-semibold text-slate-500 shrink-0">
                  Error fallback
                </label>
                <input
                  type="text"
                  value={effectiveTableValue.errorFallback ?? ''}
                  onChange={(e) => updateTableValue({ errorFallback: e.target.value })}
                  placeholder="e.g. 0 or N/A"
                  className="flex-1 min-w-0 h-6 rounded border border-slate-300 bg-white px-2 text-[11px] text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>

              {onSaveTableMetric && activeTableEntry && (
                <button
                  type="button"
                  onClick={handleSaveInlineAsMetric}
                  disabled={!canSaveAsMetric}
                  className="inline-flex w-full items-center justify-center gap-1 rounded-md border border-[#0D6E52]/35 bg-[#ECFDF5] px-2 py-1 text-[10px] font-semibold text-[#065F46] hover:bg-[#D1FAE5] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
                >
                  <BookmarkPlus className="h-3 w-3 shrink-0" />
                  Save as table metric on {activeTableEntry.table.name}
                </button>
              )}
            </div>
          )}

          {!tableMissing && activeTableEntry && (
            <div className="pt-1 border-t border-slate-100">
              <PivotFilterSection
                compact
                fields={tableColumns.map((c) => c.name).filter(Boolean)}
                filters={activeFilters}
                filterOptions={filterOptions}
                emptyText="Filter table rows before calculating this KPI."
                onChange={(next) =>
                  onChangeConfig({
                    ...config,
                    filters: next.length > 0 ? next : undefined,
                  })
                }
              />
            </div>
          )}
        </div>
      ) : (
        <div className="space-y-2">
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Worksheet
            </label>
            <select
              value={config.sourceSheetId}
              onChange={(e) =>
                onChangeConfig({
                  ...config,
                  sourceSheetId: e.target.value,
                })
              }
              className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            >
              {dataSheets.map((s) => (
                <option key={s.id} value={s.id}>
                  {s.name}
                </option>
              ))}
            </select>
          </div>
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Range
            </label>
            <div className="flex items-center gap-1.5">
              <input
                type="text"
                value={rangeText}
                onChange={(e) => onChangeRangeText(e.target.value)}
                placeholder="B2:B25"
                className={`flex-1 min-w-0 h-7 rounded-md border bg-white px-2 font-mono text-xs text-slate-900 focus:outline-none ${
                  rangeError
                    ? 'border-red-400 focus:border-red-500'
                    : 'border-slate-300 focus:border-[#0D6E52]'
                }`}
              />
              {onPickRange ? (
                <button
                  type="button"
                  onClick={onPickRange}
                  className="inline-flex h-7 items-center gap-1 rounded-md border border-[#0D6E52] bg-[#ECFDF5] px-2 text-[11px] font-semibold text-[#065F46] hover:bg-[#D1FAE5] cursor-pointer shrink-0 whitespace-nowrap"
                  title="Pick cells directly on any worksheet"
                >
                  <Crosshair className="h-3 w-3" />
                  Pick
                </button>
              ) : null}
            </div>
            {rangeError ? (
              <p className="text-[10px] text-red-600">{rangeError}</p>
            ) : null}
          </div>
        </div>
      )}

      {/* Function (range mode) + Format */}
      <div className={config.sourceKind === 'table' ? 'space-y-1' : 'grid grid-cols-2 gap-2'}>
        {config.sourceKind !== 'table' && (
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Function
            </label>
            <select
              value={config.fn}
              onChange={(e) =>
                onChangeConfig({
                  ...config,
                  fn: e.target.value as DashboardKpiFunction,
                })
              }
              className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            >
              {KPI_FUNCTIONS.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.label}
                </option>
              ))}
            </select>
          </div>
        )}

        <div className="space-y-1">
          <label className="block text-[10px] font-semibold text-slate-500">
            Format
          </label>
          <select
            value={config.format}
            onChange={(e) => {
              const nextFmt = e.target.value as DashboardKpiNumberFormat;
              onChangeConfig({
                ...config,
                format: nextFmt,
                ...(config.sourceKind === 'table' && config.tableValue && !isLinkedMetric
                  ? {
                      tableValue: {
                        ...config.tableValue,
                        numFormat: mapKpiFormatToNumberFormat(nextFmt),
                      },
                    }
                  : {}),
              });
            }}
            className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
          >
            {KPI_FORMATS.map((f) => (
              <option key={f.id} value={f.id}>
                {f.label}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Decimals / Currency / Prefix / Suffix */}
      <div className="grid grid-cols-3 gap-1.5">
        <div className="space-y-1">
          <label className="block text-[10px] font-semibold text-slate-500">
            Decimals
          </label>
          <input
            type="number"
            min={0}
            max={6}
            value={config.decimals ?? ''}
            onChange={(e) => {
              const raw = e.target.value;
              if (raw === '') {
                onChangeConfig({ ...config, decimals: undefined });
                return;
              }
              const parsed = Number(raw);
              if (!Number.isFinite(parsed)) return;
              onChangeConfig({
                ...config,
                decimals: Math.max(0, Math.min(6, Math.round(parsed))),
              });
            }}
            placeholder="auto"
            className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none tabular-nums"
          />
        </div>
        <div className="space-y-1">
          <label className="block text-[10px] font-semibold text-slate-500">
            Prefix
          </label>
          <input
            type="text"
            value={config.prefix ?? ''}
            onChange={(e) => onChangeConfig({ ...config, prefix: e.target.value })}
            placeholder="e.g. ~"
            className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
          />
        </div>
        <div className="space-y-1">
          <label className="block text-[10px] font-semibold text-slate-500">
            Suffix
          </label>
          <input
            type="text"
            value={config.suffix ?? ''}
            onChange={(e) => onChangeConfig({ ...config, suffix: e.target.value })}
            placeholder="e.g. pts"
            className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
          />
        </div>
      </div>

      {config.format === 'currency' ? (
        <div className="flex items-center gap-2">
          <label className="text-[10px] font-semibold text-slate-500 shrink-0">
            Currency symbol
          </label>
          <input
            type="text"
            maxLength={4}
            value={config.currencySymbol ?? '$'}
            onChange={(e) =>
              onChangeConfig({ ...config, currencySymbol: e.target.value })
            }
            className="w-16 h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
          />
        </div>
      ) : null}
    </div>
  );
};

export const DashboardKpiModal: React.FC<DashboardKpiModalProps> = ({
  open,
  mode,
  workbook,
  evalCache,
  initialKpi = null,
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

  const fallbackSheetId = dataSheets[0]?.id ?? '';

  const [kpi, setKpi] = useState<DashboardKpi>(() =>
    createDefaultKpi(fallbackSheetId, null, allTables[0] ?? null),
  );
  const [metricRangeText, setMetricRangeText] = useState('A1:A10');
  const [submetricRangeText, setSubmetricRangeText] = useState('A1:A10');
  const [metricRangeError, setMetricRangeError] = useState<string | null>(null);
  const [submetricRangeError, setSubmetricRangeError] = useState<string | null>(null);

  const wasOpenRef = useRef(false);
  const initKeyRef = useRef('');

  useEffect(() => {
    if (!open) {
      wasOpenRef.current = false;
      initKeyRef.current = '';
      return;
    }

    const nextKey = `${mode}:${initialKpi?.title ?? ''}:${initialKpi?.metric.sourceSheetId ?? ''}:${
      initialKpi?.metric.sourceTableId ?? ''
    }:${initialKpi?.metric.tableValue?.id ?? ''}:${
      initialKpi ? formatRangeA1(initialKpi.metric.range) : ''
    }:${initialKpi?.submetric?.sourceTableId ?? ''}:${initialKpi?.submetric?.tableValue?.id ?? ''}:${
      restoredDraft
        ? `r_${restoredDraft.field}_${restoredDraft.kpi.metric.sourceSheetId}_${restoredDraft.metricRangeText}_${restoredDraft.kpi.submetric?.sourceSheetId ?? ''}_${restoredDraft.submetricRangeText}`
        : ''
    }`;

    if (wasOpenRef.current && initKeyRef.current === nextKey) return;
    wasOpenRef.current = true;
    initKeyRef.current = nextKey;
    setMetricRangeError(null);
    setSubmetricRangeError(null);

    if (restoredDraft) {
      setKpi(restoredDraft.kpi);
      setMetricRangeText(restoredDraft.metricRangeText);
      setSubmetricRangeText(restoredDraft.submetricRangeText);
      return;
    }

    if (mode === 'edit' && initialKpi) {
      const seedLegacyTableValue = (cfg: DashboardKpiMetricConfig): DashboardKpiMetricConfig => {
        if (cfg.sourceKind !== 'table' || !cfg.sourceTableId || cfg.tableValue) {
          return { ...cfg, range: { ...cfg.range } };
        }
        const entry = allTables.find((t) => t.table.id === cfg.sourceTableId);
        return {
          ...cfg,
          range: { ...cfg.range },
          tableValue: createPivotValueFromLegacyKpi(
            cfg,
            entry?.table ?? null,
            entry?.sheet ?? null,
            entry ? evalCache.get(entry.sheet.id) : undefined,
          ),
        };
      };
      const safeSub =
        initialKpi.submetric ??
        createDefaultKpiMetric(initialKpi.metric.sourceSheetId, initialKpi.metric.range, null, {
          label: 'Average',
          fn: 'average',
          format: initialKpi.metric.format,
        });
      setKpi({
        ...initialKpi,
        metric: seedLegacyTableValue(initialKpi.metric),
        submetric: seedLegacyTableValue(safeSub),
      });
      setMetricRangeText(formatRangeA1(initialKpi.metric.range));
      setSubmetricRangeText(formatRangeA1(safeSub.range));
      return;
    }

    const firstTable = allTables[0] ?? null;
    const fresh = createDefaultKpi(fallbackSheetId, null, firstTable);
    if (firstTable) {
      const firstEval = evalCache.get(firstTable.sheet.id);
      fresh.metric = {
        ...fresh.metric,
        tableValue: createPivotValueFromLegacyKpi(fresh.metric, firstTable.table, firstTable.sheet, firstEval),
      };
      if (fresh.submetric) {
        fresh.submetric = {
          ...fresh.submetric,
          tableValue: createPivotValueFromLegacyKpi(fresh.submetric, firstTable.table, firstTable.sheet, firstEval),
        };
      }
    }
    setKpi(fresh);
    setMetricRangeText(formatRangeA1(fresh.metric.range));
    setSubmetricRangeText(formatRangeA1(fresh.submetric?.range ?? fresh.metric.range));
  }, [open, mode, initialKpi, restoredDraft, fallbackSheetId, allTables, evalCache]);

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

  const metricPreview = useMemo(
    () => (open ? computeKpiMetric(kpi.metric, workbook, evalCache) : null),
    [open, kpi.metric, workbook, evalCache],
  );
  const submetricPreview = useMemo(
    () =>
      open && kpi.showSubmetric && kpi.submetric
        ? computeKpiMetric(kpi.submetric, workbook, evalCache)
        : null,
    [open, kpi.showSubmetric, kpi.submetric, workbook, evalCache],
  );

  if (!open || !metricPreview) return null;

  const ensureSubmetric = (): DashboardKpiMetricConfig =>
    kpi.submetric ??
    createDefaultKpiMetric(kpi.metric.sourceSheetId, kpi.metric.range, null, {
      label: 'Average',
      fn: 'average',
      format: kpi.metric.format,
    });

  const handleMetricRangeText = (next: string) => {
    setMetricRangeText(next);
    const parsed = parseA1RangeInput(next);
    setMetricRangeError(parsed ? null : 'Enter a valid range like B2:B25.');
    if (parsed) {
      setKpi((cur) => ({
        ...cur,
        metric: { ...cur.metric, range: parsed },
      }));
    }
  };

  const handleSubmetricRangeText = (next: string) => {
    setSubmetricRangeText(next);
    const parsed = parseA1RangeInput(next);
    setSubmetricRangeError(parsed ? null : 'Enter a valid range like C2:C25.');
    if (parsed) {
      setKpi((cur) => ({
        ...cur,
        submetric: {
          ...(cur.submetric ?? ensureSubmetric()),
          range: parsed,
        },
      }));
    }
  };

  const triggerRangePick = (field: 'metric' | 'submetric') => {
    if (!onStartRangePick) return;
    const cfg = field === 'metric' ? kpi.metric : ensureSubmetric();
    const sheetId =
      dataSheets.find((s) => s.id === cfg.sourceSheetId)?.id ?? fallbackSheetId;
    if (!sheetId) return;
    const text = field === 'metric' ? metricRangeText : submetricRangeText;
    const initialRange = parseA1RangeInput(text) ?? cfg.range;
    onStartRangePick(sheetId, initialRange, field, {
      field,
      kpi: {
        ...kpi,
        submetric: kpi.submetric ?? ensureSubmetric(),
      },
      metricRangeText,
      submetricRangeText,
      initialKpi: initialKpi ?? null,
    });
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    let hasErr = false;
    let finalMetric = kpi.metric;
    let finalSub = kpi.submetric ?? null;

    if (kpi.metric.sourceKind === 'range') {
      const parsed = parseA1RangeInput(metricRangeText);
      if (!parsed) {
        setMetricRangeError('Enter a valid range like B2:B25.');
        hasErr = true;
      } else {
        finalMetric = { ...kpi.metric, range: parsed };
      }
    }

    if (kpi.showSubmetric && kpi.submetric) {
      if (kpi.submetric.sourceKind === 'range') {
        const parsed = parseA1RangeInput(submetricRangeText);
        if (!parsed) {
          setSubmetricRangeError('Enter a valid range like C2:C25.');
          hasErr = true;
        } else {
          finalSub = { ...kpi.submetric, range: parsed };
        }
      }
    }

    if (hasErr) return;

    onSave({
      ...kpi,
      title: kpi.title.trim() || 'Key Metric',
      subtitle: kpi.subtitle.trim(),
      metric: finalMetric,
      submetric: kpi.showSubmetric ? finalSub : null,
      showSubmetric: Boolean(kpi.showSubmetric && finalSub),
    });
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-4"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-labelledby="dashboard-kpi-modal-title"
    >
      <form
        onSubmit={handleSubmit}
        onClick={(e) => e.stopPropagation()}
        className="flex w-full max-w-4xl max-h-[90vh] flex-col rounded-2xl border border-slate-200 bg-white shadow-2xl overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
              <Gauge className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2
                id="dashboard-kpi-modal-title"
                className="text-sm font-semibold text-slate-900"
              >
                {mode === 'edit' ? 'Edit KPI card' : 'Add KPI card to dashboard'}
              </h2>
              <p className="text-[11px] text-slate-500">
                Calculate a primary metric and optional submetric from any cell range or structured table
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
            aria-label="Close modal"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Split Body */}
        <div className="flex flex-1 min-h-0 flex-col md:flex-row overflow-hidden">
          {/* Left Editor Column */}
          <div className="w-full md:w-[340px] shrink-0 border-b md:border-b-0 md:border-r border-slate-200 bg-slate-50/75 p-4 space-y-3.5 overflow-y-auto">
            {/* Title & Subtitle */}
            <div className="space-y-2">
              <div className="space-y-1">
                <label className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  KPI title
                </label>
                <input
                  type="text"
                  value={kpi.title}
                  onChange={(e) => setKpi((cur) => ({ ...cur, title: e.target.value }))}
                  placeholder="Monthly Revenue"
                  className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>
              <div className="space-y-1">
                <label className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  Subtitle <span className="font-normal normal-case text-slate-400">(optional)</span>
                </label>
                <input
                  type="text"
                  value={kpi.subtitle}
                  onChange={(e) => setKpi((cur) => ({ ...cur, subtitle: e.target.value }))}
                  placeholder="FY 2026 cumulative totals"
                  className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
                />
              </div>
            </div>

            {/* Primary Metric */}
            <MetricEditorSection
              heading="Primary metric"
              config={kpi.metric}
              rangeText={metricRangeText}
              rangeError={metricRangeError}
              workbook={workbook}
              dataSheets={dataSheets}
              allTables={allTables}
              evalCache={evalCache}
              onChangeConfig={(metric) => setKpi((cur) => ({ ...cur, metric }))}
              onChangeRangeText={handleMetricRangeText}
              onPickRange={onStartRangePick ? () => triggerRangePick('metric') : undefined}
              onSaveTableMetric={onSaveTableMetric}
            />

            {/* Submetric Toggle & Editor */}
            <div className="space-y-2">
              <label className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 cursor-pointer">
                <span className="text-xs font-semibold text-slate-800">
                  Include submetric
                </span>
                <input
                  type="checkbox"
                  checked={Boolean(kpi.showSubmetric)}
                  onChange={(e) => {
                    const checked = e.target.checked;
                    setKpi((cur) => ({
                      ...cur,
                      showSubmetric: checked,
                      submetric: checked ? cur.submetric ?? ensureSubmetric() : cur.submetric,
                    }));
                  }}
                  className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] focus:ring-[#0D6E52]"
                />
              </label>

              {kpi.showSubmetric ? (
                <MetricEditorSection
                  heading="Submetric"
                  config={kpi.submetric ?? ensureSubmetric()}
                  rangeText={submetricRangeText}
                  rangeError={submetricRangeError}
                  workbook={workbook}
                  dataSheets={dataSheets}
                  allTables={allTables}
                  evalCache={evalCache}
                  onChangeConfig={(submetric) =>
                    setKpi((cur) => ({ ...cur, submetric }))
                  }
                  onChangeRangeText={handleSubmetricRangeText}
                  onPickRange={onStartRangePick ? () => triggerRangePick('submetric') : undefined}
                  onSaveTableMetric={onSaveTableMetric}
                />
              ) : null}
            </div>

            {/* Appearance */}
            <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5">
              <span className="block text-[11px] font-bold uppercase tracking-wider text-slate-600">
                Appearance
              </span>
              <div className="flex items-center justify-between gap-3">
                <div className="space-y-1">
                  <span className="block text-[10px] font-semibold text-slate-500">
                    Accent color
                  </span>
                  <div className="flex items-center gap-1.5">
                    {KPI_ACCENT_LIST.map((theme) => {
                      const active = kpi.accent === theme.id;
                      return (
                        <button
                          key={theme.id}
                          type="button"
                          onClick={() => setKpi((cur) => ({ ...cur, accent: theme.id }))}
                          title={theme.label}
                          aria-label={`Accent color: ${theme.label}`}
                          className={`flex h-6 w-6 items-center justify-center rounded-full border-2 cursor-pointer transition-transform ${
                            active
                              ? 'border-slate-900 scale-110'
                              : 'border-transparent hover:scale-105'
                          }`}
                          style={{ backgroundColor: theme.swatch }}
                        >
                          {active ? <Check className="h-3 w-3 text-white" /> : null}
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className="space-y-1 shrink-0">
                  <span className="block text-[10px] font-semibold text-slate-500">
                    Alignment
                  </span>
                  <div className="inline-flex items-center rounded-md border border-slate-200 bg-slate-100 p-0.5">
                    {(['left', 'center'] as DashboardKpiAlign[]).map((align) => (
                      <button
                        key={align}
                        type="button"
                        onClick={() => setKpi((cur) => ({ ...cur, align }))}
                        className={`inline-flex h-6 w-7 items-center justify-center rounded cursor-pointer ${
                          kpi.align === align
                            ? 'bg-white text-[#065F46] shadow-xs'
                            : 'text-slate-500 hover:text-slate-900'
                        }`}
                        title={align === 'left' ? 'Align left' : 'Align center'}
                        aria-label={align === 'left' ? 'Align left' : 'Align center'}
                      >
                        {align === 'left' ? (
                          <AlignLeft className="h-3.5 w-3.5" />
                        ) : (
                          <AlignCenter className="h-3.5 w-3.5" />
                        )}
                      </button>
                    ))}
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* Right Live Preview Pane */}
          <div className="flex flex-1 min-h-[240px] flex-col bg-slate-100/80 p-6 overflow-auto">
            <div className="mb-2.5 flex items-center justify-between text-[11px] font-semibold uppercase tracking-wider text-slate-500">
              <span>Live preview</span>
              <span className="font-normal normal-case text-slate-400">
                Auto-updates as source cells change
              </span>
            </div>

            <div className="flex flex-1 items-center justify-center">
              <div className="w-full max-w-md h-64 rounded-xl border border-slate-200 bg-white shadow-sm overflow-hidden">
                <DashboardKpiCard kpi={kpi} workbook={workbook} evalCache={evalCache} />
              </div>
            </div>

            {/* Compact Calculation Audit */}
            <div className="mt-4 grid grid-cols-1 sm:grid-cols-2 gap-2.5">
              <div className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-[11px]">
                <div className="font-semibold text-slate-700">Primary calculation</div>
                <div className="mt-0.5 text-slate-500 truncate">
                  {metricPreview.error
                    ? metricPreview.error
                    : `${metricPreview.fnLabel}(${metricPreview.sourceLabel}) · ${metricPreview.sampleCount.toLocaleString()} ${metricPreview.isTableCalc ? 'rows' : 'cells'}`}
                </div>
              </div>
              {submetricPreview ? (
                <div className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-[11px]">
                  <div className="font-semibold text-slate-700">Submetric calculation</div>
                  <div className="mt-0.5 text-slate-500 truncate">
                    {submetricPreview.error
                      ? submetricPreview.error
                      : `${submetricPreview.fnLabel}(${submetricPreview.sourceLabel}) · ${submetricPreview.sampleCount.toLocaleString()} ${submetricPreview.isTableCalc ? 'rows' : 'cells'}`}
                  </div>
                </div>
              ) : null}
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3 shrink-0">
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-8 items-center rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={dataSheets.length === 0}
            className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
          >
            <Check className="h-3.5 w-3.5" />
            {mode === 'edit' ? 'Save KPI' : 'Add KPI to dashboard'}
          </button>
        </div>
      </form>
    </div>
  );
};
