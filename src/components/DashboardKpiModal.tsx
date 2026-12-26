import {
  AlignCenter,
  AlignLeft,
  Check,
  Crosshair,
  Gauge,
  Table2,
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
} from '../spreadsheet/kpiUtils';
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
  SheetData,
  WorkbookData,
} from '../spreadsheet/types';
import { DashboardKpiCard } from './DashboardKpiCard';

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
  onClose: () => void;
}

interface MetricEditorSectionProps {
  heading: string;
  config: DashboardKpiMetricConfig;
  rangeText: string;
  rangeError: string | null;
  dataSheets: SheetData[];
  allTables: ResolvedTableLocation[];
  evalCache: Map<string, Record<string, EvalValue>>;
  onChangeConfig: (next: DashboardKpiMetricConfig) => void;
  onChangeRangeText: (nextText: string) => void;
  onPickRange?: () => void;
}

const MetricEditorSection: React.FC<MetricEditorSectionProps> = ({
  heading,
  config,
  rangeText,
  rangeError,
  dataSheets,
  allTables,
  evalCache,
  onChangeConfig,
  onChangeRangeText,
  onPickRange,
}) => {
  const activeTableEntry = useMemo(
    () =>
      config.sourceKind === 'table'
        ? allTables.find((t) => t.table.id === config.sourceTableId) ?? null
        : null,
    [config.sourceKind, config.sourceTableId, allTables],
  );

  const tableColumns = useMemo(() => {
    if (!activeTableEntry) return [];
    return getTableColumnFields(
      activeTableEntry.table,
      activeTableEntry.sheet,
      evalCache.get(activeTableEntry.sheet.id),
    );
  }, [activeTableEntry, evalCache]);

  const switchSourceKind = (nextKind: 'table' | 'range') => {
    if (nextKind === 'table' && allTables.length > 0) {
      const target = activeTableEntry ?? allTables[0];
      onChangeConfig({
        ...config,
        sourceKind: 'table',
        sourceSheetId: target.sheet.id,
        sourceTableId: target.table.id,
        tableColumnIndex:
          config.tableColumnIndex !== undefined ? config.tableColumnIndex : 0,
        range: { ...target.table.range },
      });
      onChangeRangeText(formatRangeA1(target.table.range));
    } else {
      onChangeConfig({
        ...config,
        sourceKind: 'range',
        sourceTableId: undefined,
        tableColumnIndex: undefined,
      });
    }
  };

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

      {config.sourceKind === 'table' && allTables.length > 0 ? (
        <div className="space-y-2">
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Structured table
            </label>
            <select
              value={config.sourceTableId ?? allTables[0].table.id}
              onChange={(e) => {
                const hit = allTables.find((t) => t.table.id === e.target.value);
                if (!hit) return;
                onChangeConfig({
                  ...config,
                  sourceKind: 'table',
                  sourceSheetId: hit.sheet.id,
                  sourceTableId: hit.table.id,
                  tableColumnIndex: 0,
                  range: { ...hit.table.range },
                });
                onChangeRangeText(formatRangeA1(hit.table.range));
              }}
              className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            >
              {allTables.map((t) => (
                <option key={t.table.id} value={t.table.id}>
                  {t.table.name} ({t.sheet.name})
                </option>
              ))}
            </select>
          </div>
          <div className="space-y-1">
            <label className="block text-[10px] font-semibold text-slate-500">
              Column
            </label>
            <select
              value={
                config.tableColumnIndex !== undefined ? String(config.tableColumnIndex) : '__all__'
              }
              onChange={(e) => {
                const val = e.target.value;
                onChangeConfig({
                  ...config,
                  tableColumnIndex: val === '__all__' ? undefined : Number(val),
                });
              }}
              className="w-full h-7 rounded-md border border-slate-300 bg-white px-2 text-xs text-slate-900 focus:border-[#0D6E52] focus:outline-none"
            >
              <option value="__all__">Entire table data</option>
              {tableColumns.map((col) => (
                <option key={col.index} value={String(col.index)}>
                  {col.name}
                </option>
              ))}
            </select>
          </div>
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

      {/* Function + Format */}
      <div className="grid grid-cols-2 gap-2">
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

        <div className="space-y-1">
          <label className="block text-[10px] font-semibold text-slate-500">
            Format
          </label>
          <select
            value={config.format}
            onChange={(e) =>
              onChangeConfig({
                ...config,
                format: e.target.value as DashboardKpiNumberFormat,
              })
            }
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
      initialKpi ? formatRangeA1(initialKpi.metric.range) : ''
    }:${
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
      const safeSub =
        initialKpi.submetric ??
        createDefaultKpiMetric(initialKpi.metric.sourceSheetId, initialKpi.metric.range, null, {
          label: 'Average',
          fn: 'average',
          format: initialKpi.metric.format,
        });
      setKpi({
        ...initialKpi,
        metric: { ...initialKpi.metric, range: { ...initialKpi.metric.range } },
        submetric: { ...safeSub, range: { ...safeSub.range } },
      });
      setMetricRangeText(formatRangeA1(initialKpi.metric.range));
      setSubmetricRangeText(formatRangeA1(safeSub.range));
      return;
    }

    const firstTable = allTables[0] ?? null;
    const fresh = createDefaultKpi(fallbackSheetId, null, firstTable);
    setKpi(fresh);
    setMetricRangeText(formatRangeA1(fresh.metric.range));
    setSubmetricRangeText(formatRangeA1(fresh.submetric?.range ?? fresh.metric.range));
  }, [open, mode, initialKpi, restoredDraft, fallbackSheetId, allTables]);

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
    () => computeKpiMetric(kpi.metric, workbook, evalCache),
    [kpi.metric, workbook, evalCache],
  );
  const submetricPreview = useMemo(
    () =>
      kpi.showSubmetric && kpi.submetric
        ? computeKpiMetric(kpi.submetric, workbook, evalCache)
        : null,
    [kpi.showSubmetric, kpi.submetric, workbook, evalCache],
  );

  if (!open) return null;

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
              dataSheets={dataSheets}
              allTables={allTables}
              evalCache={evalCache}
              onChangeConfig={(metric) => setKpi((cur) => ({ ...cur, metric }))}
              onChangeRangeText={handleMetricRangeText}
              onPickRange={onStartRangePick ? () => triggerRangePick('metric') : undefined}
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
                  dataSheets={dataSheets}
                  allTables={allTables}
                  evalCache={evalCache}
                  onChangeConfig={(submetric) =>
                    setKpi((cur) => ({ ...cur, submetric }))
                  }
                  onChangeRangeText={handleSubmetricRangeText}
                  onPickRange={onStartRangePick ? () => triggerRangePick('submetric') : undefined}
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
                    : `${metricPreview.fnLabel}(${metricPreview.sourceLabel}) · ${metricPreview.sampleCount.toLocaleString()} cells`}
                </div>
              </div>
              {submetricPreview ? (
                <div className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-[11px]">
                  <div className="font-semibold text-slate-700">Submetric calculation</div>
                  <div className="mt-0.5 text-slate-500 truncate">
                    {submetricPreview.error
                      ? submetricPreview.error
                      : `${submetricPreview.fnLabel}(${submetricPreview.sourceLabel}) · ${submetricPreview.sampleCount.toLocaleString()} cells`}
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
