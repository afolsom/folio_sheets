import { AlertTriangle } from 'lucide-react';
import React, { useMemo } from 'react';
import {
  KPI_ACCENTS,
  computeKpiMetric,
  getKpiFunctionMeta,
  type KpiMetricResult,
} from '../spreadsheet/kpiUtils';
import type { DashboardKpi, EvalValue, WorkbookData } from '../spreadsheet/types';

interface DashboardKpiCardProps {
  kpi: DashboardKpi;
  workbook: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
}

function primaryValueSizeClass(text: string): string {
  const len = text.length;
  if (len <= 7) return 'text-4xl sm:text-[42px] leading-[1.08]';
  if (len <= 11) return 'text-3xl sm:text-[34px] leading-[1.12]';
  if (len <= 16) return 'text-2xl sm:text-[28px] leading-[1.18]';
  return 'text-xl sm:text-2xl leading-[1.22]';
}

function submetricValueSizeClass(text: string): string {
  const len = text.length;
  if (len <= 12) return 'text-lg sm:text-xl leading-tight';
  if (len <= 18) return 'text-base sm:text-lg leading-tight';
  return 'text-sm sm:text-base leading-snug';
}

function formatMetaSummary(result: KpiMetricResult): string {
  if (result.error) return result.error;
  const unit = result.isTableCalc
    ? result.sampleCount === 1
      ? '1 row'
      : `${result.sampleCount.toLocaleString()} rows`
    : result.sampleCount === 1
      ? '1 cell'
      : `${result.sampleCount.toLocaleString()} cells`;
  const filterPart =
    result.activeFilterCount && result.activeFilterCount > 0
      ? ` · ${result.activeFilterCount} ${result.activeFilterCount === 1 ? 'filter' : 'filters'}`
      : '';
  return `${result.fnLabel} · ${result.sourceLabel} · ${unit}${filterPart}`;
}

export const DashboardKpiCard = React.memo<DashboardKpiCardProps>(
  ({ kpi, workbook, evalCache }) => {
    const accent = KPI_ACCENTS[kpi.accent] ?? KPI_ACCENTS.emerald;
    const isCentered = kpi.align === 'center';

    const metricResult = useMemo(
      () => computeKpiMetric(kpi.metric, workbook, evalCache),
      [kpi.metric, workbook, evalCache],
    );

    const hasSubmetric = Boolean(kpi.showSubmetric && kpi.submetric);
    const submetricResult = useMemo(
      () => (hasSubmetric && kpi.submetric ? computeKpiMetric(kpi.submetric, workbook, evalCache) : null),
      [hasSubmetric, kpi.submetric, workbook, evalCache],
    );

    const metricLabel = kpi.metric.label?.trim() || '';
    const subLabel =
      kpi.submetric?.label?.trim() ||
      (submetricResult?.isTableCalc
        ? submetricResult.fnLabel
        : kpi.submetric
          ? getKpiFunctionMeta(kpi.submetric.fn).label
          : '');

    return (
      <div
        className={`flex h-full w-full flex-col justify-between bg-white px-5 py-4 overflow-hidden ${
          isCentered ? 'items-center text-center' : 'items-stretch text-left'
        }`}
        style={{
          borderTop: `3px solid ${accent.barHex}`,
        }}
      >
        {/* Title & Subtitle */}
        <div className={`w-full min-w-0 shrink-0 ${isCentered ? 'text-center' : 'text-left'}`}>
          <h3 className="truncate text-sm font-semibold text-slate-900 leading-snug">
            {kpi.title.trim() || 'Key Metric'}
          </h3>
          {kpi.subtitle.trim() ? (
            <p className="mt-0.5 line-clamp-2 text-xs text-slate-500 leading-snug">
              {kpi.subtitle.trim()}
            </p>
          ) : null}
        </div>

        {/* Primary Metric Hero */}
        <div
          className={`flex w-full min-w-0 flex-1 flex-col justify-center py-3 ${
            isCentered ? 'items-center text-center' : 'items-start text-left'
          }`}
        >
          {metricLabel ? (
            <span
              className="mb-1 text-[11px] font-semibold uppercase tracking-wider"
              style={{ color: accent.badgeTextLightHex }}
            >
              {metricLabel}
            </span>
          ) : null}

          <div
            className={`max-w-full break-words font-mono font-bold tracking-tight tabular-nums ${primaryValueSizeClass(
              metricResult.formatted,
            )}`}
            style={{
              color: metricResult.error ? '#94A3B8' : accent.valueLightHex,
            }}
            title={metricResult.error ?? `${metricResult.fnLabel}: ${metricResult.formatted}`}
          >
            {metricResult.formatted}
          </div>

          <div
            className={`mt-1.5 flex max-w-full items-center gap-1.5 text-[11px] text-slate-500 ${
              isCentered ? 'justify-center' : 'justify-start'
            }`}
          >
            {metricResult.error ? (
              <span className="inline-flex items-center gap-1 text-amber-700 truncate">
                <AlertTriangle className="h-3 w-3 shrink-0" />
                <span className="truncate">{metricResult.error}</span>
              </span>
            ) : (
              <span className="truncate" title={formatMetaSummary(metricResult)}>
                <span className="font-semibold text-slate-600">{metricResult.fnLabel}</span>
                <span className="mx-1 text-slate-300">·</span>
                <span className="truncate">{metricResult.sourceLabel}</span>
                {metricResult.activeFilterCount && metricResult.activeFilterCount > 0 ? (
                  <>
                    <span className="mx-1 text-slate-300">·</span>
                    <span className="text-[#065F46]">
                      {metricResult.activeFilterCount}{' '}
                      {metricResult.activeFilterCount === 1 ? 'filter' : 'filters'}
                    </span>
                  </>
                ) : null}
              </span>
            )}
          </div>
        </div>

        {/* Optional Submetric Footer */}
        {hasSubmetric && submetricResult ? (
          <div className="w-full shrink-0 border-t border-slate-200/85 pt-3">
            <div
              className={`flex gap-3 ${
                isCentered
                  ? 'flex-col items-center text-center gap-0.5'
                  : 'items-baseline justify-between'
              }`}
            >
              <div className={`min-w-0 ${isCentered ? 'text-center' : 'text-left'}`}>
                <div className="truncate text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  {subLabel}
                </div>
                <div
                  className="truncate text-[10px] text-slate-400"
                  title={formatMetaSummary(submetricResult)}
                >
                  {submetricResult.error
                    ? submetricResult.error
                    : `${submetricResult.fnLabel} · ${submetricResult.sourceLabel}${
                        submetricResult.activeFilterCount && submetricResult.activeFilterCount > 0
                          ? ` · ${submetricResult.activeFilterCount} ${
                              submetricResult.activeFilterCount === 1 ? 'filter' : 'filters'
                            }`
                          : ''
                      }`}
                </div>
              </div>
              <div
                className={`max-w-full shrink-0 break-words font-mono font-semibold tracking-tight tabular-nums text-slate-800 ${submetricValueSizeClass(
                  submetricResult.formatted,
                )}`}
                title={submetricResult.error ?? submetricResult.formatted}
              >
                {submetricResult.formatted}
              </div>
            </div>
          </div>
        ) : null}
      </div>
    );
  },
);
