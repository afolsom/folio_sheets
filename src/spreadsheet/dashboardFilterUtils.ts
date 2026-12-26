import { cellKey, formatDisplayValue } from './formulaEngine';
import { getTableColumnFields, getTableDataBounds } from './tableUtils';
import type {
  DashboardKpi,
  DashboardKpiMetricConfig,
  DashboardTableFilter,
  DashboardWidgetRef,
  EvalValue,
  PivotFilterField,
  SheetChart,
  SheetData,
  SheetPivotTable,
  SheetTable,
  WorkbookData,
} from './types';

/**
 * Returns only active (narrowing, allowedValues !== null) dashboard filters for a given tableId.
 */
export function getActiveDashboardFiltersForTable(
  dashboardFilters: DashboardTableFilter[] | undefined,
  tableId: string | undefined,
): PivotFilterField[] {
  if (!dashboardFilters || dashboardFilters.length === 0 || !tableId) return [];
  const out: PivotFilterField[] = [];
  for (const f of dashboardFilters) {
    if (f.tableId === tableId && f.allowedValues !== null) {
      out.push({ field: f.field, allowedValues: f.allowedValues });
    }
  }
  return out;
}

/**
 * Intersects dashboard-level table filters with a widget's own filters (case-insensitive field matching).
 * Never mutates the input arrays or objects.
 */
export function mergePivotFilters(
  widgetFilters: PivotFilterField[] | undefined,
  dashboardFilters: PivotFilterField[],
): PivotFilterField[] {
  if (dashboardFilters.length === 0) return widgetFilters ?? [];
  const base = widgetFilters ?? [];
  if (base.length === 0) return dashboardFilters;

  const result: PivotFilterField[] = base.map((f) => ({ ...f }));
  const idxByLower = new Map<string, number>();
  result.forEach((f, idx) => {
    idxByLower.set(f.field.toLowerCase(), idx);
  });

  for (const df of dashboardFilters) {
    if (df.allowedValues === null) continue;
    const key = df.field.toLowerCase();
    const existingIdx = idxByLower.get(key);
    if (existingIdx === undefined) {
      idxByLower.set(key, result.length);
      result.push({ field: df.field, allowedValues: df.allowedValues });
      continue;
    }
    const existing = result[existingIdx];
    if (existing.allowedValues === null) {
      result[existingIdx] = { ...existing, allowedValues: df.allowedValues };
    } else {
      const dashSet = new Set(df.allowedValues);
      result[existingIdx] = {
        ...existing,
        allowedValues: existing.allowedValues.filter((v) => dashSet.has(v)),
      };
    }
  }

  return result;
}

/**
 * Returns a chart with matching dashboard table filters merged into `tableAggregate.filters`.
 * Preserves reference identity when no dashboard filter applies.
 */
export function applyDashboardFiltersToChart(
  chart: SheetChart,
  dashboardFilters: DashboardTableFilter[] | undefined,
): SheetChart {
  if (chart.dataMode !== 'table-aggregate' || !chart.tableAggregate) return chart;
  const active = getActiveDashboardFiltersForTable(
    dashboardFilters,
    chart.tableAggregate.tableId,
  );
  if (active.length === 0) return chart;
  return {
    ...chart,
    tableAggregate: {
      ...chart.tableAggregate,
      filters: mergePivotFilters(chart.tableAggregate.filters, active),
    },
  };
}

/**
 * Returns a pivot table with matching dashboard table filters merged into `pivot.filters`.
 * Preserves reference identity when no dashboard filter applies.
 */
export function applyDashboardFiltersToPivot(
  pivot: SheetPivotTable,
  dashboardFilters: DashboardTableFilter[] | undefined,
): SheetPivotTable {
  if (pivot.source.kind !== 'table' || !pivot.source.tableId) return pivot;
  const active = getActiveDashboardFiltersForTable(dashboardFilters, pivot.source.tableId);
  if (active.length === 0) return pivot;
  return {
    ...pivot,
    filters: mergePivotFilters(pivot.filters, active),
  };
}

/**
 * Returns a KPI metric config with matching dashboard table filters merged into `metric.filters`.
 * Preserves reference identity when no dashboard filter applies.
 */
export function applyDashboardFiltersToKpiMetric(
  metric: DashboardKpiMetricConfig,
  dashboardFilters: DashboardTableFilter[] | undefined,
): DashboardKpiMetricConfig {
  if (metric.sourceKind !== 'table' || !metric.sourceTableId) return metric;
  const active = getActiveDashboardFiltersForTable(dashboardFilters, metric.sourceTableId);
  if (active.length === 0) return metric;
  return {
    ...metric,
    filters: mergePivotFilters(metric.filters, active),
  };
}

/**
 * Returns a KPI card config with matching dashboard table filters merged into both primary metric
 * and optional submetric independently. Preserves reference identity when unchanged.
 */
export function applyDashboardFiltersToKpi(
  kpi: DashboardKpi,
  dashboardFilters: DashboardTableFilter[] | undefined,
): DashboardKpi {
  if (!dashboardFilters || dashboardFilters.length === 0) return kpi;
  const nextMetric = applyDashboardFiltersToKpiMetric(kpi.metric, dashboardFilters);
  const nextSub =
    kpi.showSubmetric && kpi.submetric
      ? applyDashboardFiltersToKpiMetric(kpi.submetric, dashboardFilters)
      : kpi.submetric;
  if (nextMetric === kpi.metric && nextSub === kpi.submetric) return kpi;
  return {
    ...kpi,
    metric: nextMetric,
    submetric: nextSub,
  };
}

/**
 * Computes the set of 0-based worksheet row indices to hide inside a table-linked cell-range card
 * when active dashboard filters apply to that table. Header and totals rows are never hidden.
 */
export function getHiddenRowsForFilteredTable(
  sheet: SheetData,
  table: SheetTable,
  dashboardFilters: DashboardTableFilter[] | undefined,
  evalValues: Record<string, EvalValue> | undefined,
): Set<number> | undefined {
  const active = getActiveDashboardFiltersForTable(dashboardFilters, table.id);
  if (active.length === 0) return undefined;

  // Skip row hiding if merged cells intersect the table body to avoid broken rowspans
  const bounds = getTableDataBounds(table);
  if (!bounds.hasDataRows) return undefined;
  if (sheet.merges && sheet.merges.length > 0) {
    const hasBodyMerge = sheet.merges.some(
      (m) =>
        m.maxRow >= bounds.minRow &&
        m.minRow <= bounds.maxRow &&
        m.maxCol >= table.range.minCol &&
        m.minCol <= table.range.maxCol &&
        m.maxRow > m.minRow,
    );
    if (hasBodyMerge) return undefined;
  }

  const colFields = getTableColumnFields(table, sheet, evalValues);
  const colByLower = new Map<string, number>();
  for (const f of colFields) {
    colByLower.set(f.name.toLowerCase(), f.col);
  }

  const checks: Array<{ col: number; allowedSet: Set<string> }> = [];
  for (const af of active) {
    const col = colByLower.get(af.field.toLowerCase());
    if (col === undefined || af.allowedValues === null) continue;
    checks.push({ col, allowedSet: new Set(af.allowedValues) });
  }
  if (checks.length === 0) return undefined;

  const hidden = new Set<number>();
  for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
    let matches = true;
    for (const chk of checks) {
      const k = cellKey(r, chk.col);
      const cell = sheet.cells[k];
      let display = '';
      if (evalValues && k in evalValues) {
        display = formatDisplayValue(evalValues[k], cell?.style).trim();
      } else {
        const raw = cell?.raw ?? '';
        display = raw.startsWith('=') ? '' : raw.trim();
      }
      if (!chk.allowedSet.has(display)) {
        matches = false;
        break;
      }
    }
    if (!matches) hidden.add(r);
  }

  return hidden.size > 0 ? hidden : undefined;
}

/**
 * Collects all structured table IDs referenced by any widget slot on a dashboard.
 */
export function collectDashboardUsedTableIds(
  slots: (DashboardWidgetRef | null)[],
  workbook: WorkbookData,
): Set<string> {
  const ids = new Set<string>();
  for (const ref of slots) {
    if (!ref) continue;
    if (ref.kind === 'inline-chart') {
      if (ref.chart.dataMode === 'table-aggregate' && ref.chart.tableAggregate?.tableId) {
        ids.add(ref.chart.tableAggregate.tableId);
      } else if (ref.sourceTableId) {
        ids.add(ref.sourceTableId);
      }
    } else if (ref.kind === 'chart') {
      const s = workbook.sheets.find((sh) => sh.id === ref.sheetId);
      const ch =
        s?.charts?.find((c) => c.id === ref.chartId) ??
        workbook.sheets.flatMap((sh) => sh.charts ?? []).find((c) => c.id === ref.chartId);
      if (ch?.dataMode === 'table-aggregate' && ch.tableAggregate?.tableId) {
        ids.add(ch.tableAggregate.tableId);
      }
    } else if (ref.kind === 'inline-pivot') {
      if (ref.pivot.source.kind === 'table' && ref.pivot.source.tableId) {
        ids.add(ref.pivot.source.tableId);
      }
    } else if (ref.kind === 'pivot') {
      const s = workbook.sheets.find((sh) => sh.id === ref.sheetId);
      const p =
        s?.pivots?.find((pv) => pv.id === ref.pivotId) ??
        workbook.sheets.flatMap((sh) => sh.pivots ?? []).find((pv) => pv.id === ref.pivotId);
      if (p?.source.kind === 'table' && p.source.tableId) {
        ids.add(p.source.tableId);
      }
    } else if (ref.kind === 'kpi') {
      if (ref.kpi.metric.sourceKind === 'table' && ref.kpi.metric.sourceTableId) {
        ids.add(ref.kpi.metric.sourceTableId);
      }
      if (
        ref.kpi.showSubmetric &&
        ref.kpi.submetric?.sourceKind === 'table' &&
        ref.kpi.submetric.sourceTableId
      ) {
        ids.add(ref.kpi.submetric.sourceTableId);
      }
    } else if (ref.kind === 'cell-range') {
      if (ref.cellRange.sourceTableId) {
        ids.add(ref.cellRange.sourceTableId);
      }
    }
  }
  return ids;
}

/**
 * Returns the active (narrowing) dashboard filters applying to a given widget, for subtle card UI badges.
 */
export function getDashboardFilterSummaryForTableIds(
  dashboardFilters: DashboardTableFilter[] | undefined,
  tableIds: (string | undefined)[],
): DashboardTableFilter[] {
  if (!dashboardFilters || dashboardFilters.length === 0) return [];
  const wanted = new Set(tableIds.filter((id): id is string => Boolean(id)));
  if (wanted.size === 0) return [];
  return dashboardFilters.filter((f) => wanted.has(f.tableId) && f.allowedValues !== null);
}
