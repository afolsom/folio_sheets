import {
  cellKey,
  colIndexToLetter,
  evaluateSheetWithSpills,
  formatDisplayValue,
  isErrorValue,
  rowsToSheet,
} from './formulaEngine';
import {
  formatRangeA1,
  getTableColumnFields,
  getTableDataBounds,
} from './tableUtils';
import {
  type PivotAstNode,
  type PivotRowFilterContext,
  evaluatePivotFormula,
  parsePivotFormula,
} from './pivotFormula';
import type {
  CellAddress,
  CellData,
  CellStyle,
  EvalValue,
  NormalizedRange,
  NumberFormatType,
  PivotAggFn,
  PivotColSort,
  PivotRowSort,
  PivotShowAs,
  PivotSource,
  PivotValueField,
  SheetData,
  SheetPivotTable,
  SheetTable,
  TableMetric,
  WorkbookData,
} from './types';

export const NEW_SHEET_DEST_ID = '__new_sheet__';

export const PIVOT_AGG_OPTIONS: { value: PivotAggFn; label: string; shortLabel: string }[] = [
  { value: 'sum', label: 'Sum', shortLabel: 'SUM' },
  { value: 'count', label: 'Count (numbers)', shortLabel: 'COUNT' },
  { value: 'counta', label: 'Count (non-empty)', shortLabel: 'COUNTA' },
  { value: 'average', label: 'Average', shortLabel: 'AVG' },
  { value: 'min', label: 'Min', shortLabel: 'MIN' },
  { value: 'max', label: 'Max', shortLabel: 'MAX' },
  { value: 'median', label: 'Median', shortLabel: 'MEDIAN' },
  { value: 'product', label: 'Product', shortLabel: 'PRODUCT' },
  { value: 'distinct', label: 'Count unique', shortLabel: 'DISTINCT' },
];

export const PIVOT_SHOW_AS_OPTIONS: { value: PivotShowAs; label: string }[] = [
  { value: 'value', label: 'Value' },
  { value: 'pct_total', label: '% of grand total' },
  { value: 'pct_row', label: '% of row total' },
  { value: 'pct_col', label: '% of column total' },
];

export const PIVOT_FORMAT_OPTIONS: { value: NumberFormatType; label: string }[] = [
  { value: 'auto', label: 'Auto' },
  { value: 'number', label: 'Number (0.00)' },
  { value: 'integer', label: 'Integer (0)' },
  { value: 'currency', label: 'Currency ($)' },
  { value: 'percent', label: 'Percent (%)' },
];

let _pivotIdSeq = 0;

export function createPivotId(): string {
  _pivotIdSeq += 1;
  return `piv_${Date.now().toString(36)}_${_pivotIdSeq.toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

export function createPivotValueId(): string {
  _pivotIdSeq += 1;
  return `pval_${Date.now().toString(36)}_${_pivotIdSeq.toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

export function createTableMetricId(): string {
  _pivotIdSeq += 1;
  return `tmet_${Date.now().toString(36)}_${_pivotIdSeq.toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

export function clonePivotTable(
  pivot: SheetPivotTable,
  overrides: { name: string; anchor: CellAddress },
): SheetPivotTable {
  const source: PivotSource =
    pivot.source.kind === 'table'
      ? { ...pivot.source }
      : { ...pivot.source, range: { ...pivot.source.range } };

  return {
    ...pivot,
    id: createPivotId(),
    name: overrides.name.trim() || `${pivot.name} (Copy)`,
    anchor: { row: overrides.anchor.row, col: overrides.anchor.col },
    lastBounds: undefined,
    source,
    rows: [...pivot.rows],
    columns: [...pivot.columns],
    filters: pivot.filters.map((f) => ({
      ...f,
      allowedValues: f.allowedValues ? [...f.allowedValues] : null,
    })),
    values: pivot.values.map((v) => ({
      ...v,
      id: createPivotValueId(),
    })),
  };
}

export function resolvePivotValueField(
  vf: PivotValueField,
  table?: SheetTable | null,
): PivotValueField {
  if (!vf.metricId || !table?.metrics?.length) return vf;
  const metric = table.metrics.find((m) => m.id === vf.metricId);
  if (!metric) return vf;
  return {
    ...vf,
    kind: 'calculated',
    field: metric.name,
    label: metric.name,
    formula: metric.formula,
    numFormat: vf.numFormat && vf.numFormat !== 'auto' ? vf.numFormat : (metric.numFormat ?? 'auto'),
    errorFallback:
      vf.errorFallback !== undefined && vf.errorFallback !== ''
        ? vf.errorFallback
        : (metric.errorFallback ?? ''),
  };
}

export function createValueFieldFromMetric(metric: TableMetric): PivotValueField {
  return {
    id: createPivotValueId(),
    metricId: metric.id,
    kind: 'calculated',
    field: metric.name,
    label: metric.name,
    agg: 'sum',
    showAs: 'value',
    numFormat: metric.numFormat ?? 'auto',
    formula: metric.formula,
    errorFallback: metric.errorFallback ?? '',
  };
}

export function countTableMetricUsages(
  workbook: WorkbookData,
  metricId: string,
): { pivots: number; charts: number; kpis: number } {
  let pivots = 0;
  let charts = 0;
  let kpis = 0;
  const checkSlots = (slots?: (import('./types').DashboardWidgetRef | null)[]) => {
    if (!slots) return;
    for (const slot of slots) {
      if (!slot) continue;
      if (slot.kind === 'inline-pivot') {
        if (slot.pivot.values.some((v) => v.metricId === metricId)) pivots++;
      } else if (slot.kind === 'inline-chart') {
        if (slot.chart.tableAggregate?.values.some((v) => v.metricId === metricId)) charts++;
      } else if (slot.kind === 'kpi') {
        const m = slot.kpi.metric;
        const sub = slot.kpi.showSubmetric ? slot.kpi.submetric : null;
        if (
          (m.sourceKind === 'table' && m.tableValue?.metricId === metricId) ||
          (sub && sub.sourceKind === 'table' && sub.tableValue?.metricId === metricId)
        ) {
          kpis++;
        }
      }
    }
  };
  for (const s of workbook.sheets) {
    for (const p of s.pivots ?? []) {
      if (p.values.some((v) => v.metricId === metricId)) pivots++;
    }
    for (const c of s.charts ?? []) {
      if (c.tableAggregate?.values.some((v) => v.metricId === metricId)) charts++;
    }
    if (s.dashboard) {
      if (s.dashboard.insights?.length) {
        for (const ins of s.dashboard.insights) checkSlots(ins.slots);
      } else {
        checkSlots(s.dashboard.slots);
      }
    }
  }
  return { pivots, charts, kpis };
}

/** Keeps snapshot formula/label/format synced on all pivot & chart values linked via metricId. */
export function syncTableMetricReferences(
  workbook: WorkbookData,
  tableId: string,
  metrics: TableMetric[],
): WorkbookData {
  const byId = new Map(metrics.map((m) => [m.id, m]));
  const syncValueList = <T extends PivotValueField>(values: T[]): { next: T[]; changed: boolean } => {
    let changed = false;
    const next = values.map((v) => {
      if (!v.metricId) return v;
      const m = byId.get(v.metricId);
      if (!m) return v;
      if (
        v.kind === 'calculated' &&
        v.field === m.name &&
        v.label === m.name &&
        v.formula === m.formula &&
        v.numFormat === (m.numFormat ?? v.numFormat) &&
        (v.errorFallback ?? '') === (m.errorFallback ?? '')
      ) {
        return v;
      }
      changed = true;
      return {
        ...v,
        kind: 'calculated' as const,
        field: m.name,
        label: m.name,
        formula: m.formula,
        ...(m.numFormat !== undefined ? { numFormat: m.numFormat } : {}),
        errorFallback: m.errorFallback ?? '',
      };
    });
    return { next, changed };
  };

  let wbChanged = false;
  const nextSheets = workbook.sheets.map((s) => {
    let sheetChanged = false;
    let nextPivots = s.pivots;
    if (s.pivots?.length) {
      let pivChanged = false;
      const mapped = s.pivots.map((p) => {
        if (p.source.kind === 'table' && p.source.tableId === tableId) {
          const synced = syncValueList(p.values);
          if (synced.changed) {
            pivChanged = true;
            return { ...p, values: synced.next };
          }
        }
        return p;
      });
      if (pivChanged) {
        nextPivots = mapped;
        sheetChanged = true;
      }
    }

    let nextCharts = s.charts;
    if (s.charts?.length) {
      let chartChanged = false;
      const mapped = s.charts.map((c) => {
        if (c.tableAggregate && c.tableAggregate.tableId === tableId) {
          const synced = syncValueList(c.tableAggregate.values);
          if (synced.changed) {
            chartChanged = true;
            return { ...c, tableAggregate: { ...c.tableAggregate, values: synced.next } };
          }
        }
        return c;
      });
      if (chartChanged) {
        nextCharts = mapped;
        sheetChanged = true;
      }
    }

    let nextDashboard = s.dashboard;
    if (s.dashboard) {
      const syncSlots = (slots: NonNullable<SheetData['dashboard']>['slots']) => {
        let changed = false;
        const next = slots.map((slot) => {
          if (!slot) return slot;
          if (
            slot.kind === 'inline-pivot' &&
            slot.pivot.source.kind === 'table' &&
            slot.pivot.source.tableId === tableId
          ) {
            const synced = syncValueList(slot.pivot.values);
            if (synced.changed) {
              changed = true;
              return { ...slot, pivot: { ...slot.pivot, values: synced.next } };
            }
          } else if (
            slot.kind === 'inline-chart' &&
            slot.chart.tableAggregate &&
            slot.chart.tableAggregate.tableId === tableId
          ) {
            const synced = syncValueList(slot.chart.tableAggregate.values);
            if (synced.changed) {
              changed = true;
              return {
                ...slot,
                chart: {
                  ...slot.chart,
                  tableAggregate: { ...slot.chart.tableAggregate, values: synced.next },
                },
              };
            }
          } else if (slot.kind === 'kpi') {
            const syncKpiCfg = (cfg: import('./types').DashboardKpiMetricConfig) => {
              if (cfg.sourceKind !== 'table' || cfg.sourceTableId !== tableId || !cfg.tableValue) {
                return { next: cfg, changed: false };
              }
              const synced = syncValueList([cfg.tableValue]);
              if (!synced.changed) return { next: cfg, changed: false };
              return { next: { ...cfg, tableValue: synced.next[0] }, changed: true };
            };
            const nextMetric = syncKpiCfg(slot.kpi.metric);
            const nextSub = slot.kpi.submetric ? syncKpiCfg(slot.kpi.submetric) : null;
            if (nextMetric.changed || nextSub?.changed) {
              changed = true;
              return {
                ...slot,
                kpi: {
                  ...slot.kpi,
                  metric: nextMetric.next,
                  ...(nextSub ? { submetric: nextSub.next } : {}),
                },
              };
            }
          }
          return slot;
        });
        return changed ? next : slots;
      };
      const syncedTop = syncSlots(s.dashboard.slots);
      let insightsChanged = false;
      const syncedInsights = s.dashboard.insights?.map((ins) => {
        const res = syncSlots(ins.slots);
        if (res !== ins.slots) {
          insightsChanged = true;
          return { ...ins, slots: res };
        }
        return ins;
      });
      if (syncedTop !== s.dashboard.slots || insightsChanged) {
        nextDashboard = {
          ...s.dashboard,
          slots: syncedTop,
          ...(insightsChanged && syncedInsights ? { insights: syncedInsights } : {}),
        };
        sheetChanged = true;
      }
    }

    if (!sheetChanged) return s;
    wbChanged = true;
    return {
      ...s,
      ...(nextPivots !== s.pivots ? { pivots: nextPivots } : {}),
      ...(nextCharts !== s.charts ? { charts: nextCharts } : {}),
      ...(nextDashboard !== s.dashboard ? { dashboard: nextDashboard } : {}),
    };
  });

  return wbChanged ? { ...workbook, sheets: nextSheets } : workbook;
}

export function getAggLabel(agg: PivotAggFn): string {
  return PIVOT_AGG_OPTIONS.find((o) => o.value === agg)?.label ?? agg.toUpperCase();
}

export function getAggShortLabel(agg: PivotAggFn): string {
  return PIVOT_AGG_OPTIONS.find((o) => o.value === agg)?.shortLabel ?? agg.toUpperCase();
}

export function getDefaultValueLabel(vf: PivotValueField): string {
  const custom = vf.label?.trim();
  const base =
    vf.kind === 'calculated'
      ? custom || vf.field.trim() || 'Calculated field'
      : custom || `${getAggLabel(vf.agg)} of ${vf.field}`;
  if (vf.showAs === 'pct_total') return `${base} (% total)`;
  if (vf.showAs === 'pct_row') return `${base} (% row)`;
  if (vf.showAs === 'pct_col') return `${base} (% col)`;
  return base;
}

export interface PivotRawCell {
  raw: EvalValue;
  display: string;
  num: number | null;
  isEmpty: boolean;
}

export interface ResolvedPivotSource {
  isMissing: boolean;
  missingReason?: string;
  isTable: boolean;
  sourceSheet: SheetData | null;
  table: SheetTable | null;
  range: NormalizedRange | null;
  label: string;
  fields: string[];
  /** Each entry maps field index -> cell info for that source row */
  rows: PivotRawCell[][];
  totalRowCount: number;
  fieldIndexByName: Map<string, number>;
}

const KEY_SEP = '\u001f';
const BLANK_LABEL = '(Blank)';

function toNumber(val: EvalValue): number | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  if (typeof val === 'boolean') return null;
  if (typeof val === 'object') return null;
  const cleaned = String(val).trim().replace(/,/g, '').replace(/^\$/, '');
  if (!cleaned) return null;
  if (cleaned.endsWith('%')) {
    const n = Number(cleaned.slice(0, -1));
    return Number.isFinite(n) ? n / 100 : null;
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

function readCell(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  row: number,
  col: number,
): PivotRawCell {
  const key = cellKey(row, col);
  const cell = sheet.cells[key];
  const ev = evaluated[key];
  if (ev !== undefined && ev !== null && ev !== '') {
    if (isErrorValue(ev)) {
      return { raw: ev, display: ev.error, num: null, isEmpty: false };
    }
    const display = formatDisplayValue(ev, cell?.style).trim();
    const num = toNumber(ev);
    return { raw: ev, display, num, isEmpty: display === '' };
  }
  const rawStr = cell?.raw ?? '';
  if (rawStr === '' || rawStr.startsWith('=')) {
    return { raw: null, display: '', num: null, isEmpty: true };
  }
  const num = toNumber(rawStr);
  const display = num !== null && cell?.style ? formatDisplayValue(num, cell.style).trim() : rawStr.trim();
  return { raw: num !== null ? num : rawStr, display, num, isEmpty: display === '' };
}

function makeUniqueFieldNames(rawNames: string[]): string[] {
  const seen = new Map<string, number>();
  return rawNames.map((raw, idx) => {
    const base = raw.trim() || `Column ${idx + 1}`;
    const lower = base.toLowerCase();
    const count = seen.get(lower) ?? 0;
    seen.set(lower, count + 1);
    if (count === 0) return base;
    let suffix = count + 1;
    while (seen.has(`${lower}_${suffix}`)) suffix++;
    const next = `${base}_${suffix}`;
    seen.set(next.toLowerCase(), 1);
    return next;
  });
}

function locateTableForSource(
  source: Extract<PivotSource, { kind: 'table' }>,
  workbook: WorkbookData,
): { sheet: SheetData; table: SheetTable } | null {
  const preferredSheet = workbook.sheets.find((s) => s.id === source.sheetId);
  if (preferredSheet) {
    const exact = preferredSheet.tables?.find((t) => t.id === source.tableId);
    if (exact) return { sheet: preferredSheet, table: exact };
  }
  for (const s of workbook.sheets) {
    const exact = s.tables?.find((t) => t.id === source.tableId);
    if (exact) return { sheet: s, table: exact };
  }
  if (source.tableName) {
    const lower = source.tableName.toLowerCase();
    for (const s of workbook.sheets) {
      const byName = s.tables?.find((t) => t.name.toLowerCase() === lower);
      if (byName) return { sheet: s, table: byName };
    }
  }
  return null;
}

export function resolvePivotSource(
  source: PivotSource,
  workbook: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): ResolvedPivotSource {
  const getEval = (sheet: SheetData): Record<string, EvalValue> => {
    const hit = evalCache?.get(sheet.id);
    if (hit) return hit;
    const vals = evaluateSheetWithSpills(sheet, workbook).values;
    evalCache?.set(sheet.id, vals);
    return vals;
  };

  if (source.kind === 'table') {
    const found = locateTableForSource(source, workbook);
    if (!found) {
      return {
        isMissing: true,
        missingReason: source.tableName
          ? `Linked table "${source.tableName}" was deleted or converted to a range.`
          : 'Linked table was deleted or converted to a range.',
        isTable: true,
        sourceSheet: null,
        table: null,
        range: null,
        label: source.tableName ? `Table: ${source.tableName} (missing)` : 'Missing table',
        fields: [],
        rows: [],
        totalRowCount: 0,
        fieldIndexByName: new Map(),
      };
    }

    const { sheet, table } = found;
    const evaluated = getEval(sheet);
    const colFields = getTableColumnFields(table, sheet, evaluated);
    const fields = colFields.map((f) => f.name);
    const bounds = getTableDataBounds(table);
    const rows: PivotRawCell[][] = [];

    if (bounds.hasDataRows) {
      for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
        const rowCells: PivotRawCell[] = [];
        let anyNonEmpty = false;
        for (const f of colFields) {
          const c = readCell(sheet, evaluated, r, f.col);
          if (!c.isEmpty) anyNonEmpty = true;
          rowCells.push(c);
        }
        // Skip completely blank trailing/spacer rows inside a table
        if (anyNonEmpty) {
          rows.push(rowCells);
        }
      }
    }

    const fieldIndexByName = new Map<string, number>();
    fields.forEach((name, idx) => {
      fieldIndexByName.set(name, idx);
      if (!fieldIndexByName.has(name.toLowerCase())) {
        fieldIndexByName.set(name.toLowerCase(), idx);
      }
    });

    return {
      isMissing: false,
      isTable: true,
      sourceSheet: sheet,
      table,
      range: table.range,
      label: `Table: ${table.name}`,
      fields,
      rows,
      totalRowCount: rows.length,
      fieldIndexByName,
    };
  }

  // Range source
  const sheet = workbook.sheets.find((s) => s.id === source.sheetId);
  if (!sheet) {
    return {
      isMissing: true,
      missingReason: 'The source sheet no longer exists.',
      isTable: false,
      sourceSheet: null,
      table: null,
      range: source.range,
      label: 'Missing sheet',
      fields: [],
      rows: [],
      totalRowCount: 0,
      fieldIndexByName: new Map(),
    };
  }

  const evaluated = getEval(sheet);
  const rNorm: NormalizedRange = {
    minRow: Math.max(0, Math.min(source.range.minRow, source.range.maxRow)),
    maxRow: Math.max(0, Math.max(source.range.minRow, source.range.maxRow)),
    minCol: Math.max(0, Math.min(source.range.minCol, source.range.maxCol)),
    maxCol: Math.max(0, Math.max(source.range.minCol, source.range.maxCol)),
  };

  const rawFieldNames: string[] = [];
  for (let c = rNorm.minCol; c <= rNorm.maxCol; c++) {
    if (source.hasHeaders) {
      const header = readCell(sheet, evaluated, rNorm.minRow, c);
      rawFieldNames.push(header.display || colIndexToLetter(c));
    } else {
      rawFieldNames.push(`Column ${colIndexToLetter(c)}`);
    }
  }
  const fields = makeUniqueFieldNames(rawFieldNames);

  const dataStart = source.hasHeaders ? rNorm.minRow + 1 : rNorm.minRow;
  const rows: PivotRawCell[][] = [];
  for (let r = dataStart; r <= rNorm.maxRow; r++) {
    const rowCells: PivotRawCell[] = [];
    let anyNonEmpty = false;
    for (let c = rNorm.minCol; c <= rNorm.maxCol; c++) {
      const cell = readCell(sheet, evaluated, r, c);
      if (!cell.isEmpty) anyNonEmpty = true;
      rowCells.push(cell);
    }
    if (anyNonEmpty) {
      rows.push(rowCells);
    }
  }

  const fieldIndexByName = new Map<string, number>();
  fields.forEach((name, idx) => {
    fieldIndexByName.set(name, idx);
    if (!fieldIndexByName.has(name.toLowerCase())) {
      fieldIndexByName.set(name.toLowerCase(), idx);
    }
  });

  return {
    isMissing: false,
    isTable: false,
    sourceSheet: sheet,
    table: null,
    range: rNorm,
    label: `${sheet.name}!${formatRangeA1(rNorm)}`,
    fields,
    rows,
    totalRowCount: rows.length,
    fieldIndexByName,
  };
}

function createPivotRowFilterContext(
  source: ResolvedPivotSource,
  rows: PivotRawCell[][],
  indices?: number[],
): PivotRowFilterContext {
  const rowCount = indices ? indices.length : rows.length;
  const getRow = (localIdx: number): PivotRawCell[] | undefined =>
    indices ? rows[indices[localIdx]] : rows[localIdx];
  return {
    rowCount,
    getCell: (localIdx, fieldName) => {
      const cIdx = getFieldIdx(source, fieldName);
      if (cIdx < 0) return null;
      return getRow(localIdx)?.[cIdx] ?? null;
    },
    aggregateMatching: (fieldName, aggFn, matchingLocalIndices) => {
      const cIdx = getFieldIdx(source, fieldName);
      if (cIdx < 0) return null;
      if (matchingLocalIndices.length === 0) {
        return aggFn === 'sum' || aggFn === 'count' || aggFn === 'counta' || aggFn === 'distinct'
          ? 0
          : null;
      }
      const cells: PivotRawCell[] = [];
      for (const localIdx of matchingLocalIndices) {
        const cell = getRow(localIdx)?.[cIdx];
        if (cell) cells.push(cell);
      }
      return aggregateCells(cells, aggFn);
    },
  };
}

function getFieldIdx(resolved: ResolvedPivotSource, name: string): number {
  const exact = resolved.fieldIndexByName.get(name);
  if (exact !== undefined) return exact;
  const ci = resolved.fieldIndexByName.get(name.toLowerCase());
  return ci !== undefined ? ci : -1;
}

function compareLabelValues(a: string, b: string): number {
  if (a === b) return 0;
  if (a === '') return 1;
  if (b === '') return -1;
  const na = Number(a.replace(/,/g, '').replace(/^\$/, ''));
  const nb = Number(b.replace(/,/g, '').replace(/^\$/, ''));
  if (Number.isFinite(na) && Number.isFinite(nb) && a.trim() !== '' && b.trim() !== '') {
    return na - nb;
  }
  return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
}

function aggregateCells(cells: PivotRawCell[], agg: PivotAggFn): number | null {
  if (agg === 'count') {
    let n = 0;
    for (const c of cells) if (c.num !== null) n++;
    return n;
  }
  if (agg === 'counta') {
    let n = 0;
    for (const c of cells) if (!c.isEmpty) n++;
    return n;
  }
  if (agg === 'distinct') {
    const s = new Set<string>();
    for (const c of cells) {
      if (!c.isEmpty) s.add(c.display.toLowerCase());
    }
    return s.size;
  }

  const nums: number[] = [];
  for (const c of cells) {
    if (c.num !== null) nums.push(c.num);
  }
  if (nums.length === 0) return null;

  if (agg === 'sum') {
    let total = 0;
    for (const n of nums) total += n;
    return total;
  }
  if (agg === 'average') {
    let total = 0;
    for (const n of nums) total += n;
    return total / nums.length;
  }
  if (agg === 'min') {
    let m = nums[0];
    for (let i = 1; i < nums.length; i++) if (nums[i] < m) m = nums[i];
    return m;
  }
  if (agg === 'max') {
    let m = nums[0];
    for (let i = 1; i < nums.length; i++) if (nums[i] > m) m = nums[i];
    return m;
  }
  if (agg === 'median') {
    const sorted = [...nums].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    return sorted.length % 2 === 0 ? (sorted[mid - 1] + sorted[mid]) / 2 : sorted[mid];
  }
  if (agg === 'product') {
    let prod = 1;
    for (const n of nums) prod *= n;
    return prod;
  }
  return null;
}

export interface PivotColHeaderCell {
  label: string;
  colSpan: number;
  isTotal?: boolean;
}

export interface PivotColDescriptor {
  key: string;
  colValues: string[];
  valueIndex: number;
  valueField: PivotValueField;
  isTotalCol: boolean;
}

export interface PivotComputedRow {
  key: string;
  rowValues: string[];
  values: (number | null)[];
  displayValues: string[];
}

export interface PivotComputationResult {
  source: ResolvedPivotSource;
  activeRowFields: string[];
  activeColFields: string[];
  activeValues: PivotValueField[];
  missingFields: string[];
  filteredRowCount: number;
  filterOptions: Record<string, string[]>;
  colHeaderRows: PivotColHeaderCell[][];
  colDescriptors: PivotColDescriptor[];
  dataRows: PivotComputedRow[];
  grandTotalRow: PivotComputedRow | null;
  hasAnyConfig: boolean;
}

export function formatPivotCellValue(val: number | null, vf: PivotValueField): string {
  if (val === null || !Number.isFinite(val)) return '';
  if (vf.showAs && vf.showAs !== 'value') {
    return `${(val * 100).toFixed(1)}%`;
  }
  const fmt = vf.numFormat ?? 'auto';
  if (fmt === 'integer') {
    return new Intl.NumberFormat(undefined, { maximumFractionDigits: 0 }).format(Math.round(val));
  }
  if (fmt === 'number') {
    return new Intl.NumberFormat(undefined, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(val);
  }
  if (fmt === 'currency') {
    return new Intl.NumberFormat(undefined, {
      style: 'currency',
      currency: 'USD',
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }).format(val);
  }
  if (fmt === 'percent') {
    return new Intl.NumberFormat(undefined, {
      style: 'percent',
      minimumFractionDigits: 1,
      maximumFractionDigits: 2,
    }).format(val);
  }
  // Auto
  if (
    vf.kind !== 'calculated' &&
    (vf.agg === 'count' || vf.agg === 'counta' || vf.agg === 'distinct')
  ) {
    return new Intl.NumberFormat(undefined, { maximumFractionDigits: 0 }).format(val);
  }
  const rounded = Math.round(val * 1e6) / 1e6;
  const isInt = Math.abs(rounded - Math.round(rounded)) < 1e-9;
  return new Intl.NumberFormat(undefined, {
    minimumFractionDigits: isInt ? 0 : 2,
    maximumFractionDigits: isInt ? 0 : 2,
  }).format(rounded);
}

export function formatPivotLabel(val: string): string {
  return val === '' ? BLANK_LABEL : val;
}

/**
 * Extracts sorted distinct display labels for each requested filter field from a resolved source.
 */
export function getPivotFilterOptions(
  source: ResolvedPivotSource,
  fields: string[],
): { filterOptions: Record<string, string[]>; missingFields: string[] } {
  const filterOptions: Record<string, string[]> = {};
  const missingFields: string[] = [];
  for (const field of fields) {
    const idx = getFieldIdx(source, field);
    if (idx < 0) {
      missingFields.push(field);
      filterOptions[field] = [];
      continue;
    }
    const distinct = new Set<string>();
    for (const row of source.rows) {
      distinct.add(row[idx]?.display ?? '');
    }
    filterOptions[field] = Array.from(distinct).sort(compareLabelValues);
  }
  return { filterOptions, missingFields };
}

export function computePivotTable(
  pivot: SheetPivotTable,
  workbook: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): PivotComputationResult {
  const source = resolvePivotSource(pivot.source, workbook, evalCache);
  const missingFieldsSet = new Set<string>();

  const { filterOptions, missingFields: missingFilterFields } = getPivotFilterOptions(
    source,
    pivot.filters.map((f) => f.field),
  );
  for (const mf of missingFilterFields) missingFieldsSet.add(mf);

  const activeRowFields: string[] = [];
  const rowFieldIndices: number[] = [];
  for (const rf of pivot.rows) {
    const idx = getFieldIdx(source, rf);
    if (idx < 0) missingFieldsSet.add(rf);
    else {
      activeRowFields.push(source.fields[idx]);
      rowFieldIndices.push(idx);
    }
  }

  const activeColFields: string[] = [];
  const colFieldIndices: number[] = [];
  for (const cf of pivot.columns) {
    const idx = getFieldIdx(source, cf);
    if (idx < 0) missingFieldsSet.add(cf);
    else {
      activeColFields.push(source.fields[idx]);
      colFieldIndices.push(idx);
    }
  }

  type CompiledValueEntry =
    | { kind: 'field'; colIdx: number }
    | { kind: 'calculated'; ast: PivotAstNode | null; hasMissingField: boolean };

  const activeValues: PivotValueField[] = [];
  const compiledValues: CompiledValueEntry[] = [];
  for (const rawVf of pivot.values) {
    const vf = source.isTable ? resolvePivotValueField(rawVf, source.table) : rawVf;
    if (vf.kind === 'calculated') {
      const parsed = parsePivotFormula(vf.formula ?? '');
      if (!parsed.ok) {
        activeValues.push(vf);
        compiledValues.push({ kind: 'calculated', ast: null, hasMissingField: false });
        continue;
      }
      let missingAny = false;
      for (const refField of parsed.referencedFields) {
        if (getFieldIdx(source, refField) < 0) {
          missingFieldsSet.add(refField);
          missingAny = true;
        }
      }
      activeValues.push(vf);
      compiledValues.push({
        kind: 'calculated',
        ast: missingAny ? null : parsed.ast,
        hasMissingField: missingAny,
      });
    } else {
      const idx = getFieldIdx(source, vf.field);
      if (idx < 0) missingFieldsSet.add(vf.field);
      else {
        activeValues.push(vf);
        compiledValues.push({ kind: 'field', colIdx: idx });
      }
    }
  }

  // Apply filters
  const activeFilterChecks = pivot.filters
    .map((f) => ({ idx: getFieldIdx(source, f.field), allowed: f.allowedValues }))
    .filter((f) => f.idx >= 0 && f.allowed !== null)
    .map((f) => ({ idx: f.idx, allowedSet: new Set(f.allowed!) }));

  const filteredRows =
    activeFilterChecks.length === 0
      ? source.rows
      : source.rows.filter((row) =>
          activeFilterChecks.every((chk) => chk.allowedSet.has(row[chk.idx]?.display ?? '')),
        );

  const hasAnyConfig =
    activeRowFields.length > 0 || activeColFields.length > 0 || activeValues.length > 0;

  if (source.isMissing || !hasAnyConfig) {
    return {
      source,
      activeRowFields,
      activeColFields,
      activeValues,
      missingFields: Array.from(missingFieldsSet),
      filteredRowCount: filteredRows.length,
      filterOptions,
      colHeaderRows: [],
      colDescriptors: [],
      dataRows: [],
      grandTotalRow: null,
      hasAnyConfig,
    };
  }

  // Collect unique row tuples and column tuples
  const rowTupleMap = new Map<string, string[]>();
  const colTupleMap = new Map<string, string[]>();
  // Bucket: rowKey -> colKey -> row indices inside filteredRows
  const buckets = new Map<string, Map<string, number[]>>();
  const rowBuckets = new Map<string, number[]>();
  const colBuckets = new Map<string, number[]>();

  const hasRows = rowFieldIndices.length > 0;
  const hasCols = colFieldIndices.length > 0;

  for (let ri = 0; ri < filteredRows.length; ri++) {
    const row = filteredRows[ri];
    const rTuple = hasRows ? rowFieldIndices.map((idx) => row[idx]?.display ?? '') : ['All'];
    const rKey = hasRows ? rTuple.join(KEY_SEP) : '__all__';
    if (!rowTupleMap.has(rKey)) rowTupleMap.set(rKey, rTuple);

    const cTuple = hasCols ? colFieldIndices.map((idx) => row[idx]?.display ?? '') : [];
    const cKey = hasCols ? cTuple.join(KEY_SEP) : '__all__';
    if (!colTupleMap.has(cKey)) colTupleMap.set(cKey, cTuple);

    let rMap = buckets.get(rKey);
    if (!rMap) {
      rMap = new Map();
      buckets.set(rKey, rMap);
    }
    let list = rMap.get(cKey);
    if (!list) {
      list = [];
      rMap.set(cKey, list);
    }
    list.push(ri);

    let rb = rowBuckets.get(rKey);
    if (!rb) {
      rb = [];
      rowBuckets.set(rKey, rb);
    }
    rb.push(ri);

    let cb = colBuckets.get(cKey);
    if (!cb) {
      cb = [];
      colBuckets.set(cKey, cb);
    }
    cb.push(ri);
  }

  // Sort helper for tuples
  const compareTuples = (a: string[], b: string[], dir: 'asc' | 'desc') => {
    const mult = dir === 'desc' ? -1 : 1;
    for (let i = 0; i < Math.min(a.length, b.length); i++) {
      const cmp = compareLabelValues(a[i], b[i]);
      if (cmp !== 0) return cmp * mult;
    }
    return 0;
  };

  const colSort: PivotColSort = pivot.sortCols ?? 'asc';
  const colKeys = Array.from(colTupleMap.keys()).sort((a, b) =>
    compareTuples(colTupleMap.get(a)!, colTupleMap.get(b)!, colSort),
  );

  // If no values configured yet, count distinct rows cleanly (or show row/col structure with no value cols)
  const effectiveValues: PivotValueField[] = activeValues;
  const includeRowTotals = pivot.showRowTotals && hasCols && effectiveValues.length > 0;
  const includeColTotals = pivot.showColTotals && hasRows && effectiveValues.length > 0;

  // Build column descriptors
  const colDescriptors: PivotColDescriptor[] = [];
  if (effectiveValues.length > 0) {
    for (const cKey of colKeys) {
      const cVals = colTupleMap.get(cKey)!;
      for (let vi = 0; vi < effectiveValues.length; vi++) {
        colDescriptors.push({
          key: `${cKey}::v${vi}`,
          colValues: cVals,
          valueIndex: vi,
          valueField: effectiveValues[vi],
          isTotalCol: false,
        });
      }
    }
    if (includeRowTotals) {
      for (let vi = 0; vi < effectiveValues.length; vi++) {
        colDescriptors.push({
          key: `__total__::v${vi}`,
          colValues: hasCols ? ['Grand Total'] : [],
          valueIndex: vi,
          valueField: effectiveValues[vi],
          isTotalCol: true,
        });
      }
    }
  }

  // Build stacked multi-level column header rows
  const colHeaderRows: PivotColHeaderCell[][] = [];
  if (effectiveValues.length > 0) {
    const depth = activeColFields.length;
    for (let level = 0; level < depth; level++) {
      const headerRow: PivotColHeaderCell[] = [];
      for (let i = 0; i < colKeys.length; i++) {
        const tuple = colTupleMap.get(colKeys[i])!;
        const label = formatPivotLabel(tuple[level] ?? '');
        const prev = headerRow[headerRow.length - 1];
        const canMerge =
          prev &&
          !prev.isTotal &&
          i > 0 &&
          (() => {
            const prevTuple = colTupleMap.get(colKeys[i - 1])!;
            for (let k = 0; k <= level; k++) {
              if ((prevTuple[k] ?? '') !== (tuple[k] ?? '')) return false;
            }
            return true;
          })();
        if (canMerge) {
          prev.colSpan += effectiveValues.length;
        } else {
          headerRow.push({ label, colSpan: effectiveValues.length });
        }
      }
      if (includeRowTotals && level === 0) {
        headerRow.push({
          label: 'Grand Total',
          colSpan: effectiveValues.length,
          isTotal: true,
        });
      } else if (includeRowTotals) {
        headerRow.push({
          label: '',
          colSpan: effectiveValues.length,
          isTotal: true,
        });
      }
      colHeaderRows.push(headerRow);
    }

    // Bottom value header row (always shown if multiple values OR no col fields OR multiple col levels)
    if (effectiveValues.length > 1 || depth === 0) {
      const valHeaderRow: PivotColHeaderCell[] = colDescriptors.map((cd) => ({
        label: getDefaultValueLabel(cd.valueField),
        colSpan: 1,
        isTotal: cd.isTotalCol,
      }));
      colHeaderRows.push(valHeaderRow);
    }
  }

  // Helper to evaluate a given bucket of row indices for a value field (standard or calculated)
  type BucketEval = { value: number | null; displayOverride?: string };
  const computeBucketValue = (indices: number[] | undefined, valueIdx: number): BucketEval => {
    const vf = effectiveValues[valueIdx];
    const compiled = compiledValues[valueIdx];
    if (compiled.kind === 'calculated') {
      const fallback = vf.errorFallback ?? '';
      if (!compiled.ast || compiled.hasMissingField) {
        return { value: null, displayOverride: fallback };
      }
      const cache = new Map<string, number | null>();
      const resolveAgg = (fieldName: string, aggFn: PivotAggFn): number | null => {
        const cacheKey = `${fieldName.toLowerCase()}::${aggFn}`;
        if (cache.has(cacheKey)) return cache.get(cacheKey)!;
        const cIdx = getFieldIdx(source, fieldName);
        let resultVal: number | null;
        if (cIdx < 0) {
          resultVal = null;
        } else if (!indices || indices.length === 0) {
          resultVal = aggFn === 'count' || aggFn === 'counta' || aggFn === 'distinct' ? 0 : null;
        } else {
          const cells = indices.map((ri) => filteredRows[ri][cIdx]);
          resultVal = aggregateCells(cells, aggFn);
        }
        cache.set(cacheKey, resultVal);
        return resultVal;
      };
      const rowContext = createPivotRowFilterContext(source, filteredRows, indices ?? []);
      const evalRes = evaluatePivotFormula(compiled.ast, resolveAgg, rowContext);
      if (!evalRes.ok) {
        return { value: null, displayOverride: fallback };
      }
      if (evalRes.displayText !== undefined) {
        return { value: null, displayOverride: evalRes.displayText };
      }
      return { value: evalRes.value };
    }

    if (!indices || indices.length === 0) {
      const agg = vf.agg;
      return {
        value: agg === 'count' || agg === 'counta' || agg === 'distinct' ? 0 : null,
      };
    }
    const cells = indices.map((ri) => filteredRows[ri][compiled.colIdx]);
    return { value: aggregateCells(cells, vf.agg) };
  };

  // Compute raw matrix values
  const allIndices = filteredRows.map((_, i) => i);
  const grandTotalsEval = effectiveValues.map((_, vi) => computeBucketValue(allIndices, vi));
  const grandTotalsByValue = grandTotalsEval.map((e) => e.value);

  const rowSort: PivotRowSort = pivot.sortRows ?? 'asc';
  let rowKeys = Array.from(rowTupleMap.keys());
  if (rowSort === 'asc' || rowSort === 'desc') {
    rowKeys.sort((a, b) => compareTuples(rowTupleMap.get(a)!, rowTupleMap.get(b)!, rowSort));
  } else if (effectiveValues.length > 0) {
    // Sort by first value field's row total
    const dir = rowSort === 'value_desc' ? -1 : 1;
    rowKeys.sort((a, b) => {
      const va = computeBucketValue(rowBuckets.get(a), 0).value;
      const vb = computeBucketValue(rowBuckets.get(b), 0).value;
      if (va === null && vb === null) return 0;
      if (va === null) return 1;
      if (vb === null) return -1;
      return (va - vb) * dir;
    });
  }

  const colTotalsEval = colKeys.map((cKey) =>
    effectiveValues.map((_, vi) => computeBucketValue(colBuckets.get(cKey), vi)),
  );

  const colKeyIndexMap = new Map<string, number>();
  colKeys.forEach((ck, i) => colKeyIndexMap.set(ck, i));

  const formatBucketResult = (
    evalRes: BucketEval,
    vf: PivotValueField,
    rowTotalForVal: number | null,
    colTotalForVal: number | null,
    grandTotalForVal: number | null,
  ): { value: number | null; display: string } => {
    const mode = vf.showAs ?? 'value';
    if (evalRes.displayOverride !== undefined) {
      return { value: null, display: evalRes.displayOverride };
    }
    if (evalRes.value === null) {
      return { value: null, display: '' };
    }
    if (mode === 'value') {
      return { value: evalRes.value, display: formatPivotCellValue(evalRes.value, vf) };
    }
    const denom =
      mode === 'pct_total'
        ? grandTotalForVal
        : mode === 'pct_row'
          ? rowTotalForVal
          : colTotalForVal;
    if (denom === null || denom === 0) {
      return {
        value: null,
        display: vf.kind === 'calculated' ? (vf.errorFallback ?? '') : '',
      };
    }
    const ratio = evalRes.value / denom;
    return { value: ratio, display: formatPivotCellValue(ratio, vf) };
  };

  const dataRows: PivotComputedRow[] = rowKeys.map((rKey) => {
    const rTuple = rowTupleMap.get(rKey)!;
    const rMap = buckets.get(rKey);
    const rowTotalsEval = effectiveValues.map((_, vi) =>
      computeBucketValue(rowBuckets.get(rKey), vi),
    );

    const values: (number | null)[] = [];
    const displayValues: string[] = [];

    for (const cd of colDescriptors) {
      const vi = cd.valueIndex;
      const vf = cd.valueField;
      if (cd.isTotalCol) {
        const res = formatBucketResult(
          rowTotalsEval[vi],
          vf,
          rowTotalsEval[vi].value,
          grandTotalsByValue[vi],
          grandTotalsByValue[vi],
        );
        values.push(res.value);
        displayValues.push(res.display);
      } else {
        const cKey = hasCols ? cd.colValues.join(KEY_SEP) : '__all__';
        const cIdx = colKeyIndexMap.get(cKey) ?? 0;
        const evalRes = computeBucketValue(rMap?.get(cKey), vi);
        const res = formatBucketResult(
          evalRes,
          vf,
          rowTotalsEval[vi].value,
          colTotalsEval[cIdx]?.[vi]?.value ?? null,
          grandTotalsByValue[vi],
        );
        values.push(res.value);
        displayValues.push(res.display);
      }
    }

    return {
      key: rKey,
      rowValues: rTuple.map(formatPivotLabel),
      values,
      displayValues,
    };
  });

  // Grand total row
  let grandTotalRow: PivotComputedRow | null = null;
  if (includeColTotals) {
    const values: (number | null)[] = [];
    const displayValues: string[] = [];
    for (const cd of colDescriptors) {
      const vi = cd.valueIndex;
      const vf = cd.valueField;
      if (cd.isTotalCol) {
        const res = formatBucketResult(
          grandTotalsEval[vi],
          vf,
          grandTotalsByValue[vi],
          grandTotalsByValue[vi],
          grandTotalsByValue[vi],
        );
        values.push(res.value);
        displayValues.push(res.display);
      } else {
        const cKey = hasCols ? cd.colValues.join(KEY_SEP) : '__all__';
        const cIdx = colKeyIndexMap.get(cKey) ?? 0;
        const colEval = colTotalsEval[cIdx]?.[vi] ?? { value: null };
        const res = formatBucketResult(
          colEval,
          vf,
          grandTotalsByValue[vi],
          colEval.value,
          grandTotalsByValue[vi],
        );
        values.push(res.value);
        displayValues.push(res.display);
      }
    }
    grandTotalRow = {
      key: '__grand_total__',
      rowValues: activeRowFields.map((_, i) => (i === 0 ? 'Grand Total' : '')),
      values,
      displayValues,
    };
  }

  return {
    source,
    activeRowFields,
    activeColFields,
    activeValues: effectiveValues,
    missingFields: Array.from(missingFieldsSet),
    filteredRowCount: filteredRows.length,
    filterOptions,
    colHeaderRows,
    colDescriptors,
    dataRows,
    grandTotalRow,
    hasAnyConfig,
  };
}

/**
 * Evaluates a draft calculated-field formula against the pivot's filtered grand-total bucket
 * for live preview and validation in the Pivot Editor.
 */
export function previewCalculatedPivotFormula(
  formula: string,
  source: ResolvedPivotSource,
  filters: SheetPivotTable['filters'],
  numFormat: NumberFormatType = 'auto',
  errorFallback = '',
): { valid: boolean; error?: string; previewText: string; isFallback?: boolean } {
  const parsed = parsePivotFormula(formula);
  if (!parsed.ok) {
    return { valid: false, error: parsed.error, previewText: '' };
  }
  const missing = parsed.referencedFields.filter((f) => getFieldIdx(source, f) < 0);
  if (missing.length > 0) {
    return {
      valid: false,
      error:
        missing.length === 1
          ? `Unknown field [${missing[0]}]`
          : `Unknown fields: ${missing.map((f) => `[${f}]`).join(', ')}`,
      previewText: '',
    };
  }
  const activeFilterChecks = filters
    .map((f) => ({ idx: getFieldIdx(source, f.field), allowed: f.allowedValues }))
    .filter((f) => f.idx >= 0 && f.allowed !== null)
    .map((f) => ({ idx: f.idx, allowedSet: new Set(f.allowed!) }));
  const filtered =
    activeFilterChecks.length === 0
      ? source.rows
      : source.rows.filter((row) =>
          activeFilterChecks.every((chk) => chk.allowedSet.has(row[chk.idx]?.display ?? '')),
        );

  const cache = new Map<string, number | null>();
  const resolveAgg = (fieldName: string, aggFn: PivotAggFn): number | null => {
    const cacheKey = `${fieldName.toLowerCase()}::${aggFn}`;
    if (cache.has(cacheKey)) return cache.get(cacheKey)!;
    const cIdx = getFieldIdx(source, fieldName);
    let val: number | null;
    if (cIdx < 0) {
      val = null;
    } else if (filtered.length === 0) {
      val = aggFn === 'count' || aggFn === 'counta' || aggFn === 'distinct' ? 0 : null;
    } else {
      val = aggregateCells(
        filtered.map((r) => r[cIdx]),
        aggFn,
      );
    }
    cache.set(cacheKey, val);
    return val;
  };

  const rowContext = createPivotRowFilterContext(source, filtered);
  const res = evaluatePivotFormula(parsed.ast, resolveAgg, rowContext);
  if (!res.ok) {
    return {
      valid: true,
      previewText: errorFallback !== '' ? errorFallback : '(blank)',
      isFallback: true,
      error: res.error,
    };
  }
  if (res.displayText !== undefined) {
    return { valid: true, previewText: res.displayText || '(blank)' };
  }
  if (res.value === null) {
    return { valid: true, previewText: '(blank)' };
  }
  const formatted = formatPivotCellValue(res.value, {
    id: '__preview__',
    field: '',
    agg: 'sum',
    kind: 'calculated',
    numFormat,
  });
  return { valid: true, previewText: formatted || '(blank)' };
}

/**
 * Converts a computed pivot table into a standalone matrix of strings (for CSV export or copying to a new sheet).
 */
export function pivotResultToMatrix(result: PivotComputationResult): string[][] {
  const rows: string[][] = [];
  const rowLabelCount = Math.max(result.activeRowFields.length, result.dataRows.length > 0 ? 1 : 0);

  if (result.colHeaderRows.length === 0) {
    if (result.activeRowFields.length > 0) {
      rows.push([...result.activeRowFields]);
      for (const dr of result.dataRows) {
        rows.push([...dr.rowValues]);
      }
    }
    return rows;
  }

  result.colHeaderRows.forEach((hRow, level) => {
    const out: string[] = [];
    for (let i = 0; i < rowLabelCount; i++) {
      out.push(
        level === result.colHeaderRows.length - 1
          ? result.activeRowFields[i] ?? ''
          : '',
      );
    }
    for (const cell of hRow) {
      out.push(cell.label);
      for (let s = 1; s < cell.colSpan; s++) {
        out.push('');
      }
    }
    rows.push(out);
  });

  for (const dr of result.dataRows) {
    rows.push([...dr.rowValues, ...dr.displayValues]);
  }
  if (result.grandTotalRow) {
    rows.push([...result.grandTotalRow.rowValues, ...result.grandTotalRow.displayValues]);
  }
  return rows;
}

export function pivotResultToSheet(result: PivotComputationResult, name: string): SheetData {
  const matrix = pivotResultToMatrix(result);
  const sheet = rowsToSheet(matrix.length > 0 ? matrix : [['']], name);
  const headerRowCount = Math.max(0, result.colHeaderRows.length);
  const colWidths: Record<number, number> = {};

  for (let r = 0; r < headerRowCount; r++) {
    const len = matrix[r]?.length ?? 0;
    for (let c = 0; c < len; c++) {
      const k = cellKey(r, c);
      const existing = sheet.cells[k];
      sheet.cells[k] = {
        raw: existing?.raw ?? '',
        style: {
          bold: true,
          bg: '#ECFDF5',
          color: '#065F46',
          ...(r === headerRowCount - 1 ? { borders: { bottom: '#0D6E52' } } : {}),
        },
      };
    }
  }

  if (result.grandTotalRow && matrix.length > 0) {
    const totR = matrix.length - 1;
    const len = matrix[totR]?.length ?? 0;
    for (let c = 0; c < len; c++) {
      const k = cellKey(totR, c);
      const existing: CellData | undefined = sheet.cells[k];
      sheet.cells[k] = {
        raw: existing?.raw ?? '',
        style: {
          bold: true,
          bg: '#F1F5F9',
          borders: { top: '#64748B' },
        },
      };
    }
  }

  // Fit column widths
  const maxCols = matrix.reduce((m, row) => Math.max(m, row.length), 0);
  for (let c = 0; c < maxCols; c++) {
    let maxLen = 8;
    for (let r = 0; r < Math.min(matrix.length, 60); r++) {
      maxLen = Math.max(maxLen, (matrix[r]?.[c] ?? '').length);
    }
    colWidths[c] = Math.min(240, Math.max(96, Math.round(maxLen * 7.8 + 24)));
  }
  sheet.colWidths = colWidths;
  sheet.frozenRows = headerRowCount;
  return sheet;
}

export function getPivotBounds(pivot: SheetPivotTable): NormalizedRange {
  if (pivot.lastBounds) return pivot.lastBounds;
  return {
    minRow: pivot.anchor.row,
    maxRow: pivot.anchor.row,
    minCol: pivot.anchor.col,
    maxCol: pivot.anchor.col,
  };
}

export function pivotRangesOverlap(a: NormalizedRange, b: NormalizedRange): boolean {
  return a.minRow <= b.maxRow && a.maxRow >= b.minRow && a.minCol <= b.maxCol && a.maxCol >= b.minCol;
}

export function findPivotAt(
  pivots: SheetPivotTable[] | undefined,
  row: number,
  col: number,
): SheetPivotTable | undefined {
  if (!pivots || pivots.length === 0) return undefined;
  return pivots.find((p) => {
    const b = getPivotBounds(p);
    return row >= b.minRow && row <= b.maxRow && col >= b.minCol && col <= b.maxCol;
  });
}

export function suggestPivotAnchor(
  sheet: SheetData,
  selection: NormalizedRange | null,
  preferredTable?: SheetTable | null,
): CellAddress {
  // If user clicked a single empty cell outside tables and other pivots, prefer it
  if (
    selection &&
    selection.minRow === selection.maxRow &&
    selection.minCol === selection.maxCol
  ) {
    const k = cellKey(selection.minRow, selection.minCol);
    const cellEmpty = !sheet.cells[k]?.raw?.trim();
    const inTable = sheet.tables?.some(
      (t) =>
        selection.minRow >= t.range.minRow &&
        selection.minRow <= t.range.maxRow &&
        selection.minCol >= t.range.minCol &&
        selection.minCol <= t.range.maxCol,
    );
    const inPivot = Boolean(findPivotAt(sheet.pivots, selection.minRow, selection.minCol));
    if (cellEmpty && !inTable && !inPivot) {
      return { row: selection.minRow, col: selection.minCol };
    }
  }

  // Otherwise suggest 2 columns to the right of the rightmost used content/table/pivot on row 0
  let maxUsedCol = -1;
  if (preferredTable) {
    maxUsedCol = Math.max(maxUsedCol, preferredTable.range.maxCol);
  }
  for (const t of sheet.tables ?? []) {
    maxUsedCol = Math.max(maxUsedCol, t.range.maxCol);
  }
  for (const p of sheet.pivots ?? []) {
    maxUsedCol = Math.max(maxUsedCol, getPivotBounds(p).maxCol);
  }
  for (const k of Object.keys(sheet.cells)) {
    const raw = sheet.cells[k]?.raw;
    if (!raw || raw.trim() === '') continue;
    const m = k.match(/^([A-Za-z]+)(\d+)$/);
    if (!m) continue;
    let c = 0;
    const upper = m[1].toUpperCase();
    for (let i = 0; i < upper.length; i++) c = c * 26 + (upper.charCodeAt(i) - 64);
    maxUsedCol = Math.max(maxUsedCol, c - 1);
  }

  if (maxUsedCol < 0) return { row: 0, col: 0 };
  return { row: 0, col: maxUsedCol + 2 };
}

/**
 * Picks a safe default anchor for pasting a copy of `pivot` onto `sheet`.
 * Never clamps onto the original pivot (syncAllPivotsInWorkbook expands sheet
 * dimensions automatically) and checks the full projected footprint for overlap.
 */
export function suggestPivotCopyAnchor(
  sheet: SheetData,
  pivot: SheetPivotTable,
): CellAddress {
  if (!pivot.lastBounds) {
    return suggestPivotAnchor(sheet, null, null);
  }
  const rowSpan = Math.max(0, pivot.lastBounds.maxRow - pivot.lastBounds.minRow);
  const colSpan = Math.max(0, pivot.lastBounds.maxCol - pivot.lastBounds.minCol);
  const check = (candidate: CellAddress) =>
    checkPivotDestinationOverlap(sheet, candidate, undefined, {
      minRow: candidate.row,
      maxRow: candidate.row + rowSpan,
      minCol: candidate.col,
      maxCol: candidate.col + colSpan,
    });

  const rightCandidate: CellAddress = {
    row: pivot.lastBounds.minRow,
    col: pivot.lastBounds.maxCol + 2,
  };
  const rightCheck = check(rightCandidate);
  if (!rightCheck.overlapsPivot && !rightCheck.hasExistingData) {
    return rightCandidate;
  }

  const belowCandidate: CellAddress = {
    row: pivot.lastBounds.maxRow + 2,
    col: pivot.lastBounds.minCol,
  };
  const belowCheck = check(belowCandidate);
  if (!belowCheck.overlapsPivot && !belowCheck.hasExistingData) {
    return belowCandidate;
  }

  const sheetEdgeCandidate = suggestPivotAnchor(sheet, null, null);
  if (!check(sheetEdgeCandidate).overlapsPivot) {
    return sheetEdgeCandidate;
  }
  if (!rightCheck.overlapsPivot) return rightCandidate;
  if (!belowCheck.overlapsPivot) return belowCandidate;
  return sheetEdgeCandidate;
}

export function checkPivotDestinationOverlap(
  sheet: SheetData,
  anchor: CellAddress,
  excludePivotId?: string,
  bounds?: NormalizedRange,
): { overlapsPivot?: SheetPivotTable; hasExistingData: boolean } {
  const target: NormalizedRange = bounds ?? {
    minRow: anchor.row,
    maxRow: anchor.row,
    minCol: anchor.col,
    maxCol: anchor.col,
  };

  const overlapsPivot = (sheet.pivots ?? []).find(
    (p) => p.id !== excludePivotId && pivotRangesOverlap(getPivotBounds(p), target),
  );

  // Exclude cells currently owned by the pivot being moved
  const selfBounds = excludePivotId
    ? sheet.pivots?.find((p) => p.id === excludePivotId)?.lastBounds
    : undefined;

  let hasExistingData = false;
  for (let r = target.minRow; r <= target.maxRow && !hasExistingData; r++) {
    for (let c = target.minCol; c <= target.maxCol; c++) {
      if (
        selfBounds &&
        r >= selfBounds.minRow &&
        r <= selfBounds.maxRow &&
        c >= selfBounds.minCol &&
        c <= selfBounds.maxCol
      ) {
        continue;
      }
      const raw = sheet.cells[cellKey(r, c)]?.raw;
      if (raw && raw.trim() !== '') {
        hasExistingData = true;
        break;
      }
    }
  }

  return { overlapsPivot, hasExistingData };
}

function getStyleForPivotValue(vf: PivotValueField): CellStyle {
  const base: CellStyle = { align: 'right' };
  if (vf.showAs && vf.showAs !== 'value') {
    return { ...base, numFormat: 'percent', decimals: 1 };
  }
  const fmt = vf.numFormat ?? 'auto';
  if (fmt === 'currency') return { ...base, numFormat: 'currency', decimals: 2 };
  if (fmt === 'percent') return { ...base, numFormat: 'percent', decimals: 1 };
  if (fmt === 'integer') return { ...base, numFormat: 'integer' };
  if (fmt === 'number') return { ...base, numFormat: 'number', decimals: 2 };
  if (
    vf.kind !== 'calculated' &&
    (vf.agg === 'count' || vf.agg === 'counta' || vf.agg === 'distinct')
  ) {
    return { ...base, numFormat: 'integer' };
  }
  return { ...base, numFormat: 'auto' };
}

function numericRawString(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return '';
  const rounded = Math.round(val * 1e10) / 1e10;
  return String(rounded);
}

/**
 * Builds the exact worksheet cell matrix (real numbers + CellStyle formatting) for a pivot table.
 * Real numeric cell values allow charts and formulas to reference pivot output natively.
 */
export function buildPivotCellDataMatrix(
  pivot: SheetPivotTable,
  result: PivotComputationResult,
): CellData[][] {
  if (result.source.isMissing) {
    return [
      [
        {
          raw: `⚠ ${pivot.name}: Source missing`,
          style: {
            italic: true,
            bold: true,
            bg: '#FEF2F2',
            color: '#991B1B',
            borders: {
              top: '#EF4444',
              bottom: '#EF4444',
              left: '#EF4444',
              right: '#EF4444',
            },
          },
        },
      ],
    ];
  }

  if (!result.hasAnyConfig) {
    return [
      [
        {
          raw: `Pivot: ${pivot.name} (click to configure)`,
          style: {
            italic: true,
            bold: true,
            bg: '#ECFDF5',
            color: '#065F46',
            borders: {
              top: '#0D6E52',
              bottom: '#0D6E52',
              left: '#0D6E52',
              right: '#0D6E52',
            },
          },
        },
      ],
    ];
  }

  const rows: CellData[][] = [];
  const rowLabelCount = Math.max(
    result.activeRowFields.length,
    result.dataRows.length > 0 && result.activeColFields.length === 0 && result.activeValues.length > 0
      ? 1
      : 0,
  );
  const rowHeaders =
    result.activeRowFields.length > 0
      ? result.activeRowFields
      : rowLabelCount === 1
        ? ['Summary']
        : [];

  // Header rows
  if (result.colHeaderRows.length > 0) {
    result.colHeaderRows.forEach((hRow, level) => {
      const isBottomHeader = level === result.colHeaderRows.length - 1;
      const out: CellData[] = [];
      for (let i = 0; i < rowLabelCount; i++) {
        out.push({
          raw: isBottomHeader ? rowHeaders[i] ?? '' : '',
          style: {
            bold: true,
            bg: '#ECFDF5',
            color: '#065F46',
            align: 'left',
            ...(isBottomHeader ? { borders: { bottom: '#0D6E52' } } : {}),
            ...(i === rowLabelCount - 1
              ? {
                  borders: {
                    ...(isBottomHeader ? { bottom: '#0D6E52' } : {}),
                    right: '#A7F3D0',
                  },
                }
              : {}),
          },
        });
      }
      for (const cell of hRow) {
        for (let s = 0; s < cell.colSpan; s++) {
          const isTotal = Boolean(cell.isTotal);
          out.push({
            raw: s === 0 ? cell.label : '',
            style: {
              bold: true,
              bg: isTotal ? '#F1F5F9' : '#ECFDF5',
              color: isTotal ? '#1E293B' : '#065F46',
              align: cell.colSpan > 1 ? 'center' : 'right',
              borders: {
                ...(isBottomHeader ? { bottom: isTotal ? '#475569' : '#0D6E52' } : {}),
                ...(s === 0 && isTotal ? { left: '#94A3B8' } : {}),
              },
            },
          });
        }
      }
      rows.push(out);
    });
  } else if (rowHeaders.length > 0) {
    rows.push(
      rowHeaders.map((rh) => ({
        raw: rh,
        style: {
          bold: true,
          bg: '#ECFDF5',
          color: '#065F46',
          align: 'left',
          borders: { bottom: '#0D6E52' },
        },
      })),
    );
  }

  // Handle empty filtered data rows cleanly
  if (result.dataRows.length === 0) {
    const colCount = Math.max(1, rowLabelCount + result.colDescriptors.length);
    const emptyRow: CellData[] = [];
    for (let i = 0; i < colCount; i++) {
      emptyRow.push({
        raw: i === 0 ? '(No matching rows)' : '',
        style: { italic: true, color: '#64748B', bg: '#F8FAFC' },
      });
    }
    rows.push(emptyRow);
    return rows;
  }

  // Data rows
  result.dataRows.forEach((dr, ri) => {
    const isStripe = ri % 2 === 1;
    const out: CellData[] = [];
    for (let ci = 0; ci < rowLabelCount; ci++) {
      const label = dr.rowValues[ci] ?? '';
      out.push({
        raw: label,
        style: {
          bg: isStripe ? '#F8FAFC' : '#FFFFFF',
          color: label === '(Blank)' ? '#94A3B8' : '#0F172A',
          italic: label === '(Blank)',
          align: 'left',
          ...(ci === rowLabelCount - 1 ? { borders: { right: '#E2E8F0' } } : {}),
        },
      });
    }
    for (let vi = 0; vi < result.colDescriptors.length; vi++) {
      const cd = result.colDescriptors[vi];
      const valStyle = getStyleForPivotValue(cd.valueField);
      const isTotal = cd.isTotalCol;
      const numVal = dr.values[vi];
      const cellRaw =
        numVal !== null ? numericRawString(numVal) : dr.displayValues[vi] ?? '';
      out.push({
        raw: cellRaw,
        style: {
          ...valStyle,
          bold: isTotal,
          bg: isTotal ? '#F1F5F9' : isStripe ? '#F8FAFC' : '#FFFFFF',
          color: isTotal ? '#0F172A' : '#1E293B',
          ...(isTotal ? { borders: { left: '#94A3B8' } } : {}),
        },
      });
    }
    rows.push(out);
  });

  // Grand total row
  if (result.grandTotalRow) {
    const out: CellData[] = [];
    for (let ci = 0; ci < rowLabelCount; ci++) {
      out.push({
        raw: result.grandTotalRow.rowValues[ci] ?? '',
        style: {
          bold: true,
          bg: '#F1F5F9',
          color: '#0F172A',
          align: 'left',
          borders: {
            top: '#475569',
            ...(ci === rowLabelCount - 1 ? { right: '#94A3B8' } : {}),
          },
        },
      });
    }
    for (let vi = 0; vi < result.colDescriptors.length; vi++) {
      const cd = result.colDescriptors[vi];
      const valStyle = getStyleForPivotValue(cd.valueField);
      const isTotal = cd.isTotalCol;
      const numVal = result.grandTotalRow.values[vi];
      const cellRaw =
        numVal !== null ? numericRawString(numVal) : result.grandTotalRow.displayValues[vi] ?? '';
      out.push({
        raw: cellRaw,
        style: {
          ...valStyle,
          bold: true,
          bg: isTotal ? '#E2E8F0' : '#F1F5F9',
          color: '#0F172A',
          borders: {
            top: '#475569',
            ...(isTotal ? { left: '#94A3B8' } : {}),
          },
        },
      });
    }
    rows.push(out);
  }

  return rows;
}

function cellDataEqual(a: CellData | undefined, b: CellData): boolean {
  if (!a) return false;
  if (a.raw !== b.raw) return false;
  const sa = a.style;
  const sb = b.style;
  if (!sa && !sb) return true;
  if (!sa || !sb) return false;
  return (
    sa.bold === sb.bold &&
    sa.italic === sb.italic &&
    sa.align === sb.align &&
    sa.bg === sb.bg &&
    sa.color === sb.color &&
    sa.numFormat === sb.numFormat &&
    sa.decimals === sb.decimals &&
    sa.borders?.top === sb.borders?.top &&
    sa.borders?.bottom === sb.borders?.bottom &&
    sa.borders?.left === sb.borders?.left &&
    sa.borders?.right === sb.borders?.right
  );
}

function boundsEqual(a: NormalizedRange | undefined, b: NormalizedRange): boolean {
  if (!a) return false;
  return (
    a.minRow === b.minRow &&
    a.maxRow === b.maxRow &&
    a.minCol === b.minCol &&
    a.maxCol === b.maxCol
  );
}

/**
 * Removes a pivot table from its owning sheet and clears all cells it populated.
 */
export function clearPivotFromSheet(sheet: SheetData, pivotId: string): SheetData {
  const target = sheet.pivots?.find((p) => p.id === pivotId);
  if (!target) return sheet;
  const remainingPivots = (sheet.pivots ?? []).filter((p) => p.id !== pivotId);
  const nextCells = { ...sheet.cells };
  if (target.lastBounds) {
    const otherBounds = remainingPivots.map((p) => getPivotBounds(p));
    for (let r = target.lastBounds.minRow; r <= target.lastBounds.maxRow; r++) {
      for (let c = target.lastBounds.minCol; c <= target.lastBounds.maxCol; c++) {
        const protectedByOther = otherBounds.some(
          (b) => r >= b.minRow && r <= b.maxRow && c >= b.minCol && c <= b.maxCol,
        );
        if (!protectedByOther) {
          delete nextCells[cellKey(r, c)];
        }
      }
    }
  }
  return {
    ...sheet,
    cells: nextCells,
    pivots: remainingPivots.length > 0 ? remainingPivots : undefined,
  };
}

/**
 * Shifts pivot table anchors, rendered bounds, and range-based sources when a column
 * is inserted at `insertAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `pivots` array if nothing changes.
 */
export function shiftPivotsOnInsertCol(
  pivots: SheetPivotTable[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  insertAt: number,
  count = 1,
): SheetPivotTable[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!pivots || pivots.length === 0 || n === 0) return pivots;
  let changed = false;
  const next = pivots.map((pivot) => {
    let nextAnchor = pivot.anchor;
    let nextLastBounds = pivot.lastBounds;
    let nextSource = pivot.source;
    let pivotChanged = false;

    if (ownerSheetId === affectedSheetId) {
      if (insertAt <= pivot.anchor.col) {
        nextAnchor = { row: pivot.anchor.row, col: pivot.anchor.col + n };
        pivotChanged = true;
      }
      if (pivot.lastBounds && insertAt <= pivot.lastBounds.maxCol) {
        nextLastBounds = {
          ...pivot.lastBounds,
          minCol:
            insertAt <= pivot.lastBounds.minCol
              ? pivot.lastBounds.minCol + n
              : pivot.lastBounds.minCol,
          maxCol: pivot.lastBounds.maxCol + n,
        };
        pivotChanged = true;
      }
    }

    if (
      pivot.source.kind === 'range' &&
      pivot.source.sheetId === affectedSheetId &&
      insertAt <= pivot.source.range.maxCol
    ) {
      const r = pivot.source.range;
      nextSource = {
        ...pivot.source,
        range: {
          minRow: r.minRow,
          maxRow: r.maxRow,
          minCol: insertAt <= r.minCol ? r.minCol + n : r.minCol,
          maxCol: r.maxCol + n,
        },
      };
      pivotChanged = true;
    }

    if (!pivotChanged) return pivot;
    changed = true;
    return {
      ...pivot,
      anchor: nextAnchor,
      lastBounds: nextLastBounds,
      source: nextSource,
    };
  });
  return changed ? next : pivots;
}

/**
 * Shifts pivot table anchors, rendered bounds, and range-based sources when a column
 * is deleted at `delAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `pivots` array if nothing changes.
 */
export function shiftPivotsOnDeleteCol(
  pivots: SheetPivotTable[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  delAt: number,
): SheetPivotTable[] | undefined {
  if (!pivots || pivots.length === 0) return pivots;
  let changed = false;
  const next = pivots.map((pivot) => {
    let nextAnchor = pivot.anchor;
    let nextLastBounds = pivot.lastBounds;
    let nextSource = pivot.source;
    let pivotChanged = false;

    if (ownerSheetId === affectedSheetId) {
      if (delAt < pivot.anchor.col) {
        nextAnchor = { row: pivot.anchor.row, col: pivot.anchor.col - 1 };
        pivotChanged = true;
      }
      if (pivot.lastBounds && delAt <= pivot.lastBounds.maxCol) {
        const minCol =
          delAt < pivot.lastBounds.minCol
            ? pivot.lastBounds.minCol - 1
            : pivot.lastBounds.minCol;
        const maxCol = pivot.lastBounds.maxCol - 1;
        nextLastBounds =
          maxCol >= minCol ? { ...pivot.lastBounds, minCol, maxCol } : undefined;
        pivotChanged = true;
      }
    }

    if (
      pivot.source.kind === 'range' &&
      pivot.source.sheetId === affectedSheetId &&
      delAt <= pivot.source.range.maxCol
    ) {
      const r = pivot.source.range;
      if (delAt === r.minCol && delAt === r.maxCol) {
        const col = Math.max(0, r.minCol > 0 ? r.minCol - 1 : 0);
        nextSource = {
          ...pivot.source,
          range: { minRow: r.minRow, maxRow: r.maxRow, minCol: col, maxCol: col },
        };
      } else {
        nextSource = {
          ...pivot.source,
          range: {
            minRow: r.minRow,
            maxRow: r.maxRow,
            minCol: delAt < r.minCol ? r.minCol - 1 : r.minCol,
            maxCol: r.maxCol - 1,
          },
        };
      }
      pivotChanged = true;
    }

    if (!pivotChanged) return pivot;
    changed = true;
    return {
      ...pivot,
      anchor: nextAnchor,
      lastBounds: nextLastBounds,
      source: nextSource,
    };
  });
  return changed ? next : pivots;
}

/**
 * Shifts pivot table anchors, rendered bounds, and range-based sources when a row
 * is inserted at `insertAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `pivots` array if nothing changes.
 */
export function shiftPivotsOnInsertRow(
  pivots: SheetPivotTable[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  insertAt: number,
  count = 1,
): SheetPivotTable[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!pivots || pivots.length === 0 || n === 0) return pivots;
  let changed = false;
  const next = pivots.map((pivot) => {
    let nextAnchor = pivot.anchor;
    let nextLastBounds = pivot.lastBounds;
    let nextSource = pivot.source;
    let pivotChanged = false;

    if (ownerSheetId === affectedSheetId) {
      if (insertAt <= pivot.anchor.row) {
        nextAnchor = { row: pivot.anchor.row + n, col: pivot.anchor.col };
        pivotChanged = true;
      }
      if (pivot.lastBounds && insertAt <= pivot.lastBounds.maxRow) {
        nextLastBounds = {
          ...pivot.lastBounds,
          minRow:
            insertAt <= pivot.lastBounds.minRow
              ? pivot.lastBounds.minRow + n
              : pivot.lastBounds.minRow,
          maxRow: pivot.lastBounds.maxRow + n,
        };
        pivotChanged = true;
      }
    }

    if (
      pivot.source.kind === 'range' &&
      pivot.source.sheetId === affectedSheetId &&
      insertAt <= pivot.source.range.maxRow
    ) {
      const r = pivot.source.range;
      nextSource = {
        ...pivot.source,
        range: {
          minRow: insertAt <= r.minRow ? r.minRow + n : r.minRow,
          maxRow: r.maxRow + n,
          minCol: r.minCol,
          maxCol: r.maxCol,
        },
      };
      pivotChanged = true;
    }

    if (!pivotChanged) return pivot;
    changed = true;
    return {
      ...pivot,
      anchor: nextAnchor,
      lastBounds: nextLastBounds,
      source: nextSource,
    };
  });
  return changed ? next : pivots;
}

/**
 * Shifts pivot table anchors, rendered bounds, and range-based sources when a row
 * is deleted at `delAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `pivots` array if nothing changes.
 */
export function shiftPivotsOnDeleteRow(
  pivots: SheetPivotTable[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  delAt: number,
): SheetPivotTable[] | undefined {
  if (!pivots || pivots.length === 0) return pivots;
  let changed = false;
  const next = pivots.map((pivot) => {
    let nextAnchor = pivot.anchor;
    let nextLastBounds = pivot.lastBounds;
    let nextSource = pivot.source;
    let pivotChanged = false;

    if (ownerSheetId === affectedSheetId) {
      if (delAt < pivot.anchor.row) {
        nextAnchor = { row: pivot.anchor.row - 1, col: pivot.anchor.col };
        pivotChanged = true;
      }
      if (pivot.lastBounds && delAt <= pivot.lastBounds.maxRow) {
        const minRow =
          delAt < pivot.lastBounds.minRow
            ? pivot.lastBounds.minRow - 1
            : pivot.lastBounds.minRow;
        const maxRow = pivot.lastBounds.maxRow - 1;
        nextLastBounds =
          maxRow >= minRow ? { ...pivot.lastBounds, minRow, maxRow } : undefined;
        pivotChanged = true;
      }
    }

    if (
      pivot.source.kind === 'range' &&
      pivot.source.sheetId === affectedSheetId &&
      delAt <= pivot.source.range.maxRow
    ) {
      const r = pivot.source.range;
      if (delAt === r.minRow && delAt === r.maxRow) {
        const row = Math.max(0, r.minRow > 0 ? r.minRow - 1 : 0);
        nextSource = {
          ...pivot.source,
          range: { minRow: row, maxRow: row, minCol: r.minCol, maxCol: r.maxCol },
        };
      } else {
        nextSource = {
          ...pivot.source,
          range: {
            minRow: delAt < r.minRow ? r.minRow - 1 : r.minRow,
            maxRow: r.maxRow - 1,
            minCol: r.minCol,
            maxCol: r.maxCol,
          },
        };
      }
      pivotChanged = true;
    }

    if (!pivotChanged) return pivot;
    changed = true;
    return {
      ...pivot,
      anchor: nextAnchor,
      lastBounds: nextLastBounds,
      source: nextSource,
    };
  });
  return changed ? next : pivots;
}

/**
 * Recomputes and materializes every pivot table in the workbook directly into its worksheet cells.
 * Pure and reference-stable: returns the exact same `wb` object if no pivot cells or bounds changed.
 */
export function syncAllPivotsInWorkbook(wb: WorkbookData): WorkbookData {
  const hasAnyPivot = wb.sheets.some((s) => s.pivots && s.pivots.length > 0);
  if (!hasAnyPivot) return wb;

  const evalCache = new Map<string, Record<string, EvalValue>>();
  let wbChanged = false;

  const nextSheets = wb.sheets.map((sheet) => {
    const pivots = sheet.pivots;
    if (!pivots || pivots.length === 0) return sheet;

    // Precompute all pivot matrices & new bounds first so we never erase another pivot's new cells
    const plans = pivots.map((pivot) => {
      const result = computePivotTable(pivot, wb, evalCache);
      const matrix = buildPivotCellDataMatrix(pivot, result);
      const numRows = Math.max(1, matrix.length);
      const numCols = Math.max(
        1,
        matrix.reduce((m, row) => Math.max(m, row.length), 0),
      );
      const newBounds: NormalizedRange = {
        minRow: pivot.anchor.row,
        maxRow: pivot.anchor.row + numRows - 1,
        minCol: pivot.anchor.col,
        maxCol: pivot.anchor.col + numCols - 1,
      };
      return { pivot, matrix, newBounds };
    });

    // Check if anything actually changed before cloning sheet.cells
    let sheetDirty = false;
    for (const { pivot, matrix, newBounds } of plans) {
      if (!boundsEqual(pivot.lastBounds, newBounds)) {
        sheetDirty = true;
        break;
      }
      for (let dr = 0; dr < matrix.length && !sheetDirty; dr++) {
        const row = matrix[dr];
        for (let dc = 0; dc < row.length; dc++) {
          const k = cellKey(newBounds.minRow + dr, newBounds.minCol + dc);
          if (!cellDataEqual(sheet.cells[k], row[dc])) {
            sheetDirty = true;
            break;
          }
        }
      }
      if (sheetDirty) break;
    }

    if (!sheetDirty) return sheet;

    wbChanged = true;
    const nextCells: Record<string, CellData> = { ...sheet.cells };
    const nextColWidths: Record<number, number> = { ...sheet.colWidths };
    let nextRowCount = sheet.rowCount;
    let nextColCount = sheet.colCount;
    const claimedKeys = new Set<string>();

    // First clear stale cells from old bounds that are NOT inside any pivot's new bounds
    const allNewBounds = plans.map((pl) => pl.newBounds);
    for (const { pivot } of plans) {
      const old = pivot.lastBounds;
      if (!old) continue;
      for (let r = old.minRow; r <= old.maxRow; r++) {
        for (let c = old.minCol; c <= old.maxCol; c++) {
          const insideAnyNew = allNewBounds.some(
            (nb) => r >= nb.minRow && r <= nb.maxRow && c >= nb.minCol && c <= nb.maxCol,
          );
          if (!insideAnyNew) {
            delete nextCells[cellKey(r, c)];
          }
        }
      }
    }

    // Write each pivot table matrix (skip cells already claimed by an earlier pivot to prevent corruption)
    const nextPivots: SheetPivotTable[] = plans.map(({ pivot, matrix, newBounds }) => {
      nextRowCount = Math.max(nextRowCount, newBounds.maxRow + 5);
      nextColCount = Math.max(nextColCount, newBounds.maxCol + 3);

      for (let dr = 0; dr < matrix.length; dr++) {
        const row = matrix[dr];
        for (let dc = 0; dc < row.length; dc++) {
          const r = newBounds.minRow + dr;
          const c = newBounds.minCol + dc;
          const k = cellKey(r, c);
          if (claimedKeys.has(k)) continue;
          claimedKeys.add(k);
          nextCells[k] = row[dc];
          // Gently ensure readable column width without shrinking manual widths
          const textLen = Math.max(row[dc].raw.length, 6);
          const minNeeded = Math.min(220, Math.max(92, Math.round(textLen * 7.5 + 24)));
          if ((nextColWidths[c] ?? 0) < minNeeded && !boundsEqual(pivot.lastBounds, newBounds)) {
            nextColWidths[c] = minNeeded;
          }
        }
      }

      return { ...pivot, lastBounds: newBounds };
    });

    return {
      ...sheet,
      rowCount: nextRowCount,
      colCount: nextColCount,
      cells: nextCells,
      colWidths: nextColWidths,
      pivots: nextPivots,
    };
  });

  if (!wbChanged) return wb;
  return { ...wb, sheets: nextSheets };
}

