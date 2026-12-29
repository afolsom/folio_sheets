import { cellKey } from './formulaEngine';
import {
  PIVOT_AGG_OPTIONS,
  computePivotTable,
  createPivotValueId,
  resolvePivotValueField,
} from './pivotTableUtils';
import {
  formatRangeA1,
  getTableColumnFields,
  getTableDataBounds,
  type ResolvedTableLocation,
} from './tableUtils';
import type {
  DashboardKpi,
  DashboardKpiAccent,
  DashboardKpiFunction,
  DashboardKpiMetricConfig,
  DashboardKpiNumberFormat,
  EvalValue,
  NormalizedRange,
  NumberFormatType,
  PivotAggFn,
  PivotValueField,
  SheetData,
  SheetPivotTable,
  SheetTable,
  WorkbookData,
} from './types';

const NUMBER_FORMAT_CACHE = new Map<string, Intl.NumberFormat>();

export interface KpiFunctionMeta {
  id: DashboardKpiFunction;
  label: string;
  shortLabel: string;
  description: string;
  numericOnly: boolean;
}

export const KPI_FUNCTIONS: KpiFunctionMeta[] = [
  { id: 'sum', label: 'Sum', shortLabel: 'SUM', description: 'Total of numeric values', numericOnly: true },
  { id: 'average', label: 'Average', shortLabel: 'AVG', description: 'Mean of numeric values', numericOnly: true },
  { id: 'count', label: 'Count (numbers)', shortLabel: 'COUNT', description: 'Number of numeric cells', numericOnly: true },
  { id: 'counta', label: 'Count (non-empty)', shortLabel: 'COUNTA', description: 'Number of non-blank cells', numericOnly: false },
  { id: 'min', label: 'Minimum', shortLabel: 'MIN', description: 'Smallest numeric value', numericOnly: true },
  { id: 'max', label: 'Maximum', shortLabel: 'MAX', description: 'Largest numeric value', numericOnly: true },
  { id: 'median', label: 'Median', shortLabel: 'MEDIAN', description: 'Middle numeric value', numericOnly: true },
  { id: 'first', label: 'First value', shortLabel: 'FIRST', description: 'First non-blank cell', numericOnly: false },
  { id: 'last', label: 'Last value', shortLabel: 'LAST', description: 'Last non-blank cell', numericOnly: false },
];

export interface KpiFormatMeta {
  id: DashboardKpiNumberFormat;
  label: string;
  example: string;
}

export const KPI_FORMATS: KpiFormatMeta[] = [
  { id: 'auto', label: 'Auto', example: '1,234.56' },
  { id: 'number', label: 'Number', example: '1,234.50' },
  { id: 'integer', label: 'Integer', example: '1,235' },
  { id: 'currency', label: 'Currency', example: '$1,234.50' },
  { id: 'percent', label: 'Percent', example: '24.5%' },
  { id: 'compact', label: 'Compact', example: '1.2M' },
];

export interface KpiAccentTheme {
  id: DashboardKpiAccent;
  label: string;
  swatch: string;
  barHex: string;
  valueLightHex: string;
  valueDarkHex: string;
  tintLightHex: string;
  tintDarkHex: string;
  badgeTextLightHex: string;
  badgeTextDarkHex: string;
}

export const KPI_ACCENTS: Record<DashboardKpiAccent, KpiAccentTheme> = {
  emerald: {
    id: 'emerald',
    label: 'Emerald',
    swatch: '#0D6E52',
    barHex: '#0D6E52',
    valueLightHex: '#065F46',
    valueDarkHex: '#6EE7B7',
    tintLightHex: '#ECFDF5',
    tintDarkHex: 'rgba(16, 185, 129, 0.14)',
    badgeTextLightHex: '#065F46',
    badgeTextDarkHex: '#6EE7B7',
  },
  ocean: {
    id: 'ocean',
    label: 'Ocean',
    swatch: '#0369A1',
    barHex: '#0284C7',
    valueLightHex: '#075985',
    valueDarkHex: '#7DD3FC',
    tintLightHex: '#F0F9FF',
    tintDarkHex: 'rgba(14, 165, 233, 0.14)',
    badgeTextLightHex: '#0369A1',
    badgeTextDarkHex: '#7DD3FC',
  },
  amber: {
    id: 'amber',
    label: 'Amber',
    swatch: '#B45309',
    barHex: '#D97706',
    valueLightHex: '#92400E',
    valueDarkHex: '#FCD34D',
    tintLightHex: '#FFFBEB',
    tintDarkHex: 'rgba(245, 158, 11, 0.14)',
    badgeTextLightHex: '#B45309',
    badgeTextDarkHex: '#FCD34D',
  },
  rose: {
    id: 'rose',
    label: 'Rose',
    swatch: '#BE123C',
    barHex: '#E11D48',
    valueLightHex: '#9F1239',
    valueDarkHex: '#FDA4AF',
    tintLightHex: '#FFF1F2',
    tintDarkHex: 'rgba(244, 63, 94, 0.14)',
    badgeTextLightHex: '#BE123C',
    badgeTextDarkHex: '#FDA4AF',
  },
  slate: {
    id: 'slate',
    label: 'Slate',
    swatch: '#334155',
    barHex: '#475569',
    valueLightHex: '#0F172A',
    valueDarkHex: '#E2E8F0',
    tintLightHex: '#F1F5F9',
    tintDarkHex: 'rgba(148, 163, 184, 0.14)',
    badgeTextLightHex: '#334155',
    badgeTextDarkHex: '#CBD5E1',
  },
};

export const KPI_ACCENT_LIST: KpiAccentTheme[] = [
  KPI_ACCENTS.emerald,
  KPI_ACCENTS.ocean,
  KPI_ACCENTS.amber,
  KPI_ACCENTS.rose,
  KPI_ACCENTS.slate,
];

export interface KpiMetricResult {
  rawValue: number | string | null;
  formatted: string;
  sampleCount: number;
  sourceLabel: string;
  fnLabel: string;
  hasData: boolean;
  isTableCalc?: boolean;
  activeFilterCount?: number;
  resolvedSheet: SheetData | null;
  resolvedRange: NormalizedRange | null;
  resolvedTable: SheetTable | null;
  error?: string;
}

export function mapKpiFormatToNumberFormat(fmt: DashboardKpiNumberFormat): NumberFormatType {
  if (fmt === 'integer') return 'integer';
  if (fmt === 'number') return 'number';
  if (fmt === 'currency') return 'currency';
  if (fmt === 'percent') return 'percent';
  return 'auto';
}

export function mapNumberFormatToKpiFormat(fmt?: NumberFormatType): DashboardKpiNumberFormat {
  if (fmt === 'integer') return 'integer';
  if (fmt === 'number') return 'number';
  if (fmt === 'currency') return 'currency';
  if (fmt === 'percent') return 'percent';
  return 'auto';
}

export function kpiFnToPivotAgg(fn: DashboardKpiFunction): PivotAggFn {
  if (
    fn === 'sum' ||
    fn === 'average' ||
    fn === 'count' ||
    fn === 'counta' ||
    fn === 'min' ||
    fn === 'max' ||
    fn === 'median'
  ) {
    return fn;
  }
  return 'sum';
}

export function createPivotValueFromLegacyKpi(
  config: DashboardKpiMetricConfig,
  table: SheetTable | null,
  sheet: SheetData | null,
  evaluated?: Record<string, EvalValue>,
): PivotValueField {
  const fields = table && sheet ? getTableColumnFields(table, sheet, evaluated) : [];
  const colIdx = config.tableColumnIndex ?? 0;
  const fieldName = fields[colIdx]?.name ?? fields[0]?.name ?? '';
  return {
    id: createPivotValueId(),
    kind: 'field',
    field: fieldName,
    agg: kpiFnToPivotAgg(config.fn),
    showAs: 'value',
    numFormat: mapKpiFormatToNumberFormat(config.format),
  };
}

export function getKpiFunctionMeta(fn: DashboardKpiFunction): KpiFunctionMeta {
  return KPI_FUNCTIONS.find((f) => f.id === fn) ?? KPI_FUNCTIONS[0];
}

export function createDefaultKpiMetric(
  sheetId: string,
  range: NormalizedRange = { minRow: 0, maxRow: 9, minCol: 0, maxCol: 0 },
  table?: SheetTable | null,
  overrides?: Partial<DashboardKpiMetricConfig>,
): DashboardKpiMetricConfig {
  const isTable = Boolean(table);
  return {
    label: overrides?.label ?? '',
    sourceKind: isTable ? 'table' : 'range',
    sourceSheetId: sheetId,
    sourceTableId: isTable ? table?.id : undefined,
    tableColumnIndex: isTable ? 0 : undefined,
    range: { ...range },
    fn: overrides?.fn ?? 'sum',
    format: overrides?.format ?? 'auto',
    decimals: overrides?.decimals,
    currencySymbol: overrides?.currencySymbol ?? '$',
    prefix: overrides?.prefix ?? '',
    suffix: overrides?.suffix ?? '',
    ...overrides,
  };
}

export function createDefaultKpi(
  sheetId: string,
  defaultRange?: NormalizedRange | null,
  defaultTable?: ResolvedTableLocation | null,
): DashboardKpi {
  const srcSheetId = defaultTable?.sheet.id ?? sheetId;
  const table = defaultTable?.table ?? null;
  const range = table
    ? { ...table.range }
    : defaultRange
      ? { ...defaultRange }
      : { minRow: 0, maxRow: 9, minCol: 0, maxCol: 0 };

  return {
    title: 'Key Metric',
    subtitle: '',
    metric: createDefaultKpiMetric(srcSheetId, range, table, {
      label: '',
      fn: 'sum',
      format: 'auto',
    }),
    submetric: createDefaultKpiMetric(srcSheetId, range, table, {
      label: 'Average',
      fn: 'average',
      format: 'auto',
    }),
    showSubmetric: false,
    accent: 'emerald',
    align: 'left',
  };
}

function clampRangeToSheet(range: NormalizedRange, sheet: SheetData): NormalizedRange {
  const maxR = Math.max(0, sheet.rowCount - 1);
  const maxC = Math.max(0, sheet.colCount - 1);
  const minRow = Math.max(0, Math.min(maxR, Math.min(range.minRow, range.maxRow)));
  const maxRow = Math.max(0, Math.min(maxR, Math.max(range.minRow, range.maxRow)));
  const minCol = Math.max(0, Math.min(maxC, Math.min(range.minCol, range.maxCol)));
  const maxCol = Math.max(0, Math.min(maxC, Math.max(range.minCol, range.maxCol)));
  return { minRow, maxRow, minCol, maxCol };
}

export function resolveKpiMetricSource(
  config: DashboardKpiMetricConfig,
  workbook: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): {
  sheet: SheetData | null;
  table: SheetTable | null;
  range: NormalizedRange | null;
  sourceLabel: string;
  error?: string;
} {
  let sheet = workbook.sheets.find((s) => s.id === config.sourceSheetId) ?? null;

  if (config.sourceKind === 'table' && config.sourceTableId) {
    let table = sheet?.tables?.find((t) => t.id === config.sourceTableId) ?? null;
    if (!table) {
      for (const s of workbook.sheets) {
        const hit = s.tables?.find((t) => t.id === config.sourceTableId);
        if (hit) {
          sheet = s;
          table = hit;
          break;
        }
      }
    }
    if (!sheet || !table) {
      return {
        sheet,
        table: null,
        range: null,
        sourceLabel: 'Deleted table',
        error: 'Source table was deleted.',
      };
    }

    const bounds = getTableDataBounds(table);
    if (!bounds.hasDataRows) {
      return {
        sheet,
        table,
        range: null,
        sourceLabel: `${table.name} (empty)`,
        error: 'Table has no data rows.',
      };
    }

    const colCount = table.range.maxCol - table.range.minCol + 1;
    if (config.tableColumnIndex !== undefined) {
      if (config.tableColumnIndex < 0 || config.tableColumnIndex >= colCount) {
        return {
          sheet,
          table,
          range: null,
          sourceLabel: `${table.name} (missing column)`,
          error: 'Referenced column was deleted.',
        };
      }
      const targetCol = table.range.minCol + config.tableColumnIndex;
      const fields = getTableColumnFields(table, sheet, evalCache?.get(sheet.id));
      const colName = fields[config.tableColumnIndex]?.name ?? `Column ${config.tableColumnIndex + 1}`;
      return {
        sheet,
        table,
        range: {
          minRow: bounds.minRow,
          maxRow: bounds.maxRow,
          minCol: targetCol,
          maxCol: targetCol,
        },
        sourceLabel: `${table.name}[${colName}]`,
      };
    }

    return {
      sheet,
      table,
      range: {
        minRow: bounds.minRow,
        maxRow: bounds.maxRow,
        minCol: bounds.minCol,
        maxCol: bounds.maxCol,
      },
      sourceLabel: table.name,
    };
  }

  if (!sheet) {
    return {
      sheet: null,
      table: null,
      range: null,
      sourceLabel: 'Deleted sheet',
      error: 'Source sheet was deleted.',
    };
  }

  const clamped = clampRangeToSheet(config.range, sheet);
  return {
    sheet,
    table: null,
    range: clamped,
    sourceLabel: `${sheet.name}!${formatRangeA1(clamped)}`,
  };
}

function isErrorValue(v: EvalValue | undefined): v is { error: string } {
  return Boolean(v && typeof v === 'object' && 'error' in v);
}

function parseKpiNumber(val: EvalValue | undefined): number | null {
  if (val === undefined || val === null || val === '' || typeof val === 'boolean') return null;
  if (isErrorValue(val)) return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;

  let text = String(val).trim();
  if (!text) return null;

  let isNegative = false;
  if (text.startsWith('(') && text.endsWith(')')) {
    isNegative = true;
    text = text.slice(1, -1).trim();
  }

  let isPercent = false;
  if (text.endsWith('%')) {
    isPercent = true;
    text = text.slice(0, -1).trim();
  }

  // Strip common currency symbols and thousands separators
  const cleaned = text.replace(/[$€£¥₹,\s]/g, '');
  if (!cleaned || !/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(cleaned)) {
    return null;
  }

  let num = Number(cleaned);
  if (!Number.isFinite(num)) return null;
  if (isNegative) num = -num;
  if (isPercent) num = num / 100;
  return num;
}

function readCellValue(
  sheet: SheetData,
  row: number,
  col: number,
  evalValues?: Record<string, EvalValue>,
): EvalValue {
  const k = cellKey(row, col);
  if (evalValues && Object.prototype.hasOwnProperty.call(evalValues, k)) {
    return evalValues[k];
  }
  const cell = sheet.cells[k];
  if (!cell || cell.raw === '') return null;
  return cell.raw;
}

export function formatKpiValue(
  value: number | string | null,
  config: DashboardKpiMetricConfig,
): string {
  if (value === null || value === undefined || value === '') return '—';
  const prefix = config.prefix ?? '';
  const suffix = config.suffix ?? '';

  if (typeof value === 'string') {
    return `${prefix}${value}${suffix}`;
  }
  if (!Number.isFinite(value)) return '—';
  // Avoid displaying "-0" / "-$0.00" after floating-point rounding
  const safeVal = value === 0 ? 0 : value;

  const hasExplicitDecimals =
    typeof config.decimals === 'number' && Number.isFinite(config.decimals) && config.decimals >= 0;
  const decimals = hasExplicitDecimals ? Math.min(6, Math.max(0, Math.round(config.decimals!))) : undefined;
  const symbol = config.currencySymbol !== undefined ? config.currencySymbol : '$';

  const getFormatter = (minFrac: number, maxFrac: number): Intl.NumberFormat => {
    const key = `${minFrac}:${maxFrac}`;
    let fmt = NUMBER_FORMAT_CACHE.get(key);
    if (!fmt) {
      fmt = new Intl.NumberFormat(undefined, {
        minimumFractionDigits: minFrac,
        maximumFractionDigits: maxFrac,
      });
      NUMBER_FORMAT_CACHE.set(key, fmt);
    }
    return fmt;
  };

  let formatted = '';
  switch (config.format) {
    case 'integer': {
      const rounded = Math.round(safeVal);
      formatted = getFormatter(0, 0).format(rounded === 0 ? 0 : rounded);
      break;
    }
    case 'number': {
      const frac = decimals ?? 2;
      formatted = getFormatter(frac, frac).format(safeVal);
      break;
    }
    case 'currency': {
      const frac = decimals ?? 2;
      const absFormatted = getFormatter(frac, frac).format(Math.abs(safeVal));
      const isNegative = safeVal < 0 && Math.abs(safeVal) >= 0.5 / Math.pow(10, frac);
      formatted = isNegative ? `-${symbol}${absFormatted}` : `${symbol}${absFormatted}`;
      break;
    }
    case 'percent': {
      const frac = decimals ?? 1;
      formatted = `${getFormatter(frac, frac).format(safeVal * 100)}%`;
      break;
    }
    case 'compact': {
      const units: Array<{ divisor: number; suffix: string }> = [
        { divisor: 1e12, suffix: 'T' },
        { divisor: 1e9, suffix: 'B' },
        { divisor: 1e6, suffix: 'M' },
        { divisor: 1e3, suffix: 'K' },
      ];
      const abs = Math.abs(safeVal);
      let unitIdx = units.findIndex((u) => abs >= u.divisor);
      if (unitIdx < 0) {
        formatted = getFormatter(0, hasExplicitDecimals ? decimals! : 2).format(safeVal);
      } else {
        let scaled = safeVal / units[unitIdx].divisor;
        let frac = decimals ?? (Math.abs(scaled) >= 100 ? 0 : 1);
        // Promote unit if rounding hits 1000 (e.g. 999.9K -> 1.0M)
        while (unitIdx > 0 && Math.abs(Number(scaled.toFixed(frac))) >= 1000) {
          unitIdx -= 1;
          scaled = safeVal / units[unitIdx].divisor;
          frac = decimals ?? (Math.abs(scaled) >= 100 ? 0 : 1);
        }
        formatted = `${scaled.toFixed(frac)}${units[unitIdx].suffix}`;
      }
      break;
    }
    case 'auto':
    default: {
      if (hasExplicitDecimals) {
        formatted = getFormatter(decimals!, decimals!).format(safeVal);
      } else if (Number.isInteger(safeVal)) {
        formatted = getFormatter(0, 0).format(safeVal);
      } else {
        formatted = getFormatter(0, 2).format(safeVal);
      }
      break;
    }
  }

  return `${prefix}${formatted}${suffix}`;
}

export function computeKpiMetric(
  config: DashboardKpiMetricConfig,
  workbook: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): KpiMetricResult {
  const fnMeta = getKpiFunctionMeta(config.fn);

  // Structured table calculated value path (shared with pivot tables & table-aggregate charts)
  if (config.sourceKind === 'table' && config.sourceTableId && config.tableValue) {
    let sheet = workbook.sheets.find((s) => s.id === config.sourceSheetId) ?? null;
    let table = sheet?.tables?.find((t) => t.id === config.sourceTableId) ?? null;
    if (!table) {
      for (const s of workbook.sheets) {
        const hit = s.tables?.find((t) => t.id === config.sourceTableId);
        if (hit) {
          sheet = s;
          table = hit;
          break;
        }
      }
    }

    if (!sheet || !table) {
      return {
        rawValue: null,
        formatted: '—',
        sampleCount: 0,
        sourceLabel: 'Deleted table',
        fnLabel: fnMeta.shortLabel,
        hasData: false,
        isTableCalc: true,
        resolvedSheet: sheet,
        resolvedRange: null,
        resolvedTable: null,
        error: 'Source table was deleted.',
      };
    }

    const effectiveVf = resolvePivotValueField(config.tableValue, table);
    const isCalc = effectiveVf.kind === 'calculated';
    const isLinkedMetric = Boolean(
      effectiveVf.metricId && table.metrics?.some((m) => m.id === effectiveVf.metricId),
    );
    const aggMeta =
      PIVOT_AGG_OPTIONS.find((o) => o.value === effectiveVf.agg) ?? PIVOT_AGG_OPTIONS[0];
    const fnLabel = isLinkedMetric
      ? effectiveVf.label || effectiveVf.field || 'METRIC'
      : isCalc
        ? 'CALC'
        : aggMeta.shortLabel;
    const sourceLabel = isCalc
      ? table.name
      : `${table.name}[${effectiveVf.field || '—'}]`;

    if (isCalc && !effectiveVf.formula?.trim()) {
      return {
        rawValue: null,
        formatted: '—',
        sampleCount: 0,
        sourceLabel,
        fnLabel,
        hasData: false,
        isTableCalc: true,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
        error: 'Enter a calculated formula.',
      };
    }
    if (!isCalc && !effectiveVf.field) {
      return {
        rawValue: null,
        formatted: '—',
        sampleCount: 0,
        sourceLabel,
        fnLabel,
        hasData: false,
        isTableCalc: true,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
        error: 'Select a table field.',
      };
    }

    const syntheticPivot: SheetPivotTable = {
      id: `__kpi_calc_${config.tableValue.id}`,
      name: 'KPI',
      source: {
        kind: 'table',
        sheetId: sheet.id,
        tableId: table.id,
        tableName: table.name,
      },
      anchor: { row: 0, col: 0 },
      rows: [],
      columns: [],
      values: [effectiveVf],
      filters: config.filters ?? [],
      showRowTotals: false,
      showColTotals: false,
    };

    const pivotRes = computePivotTable(syntheticPivot, workbook, evalCache);
    const activeFilterCount = (config.filters ?? []).filter((f) => {
      if (f.allowedValues === null) return false;
      const opts = pivotRes.filterOptions[f.field];
      return !opts || f.allowedValues.length < opts.length;
    }).length;
    if (pivotRes.source.isMissing) {
      return {
        rawValue: null,
        formatted: '—',
        sampleCount: 0,
        sourceLabel,
        fnLabel,
        hasData: false,
        isTableCalc: true,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
        error: pivotRes.source.missingReason ?? 'Source table is unavailable.',
      };
    }

    if (pivotRes.missingFields.length > 0) {
      return {
        rawValue: null,
        formatted: '—',
        sampleCount: pivotRes.filteredRowCount,
        sourceLabel,
        fnLabel,
        hasData: false,
        isTableCalc: true,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
        error: `Missing field: ${pivotRes.missingFields[0]}`,
      };
    }

    const row = pivotRes.dataRows[0];
    const numVal = row?.values[0] ?? null;
    const dispVal = row?.displayValues[0] ?? '';

    const effectiveFormat: DashboardKpiNumberFormat =
      config.format && config.format !== 'auto'
        ? config.format
        : mapNumberFormatToKpiFormat(effectiveVf.numFormat);

    if (numVal !== null && Number.isFinite(numVal)) {
      return {
        rawValue: numVal,
        formatted: formatKpiValue(numVal, { ...config, format: effectiveFormat }),
        sampleCount: pivotRes.filteredRowCount,
        sourceLabel,
        fnLabel,
        hasData: true,
        isTableCalc: true,
        activeFilterCount,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
      };
    }

    if (dispVal) {
      const isErrText = dispVal.startsWith('#');
      return {
        rawValue: dispVal,
        formatted: isErrText ? '—' : dispVal,
        sampleCount: pivotRes.filteredRowCount,
        sourceLabel,
        fnLabel,
        hasData: !isErrText,
        isTableCalc: true,
        activeFilterCount,
        resolvedSheet: sheet,
        resolvedRange: table.range,
        resolvedTable: table,
        ...(isErrText ? { error: `Formula error (${dispVal})` } : {}),
      };
    }

    return {
      rawValue: null,
      formatted: '—',
      sampleCount: pivotRes.filteredRowCount,
      sourceLabel,
      fnLabel,
      hasData: false,
      isTableCalc: true,
      activeFilterCount,
      resolvedSheet: sheet,
      resolvedRange: table.range,
      resolvedTable: table,
    };
  }

  const resolved = resolveKpiMetricSource(config, workbook, evalCache);
  if (resolved.error || !resolved.sheet || !resolved.range) {
    return {
      rawValue: null,
      formatted: '—',
      sampleCount: 0,
      sourceLabel: resolved.sourceLabel,
      fnLabel: fnMeta.shortLabel,
      hasData: false,
      resolvedSheet: resolved.sheet,
      resolvedRange: resolved.range,
      resolvedTable: resolved.table,
      error: resolved.error ?? 'Invalid source range.',
    };
  }

  const evalValues = evalCache?.get(resolved.sheet.id);
  const numbers: number[] = [];
  const nonEmpty: (number | string)[] = [];

  for (let r = resolved.range.minRow; r <= resolved.range.maxRow; r++) {
    for (let c = resolved.range.minCol; c <= resolved.range.maxCol; c++) {
      const val = readCellValue(resolved.sheet, r, c, evalValues);
      if (val === undefined || val === null || val === '') continue;
      if (isErrorValue(val)) continue;

      const parsed = parseKpiNumber(val);
      if (parsed !== null) {
        numbers.push(parsed);
        nonEmpty.push(parsed);
      } else if (typeof val === 'boolean') {
        nonEmpty.push(val ? 'TRUE' : 'FALSE');
      } else {
        const trimmed = String(val).trim();
        if (trimmed) nonEmpty.push(trimmed);
      }
    }
  }

  let rawValue: number | string | null = null;
  let sampleCount = numbers.length;
  let hasData = false;

  switch (config.fn) {
    case 'sum':
      sampleCount = numbers.length;
      if (numbers.length > 0) {
        rawValue = numbers.reduce((acc, n) => acc + n, 0);
        hasData = true;
      }
      break;
    case 'average':
      sampleCount = numbers.length;
      if (numbers.length > 0) {
        rawValue = numbers.reduce((acc, n) => acc + n, 0) / numbers.length;
        hasData = true;
      }
      break;
    case 'count':
      sampleCount = numbers.length;
      rawValue = numbers.length;
      hasData = true;
      break;
    case 'counta':
      sampleCount = nonEmpty.length;
      rawValue = nonEmpty.length;
      hasData = true;
      break;
    case 'min':
      sampleCount = numbers.length;
      if (numbers.length > 0) {
        let minVal = numbers[0];
        for (let i = 1; i < numbers.length; i++) {
          if (numbers[i] < minVal) minVal = numbers[i];
        }
        rawValue = minVal;
        hasData = true;
      }
      break;
    case 'max':
      sampleCount = numbers.length;
      if (numbers.length > 0) {
        let maxVal = numbers[0];
        for (let i = 1; i < numbers.length; i++) {
          if (numbers[i] > maxVal) maxVal = numbers[i];
        }
        rawValue = maxVal;
        hasData = true;
      }
      break;
    case 'median':
      sampleCount = numbers.length;
      if (numbers.length > 0) {
        const sorted = [...numbers].sort((a, b) => a - b);
        const mid = Math.floor(sorted.length / 2);
        rawValue = sorted.length % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
        hasData = true;
      }
      break;
    case 'first':
      sampleCount = nonEmpty.length;
      if (nonEmpty.length > 0) {
        rawValue = nonEmpty[0];
        hasData = true;
      }
      break;
    case 'last':
      sampleCount = nonEmpty.length;
      if (nonEmpty.length > 0) {
        rawValue = nonEmpty[nonEmpty.length - 1];
        hasData = true;
      }
      break;
  }

  return {
    rawValue,
    formatted: hasData ? formatKpiValue(rawValue, config) : '—',
    sampleCount,
    sourceLabel: resolved.sourceLabel,
    fnLabel: fnMeta.shortLabel,
    hasData,
    resolvedSheet: resolved.sheet,
    resolvedRange: resolved.range,
    resolvedTable: resolved.table,
  };
}

export function getKpiDisplayTitle(kpi: DashboardKpi): string {
  return kpi.title.trim() || 'Key Metric';
}
