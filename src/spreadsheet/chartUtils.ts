import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  cellKey,
  colIndexToLetter,
  formatDisplayValue,
  isErrorValue,
  parseCellRef,
} from './formulaEngine';
import {
  computePivotTable,
  createPivotValueId,
  formatPivotLabel,
  getDefaultValueLabel,
} from './pivotTableUtils';
import { getAllWorkbookTables, getTableColumnFields } from './tableUtils';
import type {
  ChartAxisRangeConfig,
  ChartAxisSide,
  ChartLayout,
  ChartPaletteId,
  ChartSeriesConfig,
  ChartSeriesRenderType,
  ChartTableAggregateConfig,
  ChartType,
  DashboardConfig,
  EvalValue,
  NormalizedRange,
  SheetChart,
  SheetData,
  SheetPivotTable,
  WorkbookData,
} from './types';

export interface ChartPalette {
  id: ChartPaletteId;
  label: string;
  colors: string[];
}

export const CHART_PALETTES: ChartPalette[] = [
  {
    id: 'emerald',
    label: 'Emerald',
    colors: ['#0D6E52', '#10B981', '#047857', '#34D399', '#0F766E', '#6EE7B7'],
  },
  {
    id: 'earth',
    label: 'Classic',
    colors: ['#0D6E52', '#2563EB', '#D97706', '#7C3AED', '#DC2626', '#0891B2'],
  },
  {
    id: 'ocean',
    label: 'Ocean',
    colors: ['#1D4ED8', '#0284C7', '#0EA5E9', '#6366F1', '#38BDF8', '#818CF8'],
  },
  {
    id: 'sunset',
    label: 'Sunset',
    colors: ['#EA580C', '#F59E0B', '#DC2626', '#FB923C', '#E11D48', '#FBBF24'],
  },
  {
    id: 'berry',
    label: 'Berry',
    colors: ['#7C3AED', '#DB2777', '#6366F1', '#EC4899', '#A855F7', '#F472B6'],
  },
  {
    id: 'slate',
    label: 'Slate',
    colors: ['#0F172A', '#334155', '#475569', '#64748B', '#94A3B8', '#CBD5E1'],
  },
];

export const ACCENT_SWATCHES = [
  '#0D6E52',
  '#2563EB',
  '#0284C7',
  '#7C3AED',
  '#DB2777',
  '#EA580C',
  '#D97706',
  '#334155',
];

export function getPaletteColors(paletteId: ChartPaletteId, accentColor?: string, seriesCount = 1): string[] {
  const palette = CHART_PALETTES.find((p) => p.id === paletteId) ?? CHART_PALETTES[0];
  if (accentColor && seriesCount === 1) {
    return [accentColor, ...palette.colors.filter((c) => c !== accentColor)];
  }
  return palette.colors;
}

export interface ChartSeries {
  id?: string;
  name: string;
  values: Array<number | null>;
  color: string;
  renderType: ChartSeriesRenderType;
  yAxis: ChartAxisSide;
}

export interface ChartDataset {
  categories: string[];
  series: ChartSeries[];
  minValue: number;
  maxValue: number;
  leftMinValue: number;
  leftMaxValue: number;
  rightMinValue: number;
  rightMaxValue: number;
  hasLeftAxis: boolean;
  hasRightAxis: boolean;
  hasData: boolean;
}

export function createChartSeriesId(): string {
  return `ser-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

export function defaultSeriesRenderType(
  chartType: ChartType,
  index: number,
): ChartSeriesRenderType {
  if (chartType === 'combo') return index === 0 ? 'column' : 'line';
  if (chartType === 'line') return 'line';
  if (chartType === 'area') return 'area';
  return 'column';
}

function toNumericCell(v: EvalValue): number | null {
  if (v === null || v === '' || typeof v === 'boolean' || isErrorValue(v)) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const cleaned = v.trim().replace(/[$€£¥₹,\s]/g, '');
  if (cleaned === '') return null;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    return Number.isFinite(p) ? p / 100 : null;
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

function resolveSheetAndEval(
  targetSheetId: string | undefined,
  fallbackSheet: SheetData,
  fallbackEvaluated: Record<string, EvalValue>,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): { sheet: SheetData | null; evaluated: Record<string, EvalValue> } {
  if (!targetSheetId || targetSheetId === fallbackSheet.id) {
    return {
      sheet: fallbackSheet,
      evaluated: evalCache?.get(fallbackSheet.id) ?? fallbackEvaluated,
    };
  }
  const target = workbook?.sheets.find((s) => s.id === targetSheetId) ?? null;
  if (!target) return { sheet: null, evaluated: {} };
  const cached = evalCache?.get(target.id);
  if (cached) return { sheet: target, evaluated: cached };
  return { sheet: target, evaluated: {} };
}

function readCellEval(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  r: number,
  c: number,
): EvalValue {
  const k = cellKey(r, c);
  if (k in evaluated) return evaluated[k] ?? null;
  const raw = sheet.cells[k]?.raw;
  if (raw === undefined || raw === null || raw === '') return null;
  if (raw.startsWith('=')) return null;
  const trimmed = raw.trim();
  if (trimmed === '' || /^-?0\d+$/.test(trimmed)) return raw;
  const n = Number(raw);
  return Number.isFinite(n) ? n : raw;
}

function extract1DRangeCoords(
  range: NormalizedRange,
  sheet: SheetData,
): Array<{ r: number; c: number }> {
  const minRow = Math.max(0, Math.min(range.minRow, sheet.rowCount - 1));
  const maxRow = Math.max(minRow, Math.min(range.maxRow, sheet.rowCount - 1));
  const minCol = Math.max(0, Math.min(range.minCol, sheet.colCount - 1));
  const maxCol = Math.max(minCol, Math.min(range.maxCol, sheet.colCount - 1));
  const rows = maxRow - minRow + 1;
  const cols = maxCol - minCol + 1;
  const coords: Array<{ r: number; c: number }> = [];
  if (rows === 1) {
    for (let c = minCol; c <= maxCol; c++) coords.push({ r: minRow, c });
  } else if (cols === 1 || rows >= cols) {
    for (let r = minRow; r <= maxRow; r++) coords.push({ r, c: minCol });
  } else {
    for (let c = minCol; c <= maxCol; c++) coords.push({ r: minRow, c });
  }
  return coords;
}

function emptyDataset(): ChartDataset {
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

function finalizeDataset(
  categories: string[],
  series: ChartSeries[],
  allowDualAxis: boolean,
  isStacked = false,
): ChartDataset {
  let minVal = Infinity;
  let maxVal = -Infinity;
  let leftMin = Infinity;
  let leftMax = -Infinity;
  let rightMin = Infinity;
  let rightMax = -Infinity;
  let anyNumber = false;
  let hasLeft = false;
  let hasRight = false;

  if (isStacked) {
    const numCats = categories.length;
    for (let cIdx = 0; cIdx < numCats; cIdx++) {
      let posSum = 0;
      let negSum = 0;
      let catHasVal = false;
      for (const s of series) {
        const v = s.values[cIdx];
        if (v === null || v === undefined || !Number.isFinite(v)) continue;
        catHasVal = true;
        anyNumber = true;
        if (v >= 0) posSum += v;
        else negSum += v;
      }
      if (!catHasVal) continue;
      hasLeft = true;
      if (negSum < minVal) minVal = negSum;
      if (posSum > maxVal) maxVal = posSum;
      if (negSum < leftMin) leftMin = negSum;
      if (posSum > leftMax) leftMax = posSum;
    }
  } else {
    for (const s of series) {
      const useRight = allowDualAxis && s.yAxis === 'right';
      for (const v of s.values) {
        if (v === null || !Number.isFinite(v)) continue;
        anyNumber = true;
        if (v < minVal) minVal = v;
        if (v > maxVal) maxVal = v;
        if (useRight) {
          hasRight = true;
          if (v < rightMin) rightMin = v;
          if (v > rightMax) rightMax = v;
        } else {
          hasLeft = true;
          if (v < leftMin) leftMin = v;
          if (v > leftMax) leftMax = v;
        }
      }
    }
  }

  if (!anyNumber) {
    return {
      ...emptyDataset(),
      categories,
      series,
    };
  }

  return {
    categories,
    series,
    minValue: minVal,
    maxValue: maxVal,
    leftMinValue: hasLeft ? leftMin : 0,
    leftMaxValue: hasLeft ? leftMax : 0,
    rightMinValue: hasRight ? rightMin : 0,
    rightMaxValue: hasRight ? rightMax : 0,
    hasLeftAxis: hasLeft,
    hasRightAxis: hasRight,
    hasData: true,
  };
}

interface QuickRangeStructure {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  transposed: boolean;
  hasHeader: boolean;
  firstLineIsLabels: boolean;
  dataStartRow: number;
  dataStartCol: number;
  categoriesCount: number;
  seriesCount: number;
}

function analyzeQuickRange(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  chart: SheetChart,
): QuickRangeStructure | null {
  const minRow = Math.max(0, Math.min(chart.range.minRow, sheet.rowCount - 1));
  const maxRow = Math.max(minRow, Math.min(chart.range.maxRow, sheet.rowCount - 1));
  const minCol = Math.max(0, Math.min(chart.range.minCol, sheet.colCount - 1));
  const maxCol = Math.max(minCol, Math.min(chart.range.maxCol, sheet.colCount - 1));

  const rowCount = maxRow - minRow + 1;
  const colCount = maxCol - minCol + 1;
  const transposed = Boolean(chart.switchRowsCols);

  if (!transposed) {
    const hasHeader = chart.firstRowHeader && rowCount >= 2;
    const dataStartRow = hasHeader ? minRow + 1 : minRow;
    if (dataStartRow > maxRow || colCount < 1) return null;

    let firstColIsLabels = false;
    if (colCount >= 2) {
      let textCount = 0;
      let nonEmptyCount = 0;
      for (let r = dataStartRow; r <= maxRow; r++) {
        const val = readCellEval(sheet, evaluated, r, minCol);
        if (val === null || val === '') continue;
        nonEmptyCount++;
        if (toNumericCell(val) === null) textCount++;
      }
      firstColIsLabels = nonEmptyCount > 0 ? textCount / nonEmptyCount >= 0.4 : true;
    }

    const dataStartCol = firstColIsLabels ? minCol + 1 : minCol;
    const categoriesCount = maxRow - dataStartRow + 1;
    const seriesCount = Math.max(0, maxCol - dataStartCol + 1);
    return {
      minRow,
      maxRow,
      minCol,
      maxCol,
      transposed: false,
      hasHeader,
      firstLineIsLabels: firstColIsLabels,
      dataStartRow,
      dataStartCol,
      categoriesCount,
      seriesCount,
    };
  }

  // Transposed (Switch rows / columns): rows become series, columns become categories
  const hasCatHeaderRow = chart.firstRowHeader && rowCount >= 2;
  const dataStartRow = hasCatHeaderRow ? minRow + 1 : minRow;
  if (dataStartRow > maxRow || colCount < 1) return null;

  let firstColIsSeriesNames = false;
  if (colCount >= 2) {
    let textCount = 0;
    let nonEmptyCount = 0;
    for (let r = dataStartRow; r <= maxRow; r++) {
      const val = readCellEval(sheet, evaluated, r, minCol);
      if (val === null || val === '') continue;
      nonEmptyCount++;
      if (toNumericCell(val) === null) textCount++;
    }
    firstColIsSeriesNames = nonEmptyCount > 0 ? textCount / nonEmptyCount >= 0.4 : true;
  }

  const dataStartCol = firstColIsSeriesNames ? minCol + 1 : minCol;
  const categoriesCount = Math.max(0, maxCol - dataStartCol + 1);
  const seriesCount = Math.max(0, maxRow - dataStartRow + 1);
  return {
    minRow,
    maxRow,
    minCol,
    maxCol,
    transposed: true,
    hasHeader: firstColIsSeriesNames,
    firstLineIsLabels: hasCatHeaderRow,
    dataStartRow,
    dataStartCol,
    categoriesCount,
    seriesCount,
  };
}

export function deriveSeriesFromQuickRange(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  chart: SheetChart,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): { xAxisRange?: ChartAxisRangeConfig; seriesConfigs: ChartSeriesConfig[] } {
  const resolved = resolveSheetAndEval(
    chart.sourceSheetId,
    sheet,
    evaluated,
    workbook,
    evalCache,
  );
  if (!resolved.sheet) {
    return { seriesConfigs: [] };
  }
  const srcSheet = resolved.sheet;
  const srcEval = resolved.evaluated;
  const info = analyzeQuickRange(srcSheet, srcEval, chart);
  if (!info || info.seriesCount === 0) {
    return { seriesConfigs: [] };
  }

  const colors = getPaletteColors(
    chart.palette,
    chart.type === 'pie' ? undefined : chart.accentColor,
    info.seriesCount,
  );
  const sourceSheetId = chart.sourceSheetId;

  if (!info.transposed) {
    const xAxisRange: ChartAxisRangeConfig | undefined = info.firstLineIsLabels
      ? {
          ...(sourceSheetId ? { sourceSheetId } : {}),
          range: {
            minRow: info.hasHeader ? info.minRow : info.dataStartRow,
            maxRow: info.maxRow,
            minCol: info.minCol,
            maxCol: info.minCol,
          },
          hasHeader: info.hasHeader,
        }
      : undefined;

    const seriesConfigs: ChartSeriesConfig[] = [];
    for (let sIdx = 0; sIdx < info.seriesCount; sIdx++) {
      const c = info.dataStartCol + sIdx;
      const existing = chart.seriesConfigs?.[sIdx];
      const headerKey = cellKey(info.minRow, c);
      const headerText = info.hasHeader
        ? formatDisplayValue(readCellEval(srcSheet, srcEval, info.minRow, c), srcSheet.cells[headerKey]?.style).trim()
        : '';
      seriesConfigs.push({
        id: existing?.id ?? createChartSeriesId(),
        name: headerText || undefined,
        ...(sourceSheetId ? { sourceSheetId } : {}),
        range: {
          minRow: info.hasHeader ? info.minRow : info.dataStartRow,
          maxRow: info.maxRow,
          minCol: c,
          maxCol: c,
        },
        hasHeader: info.hasHeader,
        renderType: existing?.renderType ?? defaultSeriesRenderType(chart.type, sIdx),
        yAxis: existing?.yAxis ?? 'left',
        color: existing?.color ?? colors[sIdx % colors.length],
      });
    }
    return { xAxisRange, seriesConfigs };
  }

  // Transposed: X-axis is row minRow, series are rows dataStartRow..maxRow
  const xAxisRange: ChartAxisRangeConfig | undefined = info.firstLineIsLabels
    ? {
        ...(sourceSheetId ? { sourceSheetId } : {}),
        range: {
          minRow: info.minRow,
          maxRow: info.minRow,
          minCol: info.hasHeader ? info.minCol : info.dataStartCol,
          maxCol: info.maxCol,
        },
        hasHeader: info.hasHeader,
      }
    : undefined;

  const seriesConfigs: ChartSeriesConfig[] = [];
  for (let sIdx = 0; sIdx < info.seriesCount; sIdx++) {
    const r = info.dataStartRow + sIdx;
    const existing = chart.seriesConfigs?.[sIdx];
    const headerKey = cellKey(r, info.minCol);
    const headerText = info.hasHeader
      ? formatDisplayValue(readCellEval(srcSheet, srcEval, r, info.minCol), srcSheet.cells[headerKey]?.style).trim()
      : '';
    seriesConfigs.push({
      id: existing?.id ?? createChartSeriesId(),
      name: headerText || undefined,
      ...(sourceSheetId ? { sourceSheetId } : {}),
      range: {
        minRow: r,
        maxRow: r,
        minCol: info.hasHeader ? info.minCol : info.dataStartCol,
        maxCol: info.maxCol,
      },
      hasHeader: info.hasHeader,
      renderType: existing?.renderType ?? defaultSeriesRenderType(chart.type, sIdx),
      yAxis: existing?.yAxis ?? 'left',
      color: existing?.color ?? colors[sIdx % colors.length],
    });
  }
  return { xAxisRange, seriesConfigs };
}

export function collectChartReferencedSheetIds(
  chart: SheetChart,
  workbook?: WorkbookData,
  excludeSheetId?: string,
): string[] {
  const needed = new Set<string>();
  const add = (sid?: string) => {
    if (sid && sid !== excludeSheetId) needed.add(sid);
  };
  add(chart.sourceSheetId);
  add(chart.xAxisRange?.sourceSheetId);
  for (const sc of chart.seriesConfigs ?? []) {
    add(sc.sourceSheetId);
  }
  if (chart.tableAggregate) {
    let ownerFound = false;
    if (workbook && chart.tableAggregate.tableId) {
      const owner = workbook.sheets.find((s) =>
        s.tables?.some((t) => t.id === chart.tableAggregate!.tableId),
      );
      if (owner) {
        add(owner.id);
        ownerFound = true;
      }
    }
    if (!ownerFound) {
      add(chart.tableAggregate.tableSheetId);
    }
  }
  return Array.from(needed);
}

export function createDefaultTableAggregateConfig(
  workbook: WorkbookData,
  preferredSheet?: SheetData,
  preferredTableId?: string,
  evalCache?: Map<string, Record<string, EvalValue>>,
  evaluated?: Record<string, EvalValue>,
): ChartTableAggregateConfig | null {
  const all = getAllWorkbookTables(workbook).filter((t) => !t.sheet.dashboard);
  if (all.length === 0) return null;
  const entry =
    (preferredTableId ? all.find((t) => t.table.id === preferredTableId) : undefined) ??
    (preferredSheet ? all.find((t) => t.sheet.id === preferredSheet.id) : undefined) ??
    all[0];
  const sheetEval =
    preferredSheet && entry.sheet.id === preferredSheet.id && evaluated
      ? evaluated
      : evalCache?.get(entry.sheet.id) ?? {};
  const fieldInfos = getTableColumnFields(entry.table, entry.sheet, sheetEval);
  const fields = fieldInfos.map((f) => f.name).filter(Boolean);
  if (fields.length === 0) return null;

  const xAxisField = fields[0];
  // Pick first non-axis field as default numeric value (prefer one that looks numeric)
  let valueField = fields[1] ?? fields[0];
  const startR = entry.table.hasHeaders ? entry.table.range.minRow + 1 : entry.table.range.minRow;
  const endR = entry.table.showTotalsRow ? entry.table.range.maxRow - 1 : entry.table.range.maxRow;
  for (let cOffset = 1; cOffset < fieldInfos.length; cOffset++) {
    const col = entry.table.range.minCol + cOffset;
    let numericHits = 0;
    for (let r = startR; r <= Math.min(endR, startR + 10); r++) {
      if (toNumericCell(readCellEval(entry.sheet, sheetEval, r, col)) !== null) {
        numericHits++;
      }
    }
    if (numericHits > 0) {
      valueField = fieldInfos[cOffset].name || valueField;
      break;
    }
  }

  return {
    tableSheetId: entry.sheet.id,
    tableId: entry.table.id,
    tableName: entry.table.name,
    xAxisField,
    values: [
      {
        id: createPivotValueId(),
        kind: 'field',
        field: valueField,
        agg: 'sum',
        renderType: 'column',
        yAxis: 'left',
      },
    ],
    sortRows: 'value_desc',
  };
}

export function extractChartDataset(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  chart: SheetChart,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): ChartDataset {
  // Table aggregate (pivot-style calculated fields) mode
  if (chart.dataMode === 'table-aggregate' && chart.tableAggregate && workbook) {
    const agg = chart.tableAggregate;
    if (!agg.xAxisField || !Array.isArray(agg.values) || agg.values.length === 0) {
      return emptyDataset();
    }
    const resolvedTableOwner =
      workbook.sheets.find((s) => s.tables?.some((t) => t.id === agg.tableId)) ??
      (agg.tableSheetId ? workbook.sheets.find((s) => s.id === agg.tableSheetId) : undefined) ??
      sheet;
    if (!resolvedTableOwner) return emptyDataset();

    const cache =
      evalCache && evalCache.has(sheet.id)
        ? evalCache
        : (() => {
            const m = new Map<string, Record<string, EvalValue>>();
            if (evalCache) evalCache.forEach((v, k) => m.set(k, v));
            m.set(sheet.id, evaluated);
            return m;
          })();

    const virtualPivot: SheetPivotTable = {
      id: `__chart_agg_${chart.id}`,
      name: chart.title || 'Chart Aggregation',
      anchor: { row: 0, col: 0 },
      source: {
        kind: 'table',
        sheetId: resolvedTableOwner.id,
        tableId: agg.tableId,
        tableName: agg.tableName,
      },
      rows: [agg.xAxisField],
      columns: agg.seriesField ? [agg.seriesField] : [],
      filters: agg.filters ?? [],
      values: agg.values,
      showRowTotals: false,
      showColTotals: false,
      sortRows: agg.sortRows,
      sortCols: agg.sortCols,
    };

    const result = computePivotTable(virtualPivot, workbook, cache);
    if (result.source.isMissing || result.dataRows.length === 0 || result.colDescriptors.length === 0) {
      return emptyDataset();
    }

    const includeBlankX = Boolean(chart.includeBlankX);
    const baseRows = includeBlankX
      ? result.dataRows
      : result.dataRows.filter((row) => {
          const lbl = (row.rowValues[0] ?? '').trim();
          return lbl !== '' && lbl !== '(Blank)';
        });
    const rows = agg.topN && agg.topN > 0 ? baseRows.slice(0, agg.topN) : baseRows;
    const categories = rows.map((row) => row.rowValues[0] || '(Blank)');

    const includeBlankSeries = Boolean(chart.includeBlankSeries);
    const hasSplit = Boolean(agg.seriesField);
    const multipleValues = result.activeValues.length > 1;
    const nonTotalIndices: number[] = [];
    for (let i = 0; i < result.colDescriptors.length; i++) {
      const cd = result.colDescriptors[i];
      if (cd.isTotalCol) continue;
      if (hasSplit && !includeBlankSeries && cd.colValues.length > 0) {
        const splitLbl = formatPivotLabel(cd.colValues[0]).trim();
        if (splitLbl === '' || splitLbl === '(Blank)') continue;
      }
      nonTotalIndices.push(i);
    }
    const paletteColors = getPaletteColors(
      chart.palette,
      chart.type === 'pie' ? undefined : chart.accentColor,
      Math.max(1, nonTotalIndices.length),
    );

    const valuesById = new Map(agg.values.map((v) => [v.id, v]));
    const series: ChartSeries[] = nonTotalIndices.map((colIdx, sIdx) => {
      const cd = result.colDescriptors[colIdx];
      const valueCfg = valuesById.get(cd.valueField.id) ?? agg.values[cd.valueIndex];
      const baseLabel = getDefaultValueLabel(cd.valueField);
      let name = baseLabel;
      if (hasSplit && cd.colValues.length > 0) {
        const splitLabel = formatPivotLabel(cd.colValues[0]);
        name = multipleValues ? `${splitLabel} — ${baseLabel}` : splitLabel;
      }
      const values = rows.map((r) => {
        const raw = r.values[colIdx];
        return typeof raw === 'number' && Number.isFinite(raw) ? raw : null;
      });
      const color =
        !hasSplit && valueCfg?.color
          ? valueCfg.color
          : paletteColors[sIdx % paletteColors.length];
      return {
        id: valueCfg?.id ? `${valueCfg.id}_${sIdx}` : `agg_${sIdx}`,
        name,
        values,
        color,
        renderType: valueCfg?.renderType ?? defaultSeriesRenderType(chart.type, hasSplit ? cd.valueIndex : sIdx),
        yAxis: valueCfg?.yAxis ?? 'left',
      };
    });

    return finalizeDataset(
      categories,
      series,
      chart.type === 'combo',
      chart.type === 'stacked-bar',
    );
  }

  // Custom series mode: separate X-axis range + per-series Y-axis ranges (cross-sheet aware)
  if (chart.dataMode === 'series' && Array.isArray(chart.seriesConfigs) && chart.seriesConfigs.length > 0) {
    const includeBlankX = Boolean(chart.includeBlankX);
    const hasExplicitXAxis = Boolean(chart.xAxisRange?.range);
    const rawLabels: string[] = [];
    const fallbackLabels: string[] = [];
    if (chart.xAxisRange?.range) {
      const xRes = resolveSheetAndEval(
        chart.xAxisRange.sourceSheetId ?? chart.sourceSheetId,
        sheet,
        evaluated,
        workbook,
        evalCache,
      );
      if (xRes.sheet) {
        const coords = extract1DRangeCoords(chart.xAxisRange.range, xRes.sheet);
        const skipHeader = Boolean(chart.xAxisRange.hasHeader) && coords.length >= 2;
        for (let i = skipHeader ? 1 : 0; i < coords.length; i++) {
          const { r, c } = coords[i];
          const k = cellKey(r, c);
          const label = formatDisplayValue(
            readCellEval(xRes.sheet, xRes.evaluated, r, c),
            xRes.sheet.cells[k]?.style,
          ).trim();
          rawLabels.push(label);
          fallbackLabels.push(label || `${i + 1}`);
        }
      }
    }

    const paletteColors = getPaletteColors(
      chart.palette,
      chart.type === 'pie' ? undefined : chart.accentColor,
      chart.seriesConfigs.length,
    );

    const includeBlankSeries = Boolean(chart.includeBlankSeries);
    const series: ChartSeries[] = [];
    let maxLen = rawLabels.length;

    for (let sIdx = 0; sIdx < chart.seriesConfigs.length; sIdx++) {
      const cfg = chart.seriesConfigs[sIdx];
      let headerText = '';
      let skipHeader = false;
      const values: Array<number | null> = [];
      if (cfg.range) {
        const sRes = resolveSheetAndEval(
          cfg.sourceSheetId ?? chart.sourceSheetId,
          sheet,
          evaluated,
          workbook,
          evalCache,
        );
        if (sRes.sheet) {
          const coords = extract1DRangeCoords(cfg.range, sRes.sheet);
          skipHeader = Boolean(cfg.hasHeader) && coords.length >= 2;
          if (skipHeader) {
            const { r, c } = coords[0];
            const k = cellKey(r, c);
            headerText = formatDisplayValue(
              readCellEval(sRes.sheet, sRes.evaluated, r, c),
              sRes.sheet.cells[k]?.style,
            ).trim();
          }
          for (let i = skipHeader ? 1 : 0; i < coords.length; i++) {
            const { r, c } = coords[i];
            values.push(toNumericCell(readCellEval(sRes.sheet, sRes.evaluated, r, c)));
          }
        }
      }
      if (skipHeader && !includeBlankSeries && !cfg.name?.trim() && headerText === '') {
        continue;
      }
      if (values.length > maxLen) maxLen = values.length;
      const visibleIdx = series.length;
      series.push({
        id: cfg.id,
        name: cfg.name?.trim() || headerText || `Series ${sIdx + 1}`,
        values,
        color: cfg.color || paletteColors[visibleIdx % paletteColors.length],
        renderType: cfg.renderType ?? defaultSeriesRenderType(chart.type, visibleIdx),
        yAxis: cfg.yAxis ?? 'left',
      });
    }

    const keptIndices: number[] = [];
    const categories: string[] = [];
    for (let i = 0; i < maxLen; i++) {
      const rawLabel = i < rawLabels.length ? rawLabels[i] : '';
      if (hasExplicitXAxis && !includeBlankX && rawLabel === '') continue;
      keptIndices.push(i);
      categories.push(i < fallbackLabels.length ? fallbackLabels[i] : `${i + 1}`);
    }
    for (const s of series) {
      s.values = keptIndices.map((idx) => (idx < s.values.length ? s.values[idx] : null));
    }

    return finalizeDataset(
      categories,
      series,
      chart.type === 'combo',
      chart.type === 'stacked-bar',
    );
  }

  // Quick range mode (default)
  const resolved = resolveSheetAndEval(
    chart.sourceSheetId,
    sheet,
    evaluated,
    workbook,
    evalCache,
  );
  if (!resolved.sheet) return emptyDataset();
  const srcSheet = resolved.sheet;
  const srcEval = resolved.evaluated;

  const info = analyzeQuickRange(srcSheet, srcEval, chart);
  if (!info || info.seriesCount < 1 || info.categoriesCount < 1) {
    return emptyDataset();
  }

  const colors = getPaletteColors(
    chart.palette,
    chart.type === 'pie' ? undefined : chart.accentColor,
    info.seriesCount,
  );

  const includeBlankX = Boolean(chart.includeBlankX);
  const includeBlankSeries = Boolean(chart.includeBlankSeries);
  const categories: string[] = [];
  const series: ChartSeries[] = [];

  if (!info.transposed) {
    const labelCol = info.firstLineIsLabels ? info.minCol : -1;
    const keptRows: number[] = [];
    for (let r = info.dataStartRow; r <= info.maxRow; r++) {
      if (labelCol >= 0) {
        const k = cellKey(r, labelCol);
        const label = formatDisplayValue(readCellEval(srcSheet, srcEval, r, labelCol), srcSheet.cells[k]?.style).trim();
        if (!includeBlankX && label === '') continue;
        keptRows.push(r);
        categories.push(label || `Row ${r + 1}`);
      } else {
        keptRows.push(r);
        categories.push(`${r + 1}`);
      }
    }

    for (let sIdx = 0; sIdx < info.seriesCount; sIdx++) {
      const c = info.dataStartCol + sIdx;
      const override = chart.seriesConfigs?.[sIdx];
      const headerKey = cellKey(info.minRow, c);
      const headerText = info.hasHeader
        ? formatDisplayValue(readCellEval(srcSheet, srcEval, info.minRow, c), srcSheet.cells[headerKey]?.style).trim()
        : '';
      if (info.hasHeader && !includeBlankSeries && !override?.name?.trim() && headerText === '') {
        continue;
      }
      const name = override?.name?.trim() || headerText || `Series ${sIdx + 1} (${colIndexToLetter(c)})`;

      const values: Array<number | null> = [];
      for (const r of keptRows) {
        values.push(toNumericCell(readCellEval(srcSheet, srcEval, r, c)));
      }
      const visibleIdx = series.length;
      series.push({
        id: override?.id,
        name,
        values,
        color: override?.color || colors[visibleIdx % colors.length],
        renderType: override?.renderType ?? defaultSeriesRenderType(chart.type, visibleIdx),
        yAxis: override?.yAxis ?? 'left',
      });
    }
  } else {
    // Transposed: columns are categories, rows are series
    const keptCols: number[] = [];
    for (let c = info.dataStartCol; c <= info.maxCol; c++) {
      if (info.firstLineIsLabels) {
        const k = cellKey(info.minRow, c);
        const label = formatDisplayValue(readCellEval(srcSheet, srcEval, info.minRow, c), srcSheet.cells[k]?.style).trim();
        if (!includeBlankX && label === '') continue;
        keptCols.push(c);
        categories.push(label || colIndexToLetter(c));
      } else {
        keptCols.push(c);
        categories.push(colIndexToLetter(c));
      }
    }

    for (let sIdx = 0; sIdx < info.seriesCount; sIdx++) {
      const r = info.dataStartRow + sIdx;
      const override = chart.seriesConfigs?.[sIdx];
      const headerKey = cellKey(r, info.minCol);
      const headerText = info.hasHeader
        ? formatDisplayValue(readCellEval(srcSheet, srcEval, r, info.minCol), srcSheet.cells[headerKey]?.style).trim()
        : '';
      if (info.hasHeader && !includeBlankSeries && !override?.name?.trim() && headerText === '') {
        continue;
      }
      const name = override?.name?.trim() || headerText || `Series ${sIdx + 1} (Row ${r + 1})`;

      const values: Array<number | null> = [];
      for (const c of keptCols) {
        values.push(toNumericCell(readCellEval(srcSheet, srcEval, r, c)));
      }
      const visibleIdx = series.length;
      series.push({
        id: override?.id,
        name,
        values,
        color: override?.color || colors[visibleIdx % colors.length],
        renderType: override?.renderType ?? defaultSeriesRenderType(chart.type, visibleIdx),
        yAxis: override?.yAxis ?? 'left',
      });
    }
  }

  return finalizeDataset(
    categories,
    series,
    chart.type === 'combo',
    chart.type === 'stacked-bar',
  );
}

export interface AxisScale {
  min: number;
  max: number;
  ticks: number[];
}

function computeNiceStep(span: number, targetTicks: number): number {
  const rawStep = span / Math.max(2, targetTicks - 1);
  const magnitude = Math.pow(10, Math.floor(Math.log10(rawStep)));
  const normalized = rawStep / magnitude;
  let niceNorm = 1;
  if (normalized <= 1) niceNorm = 1;
  else if (normalized <= 2) niceNorm = 2;
  else if (normalized <= 2.5) niceNorm = 2.5;
  else if (normalized <= 5) niceNorm = 5;
  else niceNorm = 10;
  return niceNorm * magnitude;
}

export function computeNiceAxisScale(
  rawMin: number,
  rawMax: number,
  targetTicks = 5,
  override?: { min?: number; max?: number },
): AxisScale {
  const hasCustomMin = typeof override?.min === 'number' && Number.isFinite(override.min);
  const hasCustomMax = typeof override?.max === 'number' && Number.isFinite(override.max);
  const validPair = !hasCustomMin || !hasCustomMax || override!.min! < override!.max!;

  if ((hasCustomMin || hasCustomMax) && validPair) {
    let min: number;
    let max: number;
    if (hasCustomMin && hasCustomMax) {
      min = override!.min!;
      max = override!.max!;
    } else if (hasCustomMin) {
      min = override!.min!;
      const rawHi = Number.isFinite(rawMax) ? rawMax : min;
      const fallbackSpan = Math.max(1, Math.abs(min) * 0.25 || 10);
      const hiBound = rawHi > min ? rawHi : min + fallbackSpan;
      const stepHi = computeNiceStep(hiBound - min, targetTicks);
      max = Math.ceil(hiBound / stepHi) * stepHi;
      if (max <= min) max = min + stepHi;
    } else {
      max = override!.max!;
      const autoLo = Math.min(0, Number.isFinite(rawMin) ? rawMin : 0);
      const fallbackSpan = Math.max(1, Math.abs(max) * 0.25 || 10);
      const loBound = autoLo < max ? autoLo : max - fallbackSpan;
      const stepLo = computeNiceStep(max - loBound, targetTicks);
      min = loBound < 0 ? Math.floor(loBound / stepLo) * stepLo : 0;
      if (min >= max) min = max - stepLo;
    }

    const span = max - min;
    const step = computeNiceStep(span, targetTicks);
    const roundTick = (v: number) => (Math.abs(v) < 1e-10 ? 0 : Number(v.toPrecision(10)));
    const ticks: number[] = [roundTick(min)];
    const firstMultiple = Math.ceil((min + step * 0.25) / step) * step;
    for (let v = firstMultiple; v <= max - step * 0.25; v += step) {
      ticks.push(roundTick(v));
    }
    ticks.push(roundTick(max));
    return { min, max, ticks };
  }

  const minBound = Math.min(0, rawMin);
  const maxBound = Math.max(0, rawMax);
  const span = maxBound - minBound;

  if (!Number.isFinite(span) || span === 0) {
    const base = maxBound > 0 ? maxBound : 10;
    return { min: 0, max: base, ticks: [0, base / 2, base] };
  }

  const step = computeNiceStep(span, targetTicks);
  const min = minBound < 0 ? Math.floor(minBound / step) * step : 0;
  const max = maxBound > 0 ? Math.ceil(maxBound / step) * step : 0;

  const ticks: number[] = [];
  for (let v = min; v <= max + step * 0.001; v += step) {
    // Round floating point noise
    ticks.push(Math.abs(v) < 1e-10 ? 0 : Number(v.toPrecision(10)));
  }

  return { min, max, ticks };
}

export function formatAxisTick(value: number): string {
  const abs = Math.abs(value);
  if (abs >= 1_000_000_000) return `${trimZeros(value / 1_000_000_000)}B`;
  if (abs >= 1_000_000) return `${trimZeros(value / 1_000_000)}M`;
  if (abs >= 10_000) return `${trimZeros(value / 1_000)}K`;
  if (abs >= 1_000) return value.toLocaleString(undefined, { maximumFractionDigits: 0 });
  if (Number.isInteger(value)) return String(value);
  if (abs < 1) return Number(value.toFixed(2)).toString();
  return Number(value.toFixed(1)).toString();
}

export function formatTooltipValue(value: number): string {
  if (Number.isInteger(value)) return value.toLocaleString();
  return value.toLocaleString(undefined, { maximumFractionDigits: 2 });
}

function trimZeros(n: number): string {
  return n.toFixed(1).replace(/\.0$/, '');
}

export function parseChartRangeString(
  raw: string,
  rowCount: number,
  colCount: number,
): NormalizedRange | null {
  const trimmed = raw.trim().replace(/\$/g, '');
  if (!trimmed) return null;
  const parts = trimmed.split(':');
  if (parts.length > 2) return null;
  const a = parseCellRef(parts[0].trim());
  const b = parts.length === 2 ? parseCellRef(parts[1].trim()) : a;
  if (!a || !b) return null;
  return {
    minRow: Math.max(0, Math.min(rowCount - 1, Math.min(a.row, b.row))),
    maxRow: Math.max(0, Math.min(rowCount - 1, Math.max(a.row, b.row))),
    minCol: Math.max(0, Math.min(colCount - 1, Math.min(a.col, b.col))),
    maxCol: Math.max(0, Math.min(colCount - 1, Math.max(a.col, b.col))),
  };
}

export function createDefaultChart(range: NormalizedRange, index = 1): SheetChart {
  return {
    id: `chart-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    title: index === 1 ? 'Chart 1' : `Chart ${index}`,
    type: 'column',
    range,
    firstRowHeader: true,
    palette: 'emerald',
    showLegend: true,
    showGridlines: true,
    showValues: false,
    donut: false,
    xLabel: '',
    yLabel: '',
  };
}

export const DEFAULT_CHART_WIDTH = 440;
export const DEFAULT_CHART_HEIGHT = 280;
export const MIN_CHART_WIDTH = 260;
export const MIN_CHART_HEIGHT = 190;
export const MAX_CHART_WIDTH = 960;
export const MAX_CHART_HEIGHT = 680;
export const CHART_MIN_X = 52;
export const CHART_MIN_Y = 32;
export const CHART_ROW_HEADER_W = 48;
export const CHART_COL_HEADER_H = 28;

export function clampChartLayout(layout: ChartLayout): ChartLayout {
  const width = Math.round(Math.max(MIN_CHART_WIDTH, Math.min(MAX_CHART_WIDTH, layout.width)));
  const height = Math.round(Math.max(MIN_CHART_HEIGHT, Math.min(MAX_CHART_HEIGHT, layout.height)));
  const x = Math.round(Math.max(CHART_MIN_X, layout.x));
  const y = Math.round(Math.max(CHART_MIN_Y, layout.y));
  return {
    x,
    y,
    width,
    height,
    ...(typeof layout.zIndex === 'number' && Number.isFinite(layout.zIndex)
      ? { zIndex: Math.round(layout.zIndex) }
      : {}),
  };
}

export function isValidChartLayout(raw: unknown): raw is ChartLayout {
  if (!raw || typeof raw !== 'object') return false;
  const l = raw as Partial<ChartLayout>;
  return (
    typeof l.x === 'number' &&
    Number.isFinite(l.x) &&
    typeof l.y === 'number' &&
    Number.isFinite(l.y) &&
    typeof l.width === 'number' &&
    Number.isFinite(l.width) &&
    typeof l.height === 'number' &&
    Number.isFinite(l.height)
  );
}

export function getNextChartZIndex(charts?: SheetChart[]): number {
  let maxZ = 10;
  for (const c of charts ?? []) {
    if (typeof c.layout?.zIndex === 'number' && c.layout.zIndex > maxZ) {
      maxZ = c.layout.zIndex;
    }
  }
  return maxZ + 1;
}

export function computeDefaultChartLayout(
  sheet: SheetData,
  range: NormalizedRange,
  existingCharts: SheetChart[] = [],
  cascadeIndex?: number,
): ChartLayout {
  let x = CHART_ROW_HEADER_W + 16;
  for (let c = 0; c <= range.maxCol && c < sheet.colCount; c++) {
    x += sheet.colWidths[c] ?? DEFAULT_COL_WIDTH;
  }

  let y = CHART_COL_HEADER_H + 8;
  for (let r = 0; r < range.minRow && r < sheet.rowCount; r++) {
    y += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  }

  // Cascade slightly if overlapping an existing chart's starting point
  const idx = cascadeIndex ?? existingCharts.length;
  let offsetX = 0;
  let offsetY = 0;
  if (idx > 0) {
    const candidateBaseX = Math.max(CHART_MIN_X, x);
    const candidateBaseY = Math.max(CHART_MIN_Y, y);
    let bump = 0;
    for (let step = 0; step < 12; step++) {
      const cx = candidateBaseX + bump * 28;
      const cy = candidateBaseY + bump * 28;
      const collides = existingCharts.some((c) => {
        if (!c.layout) return false;
        return Math.abs(c.layout.x - cx) < 20 && Math.abs(c.layout.y - cy) < 20;
      });
      if (!collides) break;
      bump++;
    }
    offsetX = bump * 28;
    offsetY = bump * 28;
  }

  return clampChartLayout({
    x: x + offsetX,
    y: y + offsetY,
    width: DEFAULT_CHART_WIDTH,
    height: DEFAULT_CHART_HEIGHT,
    zIndex: getNextChartZIndex(existingCharts),
  });
}

export function resolveChartLayout(
  sheet: SheetData,
  chart: SheetChart,
  fallbackIndex: number,
  allCharts: SheetChart[],
): ChartLayout {
  if (isValidChartLayout(chart.layout)) {
    return clampChartLayout(chart.layout);
  }
  const prior = allCharts.slice(0, fallbackIndex);
  return computeDefaultChartLayout(sheet, chart.range, prior, fallbackIndex);
}

export function duplicateChart(
  source: SheetChart,
  sheet: SheetData,
  allCharts: SheetChart[],
): SheetChart {
  const baseIndex = allCharts.findIndex((c) => c.id === source.id);
  const srcLayout = resolveChartLayout(sheet, source, Math.max(0, baseIndex), allCharts);
  const nextTitle = source.title.trim() ? `${source.title.trim()} Copy` : `Chart ${allCharts.length + 1}`;
  return {
    ...source,
    id: `chart-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    title: nextTitle,
    range: { ...source.range },
    ...(source.xAxisRange
      ? { xAxisRange: { ...source.xAxisRange, range: { ...source.xAxisRange.range } } }
      : {}),
    ...(source.seriesConfigs
      ? {
          seriesConfigs: source.seriesConfigs.map((sc) => ({
            ...sc,
            id: createChartSeriesId(),
            ...(sc.range ? { range: { ...sc.range } } : {}),
          })),
        }
      : {}),
    layout: clampChartLayout({
      x: srcLayout.x + 28,
      y: srcLayout.y + 28,
      width: srcLayout.width,
      height: srcLayout.height,
      zIndex: getNextChartZIndex(allCharts),
    }),
  };
}

/**
 * Deep-clones a chart with fresh chart & series IDs for a duplicated worksheet,
 * rebinding any source references pointing at `sourceSheetId` to `targetSheetId`
 * while preserving the exact same cell range coordinates and card layout.
 */
export function cloneChartForSheetCopy(
  chart: SheetChart,
  sourceSheetId: string,
  targetSheetId: string,
  tableIdMap?: Map<string, string>,
  tableNameMap?: Map<string, string>,
): SheetChart {
  const nextSourceSheetId =
    chart.sourceSheetId === sourceSheetId ? targetSheetId : chart.sourceSheetId;

  const nextXAxisRange = chart.xAxisRange
    ? {
        ...chart.xAxisRange,
        range: { ...chart.xAxisRange.range },
        ...(chart.xAxisRange.sourceSheetId === sourceSheetId
          ? { sourceSheetId: targetSheetId }
          : {}),
      }
    : undefined;

  const nextSeriesConfigs = chart.seriesConfigs
    ? chart.seriesConfigs.map((sc) => ({
        ...sc,
        id: createChartSeriesId(),
        ...(sc.range ? { range: { ...sc.range } } : {}),
        ...(sc.sourceSheetId === sourceSheetId ? { sourceSheetId: targetSheetId } : {}),
      }))
    : undefined;

  let nextTableAggregate = chart.tableAggregate;
  if (chart.tableAggregate) {
    const ownerRef = chart.tableAggregate.tableSheetId ?? chart.sourceSheetId ?? sourceSheetId;
    if (ownerRef === sourceSheetId) {
      const mappedTableId = tableIdMap?.get(chart.tableAggregate.tableId);
      const mappedTableName = chart.tableAggregate.tableName
        ? tableNameMap?.get(chart.tableAggregate.tableName)
        : undefined;
      nextTableAggregate = {
        ...chart.tableAggregate,
        tableSheetId: targetSheetId,
        ...(mappedTableId ? { tableId: mappedTableId } : {}),
        ...(mappedTableName ? { tableName: mappedTableName } : {}),
        ...(chart.tableAggregate.values
          ? { values: chart.tableAggregate.values.map((v) => ({ ...v })) }
          : {}),
        ...(chart.tableAggregate.filters
          ? {
              filters: chart.tableAggregate.filters.map((f) => ({
                ...f,
                allowedValues: f.allowedValues ? [...f.allowedValues] : null,
              })),
            }
          : {}),
      };
    }
  }

  return {
    ...chart,
    id: `chart-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    ...(nextSourceSheetId !== undefined ? { sourceSheetId: nextSourceSheetId } : {}),
    range: { ...chart.range },
    ...(nextXAxisRange ? { xAxisRange: nextXAxisRange } : {}),
    ...(nextSeriesConfigs ? { seriesConfigs: nextSeriesConfigs } : {}),
    ...(nextTableAggregate ? { tableAggregate: nextTableAggregate } : {}),
    ...(chart.layout ? { layout: { ...chart.layout } } : {}),
  };
}

function countStrictlyBefore(sortedAsc: number[], value: number): number {
  let lo = 0;
  let hi = sortedAsc.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sortedAsc[mid] < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function countUpTo(sortedAsc: number[], value: number): number {
  let lo = 0;
  let hi = sortedAsc.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sortedAsc[mid] <= value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function shiftSpanForInsert(
  min: number,
  max: number,
  insertAt: number,
  count: number,
): { min: number; max: number } | null {
  if (count <= 0 || insertAt > max) return null;
  return {
    min: insertAt <= min ? min + count : min,
    max: max + count,
  };
}

function shiftSpanForDelete(
  min: number,
  max: number,
  deletedAsc: number[],
): { min: number; max: number } | null {
  if (deletedAsc.length === 0) return null;
  const delUpToMax = countUpTo(deletedAsc, max);
  if (delUpToMax === 0) return null;
  const delBeforeMin = countStrictlyBefore(deletedAsc, min);
  const deletedInside = delUpToMax - delBeforeMin;
  const spanLen = max - min + 1;

  if (deletedInside >= spanLen) {
    const shifted = min - delBeforeMin;
    const clamped = shifted > 0 ? shifted - 1 : 0;
    return clamped === min && clamped === max ? null : { min: clamped, max: clamped };
  }

  const nextMin = min - delBeforeMin;
  const nextMax = max - delUpToMax;
  if (nextMin === min && nextMax === max) return null;
  return { min: nextMin, max: nextMax };
}

function shiftRangeOnInsert(
  range: NormalizedRange,
  axis: 'row' | 'col',
  insertAt: number,
  count: number,
): NormalizedRange {
  if (axis === 'row') {
    const next = shiftSpanForInsert(range.minRow, range.maxRow, insertAt, count);
    return next ? { ...range, minRow: next.min, maxRow: next.max } : range;
  }
  const next = shiftSpanForInsert(range.minCol, range.maxCol, insertAt, count);
  return next ? { ...range, minCol: next.min, maxCol: next.max } : range;
}

function shiftRangeOnDelete(
  range: NormalizedRange,
  axis: 'row' | 'col',
  deletedAsc: number[],
): NormalizedRange {
  if (axis === 'row') {
    const next = shiftSpanForDelete(range.minRow, range.maxRow, deletedAsc);
    return next ? { ...range, minRow: next.min, maxRow: next.max } : range;
  }
  const next = shiftSpanForDelete(range.minCol, range.maxCol, deletedAsc);
  return next ? { ...range, minCol: next.min, maxCol: next.max } : range;
}

function shiftChartRanges(
  chart: SheetChart,
  defaultSourceSheetId: string,
  affectedSheetId: string,
  shiftRange: (range: NormalizedRange) => NormalizedRange,
): SheetChart {
  const baseSheetId = chart.sourceSheetId ?? defaultSourceSheetId;
  let changed = false;

  let nextRange = chart.range;
  if (baseSheetId === affectedSheetId) {
    const shifted = shiftRange(chart.range);
    if (shifted !== chart.range) {
      nextRange = shifted;
      changed = true;
    }
  }

  let nextXAxisRange = chart.xAxisRange;
  if (chart.xAxisRange?.range) {
    const xSheetId = chart.xAxisRange.sourceSheetId ?? baseSheetId;
    if (xSheetId === affectedSheetId) {
      const shifted = shiftRange(chart.xAxisRange.range);
      if (shifted !== chart.xAxisRange.range) {
        nextXAxisRange = { ...chart.xAxisRange, range: shifted };
        changed = true;
      }
    }
  }

  let nextSeriesConfigs = chart.seriesConfigs;
  if (chart.seriesConfigs && chart.seriesConfigs.length > 0) {
    let scChanged = false;
    const mapped = chart.seriesConfigs.map((sc) => {
      if (!sc.range) return sc;
      const scSheetId = sc.sourceSheetId ?? baseSheetId;
      if (scSheetId !== affectedSheetId) return sc;
      const shifted = shiftRange(sc.range);
      if (shifted === sc.range) return sc;
      scChanged = true;
      return { ...sc, range: shifted };
    });
    if (scChanged) {
      nextSeriesConfigs = mapped;
      changed = true;
    }
  }

  if (!changed) return chart;
  return {
    ...chart,
    range: nextRange,
    ...(nextXAxisRange !== chart.xAxisRange ? { xAxisRange: nextXAxisRange } : {}),
    ...(nextSeriesConfigs !== chart.seriesConfigs ? { seriesConfigs: nextSeriesConfigs } : {}),
  };
}

function shiftChartsList(
  charts: SheetChart[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  shiftRange: (range: NormalizedRange) => NormalizedRange,
): SheetChart[] | undefined {
  if (!charts || charts.length === 0) return charts;
  let changed = false;
  const next = charts.map((chart) => {
    const shifted = shiftChartRanges(chart, ownerSheetId, affectedSheetId, shiftRange);
    if (shifted !== chart) changed = true;
    return shifted;
  });
  return changed ? next : charts;
}

function shiftDashboardInlineCharts(
  dashboard: DashboardConfig | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  shiftRange: (range: NormalizedRange) => NormalizedRange,
): DashboardConfig | undefined {
  if (!dashboard) return dashboard;

  const shiftSlots = (slots: DashboardConfig['slots']) => {
    let slotsChanged = false;
    const nextSlots = slots.map((slot) => {
      if (!slot || slot.kind !== 'inline-chart') return slot;
      const defaultSourceId = slot.chart.sourceSheetId ?? slot.sourceSheetId ?? ownerSheetId;
      const nextChart = shiftChartRanges(slot.chart, defaultSourceId, affectedSheetId, shiftRange);
      if (nextChart === slot.chart) return slot;
      slotsChanged = true;
      return { ...slot, chart: nextChart };
    });
    return slotsChanged ? nextSlots : slots;
  };

  const nextSlots = shiftSlots(dashboard.slots);
  let nextInsights = dashboard.insights;
  if (dashboard.insights && dashboard.insights.length > 0) {
    let insightsChanged = false;
    const mapped = dashboard.insights.map((ins) => {
      const shifted = shiftSlots(ins.slots);
      if (shifted === ins.slots) return ins;
      insightsChanged = true;
      return { ...ins, slots: shifted };
    });
    if (insightsChanged) {
      nextInsights = mapped;
    }
  }

  if (nextSlots === dashboard.slots && nextInsights === dashboard.insights) {
    return dashboard;
  }
  return {
    ...dashboard,
    slots: nextSlots,
    ...(nextInsights !== dashboard.insights ? { insights: nextInsights } : {}),
  };
}

/**
 * Updates worksheet chart ranges (`range`, `xAxisRange.range`, and `seriesConfigs[].range`)
 * when `count` rows or columns are inserted at `insertAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `charts` array if nothing changes.
 */
export function shiftChartsOnInsert(
  charts: SheetChart[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  axis: 'row' | 'col',
  insertAt: number,
  count = 1,
): SheetChart[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (n === 0 || !charts || charts.length === 0) return charts;
  return shiftChartsList(charts, ownerSheetId, affectedSheetId, (r) =>
    shiftRangeOnInsert(r, axis, insertAt, n),
  );
}

/**
 * Updates worksheet chart ranges (`range`, `xAxisRange.range`, and `seriesConfigs[].range`)
 * when rows or columns at sorted unique ascending indices `deletedAsc` are deleted on `affectedSheetId`.
 * Pure and reference-stable: returns the original `charts` array if nothing changes.
 */
export function shiftChartsOnDelete(
  charts: SheetChart[] | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  axis: 'row' | 'col',
  deletedAsc: number[],
): SheetChart[] | undefined {
  if (!charts || charts.length === 0 || deletedAsc.length === 0) return charts;
  return shiftChartsList(charts, ownerSheetId, affectedSheetId, (r) =>
    shiftRangeOnDelete(r, axis, deletedAsc),
  );
}

/**
 * Updates inline chart widgets inside a dashboard (`slots` and `insights[].slots`)
 * when `count` rows or columns are inserted at `insertAt` on `affectedSheetId`.
 * Pure and reference-stable: returns the original `dashboard` object if nothing changes.
 */
export function shiftDashboardChartsOnInsert(
  dashboard: DashboardConfig | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  axis: 'row' | 'col',
  insertAt: number,
  count = 1,
): DashboardConfig | undefined {
  const n = Math.max(0, Math.floor(count));
  if (n === 0 || !dashboard) return dashboard;
  return shiftDashboardInlineCharts(dashboard, ownerSheetId, affectedSheetId, (r) =>
    shiftRangeOnInsert(r, axis, insertAt, n),
  );
}

/**
 * Updates inline chart widgets inside a dashboard (`slots` and `insights[].slots`)
 * when rows or columns at sorted unique ascending indices `deletedAsc` are deleted on `affectedSheetId`.
 * Pure and reference-stable: returns the original `dashboard` object if nothing changes.
 */
export function shiftDashboardChartsOnDelete(
  dashboard: DashboardConfig | undefined,
  ownerSheetId: string,
  affectedSheetId: string,
  axis: 'row' | 'col',
  deletedAsc: number[],
): DashboardConfig | undefined {
  if (!dashboard || deletedAsc.length === 0) return dashboard;
  return shiftDashboardInlineCharts(dashboard, ownerSheetId, affectedSheetId, (r) =>
    shiftRangeOnDelete(r, axis, deletedAsc),
  );
}
