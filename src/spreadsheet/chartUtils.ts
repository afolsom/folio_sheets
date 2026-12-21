import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  cellKey,
  colIndexToLetter,
  formatDisplayValue,
  isErrorValue,
  parseCellRef,
} from './formulaEngine';
import type {
  ChartLayout,
  ChartPaletteId,
  EvalValue,
  NormalizedRange,
  SheetChart,
  SheetData,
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
  name: string;
  values: Array<number | null>;
  color: string;
}

export interface ChartDataset {
  categories: string[];
  series: ChartSeries[];
  minValue: number;
  maxValue: number;
  hasData: boolean;
}

function toNumericCell(v: EvalValue): number | null {
  if (v === null || v === '' || typeof v === 'boolean' || isErrorValue(v)) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const cleaned = v.trim().replace(/[$,\s]/g, '');
  if (cleaned === '') return null;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    return Number.isFinite(p) ? p / 100 : null;
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

export function extractChartDataset(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  chart: SheetChart,
): ChartDataset {
  const minRow = Math.max(0, Math.min(chart.range.minRow, sheet.rowCount - 1));
  const maxRow = Math.max(minRow, Math.min(chart.range.maxRow, sheet.rowCount - 1));
  const minCol = Math.max(0, Math.min(chart.range.minCol, sheet.colCount - 1));
  const maxCol = Math.max(minCol, Math.min(chart.range.maxCol, sheet.colCount - 1));

  const rowCount = maxRow - minRow + 1;
  const colCount = maxCol - minCol + 1;
  const hasHeader = chart.firstRowHeader && rowCount >= 2;
  const dataStartRow = hasHeader ? minRow + 1 : minRow;

  if (dataStartRow > maxRow || colCount < 1) {
    return { categories: [], series: [], minValue: 0, maxValue: 0, hasData: false };
  }

  // Decide whether column 0 is category labels or a numeric series
  let firstColIsLabels = false;
  if (colCount >= 2) {
    let textCount = 0;
    let nonEmptyCount = 0;
    for (let r = dataStartRow; r <= maxRow; r++) {
      const k = cellKey(r, minCol);
      const val = evaluated[k] ?? null;
      if (val === null || val === '') continue;
      nonEmptyCount++;
      if (toNumericCell(val) === null) textCount++;
    }
    firstColIsLabels = nonEmptyCount > 0 ? textCount / nonEmptyCount >= 0.4 : true;
  }

  const labelCol = firstColIsLabels ? minCol : -1;
  const seriesStartCol = firstColIsLabels ? minCol + 1 : minCol;

  const categories: string[] = [];
  for (let r = dataStartRow; r <= maxRow; r++) {
    if (labelCol >= 0) {
      const k = cellKey(r, labelCol);
      const label = formatDisplayValue(evaluated[k] ?? null, sheet.cells[k]?.style).trim();
      categories.push(label || `Row ${r + 1}`);
    } else {
      categories.push(`${r + 1}`);
    }
  }

  const numSeries = Math.max(0, maxCol - seriesStartCol + 1);
  const colors = getPaletteColors(
    chart.palette,
    chart.type === 'pie' ? undefined : chart.accentColor,
    numSeries,
  );

  const series: ChartSeries[] = [];
  let minVal = Infinity;
  let maxVal = -Infinity;
  let anyNumber = false;

  for (let sIdx = 0; sIdx < numSeries; sIdx++) {
    const c = seriesStartCol + sIdx;
    const headerKey = cellKey(minRow, c);
    const headerText = hasHeader
      ? formatDisplayValue(evaluated[headerKey] ?? null, sheet.cells[headerKey]?.style).trim()
      : '';
    const name = headerText || `Series ${sIdx + 1} (${colIndexToLetter(c)})`;

    const values: Array<number | null> = [];
    for (let r = dataStartRow; r <= maxRow; r++) {
      const k = cellKey(r, c);
      const n = toNumericCell(evaluated[k] ?? null);
      values.push(n);
      if (n !== null) {
        anyNumber = true;
        if (n < minVal) minVal = n;
        if (n > maxVal) maxVal = n;
      }
    }
    series.push({
      name,
      values,
      color: colors[sIdx % colors.length],
    });
  }

  if (!anyNumber) {
    return { categories, series, minValue: 0, maxValue: 0, hasData: false };
  }

  return {
    categories,
    series,
    minValue: minVal,
    maxValue: maxVal,
    hasData: true,
  };
}

export interface AxisScale {
  min: number;
  max: number;
  ticks: number[];
}

export function computeNiceAxisScale(rawMin: number, rawMax: number, targetTicks = 5): AxisScale {
  const minBound = Math.min(0, rawMin);
  const maxBound = Math.max(0, rawMax);
  const span = maxBound - minBound;

  if (!Number.isFinite(span) || span === 0) {
    const base = maxBound > 0 ? maxBound : 10;
    return { min: 0, max: base, ticks: [0, base / 2, base] };
  }

  const rawStep = span / Math.max(2, targetTicks - 1);
  const magnitude = Math.pow(10, Math.floor(Math.log10(rawStep)));
  const normalized = rawStep / magnitude;
  let niceNorm = 1;
  if (normalized <= 1) niceNorm = 1;
  else if (normalized <= 2) niceNorm = 2;
  else if (normalized <= 2.5) niceNorm = 2.5;
  else if (normalized <= 5) niceNorm = 5;
  else niceNorm = 10;

  const step = niceNorm * magnitude;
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
    layout: clampChartLayout({
      x: srcLayout.x + 28,
      y: srcLayout.y + 28,
      width: srcLayout.width,
      height: srcLayout.height,
      zIndex: getNextChartZIndex(allCharts),
    }),
  };
}
