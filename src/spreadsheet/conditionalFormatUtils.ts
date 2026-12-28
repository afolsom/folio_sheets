import { cellKey, colIndexToLetter, parseCellRef } from './formulaEngine';
import { findNamedRangeByName, normalizeRangeBounds } from './namedRangeUtils';
import { formatSheetRefPrefix } from './rangePicker';
import { formatRangeA1 } from './tableUtils';
import type {
  CellAddress,
  ConditionalCellOperator,
  ConditionalColorScalePreset,
  ConditionalFormatRule,
  ConditionalFormatStyle,
  EvalValue,
  NormalizedRange,
  SheetData,
  WorkbookData,
} from './types';

export interface ComputedDataBar {
  /** Bar width as a percentage of cell width (0..100) */
  widthPct: number;
  /** Left offset as a percentage of cell width (0..100) */
  leftPct: number;
  color: string;
  isNegative: boolean;
  gradient?: boolean;
  /** Optional zero-axis hairline position (0..100) when negative values exist */
  axisPct?: number;
}

export interface ComputedConditionalCellFormat {
  bg?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  dataBar?: ComputedDataBar;
}

export interface ColorScalePresetDef {
  id: ConditionalColorScalePreset;
  label: string;
  minColor: string;
  midColor?: string;
  maxColor: string;
}

export const COLOR_SCALE_PRESETS: ColorScalePresetDef[] = [
  {
    id: 'red-yellow-green',
    label: 'Red – Yellow – Green',
    minColor: '#F8696B',
    midColor: '#FFEB84',
    maxColor: '#63BE7B',
  },
  {
    id: 'green-yellow-red',
    label: 'Green – Yellow – Red',
    minColor: '#63BE7B',
    midColor: '#FFEB84',
    maxColor: '#F8696B',
  },
  {
    id: 'white-green',
    label: 'White – Emerald',
    minColor: '#FFFFFF',
    maxColor: '#10B981',
  },
  {
    id: 'white-blue',
    label: 'White – Blue',
    minColor: '#FFFFFF',
    maxColor: '#3B82F6',
  },
  {
    id: 'white-red',
    label: 'White – Red',
    minColor: '#FFFFFF',
    maxColor: '#EF4444',
  },
  {
    id: 'blue-white-red',
    label: 'Blue – White – Red',
    minColor: '#60A5FA',
    midColor: '#FFFFFF',
    maxColor: '#F87171',
  },
];

export interface ConditionalStylePreset {
  id: string;
  label: string;
  style: ConditionalFormatStyle;
}

export const CF_STYLE_PRESETS: ConditionalStylePreset[] = [
  { id: 'red-fill', label: 'Light Red', style: { bg: '#FEE2E2', color: '#991B1B' } },
  { id: 'green-fill', label: 'Light Green', style: { bg: '#D1FAE5', color: '#065F46' } },
  { id: 'amber-fill', label: 'Light Amber', style: { bg: '#FEF3C7', color: '#92400E' } },
  { id: 'blue-fill', label: 'Light Blue', style: { bg: '#DBEAFE', color: '#1E40AF' } },
  { id: 'purple-fill', label: 'Light Violet', style: { bg: '#EDE9FE', color: '#5B21B6' } },
  { id: 'gray-fill', label: 'Soft Gray', style: { bg: '#E2E8F0', color: '#1E293B' } },
  { id: 'red-text', label: 'Red Text', style: { color: '#DC2626', bold: true } },
  { id: 'green-text', label: 'Green Text', style: { color: '#059669', bold: true } },
];

export const DATA_BAR_COLOR_PRESETS: { label: string; color: string; negativeColor: string }[] = [
  { label: 'Emerald', color: '#10B981', negativeColor: '#EF4444' },
  { label: 'Blue', color: '#3B82F6', negativeColor: '#EF4444' },
  { label: 'Amber', color: '#F59E0B', negativeColor: '#DC2626' },
  { label: 'Violet', color: '#8B5CF6', negativeColor: '#EC4899' },
  { label: 'Rose', color: '#F43F5E', negativeColor: '#64748B' },
  { label: 'Slate', color: '#64748B', negativeColor: '#DC2626' },
];

export const CF_OPERATOR_OPTIONS: {
  value: ConditionalCellOperator;
  label: string;
  allowCompareCell: boolean;
  needsValue: boolean;
  needsValue2: boolean;
}[] = [
  { value: 'gt', label: 'Greater than', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'gte', label: 'Greater than or equal', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'lt', label: 'Less than', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'lte', label: 'Less than or equal', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'eq', label: 'Equal to', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'neq', label: 'Not equal to', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'between', label: 'Between', allowCompareCell: false, needsValue: true, needsValue2: true },
  { value: 'not_between', label: 'Not between', allowCompareCell: false, needsValue: true, needsValue2: true },
  { value: 'contains', label: 'Text contains', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'not_contains', label: 'Text does not contain', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'starts_with', label: 'Starts with', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'ends_with', label: 'Ends with', allowCompareCell: true, needsValue: true, needsValue2: false },
  { value: 'is_blank', label: 'Is blank', allowCompareCell: false, needsValue: false, needsValue2: false },
  { value: 'is_not_blank', label: 'Is not blank', allowCompareCell: false, needsValue: false, needsValue2: false },
];

export function createConditionalFormatId(): string {
  return `cf-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function formatCellRefWithLocks(
  addr: CellAddress,
  lockRow?: boolean,
  lockCol?: boolean,
): string {
  return `${lockCol ? '$' : ''}${colIndexToLetter(addr.col)}${lockRow ? '$' : ''}${addr.row + 1}`;
}

export function parseCellRefWithLocks(raw: string): {
  addr: CellAddress;
  lockRow: boolean;
  lockCol: boolean;
} | null {
  const cleaned = raw.trim().replace(/^.*!/, '');
  const parsed = parseCellRef(cleaned);
  if (!parsed) return null;
  return {
    addr: { row: parsed.row, col: parsed.col },
    lockRow: parsed.absRow,
    lockCol: parsed.absCol,
  };
}

export function summarizeConditionalRule(rule: ConditionalFormatRule): string {
  const rangeLabel = formatRangeA1(rule.range);
  switch (rule.kind) {
    case 'color-scale': {
      const preset = COLOR_SCALE_PRESETS.find((p) => p.id === rule.colorScale?.preset);
      return `${rangeLabel} · Color scale (${preset?.label ?? 'Custom'})`;
    }
    case 'data-bar':
      return `${rangeLabel} · Data bars`;
    case 'duplicate-rows':
      return `${rangeLabel} · Duplicate rows`;
    case 'duplicate-values':
      return `${rangeLabel} · Duplicate values`;
    case 'unique-values':
      return `${rangeLabel} · Unique values`;
    case 'compare-cell': {
      const opLabel =
        CF_OPERATOR_OPTIONS.find((o) => o.value === (rule.operator ?? 'gt'))?.label ?? 'Compare';
      const refStr = rule.refNamedRange?.trim()
        ? rule.refNamedRange.trim()
        : rule.refCell
          ? formatCellRefWithLocks(rule.refCell, rule.refLockRow, rule.refLockCol)
          : '?';
      return `${rangeLabel} · ${opLabel} ${refStr}`;
    }
    case 'cell-value': {
      const op = rule.operator ?? 'gt';
      const opDef = CF_OPERATOR_OPTIONS.find((o) => o.value === op);
      const opLabel = opDef?.label ?? op;
      if (!opDef?.needsValue) return `${rangeLabel} · ${opLabel}`;
      if (opDef.needsValue2) {
        return `${rangeLabel} · ${opLabel} ${rule.value ?? ''} and ${rule.value2 ?? ''}`;
      }
      return `${rangeLabel} · ${opLabel} ${rule.value ?? ''}`;
    }
  }
}

export function parseCompareRefInput(
  raw: string,
  currentSheet: SheetData,
  workbook?: WorkbookData,
):
  | { kind: 'named'; name: string; sheetId: string; range: NormalizedRange }
  | { kind: 'cell'; addr: CellAddress; lockRow: boolean; lockCol: boolean; sheetId?: string }
  | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;

  // 1. Check workbook named ranges/cells first (case-insensitive)
  const named = findNamedRangeByName(trimmed, workbook);
  if (named) {
    return {
      kind: 'named',
      name: named.name,
      sheetId: named.sheetId,
      range: normalizeRangeBounds(named.range),
    };
  }

  // 2. Check optional Sheet! prefix (e.g., Sheet2!$C$2 or 'My Sheet'!C2)
  let sheetPrefix: string | null = null;
  let cellPart = trimmed;
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx !== -1) {
    sheetPrefix = trimmed.slice(0, bangIdx).trim();
    if (sheetPrefix.startsWith("'") && sheetPrefix.endsWith("'")) {
      sheetPrefix = sheetPrefix.slice(1, -1).replace(/''/g, "'");
    }
    cellPart = trimmed.slice(bangIdx + 1).trim();
  }

  const parsed = parseCellRef(cellPart);
  if (!parsed) return null;

  let refSheetId: string | undefined;
  if (sheetPrefix) {
    const matchedSheet = workbook?.sheets.find(
      (s) => !s.dashboard && s.name.toLowerCase() === sheetPrefix!.toLowerCase(),
    );
    if (!matchedSheet) return null;
    if (matchedSheet.id !== currentSheet.id) {
      refSheetId = matchedSheet.id;
    }
  }

  return {
    kind: 'cell',
    addr: { row: parsed.row, col: parsed.col },
    lockRow: parsed.absRow,
    lockCol: parsed.absCol,
    ...(refSheetId ? { sheetId: refSheetId } : {}),
  };
}

export function getCompareCellPreviewHint(
  rule: ConditionalFormatRule,
  workbook?: WorkbookData,
  ownerSheetId?: string,
): string | null {
  if (rule.kind !== 'compare-cell') return null;
  const startCell = formatCellRefWithLocks(
    { row: rule.range.minRow, col: rule.range.minCol },
    false,
    false,
  );
  const hasMultipleRows = rule.range.maxRow > rule.range.minRow;
  const hasMultipleCols = rule.range.maxCol > rule.range.minCol;

  if (rule.refNamedRange) {
    const named = findNamedRangeByName(rule.refNamedRange, workbook);
    if (!named) return `${startCell} → ${rule.refNamedRange} (missing name)`;
    const nr = normalizeRangeBounds(named.range);
    const isSingle = nr.minRow === nr.maxRow && nr.minCol === nr.maxCol;
    if (isSingle) {
      return `${startCell} → ${named.name} (${formatRangeA1(nr)})`;
    }
    const parts = [`${startCell} → ${named.name} (${formatCellRefWithLocks({ row: nr.minRow, col: nr.minCol }, false, false)})`];
    if (hasMultipleRows && nr.maxRow > nr.minRow) {
      const nextCell = formatCellRefWithLocks({ row: rule.range.minRow + 1, col: rule.range.minCol }, false, false);
      parts.push(`${nextCell} → ${formatCellRefWithLocks({ row: nr.minRow + 1, col: nr.minCol }, false, false)}`);
    } else if (hasMultipleCols && nr.maxCol > nr.minCol) {
      const nextCell = formatCellRefWithLocks({ row: rule.range.minRow, col: rule.range.minCol + 1 }, false, false);
      parts.push(`${nextCell} → ${formatCellRefWithLocks({ row: nr.minRow, col: nr.minCol + 1 }, false, false)}`);
    }
    return parts.join(', ');
  }

  if (!rule.refCell) return null;
  const crossPrefix =
    rule.refSheetId && rule.refSheetId !== ownerSheetId
      ? (() => {
          const s = workbook?.sheets.find((sh) => sh.id === rule.refSheetId);
          return s ? formatSheetRefPrefix(s.name) : '';
        })()
      : '';
  const startRef = `${crossPrefix}${formatCellRefWithLocks(rule.refCell, rule.refLockRow, rule.refLockCol)}`;
  const parts = [`${startCell} → ${startRef}`];
  if (hasMultipleRows) {
    const nextR = rule.range.minRow + 1;
    const nextCell = formatCellRefWithLocks({ row: nextR, col: rule.range.minCol }, false, false);
    const nextRef = `${crossPrefix}${formatCellRefWithLocks(
      {
        row: rule.refLockRow ? rule.refCell.row : rule.refCell.row + 1,
        col: rule.refCell.col,
      },
      false,
      false,
    )}`;
    parts.push(`${nextCell} → ${nextRef}`);
  } else if (hasMultipleCols) {
    const nextC = rule.range.minCol + 1;
    const nextCell = formatCellRefWithLocks({ row: rule.range.minRow, col: nextC }, false, false);
    const nextRef = `${crossPrefix}${formatCellRefWithLocks(
      {
        row: rule.refCell.row,
        col: rule.refLockCol ? rule.refCell.col : rule.refCell.col + 1,
      },
      false,
      false,
    )}`;
    parts.push(`${nextCell} → ${nextRef}`);
  }
  return parts.join(', ');
}

function toNumeric(val: EvalValue | undefined): number | null {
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

function toDisplayString(val: EvalValue | undefined): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') return val.error;
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  return String(val);
}

function isBlankValue(val: EvalValue | undefined): boolean {
  if (val === null || val === undefined) return true;
  if (typeof val === 'object') return false;
  return String(val).trim() === '';
}

function readCellEval(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  r: number,
  c: number,
): EvalValue {
  const k = cellKey(r, c);
  if (k in evaluated) return evaluated[k];
  const raw = sheet.cells[k]?.raw;
  if (raw === undefined || raw === null || raw === '') return null;
  return raw;
}

function matchesComparison(
  cellVal: EvalValue,
  op: ConditionalCellOperator,
  targetA: EvalValue | string | undefined,
  targetB?: EvalValue | string | undefined,
): boolean {
  if (op === 'is_blank') return isBlankValue(cellVal);
  if (op === 'is_not_blank') return !isBlankValue(cellVal);
  if (cellVal !== null && typeof cellVal === 'object') return false;

  const lhsStr = toDisplayString(cellVal).trim().toLowerCase();
  const rhsStr =
    targetA === undefined || targetA === null
      ? ''
      : typeof targetA === 'object'
        ? targetA.error.toLowerCase()
        : String(targetA).trim().toLowerCase();

  if (op === 'contains') return rhsStr !== '' && lhsStr.includes(rhsStr);
  if (op === 'not_contains') return rhsStr !== '' && !lhsStr.includes(rhsStr);
  if (op === 'starts_with') return rhsStr !== '' && lhsStr.startsWith(rhsStr);
  if (op === 'ends_with') return rhsStr !== '' && lhsStr.endsWith(rhsStr);

  const lhsNum = toNumeric(cellVal);
  const rhsNum = toNumeric(targetA as EvalValue);

  if (op === 'eq') {
    if (lhsNum !== null && rhsNum !== null) return lhsNum === rhsNum;
    if (isBlankValue(cellVal) && rhsStr === '') return true;
    return lhsStr === rhsStr;
  }
  if (op === 'neq') {
    if (lhsNum !== null && rhsNum !== null) return lhsNum !== rhsNum;
    if (isBlankValue(cellVal) && rhsStr === '') return false;
    return lhsStr !== rhsStr;
  }

  // Ordered numeric comparisons require valid numbers on both sides
  if (lhsNum === null || rhsNum === null) return false;
  if (op === 'gt') return lhsNum > rhsNum;
  if (op === 'gte') return lhsNum >= rhsNum;
  if (op === 'lt') return lhsNum < rhsNum;
  if (op === 'lte') return lhsNum <= rhsNum;

  const rhs2Num = toNumeric(targetB as EvalValue);
  if (rhs2Num === null) return false;
  const lo = Math.min(rhsNum, rhs2Num);
  const hi = Math.max(rhsNum, rhs2Num);
  if (op === 'between') return lhsNum >= lo && lhsNum <= hi;
  if (op === 'not_between') return lhsNum < lo || lhsNum > hi;
  return false;
}

function parseHexRgb(hex: string): [number, number, number] {
  const clean = hex.trim().replace(/^#/, '');
  if (clean.length === 3) {
    return [
      parseInt(clean[0] + clean[0], 16) || 0,
      parseInt(clean[1] + clean[1], 16) || 0,
      parseInt(clean[2] + clean[2], 16) || 0,
    ];
  }
  if (clean.length !== 6) return [255, 255, 255];
  return [
    parseInt(clean.slice(0, 2), 16) || 0,
    parseInt(clean.slice(2, 4), 16) || 0,
    parseInt(clean.slice(4, 6), 16) || 0,
  ];
}

function lerpHex(hexA: string, hexB: string, t: number): string {
  const clamped = Math.max(0, Math.min(1, t));
  const [r1, g1, b1] = parseHexRgb(hexA);
  const [r2, g2, b2] = parseHexRgb(hexB);
  const r = Math.round(r1 + (r2 - r1) * clamped);
  const g = Math.round(g1 + (g2 - g1) * clamped);
  const b = Math.round(b1 + (b2 - b1) * clamped);
  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b
    .toString(16)
    .padStart(2, '0')}`;
}

function isDarkRgb(hex: string): boolean {
  const [r, g, b] = parseHexRgb(hex);
  return (r * 299 + g * 587 + b * 114) / 1000 < 145;
}

function applyStyleIfEmpty(
  target: ComputedConditionalCellFormat,
  style: ConditionalFormatStyle | undefined,
): void {
  if (!style) return;
  if (target.bg === undefined && style.bg) target.bg = style.bg;
  if (target.color === undefined && style.color) target.color = style.color;
  if (target.bold === undefined && style.bold !== undefined) target.bold = style.bold;
  if (target.italic === undefined && style.italic !== undefined) target.italic = style.italic;
}

/**
 * Evaluates all enabled conditional formatting rules on a worksheet.
 * Rules run top-to-bottom: the first rule specifying a property (bg/color/bold/italic/dataBar) wins.
 */
export function evaluateConditionalFormats(
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): Map<string, ComputedConditionalCellFormat> {
  const result = new Map<string, ComputedConditionalCellFormat>();
  const rules = sheet.conditionalFormats;
  if (!rules || rules.length === 0) return result;

  const ensureEntry = (k: string): ComputedConditionalCellFormat => {
    let entry = result.get(k);
    if (!entry) {
      entry = {};
      result.set(k, entry);
    }
    return entry;
  };

  const maxRowIdx = Math.max(0, sheet.rowCount - 1);
  const maxColIdx = Math.max(0, sheet.colCount - 1);

  for (const rule of rules) {
    if (!rule.enabled) continue;
    const minR = Math.max(0, Math.min(maxRowIdx, rule.range.minRow));
    const maxR = Math.max(minR, Math.min(maxRowIdx, rule.range.maxRow));
    const minC = Math.max(0, Math.min(maxColIdx, rule.range.minCol));
    const maxC = Math.max(minC, Math.min(maxColIdx, rule.range.maxCol));

    if (rule.kind === 'cell-value') {
      const op = rule.operator ?? 'gt';
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const val = readCellEval(sheet, evaluated, r, c);
          if (matchesComparison(val, op, rule.value, rule.value2)) {
            applyStyleIfEmpty(ensureEntry(cellKey(r, c)), rule.style);
          }
        }
      }
      continue;
    }

    if (rule.kind === 'compare-cell') {
      const op = rule.operator ?? 'gt';
      if (rule.refNamedRange) {
        const named = findNamedRangeByName(rule.refNamedRange, workbook);
        if (!named) continue;
        const targetSheet =
          named.sheetId === sheet.id
            ? sheet
            : workbook?.sheets.find((s) => s.id === named.sheetId);
        if (!targetSheet) continue;
        const targetEval =
          targetSheet.id === sheet.id
            ? evaluated
            : evalCache?.get(targetSheet.id) ?? {};
        const nr = normalizeRangeBounds(named.range);
        const nrMaxR = Math.max(0, targetSheet.rowCount - 1);
        const nrMaxC = Math.max(0, targetSheet.colCount - 1);
        const isSingleRow = nr.minRow === nr.maxRow;
        const isSingleCol = nr.minCol === nr.maxCol;

        for (let r = minR; r <= maxR; r++) {
          for (let c = minC; c <= maxC; c++) {
            const targetR = isSingleRow ? nr.minRow : nr.minRow + (r - rule.range.minRow);
            const targetC = isSingleCol ? nr.minCol : nr.minCol + (c - rule.range.minCol);
            if (targetR < 0 || targetR > nrMaxR || targetC < 0 || targetC > nrMaxC) {
              continue;
            }
            if (!isSingleRow && targetR > nr.maxRow) continue;
            if (!isSingleCol && targetC > nr.maxCol) continue;
            const cellVal = readCellEval(sheet, evaluated, r, c);
            const refVal = readCellEval(targetSheet, targetEval, targetR, targetC);
            if (matchesComparison(cellVal, op, refVal)) {
              applyStyleIfEmpty(ensureEntry(cellKey(r, c)), rule.style);
            }
          }
        }
        continue;
      }

      if (!rule.refCell) continue;
      const targetSheet =
        !rule.refSheetId || rule.refSheetId === sheet.id
          ? sheet
          : workbook?.sheets.find((s) => s.id === rule.refSheetId);
      if (!targetSheet) continue;
      const targetEval =
        targetSheet.id === sheet.id
          ? evaluated
          : evalCache?.get(targetSheet.id) ?? {};
      const targetMaxRowIdx = Math.max(0, targetSheet.rowCount - 1);
      const targetMaxColIdx = Math.max(0, targetSheet.colCount - 1);

      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const targetR = rule.refLockRow
            ? rule.refCell.row
            : rule.refCell.row + (r - rule.range.minRow);
          const targetC = rule.refLockCol
            ? rule.refCell.col
            : rule.refCell.col + (c - rule.range.minCol);
          if (
            targetR < 0 ||
            targetR > targetMaxRowIdx ||
            targetC < 0 ||
            targetC > targetMaxColIdx
          ) {
            continue;
          }
          const cellVal = readCellEval(sheet, evaluated, r, c);
          const refVal = readCellEval(targetSheet, targetEval, targetR, targetC);
          if (matchesComparison(cellVal, op, refVal)) {
            applyStyleIfEmpty(ensureEntry(cellKey(r, c)), rule.style);
          }
        }
      }
      continue;
    }

    if (rule.kind === 'duplicate-values' || rule.kind === 'unique-values') {
      const counts = new Map<string, number>();
      const keysByCell: [string, string][] = [];
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const val = readCellEval(sheet, evaluated, r, c);
          if (isBlankValue(val)) continue;
          const norm = toDisplayString(val).trim().toLowerCase();
          const k = cellKey(r, c);
          counts.set(norm, (counts.get(norm) ?? 0) + 1);
          keysByCell.push([k, norm]);
        }
      }
      const wantDup = rule.kind === 'duplicate-values';
      for (const [k, norm] of keysByCell) {
        const cnt = counts.get(norm) ?? 0;
        if (wantDup ? cnt >= 2 : cnt === 1) {
          applyStyleIfEmpty(ensureEntry(k), rule.style);
        }
      }
      continue;
    }

    if (rule.kind === 'duplicate-rows') {
      const rowSignatures = new Map<string, number[]>();
      for (let r = minR; r <= maxR; r++) {
        const parts: string[] = [];
        let hasAny = false;
        for (let c = minC; c <= maxC; c++) {
          const val = readCellEval(sheet, evaluated, r, c);
          if (!isBlankValue(val)) hasAny = true;
          parts.push(toDisplayString(val).trim().toLowerCase());
        }
        if (!hasAny) continue;
        const sig = parts.join('\u001f');
        const existing = rowSignatures.get(sig);
        if (existing) existing.push(r);
        else rowSignatures.set(sig, [r]);
      }
      for (const rows of rowSignatures.values()) {
        if (rows.length < 2) continue;
        for (const r of rows) {
          for (let c = minC; c <= maxC; c++) {
            applyStyleIfEmpty(ensureEntry(cellKey(r, c)), rule.style);
          }
        }
      }
      continue;
    }

    if (rule.kind === 'color-scale') {
      const scale = rule.colorScale;
      if (!scale) continue;
      const numericCells: { k: string; num: number }[] = [];
      let minNum = Infinity;
      let maxNum = -Infinity;
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const n = toNumeric(readCellEval(sheet, evaluated, r, c));
          if (n === null) continue;
          numericCells.push({ k: cellKey(r, c), num: n });
          if (n < minNum) minNum = n;
          if (n > maxNum) maxNum = n;
        }
      }
      if (numericCells.length === 0) continue;
      const span = maxNum - minNum;
      for (const { k, num } of numericCells) {
        const t = span === 0 ? 0.5 : (num - minNum) / span;
        const bg = scale.midColor
          ? t <= 0.5
            ? lerpHex(scale.minColor, scale.midColor, t * 2)
            : lerpHex(scale.midColor, scale.maxColor, (t - 0.5) * 2)
          : lerpHex(scale.minColor, scale.maxColor, t);
        const entry = ensureEntry(k);
        if (entry.bg === undefined) {
          entry.bg = bg;
          if (entry.color === undefined && isDarkRgb(bg)) {
            entry.color = '#FFFFFF';
          }
        }
      }
      continue;
    }

    if (rule.kind === 'data-bar') {
      const bar = rule.dataBar;
      if (!bar) continue;
      const numericCells: { k: string; num: number }[] = [];
      let autoMin = Infinity;
      let autoMax = -Infinity;
      for (let r = minR; r <= maxR; r++) {
        for (let c = minC; c <= maxC; c++) {
          const n = toNumeric(readCellEval(sheet, evaluated, r, c));
          if (n === null) continue;
          numericCells.push({ k: cellKey(r, c), num: n });
          if (n < autoMin) autoMin = n;
          if (n > autoMax) autoMax = n;
        }
      }
      if (numericCells.length === 0) continue;

      const hasNeg =
        bar.min !== undefined ? bar.min < 0 : autoMin < 0;
      const hasPos =
        bar.max !== undefined ? bar.max > 0 : autoMax > 0;
      const lo = bar.min !== undefined ? bar.min : Math.min(0, autoMin);
      const hi = bar.max !== undefined ? bar.max : Math.max(0, autoMax);
      const totalSpan = hi - lo;
      if (totalSpan <= 0) continue;

      const axisPct = hasNeg && hasPos ? ((0 - lo) / totalSpan) * 100 : undefined;

      for (const { k, num } of numericCells) {
        const entry = ensureEntry(k);
        if (entry.dataBar !== undefined) continue;
        const clamped = Math.max(lo, Math.min(hi, num));
        const isNegative = clamped < 0;
        let leftPct = 0;
        let widthPct = 0;
        if (hasNeg && hasPos && axisPct !== undefined) {
          if (isNegative) {
            const pct = ((0 - clamped) / totalSpan) * 100;
            leftPct = Math.max(0, axisPct - pct);
            widthPct = Math.min(axisPct, pct);
          } else {
            leftPct = axisPct;
            widthPct = Math.min(100 - axisPct, (clamped / totalSpan) * 100);
          }
        } else if (hasNeg && !hasPos) {
          // All negative: anchor at right edge
          const pct = ((hi - clamped) / totalSpan) * 100;
          widthPct = Math.max(0, Math.min(100, pct));
          leftPct = 100 - widthPct;
        } else {
          widthPct = Math.max(0, Math.min(100, ((clamped - lo) / totalSpan) * 100));
          leftPct = 0;
        }

        entry.dataBar = {
          leftPct,
          widthPct,
          color: isNegative ? bar.negativeColor ?? '#EF4444' : bar.color,
          isNegative,
          gradient: bar.gradient !== false,
          axisPct,
        };
      }
    }
  }

  return result;
}

export function shiftConditionalFormatsOnInsertRow(
  rules: ConditionalFormatRule[] | undefined,
  insertAt: number,
  count = 1,
): ConditionalFormatRule[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!rules || rules.length === 0 || n === 0) return rules;
  return rules.map((rule) => {
    const r = rule.range;
    const nextRange: NormalizedRange = {
      ...r,
      minRow: insertAt <= r.minRow ? r.minRow + n : r.minRow,
      maxRow: insertAt <= r.maxRow ? r.maxRow + n : r.maxRow,
    };
    const shouldShiftRef = !rule.refNamedRange && !rule.refSheetId && rule.refCell;
    const nextRef =
      shouldShiftRef && rule.refCell && insertAt <= rule.refCell.row
        ? { row: rule.refCell.row + n, col: rule.refCell.col }
        : rule.refCell;
    return { ...rule, range: nextRange, ...(nextRef ? { refCell: nextRef } : {}) };
  });
}

export function shiftConditionalFormatsOnDeleteRow(
  rules: ConditionalFormatRule[] | undefined,
  delAt: number,
): ConditionalFormatRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  const next: ConditionalFormatRule[] = [];
  for (const rule of rules) {
    const r = rule.range;
    const minRow = delAt < r.minRow ? r.minRow - 1 : r.minRow;
    const maxRow = delAt <= r.maxRow ? r.maxRow - 1 : r.maxRow;
    if (maxRow < minRow) continue;
    const shouldShiftRef = !rule.refNamedRange && !rule.refSheetId && rule.refCell;
    const nextRef = shouldShiftRef && rule.refCell
      ? {
          row: Math.max(0, delAt < rule.refCell.row ? rule.refCell.row - 1 : rule.refCell.row),
          col: rule.refCell.col,
        }
      : rule.refCell;
    next.push({
      ...rule,
      range: { ...r, minRow, maxRow },
      ...(nextRef ? { refCell: nextRef } : {}),
    });
  }
  return next.length > 0 ? next : undefined;
}

export function shiftConditionalFormatsOnInsertCol(
  rules: ConditionalFormatRule[] | undefined,
  insertAt: number,
  count = 1,
): ConditionalFormatRule[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!rules || rules.length === 0 || n === 0) return rules;
  return rules.map((rule) => {
    const r = rule.range;
    const nextRange: NormalizedRange = {
      ...r,
      minCol: insertAt <= r.minCol ? r.minCol + n : r.minCol,
      maxCol: insertAt <= r.maxCol ? r.maxCol + n : r.maxCol,
    };
    const shouldShiftRef = !rule.refNamedRange && !rule.refSheetId && rule.refCell;
    const nextRef =
      shouldShiftRef && rule.refCell && insertAt <= rule.refCell.col
        ? { row: rule.refCell.row, col: rule.refCell.col + n }
        : rule.refCell;
    return { ...rule, range: nextRange, ...(nextRef ? { refCell: nextRef } : {}) };
  });
}

export function shiftConditionalFormatsOnDeleteCol(
  rules: ConditionalFormatRule[] | undefined,
  delAt: number,
): ConditionalFormatRule[] | undefined {
  if (!rules || rules.length === 0) return rules;
  const next: ConditionalFormatRule[] = [];
  for (const rule of rules) {
    const r = rule.range;
    const minCol = delAt < r.minCol ? r.minCol - 1 : r.minCol;
    const maxCol = delAt <= r.maxCol ? r.maxCol - 1 : r.maxCol;
    if (maxCol < minCol) continue;
    const shouldShiftRef = !rule.refNamedRange && !rule.refSheetId && rule.refCell;
    const nextRef = shouldShiftRef && rule.refCell
      ? {
          row: rule.refCell.row,
          col: Math.max(0, delAt < rule.refCell.col ? rule.refCell.col - 1 : rule.refCell.col),
        }
      : rule.refCell;
    next.push({
      ...rule,
      range: { ...r, minCol, maxCol },
      ...(nextRef ? { refCell: nextRef } : {}),
    });
  }
  return next.length > 0 ? next : undefined;
}
