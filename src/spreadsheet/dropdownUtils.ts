import type {
  CellDropdown,
  DropdownOption,
  WorkbookData,
} from './types';

export interface DropdownColorPreset {
  id: string;
  label: string;
  bg: string;
  text: string;
  border: string;
  dot: string;
}

export const DROPDOWN_COLOR_PRESETS: DropdownColorPreset[] = [
  {
    id: 'slate',
    label: 'Slate',
    bg: '#F1F5F9',
    text: '#334155',
    border: '#CBD5E1',
    dot: '#64748B',
  },
  {
    id: 'emerald',
    label: 'Emerald',
    bg: '#ECFDF5',
    text: '#065F46',
    border: '#A7F3D0',
    dot: '#059669',
  },
  {
    id: 'teal',
    label: 'Teal',
    bg: '#F0FDFA',
    text: '#115E59',
    border: '#99F6E4',
    dot: '#0D9488',
  },
  {
    id: 'sky',
    label: 'Sky',
    bg: '#F0F9FF',
    text: '#075985',
    border: '#BAE6FD',
    dot: '#0284C7',
  },
  {
    id: 'indigo',
    label: 'Indigo',
    bg: '#EEF2FF',
    text: '#3730A3',
    border: '#C7D2FE',
    dot: '#4F46E5',
  },
  {
    id: 'violet',
    label: 'Violet',
    bg: '#F5F3FF',
    text: '#5B21B6',
    border: '#DDD6FE',
    dot: '#7C3AED',
  },
  {
    id: 'rose',
    label: 'Rose',
    bg: '#FFF1F2',
    text: '#9F1239',
    border: '#FECDD3',
    dot: '#E11D48',
  },
  {
    id: 'orange',
    label: 'Orange',
    bg: '#FFF7ED',
    text: '#9A3412',
    border: '#FED7AA',
    dot: '#EA580C',
  },
  {
    id: 'amber',
    label: 'Amber',
    bg: '#FFFBEB',
    text: '#92400E',
    border: '#FDE68A',
    dot: '#D97706',
  },
  {
    id: 'lime',
    label: 'Lime',
    bg: '#F7FEE7',
    text: '#3F6212',
    border: '#D9F99D',
    dot: '#65A30D',
  },
];

const AUTO_CYCLE_COLORS = ['emerald', 'sky', 'amber', 'rose', 'violet', 'teal', 'orange', 'indigo', 'lime', 'slate'];

export function getDropdownColorPreset(colorId?: string): DropdownColorPreset {
  if (!colorId) return DROPDOWN_COLOR_PRESETS[0];
  return (
    DROPDOWN_COLOR_PRESETS.find((preset) => preset.id === colorId) ?? DROPDOWN_COLOR_PRESETS[0]
  );
}

export function pickNextDropdownColor(existingCount: number): string {
  return AUTO_CYCLE_COLORS[existingCount % AUTO_CYCLE_COLORS.length];
}

export function createDropdownId(): string {
  return `dd-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function createDropdownOptionId(): string {
  return `opt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function createDefaultDropdown(existingNames: string[] = []): CellDropdown {
  const lower = new Set(existingNames.map((n) => n.trim().toLowerCase()));
  let idx = 1;
  let name = 'Dropdown';
  if (lower.has(name.toLowerCase())) {
    while (lower.has(`dropdown ${idx}`)) {
      idx++;
    }
    name = `Dropdown ${idx}`;
  }
  return {
    id: createDropdownId(),
    name,
    options: [
      { id: createDropdownOptionId(), label: 'Option 1', color: 'emerald' },
      { id: createDropdownOptionId(), label: 'Option 2', color: 'sky' },
      { id: createDropdownOptionId(), label: 'Option 3', color: 'amber' },
    ],
  };
}

export function findDropdownById(
  dropdowns: CellDropdown[] | undefined,
  dropdownId: string | undefined,
): CellDropdown | undefined {
  if (!dropdowns || !dropdownId) return undefined;
  return dropdowns.find((d) => d.id === dropdownId);
}

export function findDropdownOption(
  dropdown: CellDropdown | undefined,
  value: string | undefined,
): DropdownOption | undefined {
  if (!dropdown || value === undefined) return undefined;
  const target = value.trim().toLowerCase();
  if (!target) return undefined;
  return dropdown.options.find((opt) => opt.label.trim().toLowerCase() === target);
}

export function countDropdownUsage(
  workbook: WorkbookData | undefined,
  dropdownId: string,
): number {
  if (!workbook || !dropdownId) return 0;
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (cell.dropdownId === dropdownId) count++;
    }
  }
  return count;
}

/**
 * Count cell usage for all dropdowns in a single pass across the workbook.
 */
export function computeDropdownUsageCounts(
  workbook: WorkbookData | undefined,
): Record<string, number> {
  const counts: Record<string, number> = {};
  if (!workbook?.dropdowns || workbook.dropdowns.length === 0) return counts;
  const validIds = new Set<string>();
  for (const dd of workbook.dropdowns) {
    validIds.add(dd.id);
    counts[dd.id] = 0;
  }
  for (const sheet of workbook.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      const id = cell.dropdownId;
      if (id && validIds.has(id)) {
        counts[id] += 1;
      }
    }
  }
  return counts;
}

/**
 * Validates and sanitizes a serialized `WorkbookData.dropdowns` array.
 * Drops malformed entries while preserving empty options lists so managed
 * dropdowns never silently vanish on reload or file switch.
 */
export function sanitizeWorkbookDropdowns(raw: unknown): CellDropdown[] {
  if (!Array.isArray(raw)) return [];
  const validColors = new Set(DROPDOWN_COLOR_PRESETS.map((p) => p.id));
  const seenIds = new Set<string>();
  const out: CellDropdown[] = [];

  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Record<string, unknown>;
    const id = typeof rec.id === 'string' ? rec.id.trim() : '';
    if (!id || seenIds.has(id)) continue;
    seenIds.add(id);

    const name =
      typeof rec.name === 'string' && rec.name.trim().length > 0
        ? rec.name.trim()
        : 'Dropdown';

    const options: DropdownOption[] = [];
    const seenOptIds = new Set<string>();
    if (Array.isArray(rec.options)) {
      for (let i = 0; i < rec.options.length; i++) {
        const opt = rec.options[i];
        if (!opt || typeof opt !== 'object') continue;
        const optRec = opt as Record<string, unknown>;
        const optLabel = typeof optRec.label === 'string' ? optRec.label : '';
        const optId =
          typeof optRec.id === 'string' && optRec.id.trim().length > 0
            ? optRec.id.trim()
            : createDropdownOptionId();
        if (seenOptIds.has(optId)) continue;
        seenOptIds.add(optId);
        const color =
          typeof optRec.color === 'string' && validColors.has(optRec.color)
            ? optRec.color
            : pickNextDropdownColor(i);
        options.push({ id: optId, label: optLabel, color });
      }
    }

    out.push({ id, name, options });
  }

  return out;
}

export const MAX_DROPDOWN_RANGE_OPTIONS = 200;

const ERROR_TEXT_RE = /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|ERROR|SPILL|NUM|NULL)!?$/i;
const NATURAL_COLLATOR = new Intl.Collator(undefined, {
  numeric: true,
  sensitivity: 'base',
});

export interface DistinctValuesExtraction {
  values: string[];
  totalDistinct: number;
  truncated: boolean;
  totalCells: number;
  skippedBlanks: number;
  skippedErrors: number;
  rangeLabel: string;
  suggestedName: string;
}

/**
 * Generates a unique dropdown name from a preferred label (or falls back to "Dropdown").
 */
export function makeUniqueDropdownName(
  preferred: string | undefined,
  existingNames: string[] = [],
): string {
  const lower = new Set(existingNames.map((n) => n.trim().toLowerCase()));
  const base = preferred?.trim() || 'Dropdown';
  if (!lower.has(base.toLowerCase())) return base;
  let idx = 2;
  while (lower.has(`${base} ${idx}`.toLowerCase())) {
    idx++;
  }
  return `${base} ${idx}`;
}

/**
 * Extracts trimmed, case-insensitively deduplicated, natural A–Z sorted values
 * from one or more normalized cell ranges while skipping blank cells and formula errors.
 * Uses a sparse scan when the selection is larger than the populated cell map.
 */
export function extractDistinctValuesFromRanges(params: {
  cells: Record<string, { raw: string; style?: unknown }>;
  ranges: Array<{ minRow: number; maxRow: number; minCol: number; maxCol: number }>;
  getDisplayValue: (row: number, col: number, key: string) => string | null;
  parseKey: (key: string) => { row: number; col: number } | null;
  makeKey: (row: number, col: number) => string;
  formatRange: (range: { minRow: number; maxRow: number; minCol: number; maxCol: number }) => string;
  extraKeys?: string[];
  preferredName?: string;
  existingNames?: string[];
  maxOptions?: number;
}): DistinctValuesExtraction {
  const {
    cells,
    ranges,
    getDisplayValue,
    parseKey,
    makeKey,
    formatRange,
    extraKeys,
    preferredName,
    existingNames = [],
    maxOptions = MAX_DROPDOWN_RANGE_OPTIONS,
  } = params;

  let totalCells = 0;
  for (const r of ranges) {
    totalCells += (r.maxRow - r.minRow + 1) * (r.maxCol - r.minCol + 1);
  }

  const deduped = new Map<string, string>();
  const seenKeys = ranges.length > 1 || (extraKeys && extraKeys.length > 0) ? new Set<string>() : null;
  let skippedBlanks = 0;
  let skippedErrors = 0;
  let visitedNonEmpty = 0;

  const processCell = (row: number, col: number, key: string) => {
    if (seenKeys) {
      if (seenKeys.has(key)) return;
      seenKeys.add(key);
    }
    const text = getDisplayValue(row, col, key);
    if (text === null) {
      skippedBlanks++;
      return;
    }
    const trimmed = text.trim();
    if (!trimmed) {
      skippedBlanks++;
      return;
    }
    if (ERROR_TEXT_RE.test(trimmed)) {
      skippedErrors++;
      return;
    }
    visitedNonEmpty++;
    const lower = trimmed.toLowerCase();
    if (!deduped.has(lower)) {
      deduped.set(lower, trimmed);
    }
  };

  const cellEntries = Object.keys(cells);
  const sparseCount = cellEntries.length + (extraKeys?.length ?? 0);
  if (totalCells > sparseCount) {
    const scanKey = (k: string) => {
      const ref = parseKey(k);
      if (!ref) return;
      if (
        ranges.some(
          (n) =>
            ref.row >= n.minRow &&
            ref.row <= n.maxRow &&
            ref.col >= n.minCol &&
            ref.col <= n.maxCol,
        )
      ) {
        processCell(ref.row, ref.col, k);
      }
    };
    // Sparse scan: avoids iterating empty rows/columns on full-column or select-all selections
    for (const k of cellEntries) {
      scanKey(k);
    }
    if (extraKeys) {
      for (const k of extraKeys) {
        scanKey(k);
      }
    }
    skippedBlanks = Math.max(0, totalCells - visitedNonEmpty - skippedErrors);
  } else {
    for (const n of ranges) {
      for (let r = n.minRow; r <= n.maxRow; r++) {
        for (let c = n.minCol; c <= n.maxCol; c++) {
          processCell(r, c, makeKey(r, c));
        }
      }
    }
  }

  const sorted = Array.from(deduped.values()).sort((a, b) =>
    NATURAL_COLLATOR.compare(a, b),
  );
  const totalDistinct = sorted.length;
  const truncated = totalDistinct > maxOptions;
  const values = truncated ? sorted.slice(0, maxOptions) : sorted;

  const rangeLabel =
    ranges.length === 0
      ? ''
      : ranges.length === 1
        ? formatRange(ranges[0])
        : `${formatRange(ranges[0])}, +${ranges.length - 1} more`;

  return {
    values,
    totalDistinct,
    truncated,
    totalCells,
    skippedBlanks,
    skippedErrors,
    rangeLabel,
    suggestedName: makeUniqueDropdownName(preferredName, existingNames),
  };
}

