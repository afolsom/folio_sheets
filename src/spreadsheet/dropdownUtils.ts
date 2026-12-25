import type {
  CellDropdown,
  DropdownOption,
  SheetData,
  SheetTable,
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
 * Find the dropdownId used by data cells in a structured table column so newly
 * inserted rows automatically inherit the column's dropdown.
 */
export function getTableColumnDropdownId(
  sheet: SheetData,
  table: SheetTable,
  col: number,
  validDropdownIds?: Set<string>,
): string | undefined {
  if (col < table.range.minCol || col > table.range.maxCol) return undefined;
  const dataStart = table.hasHeaders ? table.range.minRow + 1 : table.range.minRow;
  const dataEnd = table.showTotalsRow ? table.range.maxRow - 1 : table.range.maxRow;
  if (dataEnd < dataStart) return undefined;

  for (let r = dataEnd; r >= dataStart; r--) {
    const id = sheet.cells[`${r},${col}`]?.dropdownId;
    if (id && (!validDropdownIds || validDropdownIds.has(id))) {
      return id;
    }
  }
  return undefined;
}
