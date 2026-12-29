import type {
  CellStyle,
  EvalValue,
  NormalizedRange,
  NumberFormatType,
  SheetData,
  SheetTable,
  TableCalculatedField,
  TableStyleId,
  WorkbookData,
} from './types';

export interface TableTheme {
  id: TableStyleId;
  label: string;
  headerBg: string;
  headerText: string;
  headerBorder: string;
  outerBorder: string;
  stripeBg: string;
  totalsBg: string;
  totalsBorder: string;
  accentBg: string;
  accentText: string;
}

export const TABLE_THEMES: Record<TableStyleId, TableTheme> = {
  emerald: {
    id: 'emerald',
    label: 'Emerald',
    headerBg: '#0D6E52',
    headerText: '#FFFFFF',
    headerBorder: '#065F46',
    outerBorder: '#0D6E52',
    stripeBg: '#F0FDF4',
    totalsBg: '#ECFDF5',
    totalsBorder: '#0D6E52',
    accentBg: '#D1FAE5',
    accentText: '#065F46',
  },
  slate: {
    id: 'slate',
    label: 'Slate',
    headerBg: '#334155',
    headerText: '#FFFFFF',
    headerBorder: '#1E293B',
    outerBorder: '#475569',
    stripeBg: '#F8FAFC',
    totalsBg: '#F1F5F9',
    totalsBorder: '#334155',
    accentBg: '#E2E8F0',
    accentText: '#1E293B',
  },
  ocean: {
    id: 'ocean',
    label: 'Ocean',
    headerBg: '#0369A1',
    headerText: '#FFFFFF',
    headerBorder: '#075985',
    outerBorder: '#0284C7',
    stripeBg: '#F0F9FF',
    totalsBg: '#E0F2FE',
    totalsBorder: '#0369A1',
    accentBg: '#BAE6FD',
    accentText: '#0C4A6E',
  },
  amber: {
    id: 'amber',
    label: 'Amber',
    headerBg: '#B45309',
    headerText: '#FFFFFF',
    headerBorder: '#92400E',
    outerBorder: '#D97706',
    stripeBg: '#FFFBEB',
    totalsBg: '#FEF3C7',
    totalsBorder: '#B45309',
    accentBg: '#FDE68A',
    accentText: '#78350F',
  },
  rose: {
    id: 'rose',
    label: 'Rose',
    headerBg: '#BE123C',
    headerText: '#FFFFFF',
    headerBorder: '#9F1239',
    outerBorder: '#E11D48',
    stripeBg: '#FFF1F2',
    totalsBg: '#FFE4E6',
    totalsBorder: '#BE123C',
    accentBg: '#FECDD3',
    accentText: '#881337',
  },
  indigo: {
    id: 'indigo',
    label: 'Indigo',
    headerBg: '#4338CA',
    headerText: '#FFFFFF',
    headerBorder: '#3730A3',
    outerBorder: '#4F46E5',
    stripeBg: '#EEF2FF',
    totalsBg: '#E0E7FF',
    totalsBorder: '#4338CA',
    accentBg: '#C7D2FE',
    accentText: '#312E81',
  },
};

export const TABLE_THEME_LIST: TableTheme[] = [
  TABLE_THEMES.emerald,
  TABLE_THEMES.slate,
  TABLE_THEMES.ocean,
  TABLE_THEMES.amber,
  TABLE_THEMES.rose,
  TABLE_THEMES.indigo,
];

export function getTableTheme(style?: TableStyleId): TableTheme {
  return (style && TABLE_THEMES[style]) || TABLE_THEMES.emerald;
}

export interface TableColumnField {
  /** 0-based absolute sheet column index */
  col: number;
  /** 0-based offset inside the table */
  index: number;
  /** Effective unique display field name (used inside Sales[Field]) */
  name: string;
  /** Lowercased key for case-insensitive matching */
  key: string;
}

export interface TableAutocompleteInfo {
  id: string;
  name: string;
  sheetId: string;
  sheetName: string;
  dataRowCount: number;
  fields: string[];
  hasTotalsRow: boolean;
  range: NormalizedRange;
}

export interface ResolvedTableLocation {
  table: SheetTable;
  sheet: SheetData;
}

// Local helpers so tableUtils stays dependency-free from formulaEngine (avoids circular imports)
function colToLetter(col: number): string {
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

function makeKey(row: number, col: number): string {
  return `${colToLetter(col)}${row + 1}`;
}

function looksLikeCellRef(name: string): boolean {
  const match = name.trim().match(/^\$?[A-Za-z]{1,3}\$?(\d{1,6})$/);
  if (!match) return false;
  const row = parseInt(match[1], 10);
  return row >= 1 && row <= 1048576;
}

function parseSimpleKey(k: string): { row: number; col: number } | null {
  const m = k.match(/^([A-Za-z]{1,3})(\d{1,6})$/);
  if (!m) return null;
  let col = 0;
  const upper = m[1].toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return { row: parseInt(m[2], 10) - 1, col: col - 1 };
}

export function normalizeTableRange(range: NormalizedRange): NormalizedRange {
  return {
    minRow: Math.min(range.minRow, range.maxRow),
    maxRow: Math.max(range.minRow, range.maxRow),
    minCol: Math.min(range.minCol, range.maxCol),
    maxCol: Math.max(range.minCol, range.maxCol),
  };
}

export function formatRangeA1(range: NormalizedRange): string {
  const a = makeKey(range.minRow, range.minCol);
  const b = makeKey(range.maxRow, range.maxCol);
  return a === b ? a : `${a}:${b}`;
}

export function parseA1RangeInput(input: string): NormalizedRange | null {
  const trimmed = input.trim().replace(/\$/g, '');
  const parts = trimmed.split(':');
  if (parts.length === 1) {
    const p = parseSimpleKey(parts[0].trim());
    if (!p || p.row < 0 || p.col < 0) return null;
    return { minRow: p.row, maxRow: p.row, minCol: p.col, maxCol: p.col };
  }
  if (parts.length === 2) {
    const a = parseSimpleKey(parts[0].trim());
    const b = parseSimpleKey(parts[1].trim());
    if (!a || !b || a.row < 0 || a.col < 0 || b.row < 0 || b.col < 0) return null;
    return {
      minRow: Math.min(a.row, b.row),
      maxRow: Math.max(a.row, b.row),
      minCol: Math.min(a.col, b.col),
      maxCol: Math.max(a.col, b.col),
    };
  }
  return null;
}

export function parseA1CellInput(input: string): { row: number; col: number } | null {
  const cleaned = input.trim().replace(/\$/g, '');
  const p = parseSimpleKey(cleaned);
  if (!p || p.row < 0 || p.col < 0) return null;
  return p;
}

export function tablesOverlap(a: NormalizedRange, b: NormalizedRange): boolean {
  return a.minRow <= b.maxRow && a.maxRow >= b.minRow && a.minCol <= b.maxCol && a.maxCol >= b.minCol;
}

export function getAllWorkbookTables(workbook?: WorkbookData): ResolvedTableLocation[] {
  if (!workbook) return [];
  const out: ResolvedTableLocation[] = [];
  for (const sheet of workbook.sheets) {
    for (const table of sheet.tables ?? []) {
      out.push({ table, sheet });
    }
  }
  return out;
}

export function findTableByName(
  name: string,
  activeSheet: SheetData,
  workbook?: WorkbookData,
): ResolvedTableLocation | null {
  const target = name.trim().toLowerCase();
  if (!target) return null;
  if (workbook) {
    for (const sheet of workbook.sheets) {
      const found = sheet.tables?.find((t) => t.name.toLowerCase() === target);
      if (found) return { table: found, sheet };
    }
    return null;
  }
  const found = activeSheet.tables?.find((t) => t.name.toLowerCase() === target);
  return found ? { table: found, sheet: activeSheet } : null;
}

export function findTableAt(
  tables: SheetTable[] | undefined,
  row: number,
  col: number,
): SheetTable | undefined {
  if (!tables || tables.length === 0) return undefined;
  return tables.find(
    (t) =>
      row >= t.range.minRow &&
      row <= t.range.maxRow &&
      col >= t.range.minCol &&
      col <= t.range.maxCol,
  );
}

export function findOverlappingTable(
  tables: SheetTable[] | undefined,
  range: NormalizedRange,
  excludeTableId?: string,
): SheetTable | undefined {
  if (!tables || tables.length === 0) return undefined;
  return tables.find((t) => t.id !== excludeTableId && tablesOverlap(t.range, range));
}

export function sanitizeTableNameInput(raw: string): string {
  return raw
    .trim()
    .replace(/\s+/g, '_')
    .replace(/[^A-Za-z0-9_.]/g, '');
}

export function validateTableName(
  raw: string,
  workbook: WorkbookData,
  excludeTableId?: string,
): { ok: true; name: string } | { ok: false; error: string } {
  const name = raw.trim();
  if (!name) {
    return { ok: false, error: 'Table name is required.' };
  }
  if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)) {
    return {
      ok: false,
      error: 'Start with a letter or underscore; use only letters, numbers, _ or . (no spaces).',
    };
  }
  if (name.length > 64) {
    return { ok: false, error: 'Table name must be 64 characters or fewer.' };
  }
  const upper = name.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') {
    return { ok: false, error: 'Table name cannot be TRUE or FALSE.' };
  }
  if (looksLikeCellRef(name)) {
    return { ok: false, error: 'Table name cannot look like a cell reference (e.g. A1, Q1).' };
  }
  const lower = name.toLowerCase();
  for (const sheet of workbook.sheets) {
    for (const t of sheet.tables ?? []) {
      if (t.id !== excludeTableId && t.name.toLowerCase() === lower) {
        return { ok: false, error: `A table named "${t.name}" already exists in this workbook.` };
      }
    }
  }
  for (const nr of workbook.namedRanges ?? []) {
    if (nr.name.toLowerCase() === lower) {
      return { ok: false, error: `A named range called "${nr.name}" already uses this name.` };
    }
  }
  return { ok: true, name };
}

export function suggestTableName(workbook: WorkbookData): string {
  const used = new Set([
    ...getAllWorkbookTables(workbook).map((entry) => entry.table.name.toLowerCase()),
    ...(workbook.namedRanges ?? []).map((nr) => nr.name.toLowerCase()),
  ]);
  let i = 1;
  while (used.has(`table${i}`)) i++;
  return `Table${i}`;
}

/**
 * Turns a free-form label (e.g. a SQLite table or tab name like "Monthly Orders" or "Q1")
 * into a valid, workbook-unique structured table identifier.
 */
export function suggestTableNameFromLabel(
  rawLabel: string,
  workbook?: WorkbookData,
  excludeSheetId?: string,
): string {
  let base = rawLabel
    .trim()
    .replace(/\s+/g, '_')
    .replace(/[^A-Za-z0-9_.]/g, '')
    .replace(/^[0-9.]+/, '');

  if (!base || !/^[A-Za-z_]/.test(base)) {
    base = base ? `_${base}` : 'QueryTable';
  }
  const upper = base.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE' || looksLikeCellRef(base)) {
    base = `${base}_Table`;
  }
  base = base.slice(0, 56);

  const used = new Set<string>();
  if (workbook) {
    for (const s of workbook.sheets) {
      if (excludeSheetId && s.id === excludeSheetId) continue;
      for (const t of s.tables ?? []) {
        used.add(t.name.toLowerCase());
      }
    }
    for (const nr of workbook.namedRanges ?? []) {
      used.add(nr.name.toLowerCase());
    }
  }

  if (!used.has(base.toLowerCase())) return base;
  let i = 2;
  while (used.has(`${base}_${i}`.toLowerCase())) i++;
  return `${base}_${i}`;
}

export function getTableDataBounds(table: SheetTable): {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  hasDataRows: boolean;
} {
  const minRow = table.hasHeaders ? table.range.minRow + 1 : table.range.minRow;
  const maxRow = table.showTotalsRow ? table.range.maxRow - 1 : table.range.maxRow;
  return {
    minRow,
    maxRow,
    minCol: table.range.minCol,
    maxCol: table.range.maxCol,
    hasDataRows: maxRow >= minRow,
  };
}

export function getTableColumnFields(
  table: SheetTable,
  sheet: SheetData,
  evaluated?: Record<string, EvalValue>,
): TableColumnField[] {
  const seen = new Map<string, number>();
  const fields: TableColumnField[] = [];
  let idx = 0;

  for (let col = table.range.minCol; col <= table.range.maxCol; col++) {
    let base = '';
    if (table.hasHeaders) {
      const k = makeKey(table.range.minRow, col);
      const ev = evaluated?.[k];
      if (ev !== undefined && ev !== null && ev !== '' && typeof ev !== 'object') {
        base = String(ev).trim();
      } else {
        const raw = sheet.cells[k]?.raw?.trim() ?? '';
        if (raw && !raw.startsWith('=')) base = raw;
        else if (raw) base = raw;
      }
    }
    if (!base) {
      base = `Column ${idx + 1}`;
    }

    const lowerBase = base.toLowerCase();
    const count = seen.get(lowerBase) ?? 0;
    seen.set(lowerBase, count + 1);
    let finalName = base;
    if (count > 0) {
      let suffix = count + 1;
      while (seen.has(`${lowerBase}${suffix}`)) suffix++;
      finalName = `${base}${suffix}`;
      seen.set(finalName.toLowerCase(), 1);
    }

    fields.push({
      col,
      index: idx,
      name: finalName,
      key: finalName.toLowerCase(),
    });
    idx++;
  }

  return fields;
}

/**
 * Returns sorted, case-insensitively deduplicated non-empty display values
 * from the data rows of a table column (excluding header and totals rows).
 */
export function getDistinctFieldValues(
  table: SheetTable,
  sheet: SheetData,
  col: number,
  evaluated?: Record<string, EvalValue>,
): string[] {
  const bounds = getTableDataBounds(table);
  if (!bounds.hasDataRows) return [];

  const seen = new Map<string, string>();
  for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
    const k = makeKey(r, col);
    let val = '';
    const ev = evaluated?.[k];
    if (ev !== undefined && ev !== null && ev !== '' && typeof ev !== 'object') {
      const s = String(ev).trim();
      // Skip spreadsheet error tokens in dropdown suggestions
      if (!/^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|SPILL!|CALC!)$/i.test(s)) {
        val = s;
      }
    } else {
      const raw = sheet.cells[k]?.raw?.trim() ?? '';
      if (raw && !raw.startsWith('=')) {
        val = raw;
      }
    }
    if (!val) continue;
    const key = val.toLowerCase();
    if (!seen.has(key)) {
      seen.set(key, val);
    }
  }

  return Array.from(seen.values()).sort((a, b) =>
    a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }),
  );
}

export function buildWorkbookTableAutocompleteList(
  workbook: WorkbookData | undefined,
  activeSheet: SheetData | null,
  activeEvaluated: Record<string, EvalValue>,
): TableAutocompleteInfo[] {
  const sheets = workbook ? workbook.sheets : activeSheet ? [activeSheet] : [];
  const list: TableAutocompleteInfo[] = [];
  for (const s of sheets) {
    const ev = activeSheet && s.id === activeSheet.id ? activeEvaluated : undefined;
    for (const t of s.tables ?? []) {
      const bounds = getTableDataBounds(t);
      const fields = getTableColumnFields(t, s, ev).map((f) => f.name);
      list.push({
        id: t.id,
        name: t.name,
        sheetId: s.id,
        sheetName: s.name,
        dataRowCount: bounds.hasDataRows ? bounds.maxRow - bounds.minRow + 1 : 0,
        fields,
        hasTotalsRow: Boolean(t.showTotalsRow),
        range: t.range,
      });
    }
  }
  return list;
}

/**
 * Splits a bracketed structured reference specifier (without the outer brackets)
 * at top-level commas, respecting nested brackets and escaped `'[` / `']` sequences.
 */
function splitSpecParts(inner: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i];
    if (ch === "'" && i + 1 < inner.length && "[]#'@".includes(inner[i + 1])) {
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']') depth = Math.max(0, depth - 1);
    else if (ch === ',' && depth === 0) {
      parts.push(inner.slice(start, i).trim());
      start = i + 1;
    }
  }
  parts.push(inner.slice(start).trim());
  return parts.filter((p) => p.length > 0);
}

function unescapeFieldToken(raw: string): string {
  let s = raw.trim();
  if (s.startsWith('[') && s.endsWith(']')) {
    s = s.slice(1, -1).trim();
  }
  return s.replace(/'([\[\]#'@])/g, '$1').trim();
}

function splitColRangeToken(raw: string): [string, string] | null {
  let depth = 0;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (ch === "'" && i + 1 < raw.length && "[]#'@".includes(raw[i + 1])) {
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']') depth = Math.max(0, depth - 1);
    else if (ch === ':' && depth === 0) {
      const left = raw.slice(0, i).trim();
      const right = raw.slice(i + 1).trim();
      if (left && right) return [left, right];
    }
  }
  return null;
}

export interface StructuredRefResolveResult {
  range: NormalizedRange;
  table: SheetTable;
  sheet: SheetData;
}

/**
 * Resolves Excel-style structured references such as:
 * - Bare table name (`spec === ''`) -> data rows, all columns
 * - `Sales[Amount]` -> data rows, Amount column
 * - `Sales[Qty:Amount]` or `Sales[[Qty]:[Amount]]` -> data rows, Qty..Amount
 * - `Sales[@Amount]` or `Sales[@[Unit Price]]` -> current row, Amount column
 * - `Sales[#All]`, `Sales[#Headers]`, `Sales[#Data]`, `Sales[#Totals]`, `Sales[#This Row]`
 * - `Sales[[#Headers],[Amount]]`, `Sales[[#All],[Qty]:[Amount]]`, `Sales[[#This Row],[Amount]]`
 */
export function resolveStructuredReference(
  tableName: string,
  rawSpec: string,
  activeSheet: SheetData,
  workbook: WorkbookData | undefined,
  currentRow: number,
  currentSheetId: string,
  headerEvaluator?: (sheet: SheetData, table: SheetTable) => Record<string, EvalValue> | undefined,
  currentCol?: number,
): StructuredRefResolveResult | { error: string } {
  const loc = tableName
    ? findTableByName(tableName, activeSheet, workbook)
    : (() => {
        if (currentCol === undefined || currentCol < 0 || currentRow < 0) return null;
        const found = findTableAt(activeSheet.tables, currentRow, currentCol);
        return found ? { table: found, sheet: activeSheet } : null;
      })();
  if (!loc) return { error: tableName ? '#NAME?' : '#VALUE!' };
  const { table, sheet } = loc;
  const dataBounds = getTableDataBounds(table);
  const spec = rawSpec.trim();

  const allRange = (): NormalizedRange => ({ ...table.range });
  const headerRange = (): NormalizedRange | { error: string } => {
    if (!table.hasHeaders) return { error: '#REF!' };
    return {
      minRow: table.range.minRow,
      maxRow: table.range.minRow,
      minCol: table.range.minCol,
      maxCol: table.range.maxCol,
    };
  };
  const totalsRange = (): NormalizedRange | { error: string } => {
    if (!table.showTotalsRow) return { error: '#REF!' };
    return {
      minRow: table.range.maxRow,
      maxRow: table.range.maxRow,
      minCol: table.range.minCol,
      maxCol: table.range.maxCol,
    };
  };
  const dataRange = (): NormalizedRange | { error: string } => {
    if (!dataBounds.hasDataRows) return { error: '#REF!' };
    return {
      minRow: dataBounds.minRow,
      maxRow: dataBounds.maxRow,
      minCol: dataBounds.minCol,
      maxCol: dataBounds.maxCol,
    };
  };
  const thisRowRange = (): NormalizedRange | { error: string } => {
    if (sheet.id !== currentSheetId) return { error: '#VALUE!' };
    if (!dataBounds.hasDataRows || currentRow < dataBounds.minRow || currentRow > dataBounds.maxRow) {
      return { error: '#VALUE!' };
    }
    return {
      minRow: currentRow,
      maxRow: currentRow,
      minCol: table.range.minCol,
      maxCol: table.range.maxCol,
    };
  };

  // Bare table name: Sales -> #Data
  if (spec === '') {
    const d = dataRange();
    if ('error' in d) return d;
    return { range: d, table, sheet };
  }

  let rowBounds: NormalizedRange | null = null;
  let colSpecRaw: string | null = null;

  // Handle shorthand `[@Field]` or `[@[Field Name]]` or `[@[Col1]:[Col2]]`
  if (spec.startsWith('@')) {
    const tr = thisRowRange();
    if ('error' in tr) return tr;
    rowBounds = tr;
    const rest = spec.slice(1).trim();
    colSpecRaw = rest || null;
  } else {
    const parts = splitSpecParts(spec);
    if (parts.length === 0) {
      const d = dataRange();
      if ('error' in d) return d;
      return { range: d, table, sheet };
    }

    const rowParts: string[] = [];
    const colParts: string[] = [];

    for (const part of parts) {
      const clean = unescapeFieldToken(part);
      const upper = clean.toUpperCase();
      if (
        upper === '#ALL' ||
        upper === '#HEADERS' ||
        upper === '#DATA' ||
        upper === '#TOTALS' ||
        upper === '#THIS ROW'
      ) {
        rowParts.push(upper);
      } else {
        colParts.push(part);
      }
    }

    if (rowParts.length === 0) {
      const d = dataRange();
      if ('error' in d) return d;
      rowBounds = d;
    } else if (rowParts.length === 1) {
      const r =
        rowParts[0] === '#ALL'
          ? allRange()
          : rowParts[0] === '#HEADERS'
            ? headerRange()
            : rowParts[0] === '#TOTALS'
              ? totalsRange()
              : rowParts[0] === '#THIS ROW'
                ? thisRowRange()
                : dataRange();
      if ('error' in r) return r;
      rowBounds = r;
    } else {
      // Allow combining #Headers+#Data or #Data+#Totals cleanly
      let minR = Infinity;
      let maxR = -Infinity;
      for (const rp of rowParts) {
        const r =
          rp === '#ALL'
            ? allRange()
            : rp === '#HEADERS'
              ? headerRange()
              : rp === '#TOTALS'
                ? totalsRange()
                : rp === '#THIS ROW'
                  ? thisRowRange()
                  : dataRange();
        if ('error' in r) return r;
        minR = Math.min(minR, r.minRow);
        maxR = Math.max(maxR, r.maxRow);
      }
      rowBounds = {
        minRow: minR,
        maxRow: maxR,
        minCol: table.range.minCol,
        maxCol: table.range.maxCol,
      };
    }

    if (colParts.length > 0) {
      colSpecRaw = colParts.join(':');
      // If user wrote `[[#Headers],[Amount]]`, colParts has 1 entry (`[Amount]`).
      if (colParts.length === 1) colSpecRaw = colParts[0];
      else if (colParts.length > 2) return { error: '#REF!' };
    }
  }

  if (!colSpecRaw) {
    return { range: rowBounds, table, sheet };
  }

  const evalHeaders = headerEvaluator ? headerEvaluator(sheet, table) : undefined;
  const fields = getTableColumnFields(table, sheet, evalHeaders);

  const findColByName = (token: string): number | null => {
    const clean = unescapeFieldToken(token).toLowerCase();
    const exact = fields.find((f) => f.key === clean);
    return exact ? exact.col : null;
  };

  const rangePair = splitColRangeToken(colSpecRaw);
  if (rangePair) {
    const c1 = findColByName(rangePair[0]);
    const c2 = findColByName(rangePair[1]);
    if (c1 === null || c2 === null) return { error: '#REF!' };
    return {
      range: {
        minRow: rowBounds.minRow,
        maxRow: rowBounds.maxRow,
        minCol: Math.min(c1, c2),
        maxCol: Math.max(c1, c2),
      },
      table,
      sheet,
    };
  }

  const col = findColByName(colSpecRaw);
  if (col === null) return { error: '#REF!' };
  return {
    range: {
      minRow: rowBounds.minRow,
      maxRow: rowBounds.maxRow,
      minCol: col,
      maxCol: col,
    },
    table,
    sheet,
  };
}

/**
 * Formats a clean structured reference string for insertion into a formula.
 * e.g. formatStructuredRef('Sales', 'Amount') -> 'Sales[Amount]'
 */
export function formatStructuredRef(tableName: string, fieldName?: string): string {
  if (!fieldName) return tableName;
  const escaped = fieldName.replace(/([\[\]#'@])/g, "'$1");
  return `${tableName}[${escaped}]`;
}

/**
 * Formats a same-row implicit structured reference for use inside a table formula.
 * e.g. formatThisRowRef('Unit Price') -> '[@[Unit Price]]'
 */
export function formatThisRowRef(fieldName: string): string {
  const escaped = fieldName.replace(/([\[\]#'@])/g, "'$1");
  return `[@[${escaped}]]`;
}

/**
 * Formats a same-row implicit structured column range reference for use inside a table formula.
 * e.g. formatThisRowRangeRef('Qty', 'Price') -> '[@[Qty]:[Price]]'
 */
export function formatThisRowRangeRef(fieldA: string, fieldB: string): string {
  const escA = fieldA.replace(/([\[\]#'@])/g, "'$1");
  const escB = fieldB.replace(/([\[\]#'@])/g, "'$1");
  return `[@[${escA}]:[${escB}]]`;
}

/**
 * Updates references to `oldName` inside a formula when a table is renamed.
 * Leaves string literals untouched.
 */
export function renameTableInFormula(formula: string, oldName: string, newName: string): string {
  if (!formula.startsWith('=') || !oldName || oldName.toLowerCase() === newName.toLowerCase()) {
    return formula;
  }
  const escaped = oldName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // Match string literals OR standalone identifier matching oldName (not preceded by ident char or dot,
  // and not followed by '(' which would be a function call or another ident char/dot).
  const re = new RegExp(
    `("[^"]*(?:""[^"]*)*")|(^|[^A-Za-z0-9_.])(${escaped})(?=\\[|[^A-Za-z0-9_.(]|$)`,
    'gi',
  );
  return formula.replace(re, (full, strLit: string | undefined, prefix: string | undefined) => {
    if (strLit !== undefined) return full;
    return `${prefix ?? ''}${newName}`;
  });
}

// --- Row / Column Insert & Delete Table Bound Shifts ---

export function shiftTablesOnInsertRow(
  tables: SheetTable[] | undefined,
  insertAt: number,
  shiftFn?: (formula: string, dRow: number, dCol: number) => string,
  count = 1,
): SheetTable[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!tables || tables.length === 0) return undefined;
  if (n === 0) return tables;
  return tables.map((t) => {
    const { minRow, maxRow, minCol, maxCol } = t.range;
    let nextCalculated = t.calculatedFields;
    if (t.calculatedFields) {
      const nextMap: Record<number, TableCalculatedField> = {};
      for (const [k, v] of Object.entries(t.calculatedFields)) {
        const off = Number(k);
        if (v.baseRow !== undefined && insertAt <= v.baseRow) {
          const nextFormula =
            v.formula && shiftFn ? shiftFn(v.formula, n, 0) : v.formula;
          nextMap[off] = {
            ...(nextFormula ? { formula: nextFormula } : {}),
            baseRow: v.baseRow + n,
          };
        } else {
          nextMap[off] = v;
        }
      }
      nextCalculated = nextMap;
    }
    return {
      ...t,
      range: {
        minRow: insertAt <= minRow ? minRow + n : minRow,
        maxRow: insertAt <= maxRow ? maxRow + n : maxRow,
        minCol,
        maxCol,
      },
      ...(nextCalculated !== undefined ? { calculatedFields: nextCalculated } : {}),
    };
  });
}

export function shiftTablesOnDeleteRow(
  tables: SheetTable[] | undefined,
  delAt: number,
  shiftFn?: (formula: string, dRow: number, dCol: number) => string,
): SheetTable[] | undefined {
  if (!tables || tables.length === 0) return undefined;
  const next: SheetTable[] = [];
  for (const t of tables) {
    const { minRow, maxRow, minCol, maxCol } = t.range;
    if (delAt === minRow && t.hasHeaders) {
      // Deleting the header row removes the table definition
      continue;
    }
    const nextMin = delAt < minRow ? minRow - 1 : minRow;
    const nextMax = delAt <= maxRow ? maxRow - 1 : maxRow;
    if (nextMax < nextMin) continue;
    let nextCalculated = t.calculatedFields;
    if (t.calculatedFields) {
      const nextMap: Record<number, TableCalculatedField> = {};
      for (const [k, v] of Object.entries(t.calculatedFields)) {
        const off = Number(k);
        if (v.baseRow !== undefined && delAt < v.baseRow) {
          const nextFormula =
            v.formula && shiftFn ? shiftFn(v.formula, -1, 0) : v.formula;
          nextMap[off] = {
            ...(nextFormula ? { formula: nextFormula } : {}),
            baseRow: v.baseRow - 1,
          };
        } else if (v.baseRow !== undefined && delAt === v.baseRow) {
          // Template row itself was deleted — clear stored formula so live bottom-up scan takes over
          nextMap[off] = {};
        } else {
          nextMap[off] = v;
        }
      }
      nextCalculated = nextMap;
    }
    next.push({
      ...t,
      range: { minRow: nextMin, maxRow: nextMax, minCol, maxCol },
      ...(nextCalculated !== undefined ? { calculatedFields: nextCalculated } : {}),
    });
  }
  return next.length > 0 ? next : undefined;
}

export function isTableColumnCalculated(table: SheetTable, col: number): boolean {
  if (!table.calculatedFields) return false;
  const offset = col - table.range.minCol;
  if (offset < 0 || col > table.range.maxCol) return false;
  return Object.prototype.hasOwnProperty.call(table.calculatedFields, offset);
}

/**
 * Finds the active formula template for a table column:
 * 1) Explicit formula stored on `table.calculatedFields[colOffset]`
 * 2) Otherwise, the bottom-most data-row cell starting with '=' in that column
 */
export function findCalculatedFieldTemplate(
  table: SheetTable,
  col: number,
  sheetCells: Record<string, { raw: string }>,
): TableCalculatedField | null {
  const offset = col - table.range.minCol;
  const stored = table.calculatedFields?.[offset];
  const storedFormula = stored?.formula?.trim();
  if (storedFormula && storedFormula.startsWith('=')) {
    return {
      formula: storedFormula,
      baseRow: stored?.baseRow ?? getTableDataBounds(table).minRow,
    };
  }

  const bounds = getTableDataBounds(table);
  if (!bounds.hasDataRows) return null;
  for (let r = bounds.maxRow; r >= bounds.minRow; r--) {
    const raw = sheetCells[makeKey(r, col)]?.raw?.trim();
    if (raw && raw.startsWith('=')) {
      return { formula: raw, baseRow: r };
    }
  }
  return null;
}

/**
 * Resolves the formula to write into `(targetRow, col)` for a calculated field,
 * shifting relative references from the template's base row.
 */
export function resolveCalculatedFieldFormula(
  table: SheetTable,
  col: number,
  targetRow: number,
  sheetCells: Record<string, { raw: string }>,
  shiftFn: (formula: string, dRow: number, dCol: number) => string,
): string | null {
  const template = findCalculatedFieldTemplate(table, col, sheetCells);
  if (!template?.formula) return null;
  const baseRow = template.baseRow ?? targetRow;
  const dRow = targetRow - baseRow;
  return dRow === 0 ? template.formula : shiftFn(template.formula, dRow, 0);
}

/**
 * Carries down calculated field formulas into every row in `[fromRow, toRow]`.
 * Leaves non-empty cells untouched unless `overwrite` is true.
 */
export function fillCalculatedFieldsForRows<T extends { raw: string }>(
  table: SheetTable,
  fromRow: number,
  toRow: number,
  cells: Record<string, T>,
  shiftFn: (formula: string, dRow: number, dCol: number) => string,
  overwrite = false,
): boolean {
  if (!table.calculatedFields || toRow < fromRow) return false;
  let wrote = false;
  for (const offsetStr of Object.keys(table.calculatedFields)) {
    const offset = Number(offsetStr);
    if (!Number.isInteger(offset) || offset < 0) continue;
    const col = table.range.minCol + offset;
    if (col > table.range.maxCol) continue;
    const template = findCalculatedFieldTemplate(table, col, cells);
    if (!template?.formula) continue;
    const baseRow = template.baseRow ?? fromRow;

    for (let r = fromRow; r <= toRow; r++) {
      const k = makeKey(r, col);
      const existing = cells[k];
      const existingRaw = existing?.raw?.trim() ?? '';
      if (!overwrite && existingRaw !== '') continue;
      const dRow = r - baseRow;
      const shifted = dRow === 0 ? template.formula : shiftFn(template.formula, dRow, 0);
      cells[k] = (existing ? { ...existing, raw: shifted } : { raw: shifted }) as T;
      wrote = true;
    }
  }
  return wrote;
}

export function cleanCalculatedFieldsMap(
  map: Record<number, TableCalculatedField> | undefined,
): Record<number, TableCalculatedField> | undefined {
  if (!map) return undefined;
  const entries = Object.entries(map).filter(([k]) => Number.isInteger(Number(k)) && Number(k) >= 0);
  if (entries.length === 0) return undefined;
  const out: Record<number, TableCalculatedField> = {};
  for (const [k, v] of entries) {
    const trimmed = v.formula?.trim();
    out[Number(k)] = trimmed ? { formula: trimmed, baseRow: v.baseRow } : {};
  }
  return out;
}

export function cleanColumnFormatsMap(
  map: Record<number, NumberFormatType> | undefined,
): Record<number, NumberFormatType> | undefined {
  if (!map) return undefined;
  const out: Record<number, NumberFormatType> = {};
  let count = 0;
  for (const [k, v] of Object.entries(map)) {
    const off = Number(k);
    if (!Number.isInteger(off) || off < 0) continue;
    if (!v || v === 'auto') continue;
    out[off] = v;
    count += 1;
  }
  return count > 0 ? out : undefined;
}

export function getTableColumnFormat(
  table: SheetTable,
  col: number,
): NumberFormatType | undefined {
  if (!table.columnFormats) return undefined;
  const offset = col - table.range.minCol;
  if (offset < 0 || col > table.range.maxCol) return undefined;
  const fmt = table.columnFormats[offset];
  return fmt && fmt !== 'auto' ? fmt : undefined;
}

/**
 * Applies a table column's enforced format to rows `[fromRow, toRow]`.
 * - When `force` is true (user picked a format in the table header), updates every cell
 *   in the specified column(s) — clearing `numFormat` if the format is `'auto'` and clearing
 *   stale `decimals` so the new format displays with its natural defaults.
 * - When `force` is false (new/extended rows), applies each table column's configured
 *   `columnFormats` entry to cells that do not already have an explicit format.
 */
export function applyColumnFormatsForRows<T extends { raw: string; style?: CellStyle }>(
  table: SheetTable,
  fromRow: number,
  toRow: number,
  cells: Record<string, T>,
  options?: { onlyCols?: number[]; force?: boolean; explicitFormat?: NumberFormatType },
): boolean {
  if (toRow < fromRow) return false;
  const force = Boolean(options?.force);
  const onlyCols = options?.onlyCols;
  const explicitFormat = options?.explicitFormat;

  const targets: Array<{ col: number; fmt: NumberFormatType }> = [];
  if (onlyCols && explicitFormat !== undefined) {
    for (const col of onlyCols) {
      if (col >= table.range.minCol && col <= table.range.maxCol) {
        targets.push({ col, fmt: explicitFormat });
      }
    }
  } else if (table.columnFormats) {
    for (const [offsetStr, fmt] of Object.entries(table.columnFormats)) {
      const offset = Number(offsetStr);
      if (!Number.isInteger(offset) || offset < 0) continue;
      if (!fmt || fmt === 'auto') continue;
      const col = table.range.minCol + offset;
      if (col > table.range.maxCol) continue;
      if (onlyCols && !onlyCols.includes(col)) continue;
      targets.push({ col, fmt });
    }
  }

  if (targets.length === 0) return false;
  let changed = false;

  for (const { col, fmt } of targets) {
    for (let r = fromRow; r <= toRow; r++) {
      const k = makeKey(r, col);
      const existing = cells[k];
      if (!force && existing?.style?.numFormat) {
        continue;
      }

      if (fmt === 'auto') {
        if (!existing?.style || (existing.style.numFormat === undefined && existing.style.decimals === undefined)) {
          continue;
        }
        const { numFormat: _nf, decimals: _dec, ...restStyle } = existing.style;
        const hasStyleKeys = Object.keys(restStyle).length > 0;
        const { style: _oldStyle, ...cellRest } = existing;
        const hasOtherMeta = Object.entries(cellRest).some(
          ([key, val]) => key !== 'raw' && val !== undefined,
        );
        if (existing.raw === '' && !hasStyleKeys && !hasOtherMeta) {
          delete cells[k];
        } else {
          cells[k] = (
            hasStyleKeys ? { ...cellRest, style: restStyle } : cellRest
          ) as T;
        }
        changed = true;
      } else {
        const prevStyle = existing?.style ?? {};
        const formatChanged = prevStyle.numFormat !== fmt;
        if (!formatChanged && !force) continue;
        const { decimals: _dec, ...restStyle } = prevStyle;
        const nextStyle: CellStyle = {
          ...(formatChanged ? restStyle : prevStyle),
          numFormat: fmt,
        };
        if (existing) {
          if (prevStyle.numFormat === fmt && (!formatChanged || prevStyle.decimals === undefined)) {
            continue;
          }
          cells[k] = { ...existing, style: nextStyle } as T;
        } else {
          cells[k] = { raw: '', style: nextStyle } as T;
        }
        changed = true;
      }
    }
  }

  return changed;
}

export function cleanColumnDropdownsMap(
  map: Record<number, string> | undefined,
): Record<number, string> | undefined {
  if (!map) return undefined;
  const out: Record<number, string> = {};
  let count = 0;
  for (const [k, v] of Object.entries(map)) {
    const offset = Number(k);
    if (!Number.isInteger(offset) || offset < 0) continue;
    if (typeof v !== 'string' || !v.trim()) continue;
    out[offset] = v;
    count++;
  }
  return count > 0 ? out : undefined;
}

export function getTableColumnDropdown(
  table: SheetTable,
  col: number,
): string | undefined {
  if (!table.columnDropdowns) return undefined;
  const offset = col - table.range.minCol;
  if (offset < 0 || col > table.range.maxCol) return undefined;
  const id = table.columnDropdowns[offset];
  return id && id.trim() ? id : undefined;
}

/**
 * Applies explicit table `columnDropdowns` entries to rows `[fromRow, toRow]`.
 * - When `force` is true (user explicitly set or cleared a field as a dropdown field),
 *   sets `dropdownId` on every cell in the targeted column(s), or strips it if
 *   `explicitDropdownId` is `null`.
 * - When `force` is false (new/extended rows), applies each table column's explicit
 *   `columnDropdowns` entry only to cells that do not already have a `dropdownId`.
 */
export function applyColumnDropdownsForRows<
  T extends { raw: string; style?: CellStyle; dropdownId?: string },
>(
  table: SheetTable,
  fromRow: number,
  toRow: number,
  cells: Record<string, T>,
  options?: {
    onlyCols?: number[];
    force?: boolean;
    explicitDropdownId?: string | null;
    validDropdownIds?: Set<string>;
  },
): boolean {
  if (toRow < fromRow) return false;
  const force = Boolean(options?.force);
  const onlyCols = options?.onlyCols;
  const explicitDropdownId = options?.explicitDropdownId;
  const validIds = options?.validDropdownIds;

  const targets: Array<{ col: number; dropdownId: string | null }> = [];
  if (onlyCols && explicitDropdownId !== undefined) {
    for (const col of onlyCols) {
      if (col >= table.range.minCol && col <= table.range.maxCol) {
        targets.push({ col, dropdownId: explicitDropdownId });
      }
    }
  } else if (table.columnDropdowns) {
    for (const [offsetStr, id] of Object.entries(table.columnDropdowns)) {
      const offset = Number(offsetStr);
      if (!Number.isInteger(offset) || offset < 0) continue;
      if (!id || (validIds && !validIds.has(id))) continue;
      const col = table.range.minCol + offset;
      if (col > table.range.maxCol) continue;
      if (onlyCols && !onlyCols.includes(col)) continue;
      targets.push({ col, dropdownId: id });
    }
  }

  if (targets.length === 0) return false;
  let changed = false;

  for (const { col, dropdownId } of targets) {
    for (let r = fromRow; r <= toRow; r++) {
      const k = makeKey(r, col);
      const existing = cells[k];
      if (!force && existing?.dropdownId) continue;

      if (dropdownId === null) {
        if (!existing?.dropdownId) continue;
        const { dropdownId: _old, ...rest } = existing;
        if (rest.raw === '' && !rest.style) {
          delete cells[k];
        } else {
          cells[k] = rest as T;
        }
        changed = true;
      } else {
        if (existing?.dropdownId === dropdownId) continue;
        if (existing) {
          cells[k] = { ...existing, dropdownId } as T;
        } else {
          cells[k] = { raw: '', dropdownId } as T;
        }
        changed = true;
      }
    }
  }

  return changed;
}

export function shiftTablesOnInsertCol(
  tables: SheetTable[] | undefined,
  insertAt: number,
  count = 1,
): SheetTable[] | undefined {
  const n = Math.max(0, Math.floor(count));
  if (!tables || tables.length === 0) return undefined;
  if (n === 0) return tables;
  return tables.map((t) => {
    const { minRow, maxRow, minCol, maxCol } = t.range;
    let nextCalculated = t.calculatedFields;
    if (t.calculatedFields && insertAt > minCol && insertAt <= maxCol) {
      const shiftedOffset = insertAt - minCol;
      const nextMap: Record<number, TableCalculatedField> = {};
      for (const [k, v] of Object.entries(t.calculatedFields)) {
        const off = Number(k);
        nextMap[off >= shiftedOffset ? off + n : off] = v;
      }
      nextCalculated = nextMap;
    }
    let nextFormats = t.columnFormats;
    if (t.columnFormats && insertAt > minCol && insertAt <= maxCol) {
      const shiftedOffset = insertAt - minCol;
      const nextMap: Record<number, NumberFormatType> = {};
      for (const [k, v] of Object.entries(t.columnFormats)) {
        const off = Number(k);
        nextMap[off >= shiftedOffset ? off + n : off] = v;
      }
      nextFormats = cleanColumnFormatsMap(nextMap);
    }
    let nextDropdowns = t.columnDropdowns;
    if (t.columnDropdowns && insertAt > minCol && insertAt <= maxCol) {
      const shiftedOffset = insertAt - minCol;
      const nextMap: Record<number, string> = {};
      for (const [k, v] of Object.entries(t.columnDropdowns)) {
        const off = Number(k);
        nextMap[off >= shiftedOffset ? off + n : off] = v;
      }
      nextDropdowns = cleanColumnDropdownsMap(nextMap);
    }
    return {
      ...t,
      range: {
        minRow,
        maxRow,
        minCol: insertAt <= minCol ? minCol + n : minCol,
        maxCol: insertAt <= maxCol ? maxCol + n : maxCol,
      },
      ...(nextCalculated !== undefined ? { calculatedFields: nextCalculated } : {}),
      ...(nextFormats !== undefined ? { columnFormats: nextFormats } : {}),
      ...(nextDropdowns !== undefined ? { columnDropdowns: nextDropdowns } : {}),
    };
  });
}

export function shiftTablesOnDeleteCol(
  tables: SheetTable[] | undefined,
  delAt: number,
): SheetTable[] | undefined {
  if (!tables || tables.length === 0) return undefined;
  const next: SheetTable[] = [];
  for (const t of tables) {
    const { minRow, maxRow, minCol, maxCol } = t.range;
    const nextMin = delAt < minCol ? minCol - 1 : minCol;
    const nextMax = delAt <= maxCol ? maxCol - 1 : maxCol;
    if (nextMax < nextMin) continue;
    let nextCalculated = t.calculatedFields;
    if (t.calculatedFields && delAt >= minCol && delAt <= maxCol) {
      const delOffset = delAt - minCol;
      const nextMap: Record<number, TableCalculatedField> = {};
      for (const [k, v] of Object.entries(t.calculatedFields)) {
        const off = Number(k);
        if (off === delOffset) continue;
        nextMap[off > delOffset ? off - 1 : off] = v;
      }
      nextCalculated = cleanCalculatedFieldsMap(nextMap);
    }
    let nextFormats = t.columnFormats;
    if (t.columnFormats && delAt >= minCol && delAt <= maxCol) {
      const delOffset = delAt - minCol;
      const nextMap: Record<number, NumberFormatType> = {};
      for (const [k, v] of Object.entries(t.columnFormats)) {
        const off = Number(k);
        if (off === delOffset) continue;
        nextMap[off > delOffset ? off - 1 : off] = v;
      }
      nextFormats = cleanColumnFormatsMap(nextMap);
    }
    let nextDropdowns = t.columnDropdowns;
    if (t.columnDropdowns && delAt >= minCol && delAt <= maxCol) {
      const delOffset = delAt - minCol;
      const nextMap: Record<number, string> = {};
      for (const [k, v] of Object.entries(t.columnDropdowns)) {
        const off = Number(k);
        if (off === delOffset) continue;
        nextMap[off > delOffset ? off - 1 : off] = v;
      }
      nextDropdowns = cleanColumnDropdownsMap(nextMap);
    }
    const {
      calculatedFields: _prevCalc,
      columnFormats: _prevFmt,
      columnDropdowns: _prevDd,
      ...rest
    } = t;
    next.push({
      ...rest,
      range: { minRow, maxRow, minCol: nextMin, maxCol: nextMax },
      ...(nextCalculated ? { calculatedFields: nextCalculated } : {}),
      ...(nextFormats ? { columnFormats: nextFormats } : {}),
      ...(nextDropdowns ? { columnDropdowns: nextDropdowns } : {}),
    });
  }
  return next.length > 0 ? next : undefined;
}

/**
 * Auto-extends any structured table (without a totals row) when non-empty data is written
 * directly below its bottom edge (or across its bottom boundary) without colliding with another table.
 */
export function extendTablesForBottomRange<
  TFilter extends { range: NormalizedRange; columns: Record<number, string[]> },
>(
  tables: SheetTable[] | undefined,
  autoFilter: TFilter | undefined,
  writtenRange: NormalizedRange,
  sheetCells: Record<string, { raw: string }>,
): {
  tables: SheetTable[] | undefined;
  autoFilter: TFilter | undefined;
  extendedTableNames: string[];
  extendedTables: Array<{ table: SheetTable; prevMaxRow: number; nextMaxRow: number }>;
} {
  if (!tables || tables.length === 0) {
    return { tables, autoFilter, extendedTableNames: [], extendedTables: [] };
  }

  let nextAutoFilter = autoFilter;
  let changed = false;
  const extendedTableNames: string[] = [];
  const extendedTables: Array<{ table: SheetTable; prevMaxRow: number; nextMaxRow: number }> = [];

  const nextTables = tables.map((t) => {
    if (t.showTotalsRow) return t;
    // Written range must touch or cross the row immediately beneath this table
    if (writtenRange.minRow > t.range.maxRow + 1 || writtenRange.maxRow <= t.range.maxRow) {
      return t;
    }
    const overlapsCols =
      writtenRange.minCol <= t.range.maxCol && writtenRange.maxCol >= t.range.minCol;
    if (!overlapsCols) return t;

    // Find the lowest row beneath the table within its columns that actually contains data
    const checkMinR = Math.max(t.range.maxRow + 1, writtenRange.minRow);
    const checkMinC = Math.max(t.range.minCol, writtenRange.minCol);
    const checkMaxC = Math.min(t.range.maxCol, writtenRange.maxCol);
    let targetMaxRow = -1;
    for (let r = checkMinR; r <= writtenRange.maxRow; r++) {
      for (let c = checkMinC; c <= checkMaxC; c++) {
        const raw = sheetCells[makeKey(r, c)]?.raw;
        if (raw !== undefined && raw.trim() !== '') {
          targetMaxRow = r;
          break;
        }
      }
    }
    if (targetMaxRow <= t.range.maxRow) return t;

    const candidate: NormalizedRange = {
      minRow: t.range.minRow,
      maxRow: targetMaxRow,
      minCol: t.range.minCol,
      maxCol: t.range.maxCol,
    };
    const collides = tables.some(
      (other) => other.id !== t.id && tablesOverlap(other.range, candidate),
    );
    if (collides) return t;

    changed = true;
    const prevMaxRow = t.range.maxRow;
    const updatedTable: SheetTable = {
      ...t,
      range: candidate,
    };
    extendedTableNames.push(t.name);
    extendedTables.push({ table: updatedTable, prevMaxRow, nextMaxRow: targetMaxRow });

    if (
      nextAutoFilter &&
      nextAutoFilter.range.minRow === t.range.minRow &&
      nextAutoFilter.range.maxRow === t.range.maxRow &&
      nextAutoFilter.range.minCol === t.range.minCol &&
      nextAutoFilter.range.maxCol === t.range.maxCol
    ) {
      nextAutoFilter = {
        ...nextAutoFilter,
        range: { ...nextAutoFilter.range, maxRow: targetMaxRow },
      };
    }

    return updatedTable;
  });

  return {
    tables: changed ? nextTables : tables,
    autoFilter: nextAutoFilter,
    extendedTableNames,
    extendedTables,
  };
}

/**
 * Detects a sensible range for creating a new table from the user's current selection:
 * - If user selected more than 1 cell, use that exact selection.
 * - If user selected a single non-empty cell, expand to the contiguous data region.
 * - If user selected a single empty cell, default to a fresh 3-col × 4-row table.
 */
export function detectNewTableRange(
  sheet: SheetData,
  sel: NormalizedRange,
): { range: NormalizedRange; isBlankTemplate: boolean } {
  if (sel.maxRow > sel.minRow || sel.maxCol > sel.minCol) {
    return { range: sel, isBlankTemplate: false };
  }

  const hasContent = (r: number, c: number): boolean => {
    if (r < 0 || c < 0 || r >= sheet.rowCount || c >= sheet.colCount) return false;
    const cell = sheet.cells[makeKey(r, c)];
    return !!cell && cell.raw.trim() !== '';
  };

  if (!hasContent(sel.minRow, sel.minCol)) {
    const maxRow = Math.min(sheet.rowCount - 1, sel.minRow + 3);
    const maxCol = Math.min(sheet.colCount - 1, sel.minCol + 2);
    return {
      range: { minRow: sel.minRow, maxRow, minCol: sel.minCol, maxCol },
      isBlankTemplate: true,
    };
  }

  let minRow = sel.minRow;
  let maxRow = sel.minRow;
  let minCol = sel.minCol;
  let maxCol = sel.minCol;

  let expanded = true;
  while (expanded) {
    expanded = false;
    if (minRow > 0) {
      for (let c = minCol; c <= maxCol; c++) {
        if (hasContent(minRow - 1, c)) {
          minRow--;
          expanded = true;
          break;
        }
      }
    }
    if (maxRow < sheet.rowCount - 1) {
      for (let c = minCol; c <= maxCol; c++) {
        if (hasContent(maxRow + 1, c)) {
          maxRow++;
          expanded = true;
          break;
        }
      }
    }
    if (minCol > 0) {
      for (let r = minRow; r <= maxRow; r++) {
        if (hasContent(r, minCol - 1)) {
          minCol--;
          expanded = true;
          break;
        }
      }
    }
    if (maxCol < sheet.colCount - 1) {
      for (let r = minRow; r <= maxRow; r++) {
        if (hasContent(r, maxCol + 1)) {
          maxCol++;
          expanded = true;
          break;
        }
      }
    }
  }

  return { range: { minRow, maxRow, minCol, maxCol }, isBlankTemplate: false };
}

/**
 * Generates a unique table ID.
 */
export function createTableId(): string {
  return `table-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

/**
 * Suggests a sensible total-row formula for a column based on whether its data cells are mostly numeric.
 */
export function buildDefaultTotalFormula(
  table: SheetTable,
  sheet: SheetData,
  col: number,
  colOffset: number,
  fieldName: string,
  evaluated: Record<string, EvalValue>,
): string {
  if (colOffset === 0) return 'Total';
  const bounds = getTableDataBounds(table);
  let numericCount = 0;
  for (let r = bounds.minRow; r <= bounds.maxRow; r++) {
    const v = evaluated[makeKey(r, col)];
    if (typeof v === 'number' && Number.isFinite(v)) numericCount++;
    else {
      const raw = sheet.cells[makeKey(r, col)]?.raw?.trim() ?? '';
      if (raw && !raw.startsWith('=')) {
        const cleaned = raw.replace(/[$€£¥₹,%\s]/g, '');
        if (cleaned !== '' && Number.isFinite(Number(cleaned))) numericCount++;
      }
    }
  }
  if (numericCount > 0) {
    return `=SUM(${formatStructuredRef(table.name, fieldName)})`;
  }
  return '';
}
