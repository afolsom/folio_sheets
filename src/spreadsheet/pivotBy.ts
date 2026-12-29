import type { EvalValue } from './types';

export type EvalMatrix = EvalValue[][];

export interface PivotByArgs {
  rowFields?: EvalMatrix;
  colFields?: EvalMatrix;
  values?: EvalMatrix;
  fnName: string;
  fieldHeaders?: EvalMatrix;
  rowTotalDepth?: EvalMatrix;
  rowSortOrder?: EvalMatrix;
  colTotalDepth?: EvalMatrix;
  colSortOrder?: EvalMatrix;
  filterArray?: EvalMatrix;
  relativeTo?: EvalMatrix;
}

const KNOWN_AGGREGATORS = new Set([
  'SUM',
  'AVERAGE',
  'AVG',
  'COUNT',
  'COUNTA',
  'MAX',
  'MIN',
  'MEDIAN',
  'PRODUCT',
  'STDEV',
  'STDEV.S',
  'STDEVS',
  'STDEV.P',
  'STDEVP',
  'VAR',
  'VAR.S',
  'VARS',
  'VAR.P',
  'VARP',
  'MODE',
  'MODE.SNGL',
  'CONCAT',
  'ARRAYTOTEXT',
  'PERCENTOF',
]);

export function isPivotByAggregator(name: string): boolean {
  return KNOWN_AGGREGATORS.has(name.toUpperCase());
}

function isErr(v: EvalValue): v is { error: string } {
  return v !== null && typeof v === 'object' && 'error' in v;
}

function scalarOf(m?: EvalMatrix): EvalValue {
  if (!m || m.length === 0 || m[0].length === 0) return null;
  return m[0][0];
}

function toNumStrict(v: EvalValue): number | null {
  if (v === null || v === '' || typeof v === 'boolean' || isErr(v)) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const trimmed = v.trim();
  if (trimmed === '') return null;
  const cleaned = trimmed.replace(/[$,\s]/g, '');
  if (cleaned === '') return null;
  if (cleaned.endsWith('%')) {
    const p = Number(cleaned.slice(0, -1));
    return Number.isFinite(p) ? p / 100 : null;
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

function toIntOpt(m: EvalMatrix | undefined, fallback: number): number | { error: string } {
  if (!m) return fallback;
  const s = scalarOf(m);
  if (isErr(s)) return s;
  if (s === null || s === '') return fallback;
  if (typeof s === 'boolean') return s ? 1 : 0;
  const n = toNumStrict(s);
  if (n === null) return { error: '#VALUE!' };
  return Math.trunc(n);
}

function toBoolValue(v: EvalValue): boolean {
  if (isErr(v)) return false;
  if (v === null || v === '') return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  const upper = v.trim().toUpperCase();
  if (upper === 'FALSE' || upper === '0' || upper === '') return false;
  if (upper === 'TRUE') return true;
  const n = toNumStrict(v);
  return n !== null ? n !== 0 : true;
}

function canonKey(v: EvalValue): string {
  if (v === null || v === '') return 'blank:';
  if (isErr(v)) return `err:${v.error}`;
  if (typeof v === 'boolean') return `bool:${v ? '1' : '0'}`;
  if (typeof v === 'number') return `num:${Object.is(v, -0) ? 0 : v}`;
  return `str:${v.toLowerCase()}`;
}

function compareSortVal(a: EvalValue, b: EvalValue): number {
  const aBlank = a === null || a === '';
  const bBlank = b === null || b === '';
  if (aBlank && bBlank) return 0;
  if (aBlank) return 1;
  if (bBlank) return -1;
  const aErr = isErr(a);
  const bErr = isErr(b);
  if (aErr && bErr) return a.error.localeCompare(b.error);
  if (aErr) return 1;
  if (bErr) return -1;
  const na = typeof a === 'number' ? a : toNumStrict(a);
  const nb = typeof b === 'number' ? b : toNumStrict(b);
  if (na !== null && nb !== null) return na - nb;
  if (na !== null) return -1;
  if (nb !== null) return 1;
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  if (typeof a === 'boolean') return 1;
  if (typeof b === 'boolean') return -1;
  return String(a).toLowerCase().localeCompare(String(b).toLowerCase());
}

function displayLabel(v: EvalValue): string {
  if (v === null || v === '') return '';
  if (isErr(v)) return v.error;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function numericValues(vals: EvalValue[]): number[] {
  const nums: number[] = [];
  for (const v of vals) {
    if (typeof v === 'number' && Number.isFinite(v)) {
      nums.push(v);
    } else if (typeof v === 'string') {
      const n = toNumStrict(v);
      if (n !== null) nums.push(n);
    }
  }
  return nums;
}

function computeAggregate(
  fn: string,
  vals: EvalValue[],
  relativeDenom: number | null = null,
): EvalValue {
  if (vals.length === 0) return null;

  for (const v of vals) {
    if (isErr(v)) return v;
  }

  switch (fn) {
    case 'SUM': {
      const nums = numericValues(vals);
      if (nums.length === 0) return 0;
      let s = 0;
      for (const n of nums) s += n;
      return s;
    }
    case 'PERCENTOF': {
      const nums = numericValues(vals);
      let s = 0;
      for (const n of nums) s += n;
      if (relativeDenom === null || relativeDenom === 0) return { error: '#DIV/0!' };
      return s / relativeDenom;
    }
    case 'AVERAGE':
    case 'AVG': {
      const nums = numericValues(vals);
      if (nums.length === 0) return { error: '#DIV/0!' };
      let s = 0;
      for (const n of nums) s += n;
      return s / nums.length;
    }
    case 'COUNT': {
      return numericValues(vals).length;
    }
    case 'COUNTA': {
      let count = 0;
      for (const v of vals) {
        if (v !== null && v !== '') count++;
      }
      return count;
    }
    case 'MAX': {
      const nums = numericValues(vals);
      if (nums.length === 0) return 0;
      let m = nums[0];
      for (let i = 1; i < nums.length; i++) if (nums[i] > m) m = nums[i];
      return m;
    }
    case 'MIN': {
      const nums = numericValues(vals);
      if (nums.length === 0) return 0;
      let m = nums[0];
      for (let i = 1; i < nums.length; i++) if (nums[i] < m) m = nums[i];
      return m;
    }
    case 'MEDIAN': {
      const nums = numericValues(vals).sort((a, b) => a - b);
      if (nums.length === 0) return { error: '#NUM!' };
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 === 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
    }
    case 'PRODUCT': {
      const nums = numericValues(vals);
      if (nums.length === 0) return 0;
      let p = 1;
      for (const n of nums) p *= n;
      return p;
    }
    case 'STDEV':
    case 'STDEV.S':
    case 'STDEVS':
    case 'VAR':
    case 'VAR.S':
    case 'VARS': {
      const nums = numericValues(vals);
      if (nums.length < 2) return { error: '#DIV/0!' };
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
      const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (nums.length - 1);
      return fn.startsWith('VAR') ? variance : Math.sqrt(variance);
    }
    case 'STDEV.P':
    case 'STDEVP':
    case 'VAR.P':
    case 'VARP': {
      const nums = numericValues(vals);
      if (nums.length === 0) return { error: '#DIV/0!' };
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
      const variance = nums.reduce((a, b) => a + (b - mean) ** 2, 0) / nums.length;
      return fn.startsWith('VAR') ? variance : Math.sqrt(variance);
    }
    case 'MODE':
    case 'MODE.SNGL': {
      const nums = numericValues(vals);
      if (nums.length === 0) return { error: '#N/A' };
      const counts = new Map<number, number>();
      let bestVal = nums[0];
      let bestCount = 0;
      for (const n of nums) {
        const next = (counts.get(n) ?? 0) + 1;
        counts.set(n, next);
        if (next > bestCount) {
          bestCount = next;
          bestVal = n;
        }
      }
      return bestCount < 2 ? { error: '#N/A' } : bestVal;
    }
    case 'CONCAT': {
      return vals.map((v) => displayLabel(v)).join('');
    }
    case 'ARRAYTOTEXT': {
      return vals
        .filter((v) => v !== null && v !== '')
        .map((v) => displayLabel(v))
        .join(', ');
    }
    default:
      return { error: '#NAME?' };
  }
}

function sumNumeric(vals: EvalValue[]): number {
  let s = 0;
  for (const n of numericValues(vals)) s += n;
  return s;
}

function detectAutoHeaders(
  rowFields: EvalMatrix | undefined,
  colFields: EvalMatrix | undefined,
  values: EvalMatrix,
): boolean {
  if (values.length < 2) return false;
  // Check if values row 0 looks like a text header while data below has numbers or non-matching type
  const valRow0 = values[0];
  const valRow1 = values[1];
  const val0IsText = valRow0.every(
    (v) => typeof v === 'string' && v.trim() !== '' && toNumStrict(v) === null,
  );
  const val1HasNumber = valRow1.some((v) => toNumStrict(v) !== null);
  if (val0IsText && val1HasNumber) return true;

  // Or if row/col field row 0 is text while row 1+ is numeric/date
  const checkTextOverNum = (m?: EvalMatrix) => {
    if (!m || m.length < 2) return false;
    return m[0].every((v) => typeof v === 'string' && v.trim() !== '' && toNumStrict(v) === null) &&
      m[1].some((v) => toNumStrict(v) !== null);
  };
  return checkTextOverNum(rowFields) || checkTextOverNum(colFields);
}

interface PivotTuple {
  kind: 'data' | 'subtotal' | 'grandtotal';
  /** Number of significant leading field levels (0 for grand total, 1..N-1 for subtotal, N for data) */
  depth: number;
  /** Tuple of values for each field level (length = numFields; blank for rolled-up levels) */
  values: EvalValue[];
  /** Canonical key for matching rows belonging to this tuple */
  key: string;
}

function tupleKey(vals: EvalValue[], depth: number): string {
  const parts: string[] = [];
  for (let i = 0; i < depth; i++) {
    parts.push(canonKey(vals[i]));
  }
  return parts.join('\u0001');
}

function buildPivotTuples(
  rawTuples: EvalValue[][],
  fieldCount: number,
  totalDepth: number,
  sortOrder: number,
  totalLabel: string,
  /** Optional helper returning the numeric/eval grand aggregate for a tuple (for sorting by value) */
  getSortAggregate?: (t: PivotTuple) => EvalValue,
): PivotTuple[] {
  if (fieldCount === 0) {
    return [{ kind: 'data', depth: 0, values: [], key: '' }];
  }

  const absDepth = Math.abs(totalDepth);
  const totalsOnTop = totalDepth < 0;
  const includeGrand = absDepth >= 1;
  const includeSubtotals = absDepth >= 2 && fieldCount >= 2;

  // Deduplicate data tuples
  const seen = new Map<string, EvalValue[]>();
  for (const t of rawTuples) {
    const k = tupleKey(t, fieldCount);
    if (!seen.has(k)) seen.set(k, t);
  }
  const dataTuples: PivotTuple[] = Array.from(seen.entries()).map(([key, values]) => ({
    kind: 'data',
    depth: fieldCount,
    values,
    key,
  }));

  const sortField = Math.abs(sortOrder);
  const sortDesc = sortOrder < 0;

  const cmpByValueOrField = (a: PivotTuple, b: PivotTuple): number => {
    if (sortOrder !== 0 && sortField > fieldCount && getSortAggregate) {
      const va = getSortAggregate(a);
      const vb = getSortAggregate(b);
      const c = compareSortVal(va, vb);
      if (c !== 0) {
        const aTail = va === null || va === '' || isErr(va);
        const bTail = vb === null || vb === '' || isErr(vb);
        if (aTail || bTail) return c;
        return sortDesc ? -c : c;
      }
    }
    // Primary sort by specified field (if 1..fieldCount), then remaining fields left-to-right
    if (sortOrder !== 0 && sortField >= 1 && sortField <= fieldCount) {
      const idx = sortField - 1;
      const c = compareSortVal(a.values[idx], b.values[idx]);
      if (c !== 0) {
        const aTail = a.values[idx] === null || a.values[idx] === '' || isErr(a.values[idx]);
        const bTail = b.values[idx] === null || b.values[idx] === '' || isErr(b.values[idx]);
        if (aTail || bTail) return c;
        return sortDesc ? -c : c;
      }
    }
    for (let i = 0; i < fieldCount; i++) {
      const c = compareSortVal(a.values[i], b.values[i]);
      if (c !== 0) return c;
    }
    return 0;
  };

  if (sortOrder !== 0) {
    dataTuples.sort(cmpByValueOrField);
  }

  let body: PivotTuple[] = dataTuples;

  if (includeSubtotals) {
    // Recursive grouping to place subtotals neatly at each parent level
    const buildLevel = (items: PivotTuple[], level: number): PivotTuple[] => {
      if (level >= fieldCount - 1) return items;
      const groups = new Map<string, PivotTuple[]>();
      const order: string[] = [];
      for (const item of items) {
        const k = tupleKey(item.values, level + 1);
        let arr = groups.get(k);
        if (!arr) {
          arr = [];
          groups.set(k, arr);
          order.push(k);
        }
        arr.push(item);
      }

      // Sort sibling groups by their value aggregate if sorting by value column
      if (sortOrder !== 0 && sortField > fieldCount && getSortAggregate) {
        order.sort((ka, kb) => {
          const ga: PivotTuple = {
            kind: 'subtotal',
            depth: level + 1,
            values: groups.get(ka)![0].values.slice(0, level + 1),
            key: ka,
          };
          const gb: PivotTuple = {
            kind: 'subtotal',
            depth: level + 1,
            values: groups.get(kb)![0].values.slice(0, level + 1),
            key: kb,
          };
          const va = getSortAggregate(ga);
          const vb = getSortAggregate(gb);
          const c = compareSortVal(va, vb);
          if (c === 0) return 0;
          const aTail = va === null || va === '' || isErr(va);
          const bTail = vb === null || vb === '' || isErr(vb);
          if (aTail || bTail) return c;
          return sortDesc ? -c : c;
        });
      }

      const out: PivotTuple[] = [];
      for (const k of order) {
        const groupItems = groups.get(k)!;
        const firstVals = groupItems[0].values;
        const subVals: EvalValue[] = Array.from({ length: fieldCount }, (_, i) =>
          i <= level ? firstVals[i] : '',
        );
        const subTuple: PivotTuple = {
          kind: 'subtotal',
          depth: level + 1,
          values: subVals,
          key: k,
        };
        const nested = buildLevel(groupItems, level + 1);
        if (totalsOnTop) {
          out.push(subTuple, ...nested);
        } else {
          out.push(...nested, subTuple);
        }
      }
      return out;
    };
    body = buildLevel(dataTuples, 0);
  }

  if (includeGrand) {
    const grandVals: EvalValue[] = Array.from({ length: fieldCount }, (_, i) =>
      i === 0 ? totalLabel : '',
    );
    const grand: PivotTuple = {
      kind: 'grandtotal',
      depth: 0,
      values: grandVals,
      key: '',
    };
    return totalsOnTop ? [grand, ...body] : [...body, grand];
  }

  return body;
}

export function evaluatePivotBy(args: PivotByArgs): EvalMatrix {
  const fn = args.fnName.trim().toUpperCase();
  if (!isPivotByAggregator(fn)) {
    return [[{ error: '#NAME?' }]];
  }

  const valuesMat = args.values;
  if (!valuesMat || valuesMat.length === 0 || (valuesMat[0]?.length ?? 0) === 0) {
    return [[{ error: '#VALUE!' }]];
  }

  const rowMat = args.rowFields;
  const colMat = args.colFields;
  const totalRows = valuesMat.length;

  const hasRowFields = Boolean(rowMat && rowMat.length > 0 && (rowMat[0]?.length ?? 0) > 0);
  const hasColFields = Boolean(colMat && colMat.length > 0 && (colMat[0]?.length ?? 0) > 0);

  if (!hasRowFields && !hasColFields) {
    return [[{ error: '#VALUE!' }]];
  }

  if (hasRowFields && rowMat!.length !== totalRows) return [[{ error: '#VALUE!' }]];
  if (hasColFields && colMat!.length !== totalRows) return [[{ error: '#VALUE!' }]];

  const rowTotalDepth = toIntOpt(args.rowTotalDepth, 1);
  if (typeof rowTotalDepth !== 'number') return [[rowTotalDepth]];
  if (rowTotalDepth < -2 || rowTotalDepth > 2) return [[{ error: '#VALUE!' }]];

  const colTotalDepth = toIntOpt(args.colTotalDepth, 1);
  if (typeof colTotalDepth !== 'number') return [[colTotalDepth]];
  if (colTotalDepth < -2 || colTotalDepth > 2) return [[{ error: '#VALUE!' }]];

  const rowSortOrder = toIntOpt(args.rowSortOrder, 1);
  if (typeof rowSortOrder !== 'number') return [[rowSortOrder]];

  const colSortOrder = toIntOpt(args.colSortOrder, 1);
  if (typeof colSortOrder !== 'number') return [[colSortOrder]];

  const relativeTo = toIntOpt(args.relativeTo, 0);
  if (typeof relativeTo !== 'number') return [[relativeTo]];
  if (relativeTo < 0 || relativeTo > 4) return [[{ error: '#VALUE!' }]];

  const explicitHeaders =
    args.fieldHeaders !== undefined && scalarOf(args.fieldHeaders) !== null && scalarOf(args.fieldHeaders) !== ''
      ? toIntOpt(args.fieldHeaders, 0)
      : null;
  if (explicitHeaders !== null && typeof explicitHeaders !== 'number') return [[explicitHeaders]];
  if (explicitHeaders !== null && (explicitHeaders < 0 || explicitHeaders > 3)) {
    return [[{ error: '#VALUE!' }]];
  }

  const headerMode =
    explicitHeaders !== null
      ? explicitHeaders
      : detectAutoHeaders(rowMat, colMat, valuesMat)
        ? 1
        : 0;
  const skipFirstRow = headerMode === 1 || headerMode === 3;
  const showHeaders = headerMode === 2 || headerMode === 3;

  const dataStart = skipFirstRow ? 1 : 0;
  if (dataStart >= totalRows) return [[{ error: '#CALC!' }]];

  const rowFieldCount = hasRowFields ? rowMat![0].length : 0;
  const colFieldCount = hasColFields ? colMat![0].length : 0;
  const valColCount = valuesMat[0].length;

  // Validate filter_array dimensions if provided
  let filterFlags: boolean[] | null = null;
  if (args.filterArray && args.filterArray.length > 0) {
    const fLen = args.filterArray.length;
    if (fLen === totalRows) {
      filterFlags = args.filterArray.slice(dataStart).map((r) => toBoolValue(r[0]));
    } else if (fLen === totalRows - dataStart) {
      filterFlags = args.filterArray.map((r) => toBoolValue(r[0]));
    } else {
      return [[{ error: '#VALUE!' }]];
    }
  }

  // Extract headers
  const rowHeaders: string[] = [];
  for (let i = 0; i < rowFieldCount; i++) {
    rowHeaders.push(
      headerMode === 3
        ? displayLabel(rowMat![0][i])
        : `Row Field ${i + 1}`,
    );
  }
  const colHeaders: string[] = [];
  for (let i = 0; i < colFieldCount; i++) {
    colHeaders.push(
      headerMode === 3
        ? displayLabel(colMat![0][i])
        : `Column Field ${i + 1}`,
    );
  }
  const valHeaders: string[] = [];
  for (let i = 0; i < valColCount; i++) {
    valHeaders.push(
      headerMode === 3
        ? displayLabel(valuesMat[0][i])
        : valColCount === 1
          ? 'Value'
          : `Value ${i + 1}`,
    );
  }

  // Filter active data rows
  interface DataRecord {
    rVals: EvalValue[];
    cVals: EvalValue[];
    vVals: EvalValue[];
  }
  const records: DataRecord[] = [];
  for (let r = dataStart; r < totalRows; r++) {
    if (filterFlags && !filterFlags[r - dataStart]) continue;
    const rVals = rowFieldCount > 0 ? rowMat![r].slice(0, rowFieldCount) : [];
    const cVals = colFieldCount > 0 ? colMat![r].slice(0, colFieldCount) : [];
    const vVals = valuesMat[r].slice(0, valColCount);
    records.push({ rVals, cVals, vVals });
  }

  if (records.length === 0) return [[{ error: '#CALC!' }]];

  // Index records by prefix keys for fast aggregation lookup
  const rowPrefixIndex = new Map<string, DataRecord[]>();
  const colPrefixIndex = new Map<string, DataRecord[]>();
  const cellIndex = new Map<string, DataRecord[]>();

  const pushTo = (map: Map<string, DataRecord[]>, key: string, rec: DataRecord) => {
    let arr = map.get(key);
    if (!arr) {
      arr = [];
      map.set(key, arr);
    }
    arr.push(rec);
  };

  for (const rec of records) {
    for (let d = 0; d <= rowFieldCount; d++) {
      pushTo(rowPrefixIndex, `${d}\u0002${tupleKey(rec.rVals, d)}`, rec);
    }
    for (let d = 0; d <= colFieldCount; d++) {
      pushTo(colPrefixIndex, `${d}\u0002${tupleKey(rec.cVals, d)}`, rec);
    }
    for (let rd = 0; rd <= rowFieldCount; rd++) {
      const rk = `${rd}\u0002${tupleKey(rec.rVals, rd)}`;
      for (let cd = 0; cd <= colFieldCount; cd++) {
        const ck = `${cd}\u0002${tupleKey(rec.cVals, cd)}`;
        pushTo(cellIndex, `${rk}\u0003${ck}`, rec);
      }
    }
  }

  const getBucketRecords = (rt: PivotTuple, ct: PivotTuple): DataRecord[] => {
    const rk = `${rt.depth}\u0002${rt.key}`;
    const ck = `${ct.depth}\u0002${ct.key}`;
    return cellIndex.get(`${rk}\u0003${ck}`) ?? [];
  };

  const getRowDenom = (rt: PivotTuple, vIdx: number): number => {
    const recs = rowPrefixIndex.get(`${rt.depth}\u0002${rt.key}`) ?? [];
    return sumNumeric(recs.map((r) => r.vVals[vIdx]));
  };

  const getColDenom = (ct: PivotTuple, vIdx: number): number => {
    const recs = colPrefixIndex.get(`${ct.depth}\u0002${ct.key}`) ?? [];
    return sumNumeric(recs.map((r) => r.vVals[vIdx]));
  };

  const getGrandDenom = (vIdx: number): number => {
    return sumNumeric(records.map((r) => r.vVals[vIdx]));
  };

  const getRelativeDenom = (rt: PivotTuple, ct: PivotTuple, vIdx: number): number => {
    switch (relativeTo) {
      case 0: // Column total
        return getColDenom(ct, vIdx);
      case 1: // Row total
        return getRowDenom(rt, vIdx);
      case 2: // Grand total
        return getGrandDenom(vIdx);
      case 3: {
        // Parent column total
        const pDepth = Math.max(0, ct.depth - 1);
        const pKey = tupleKey(ct.values, pDepth);
        const recs = colPrefixIndex.get(`${pDepth}\u0002${pKey}`) ?? [];
        return sumNumeric(recs.map((r) => r.vVals[vIdx]));
      }
      case 4: {
        // Parent row total
        const pDepth = Math.max(0, rt.depth - 1);
        const pKey = tupleKey(rt.values, pDepth);
        const recs = rowPrefixIndex.get(`${pDepth}\u0002${pKey}`) ?? [];
        return sumNumeric(recs.map((r) => r.vVals[vIdx]));
      }
      default:
        return getColDenom(ct, vIdx);
    }
  };

  // Build ordered row tuples & column tuples
  const rowTuples = buildPivotTuples(
    records.map((r) => r.rVals),
    rowFieldCount,
    rowFieldCount > 0 ? rowTotalDepth : 0,
    rowSortOrder,
    'Total',
    (rt) => {
      const recs = rowPrefixIndex.get(`${rt.depth}\u0002${rt.key}`) ?? [];
      return computeAggregate(
        fn === 'PERCENTOF' ? 'SUM' : fn,
        recs.map((r) => r.vVals[0]),
      );
    },
  );

  const colTuples = buildPivotTuples(
    records.map((r) => r.cVals),
    colFieldCount,
    colFieldCount > 0 ? colTotalDepth : 0,
    colSortOrder,
    'Total',
    (ct) => {
      const recs = colPrefixIndex.get(`${ct.depth}\u0002${ct.key}`) ?? [];
      return computeAggregate(
        fn === 'PERCENTOF' ? 'SUM' : fn,
        recs.map((r) => r.vVals[0]),
      );
    },
  );

  const showValueHeaderRow = valColCount > 1 || (showHeaders && colFieldCount === 0);
  const colHeaderRowCount = colFieldCount + (showValueHeaderRow ? 1 : 0);
  const totalLabelCols = Math.max(rowFieldCount, hasRowFields ? rowFieldCount : 0);
  const dataColsPerTuple = valColCount;
  const totalDataCols = colTuples.length * dataColsPerTuple;
  const outputCols = totalLabelCols + totalDataCols;

  const matrix: EvalMatrix = [];

  // Build top column header rows
  for (let cr = 0; cr < colFieldCount; cr++) {
    const outRow: EvalValue[] = new Array(outputCols).fill('');
    const isBottomColHeader = cr === colFieldCount - 1 && !showValueHeaderRow;

    if (showHeaders) {
      if (isBottomColHeader && rowFieldCount > 0) {
        for (let i = 0; i < rowFieldCount; i++) {
          outRow[i] = rowHeaders[i];
        }
      } else if (cr === 0 && rowFieldCount > 0 && colHeaders[0]) {
        // Leave row header slots blank except optional rightmost hint
        outRow[rowFieldCount - 1] = '';
      }
    }

    for (let ci = 0; ci < colTuples.length; ci++) {
      const ct = colTuples[ci];
      const baseCol = totalLabelCols + ci * dataColsPerTuple;
      let label: EvalValue = '';
      if (ct.kind === 'grandtotal') {
        label = cr === colFieldCount - 1 ? 'Total' : '';
      } else if (ct.kind === 'subtotal') {
        if (cr < ct.depth) label = ct.values[cr];
        else if (cr === ct.depth) label = 'Total';
      } else {
        label = ct.values[cr];
      }
      outRow[baseCol] = label;
    }
    matrix.push(outRow);
  }

  // Optional value-column name row (for multi-value pivots or row-only pivots with headers)
  if (showValueHeaderRow) {
    const outRow: EvalValue[] = new Array(outputCols).fill('');
    if (showHeaders) {
      for (let i = 0; i < rowFieldCount; i++) {
        outRow[i] = rowHeaders[i];
      }
    }
    for (let ci = 0; ci < colTuples.length; ci++) {
      const baseCol = totalLabelCols + ci * dataColsPerTuple;
      for (let vi = 0; vi < valColCount; vi++) {
        outRow[baseCol + vi] = valHeaders[vi];
      }
    }
    matrix.push(outRow);
  }

  // If no column headers at all (edge case where colFieldCount === 0 and !showHeaders), still emit data rows cleanly
  void colHeaderRowCount;

  // Build data + subtotal + grand total rows
  for (const rt of rowTuples) {
    const outRow: EvalValue[] = new Array(outputCols).fill(null);

    if (rowFieldCount > 0) {
      for (let i = 0; i < rowFieldCount; i++) {
        if (rt.kind === 'grandtotal') {
          outRow[i] = i === 0 ? 'Total' : '';
        } else if (rt.kind === 'subtotal') {
          outRow[i] = i < rt.depth ? rt.values[i] : i === rt.depth ? 'Total' : '';
        } else {
          outRow[i] = rt.values[i];
        }
      }
    }

    for (let ci = 0; ci < colTuples.length; ci++) {
      const ct = colTuples[ci];
      const baseCol = totalLabelCols + ci * dataColsPerTuple;
      const bucket = getBucketRecords(rt, ct);

      for (let vi = 0; vi < valColCount; vi++) {
        if (bucket.length === 0) {
          outRow[baseCol + vi] = null;
        } else {
          const vals = bucket.map((r) => r.vVals[vi]);
          const denom = fn === 'PERCENTOF' ? getRelativeDenom(rt, ct, vi) : null;
          outRow[baseCol + vi] = computeAggregate(fn, vals, denom);
        }
      }
    }

    matrix.push(outRow);
  }

  return matrix;
}
