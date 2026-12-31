import type {
  NormalizedRange,
  ProtectionRule,
  ProtectionScope,
  SheetProtectionPassword,
  WorkbookData,
} from './types';

function bytesToHex(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i++) {
    out += bytes[i].toString(16).padStart(2, '0');
  }
  return out;
}

function generateSaltHex(byteLength = 16): string {
  const bytes = new Uint8Array(byteLength);
  if (typeof globalThis !== 'undefined' && globalThis.crypto?.getRandomValues) {
    globalThis.crypto.getRandomValues(bytes);
  } else {
    for (let i = 0; i < byteLength; i++) {
      bytes[i] = Math.floor(Math.random() * 256);
    }
  }
  return bytesToHex(bytes);
}

// Pure-JS SHA-256 fallback only used when Web Crypto SubtleCrypto is unavailable (e.g. non-HTTPS context)
function sha256FallbackHex(input: string): string {
  const utf8 = new TextEncoder().encode(input);
  const K = new Uint32Array([
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  ]);
  const H = new Uint32Array([
    0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
    0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
  ]);
  const bitLen = utf8.length * 8;
  const padLen = Math.ceil((utf8.length + 9) / 64) * 64;
  const buf = new Uint8Array(padLen);
  buf.set(utf8);
  buf[utf8.length] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(padLen - 8, Math.floor(bitLen / 0x100000000), false);
  view.setUint32(padLen - 4, bitLen >>> 0, false);

  const rotr = (n: number, b: number) => (n >>> b) | (n << (32 - b));
  const w = new Uint32Array(64);
  for (let offset = 0; offset < padLen; offset += 64) {
    for (let i = 0; i < 16; i++) w[i] = view.getUint32(offset + i * 4, false);
    for (let i = 16; i < 64; i++) {
      const s0 = rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >>> 3);
      const s1 = rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }
    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + S1 + ch + K[i] + w[i]) >>> 0;
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) >>> 0;
      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }
    H[0] = (H[0] + a) >>> 0;
    H[1] = (H[1] + b) >>> 0;
    H[2] = (H[2] + c) >>> 0;
    H[3] = (H[3] + d) >>> 0;
    H[4] = (H[4] + e) >>> 0;
    H[5] = (H[5] + f) >>> 0;
    H[6] = (H[6] + g) >>> 0;
    H[7] = (H[7] + h) >>> 0;
  }
  return Array.from(H)
    .map((n) => n.toString(16).padStart(8, '0'))
    .join('');
}

async function computeSaltedSha256Hex(salt: string, password: string): Promise<string> {
  const payload = `${salt}:${password}`;
  if (typeof globalThis !== 'undefined' && globalThis.crypto?.subtle?.digest) {
    const data = new TextEncoder().encode(payload);
    const buf = await globalThis.crypto.subtle.digest('SHA-256', data);
    return bytesToHex(new Uint8Array(buf));
  }
  return sha256FallbackHex(payload);
}

function timingSafeEqualHex(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

export async function hashProtectionPassword(password: string): Promise<SheetProtectionPassword> {
  const salt = generateSaltHex(16);
  const hash = await computeSaltedSha256Hex(salt, password);
  return { algorithm: 'sha256', salt, hash };
}

export async function verifyProtectionPassword(
  candidate: string,
  stored?: SheetProtectionPassword,
): Promise<boolean> {
  if (!stored) return true;
  if (stored.algorithm !== 'sha256' || !stored.salt || !stored.hash) return false;
  const computed = await computeSaltedSha256Hex(stored.salt, candidate);
  return timingSafeEqualHex(computed, stored.hash);
}

export function createProtectionId(): string {
  return `prot-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

export function colNumToLetters(col: number): string {
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function formatA1Range(range: NormalizedRange): string {
  const start = `${colNumToLetters(range.minCol)}${range.minRow + 1}`;
  const end = `${colNumToLetters(range.maxCol)}${range.maxRow + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function lettersToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    const code = upper.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    col = col * 26 + (code - 64);
  }
  return col - 1;
}

export function parseA1RangeRef(raw: string): NormalizedRange | null {
  const cleaned = raw.trim().replace(/\$/g, '');
  if (!cleaned) return null;
  const parts = cleaned.split(':');
  if (parts.length > 2) return null;
  const matchCell = (token: string): { row: number; col: number } | null => {
    const m = /^([A-Za-z]+)(\d+)$/.exec(token.trim());
    if (!m) return null;
    const col = lettersToColIndex(m[1]);
    const row = parseInt(m[2], 10) - 1;
    if (col < 0 || !Number.isFinite(row) || row < 0) return null;
    return { row, col };
  };
  const start = matchCell(parts[0]);
  if (!start) return null;
  const end = parts.length === 2 ? matchCell(parts[1]) : start;
  if (!end) return null;
  return {
    minRow: Math.min(start.row, end.row),
    maxRow: Math.max(start.row, end.row),
    minCol: Math.min(start.col, end.col),
    maxCol: Math.max(start.col, end.col),
  };
}

export function rangesOverlap(a: NormalizedRange, b: NormalizedRange): boolean {
  return !(
    a.maxRow < b.minRow ||
    a.minRow > b.maxRow ||
    a.maxCol < b.minCol ||
    a.minCol > b.maxCol
  );
}

export function findActiveWorkbookProtection(workbook?: WorkbookData | null): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  return rules.find((r) => r.enabled && r.scope === 'workbook') ?? null;
}

export function findActiveSheetProtection(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  const wbRule = rules.find((r) => r.enabled && r.scope === 'workbook');
  if (wbRule) return wbRule;
  return rules.find((r) => r.enabled && r.scope === 'sheet' && r.sheetId === sheetId) ?? null;
}

export function findSheetOnlyProtection(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  return rules.find((r) => r.scope === 'sheet' && r.sheetId === sheetId) ?? null;
}

export function findActiveCellProtection(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
  row: number,
  col: number,
): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  const wbRule = rules.find((r) => r.enabled && r.scope === 'workbook');
  if (wbRule) return wbRule;
  const shRule = rules.find((r) => r.enabled && r.scope === 'sheet' && r.sheetId === sheetId);
  if (shRule) return shRule;
  return (
    rules.find(
      (r) =>
        r.enabled &&
        r.scope === 'range' &&
        r.sheetId === sheetId &&
        r.range &&
        row >= r.range.minRow &&
        row <= r.range.maxRow &&
        col >= r.range.minCol &&
        col <= r.range.maxCol,
    ) ?? null
  );
}

export function findActiveRangeProtection(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
  range: NormalizedRange,
): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  const wbRule = rules.find((r) => r.enabled && r.scope === 'workbook');
  if (wbRule) return wbRule;
  const shRule = rules.find((r) => r.enabled && r.scope === 'sheet' && r.sheetId === sheetId);
  if (shRule) return shRule;
  return (
    rules.find(
      (r) =>
        r.enabled &&
        r.scope === 'range' &&
        r.sheetId === sheetId &&
        r.range &&
        rangesOverlap(r.range, range),
    ) ?? null
  );
}

export function findExactRangeProtection(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
  range: NormalizedRange,
): ProtectionRule | null {
  const rules = workbook?.protections;
  if (!rules || rules.length === 0) return null;
  return (
    rules.find(
      (r) =>
        r.scope === 'range' &&
        r.sheetId === sheetId &&
        r.range &&
        r.range.minRow === range.minRow &&
        r.range.maxRow === range.maxRow &&
        r.range.minCol === range.minCol &&
        r.range.maxCol === range.maxCol,
    ) ?? null
  );
}

export function countActiveProtections(workbook?: WorkbookData | null): number {
  const rules = workbook?.protections;
  if (!rules) return 0;
  return rules.filter((r) => r.enabled).length;
}

export function isSheetTabProtected(
  workbook: WorkbookData | null | undefined,
  sheetId: string,
): boolean {
  const rules = workbook?.protections;
  if (!rules) return false;
  return rules.some(
    (r) => r.enabled && (r.scope === 'workbook' || (r.scope === 'sheet' && r.sheetId === sheetId)),
  );
}

export function formatProtectionTargetLabel(
  rule: ProtectionRule,
  sheets: Array<{ id: string; name: string }>,
): string {
  if (rule.scope === 'workbook') return 'Entire workbook';
  const sheetName = sheets.find((s) => s.id === rule.sheetId)?.name ?? 'Sheet';
  if (rule.scope === 'sheet') return sheetName;
  if (rule.range) return `${sheetName}!${formatA1Range(rule.range)}`;
  return sheetName;
}

export function sanitizeProtections(
  raw: unknown,
  validSheetIds: Set<string>,
): ProtectionRule[] {
  if (!Array.isArray(raw)) return [];
  const validScopes = new Set<ProtectionScope>(['workbook', 'sheet', 'range']);
  const out: ProtectionRule[] = [];
  for (const item of raw) {
    if (!item || typeof item !== 'object') continue;
    const r = item as Partial<ProtectionRule>;
    if (typeof r.id !== 'string' || !r.id.trim()) continue;
    if (!r.scope || !validScopes.has(r.scope)) continue;
    if (r.scope === 'sheet' || r.scope === 'range') {
      if (typeof r.sheetId !== 'string' || !validSheetIds.has(r.sheetId)) continue;
    }
    let cleanRange: NormalizedRange | undefined;
    if (r.scope === 'range') {
      const rng = r.range;
      if (
        !rng ||
        typeof rng.minRow !== 'number' ||
        typeof rng.maxRow !== 'number' ||
        typeof rng.minCol !== 'number' ||
        typeof rng.maxCol !== 'number' ||
        !Number.isFinite(rng.minRow) ||
        !Number.isFinite(rng.maxRow) ||
        !Number.isFinite(rng.minCol) ||
        !Number.isFinite(rng.maxCol)
      ) {
        continue;
      }
      const minRow = Math.max(0, Math.floor(Math.min(rng.minRow, rng.maxRow)));
      const maxRow = Math.max(minRow, Math.floor(Math.max(rng.minRow, rng.maxRow)));
      const minCol = Math.max(0, Math.floor(Math.min(rng.minCol, rng.maxCol)));
      const maxCol = Math.max(minCol, Math.floor(Math.max(rng.minCol, rng.maxCol)));
      cleanRange = { minRow, maxRow, minCol, maxCol };
    }
    let cleanPassword: SheetProtectionPassword | undefined;
    if (r.password && typeof r.password === 'object') {
      const pw = r.password as Partial<SheetProtectionPassword>;
      if (
        pw.algorithm === 'sha256' &&
        typeof pw.salt === 'string' &&
        pw.salt.length > 0 &&
        typeof pw.hash === 'string' &&
        /^[0-9a-f]{64}$/i.test(pw.hash)
      ) {
        cleanPassword = {
          algorithm: 'sha256',
          salt: pw.salt,
          hash: pw.hash.toLowerCase(),
        };
      }
    }
    const nowIso = new Date().toISOString();
    out.push({
      id: r.id,
      scope: r.scope,
      ...(typeof r.label === 'string' && r.label.trim() ? { label: r.label.trim() } : {}),
      ...(r.scope !== 'workbook' && typeof r.sheetId === 'string' ? { sheetId: r.sheetId } : {}),
      ...(cleanRange ? { range: cleanRange } : {}),
      ...(typeof r.note === 'string' && r.note.trim() ? { note: r.note.trim() } : {}),
      enabled: typeof r.enabled === 'boolean' ? r.enabled : true,
      ...(cleanPassword ? { password: cleanPassword } : {}),
      createdAt: typeof r.createdAt === 'string' ? r.createdAt : nowIso,
      updatedAt: typeof r.updatedAt === 'string' ? r.updatedAt : nowIso,
    });
  }
  return out;
}
