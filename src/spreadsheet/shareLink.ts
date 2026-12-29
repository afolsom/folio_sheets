import { sanitizeSheetComments } from './commentUtils';
import { sanitizeWorkbookDropdowns } from './dropdownUtils';
import { parseCellRef, sanitizeConditionalFormats } from './formulaEngine';
import { sanitizeNamedRanges } from './namedRangeUtils';
import type { SelectionRange, SheetData, WorkbookData } from './types';

export const SHARE_PROTOCOL_SCHEME = 'web+foliosheets';
export const SHARE_HASH_PREFIX = 'share=';
export const SHARE_LINK_SAFE_LIMIT = 8192;
export const SHARE_LINK_MAX_LIMIT = 30000;

export type ShareLinkMode = 'workspace' | 'snapshot';
export type ShareLinkFormat = 'https' | 'protocol';
export type SnapshotScope = 'active-sheet' | 'workbook';
export type ShareSizeLevel = 'ok' | 'caution' | 'large';

export interface ShareSnapshotEnvelope {
  v: 1;
  name: string;
  fileType: 'workbook' | 'csv' | 'tsv';
  workbook: WorkbookData;
  sheet?: string;
  range?: string;
}

export type ParsedShareTarget =
  | {
      kind: 'workspace';
      path: string;
      sheet?: string;
      range?: string;
    }
  | {
      kind: 'snapshot';
      name: string;
      fileType: 'workbook' | 'csv' | 'tsv';
      workbook: WorkbookData;
      sheet?: string;
      range?: string;
    };

export interface BuiltShareLink {
  url: string;
  length: number;
  sizeLevel: ShareSizeLevel;
}

// --- URL-Safe Base64 & Compression Helpers ---

function bytesToBase64Url(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

function base64UrlToBytes(input: string): Uint8Array {
  const normalized = input.replace(/-/g, '+').replace(/_/g, '/');
  const padLen = (4 - (normalized.length % 4)) % 4;
  const padded = normalized + '='.repeat(padLen);
  const binary = atob(padded);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

async function readStreamBytes(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    if (value) {
      chunks.push(value);
      total += value.byteLength;
    }
  }
  const merged = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    merged.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return merged;
}

function supportsCompressionStream(): boolean {
  return (
    typeof CompressionStream !== 'undefined' && typeof DecompressionStream !== 'undefined'
  );
}

export async function encodeSnapshotPayload(envelope: ShareSnapshotEnvelope): Promise<string> {
  const json = JSON.stringify(envelope);
  const utf8 = new TextEncoder().encode(json);

  if (supportsCompressionStream()) {
    try {
      const cs = new CompressionStream('deflate-raw');
      const writer = cs.writable.getWriter();
      const writePromise = writer.write(utf8).then(() => writer.close());
      const readPromise = readStreamBytes(cs.readable);
      const [, compressed] = await Promise.all([writePromise, readPromise]);
      if (compressed.byteLength < utf8.byteLength) {
        return `z.${bytesToBase64Url(compressed)}`;
      }
    } catch {
      // Fall back to uncompressed URL-safe Base64 if deflate-raw is unsupported
    }
  }

  return `u.${bytesToBase64Url(utf8)}`;
}

function isValidWorkbook(value: unknown): value is WorkbookData {
  if (!value || typeof value !== 'object') return false;
  const wb = value as Partial<WorkbookData>;
  if (!Array.isArray(wb.sheets) || wb.sheets.length === 0) return false;
  for (const sheet of wb.sheets) {
    if (!sheet || typeof sheet !== 'object') return false;
    const s = sheet as Partial<SheetData>;
    if (typeof s.id !== 'string' || typeof s.name !== 'string') return false;
    if (!s.cells || typeof s.cells !== 'object') return false;
    if (typeof s.rowCount !== 'number' || typeof s.colCount !== 'number') return false;
  }
  return true;
}

export async function decodeSnapshotPayload(encoded: string): Promise<ShareSnapshotEnvelope> {
  const trimmed = encoded.trim();
  if (!trimmed || (!trimmed.startsWith('z.') && !trimmed.startsWith('u.'))) {
    throw new Error('This share link is malformed or uses an unsupported format.');
  }

  const mode = trimmed.slice(0, 2);
  const body = trimmed.slice(2);
  const rawBytes = base64UrlToBytes(body);
  let jsonBytes: Uint8Array;

  if (mode === 'z.') {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Your browser does not support opening compressed share links.');
    }
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    const copy = new Uint8Array(rawBytes.byteLength);
    copy.set(rawBytes);
    const writePromise = writer.write(copy).then(() => writer.close());
    const readPromise = readStreamBytes(ds.readable);
    const [, decompressed] = await Promise.all([writePromise, readPromise]);
    jsonBytes = decompressed;
  } else {
    jsonBytes = rawBytes;
  }

  const text = new TextDecoder().decode(jsonBytes);
  const parsed = JSON.parse(text) as Partial<ShareSnapshotEnvelope>;

  if (parsed.v !== 1 || !isValidWorkbook(parsed.workbook)) {
    throw new Error('This share link contains an unsupported or corrupted spreadsheet.');
  }

  const fileType: 'workbook' | 'csv' | 'tsv' =
    parsed.fileType === 'csv' || parsed.fileType === 'tsv' ? parsed.fileType : 'workbook';

  const sheets: SheetData[] = parsed.workbook.sheets.map((s) => {
    const comments = sanitizeSheetComments(s.comments);
    const conditionalFormats = sanitizeConditionalFormats(s.conditionalFormats);
    return {
      ...s,
      rowCount: Math.max(1, Math.min(5000, Math.round(s.rowCount))),
      colCount: Math.max(1, Math.min(200, Math.round(s.colCount))),
      colWidths: s.colWidths && typeof s.colWidths === 'object' ? s.colWidths : {},
      rowHeights: s.rowHeights && typeof s.rowHeights === 'object' ? s.rowHeights : {},
      frozenRows:
        typeof s.frozenRows === 'number' && Number.isFinite(s.frozenRows)
          ? Math.max(0, Math.floor(s.frozenRows))
          : 0,
      ...(typeof s.frozenCols === 'number' && Number.isFinite(s.frozenCols) && s.frozenCols > 0
        ? { frozenCols: Math.max(0, Math.floor(s.frozenCols)) }
        : {}),
      ...(comments ? { comments } : { comments: undefined }),
      ...(conditionalFormats ? { conditionalFormats } : { conditionalFormats: undefined }),
    };
  });

  const activeSheetId = sheets.some((s) => s.id === parsed.workbook?.activeSheetId)
    ? parsed.workbook.activeSheetId
    : sheets[0].id;
  const validSheetIds = new Set(sheets.map((s) => s.id));
  const namedRanges = sanitizeNamedRanges(parsed.workbook.namedRanges, validSheetIds);

  return {
    v: 1,
    name:
      typeof parsed.name === 'string' && parsed.name.trim()
        ? parsed.name.trim()
        : 'Shared Spreadsheet.lgrid.json',
    fileType,
    workbook: {
      format: 'ledgergrid',
      version: 1,
      sheets,
      activeSheetId,
      updatedAt:
        typeof parsed.workbook.updatedAt === 'string'
          ? parsed.workbook.updatedAt
          : new Date().toISOString(),
      ...(() => {
        const dropdowns = sanitizeWorkbookDropdowns(parsed.workbook.dropdowns);
        return dropdowns.length > 0 ? { dropdowns } : {};
      })(),
      ...(namedRanges.length > 0 ? { namedRanges } : {}),
    },
    ...(typeof parsed.sheet === 'string' && parsed.sheet.trim()
      ? { sheet: parsed.sheet.trim() }
      : {}),
    ...(typeof parsed.range === 'string' && parsed.range.trim()
      ? { range: parsed.range.trim().toUpperCase() }
      : {}),
  };
}

// --- URL Builders & Size Helpers ---

export function classifyShareLinkSize(length: number): ShareSizeLevel {
  if (length <= SHARE_LINK_SAFE_LIMIT) return 'ok';
  if (length <= SHARE_LINK_MAX_LIMIT) return 'caution';
  return 'large';
}

export function formatByteSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function getAppBaseUrl(): string {
  if (typeof window === 'undefined') return 'https://example.github.io/';
  const u = new URL(window.location.href);
  u.search = '';
  u.hash = '';
  return u.toString();
}

export function buildWorkspaceShareUrl(params: {
  path: string;
  sheet?: string;
  range?: string;
  format: ShareLinkFormat;
  baseUrl?: string;
}): BuiltShareLink {
  const qs = new URLSearchParams();
  qs.set('open', params.path);
  if (params.sheet?.trim()) qs.set('sheet', params.sheet.trim());
  if (params.range?.trim()) qs.set('range', params.range.trim().toUpperCase());

  const query = qs.toString();
  const url =
    params.format === 'protocol'
      ? `${SHARE_PROTOCOL_SCHEME}://open?${query}`
      : `${params.baseUrl ?? getAppBaseUrl()}?${query}`;

  return {
    url,
    length: url.length,
    sizeLevel: classifyShareLinkSize(url.length),
  };
}

export async function buildSnapshotShareUrl(params: {
  name: string;
  fileType: 'workbook' | 'csv' | 'tsv';
  workbook: WorkbookData;
  scope: SnapshotScope;
  sheet?: string;
  range?: string;
  format: ShareLinkFormat;
  baseUrl?: string;
}): Promise<BuiltShareLink> {
  const targetSheet =
    params.workbook.sheets.find((s) => s.id === params.workbook.activeSheetId) ??
    params.workbook.sheets[0];

  const scopedWorkbook: WorkbookData =
    params.scope === 'active-sheet' && targetSheet
      ? (() => {
          const allDropdowns = sanitizeWorkbookDropdowns(params.workbook.dropdowns);
          let sheetDropdowns = allDropdowns;
          if (allDropdowns.length > 0) {
            const referenced = new Set<string>();
            for (const cell of Object.values(targetSheet.cells)) {
              if (cell.dropdownId) referenced.add(cell.dropdownId);
            }
            for (const tbl of targetSheet.tables ?? []) {
              if (!tbl.columnDropdowns) continue;
              for (const id of Object.values(tbl.columnDropdowns)) {
                if (id) referenced.add(id);
              }
            }
            sheetDropdowns = allDropdowns.filter((d) => referenced.has(d.id));
          }
          return {
            format: 'ledgergrid',
            version: 1,
            sheets: [targetSheet],
            activeSheetId: targetSheet.id,
            updatedAt: params.workbook.updatedAt,
            ...(sheetDropdowns.length > 0 ? { dropdowns: sheetDropdowns } : {}),
          };
        })()
      : {
          ...params.workbook,
          format: 'ledgergrid',
          version: 1,
        };

  const envelope: ShareSnapshotEnvelope = {
    v: 1,
    name: params.name,
    fileType: params.scope === 'active-sheet' ? params.fileType : 'workbook',
    workbook: scopedWorkbook,
    ...(params.sheet?.trim() ? { sheet: params.sheet.trim() } : {}),
    ...(params.range?.trim() ? { range: params.range.trim().toUpperCase() } : {}),
  };

  const encoded = await encodeSnapshotPayload(envelope);
  const qs = new URLSearchParams();
  if (params.sheet?.trim()) qs.set('sheet', params.sheet.trim());
  if (params.range?.trim()) qs.set('range', params.range.trim().toUpperCase());
  const query = qs.toString();
  const hash = `#${SHARE_HASH_PREFIX}${encoded}`;

  const url =
    params.format === 'protocol'
      ? `${SHARE_PROTOCOL_SCHEME}://share${query ? `?${query}` : ''}${hash}`
      : `${params.baseUrl ?? getAppBaseUrl()}${query ? `?${query}` : ''}${hash}`;

  return {
    url,
    length: url.length,
    sizeLevel: classifyShareLinkSize(url.length),
  };
}

// --- Incoming Link Parser (supports HTTPS and wrapped web+foliosheets://) ---

function unwrapProtocolUrl(rawProtocol: string): { search: URLSearchParams; hash: string } | null {
  const trimmed = rawProtocol.trim();
  const prefixRe = new RegExp(`^${SHARE_PROTOCOL_SCHEME.replace('+', '\\+')}://`, 'i');
  if (!prefixRe.test(trimmed)) return null;

  const rest = trimmed.replace(prefixRe, '');
  const hashIdx = rest.indexOf('#');
  const beforeHash = hashIdx >= 0 ? rest.slice(0, hashIdx) : rest;
  const hash = hashIdx >= 0 ? rest.slice(hashIdx) : '';

  const qIdx = beforeHash.indexOf('?');
  const search = new URLSearchParams(qIdx >= 0 ? beforeHash.slice(qIdx + 1) : '');
  return { search, hash };
}

export async function parseIncomingShareUrl(rawUrl: string): Promise<ParsedShareTarget | null> {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl, 'https://example.local/');
  } catch {
    return null;
  }

  let search = parsed.searchParams;
  let hash = parsed.hash || '';

  // Unwrap browser protocol_handlers launch (`./?protocol=web%2Bfoliosheets%3A%2F%2F...`)
  const protocolParam = search.get('protocol');
  if (protocolParam) {
    const unwrapped = unwrapProtocolUrl(protocolParam);
    if (!unwrapped) return null;
    search = unwrapped.search;
    hash = unwrapped.hash;
  } else if (parsed.protocol.toLowerCase() === `${SHARE_PROTOCOL_SCHEME}:`) {
    const unwrapped = unwrapProtocolUrl(rawUrl);
    if (!unwrapped) return null;
    search = unwrapped.search;
    hash = unwrapped.hash;
  }

  // Priority 1: Snapshot payload in URL hash fragment (`#share=...`)
  const hashBody = hash.startsWith('#') ? hash.slice(1) : hash;
  if (hashBody.startsWith(SHARE_HASH_PREFIX)) {
    const encoded = hashBody.slice(SHARE_HASH_PREFIX.length);
    const envelope = await decodeSnapshotPayload(encoded);
    const sheetParam = search.get('sheet')?.trim();
    const rangeParam = search.get('range')?.trim();
    return {
      kind: 'snapshot',
      name: envelope.name,
      fileType: envelope.fileType,
      workbook: envelope.workbook,
      ...(envelope.sheet || sheetParam ? { sheet: envelope.sheet || sheetParam } : {}),
      ...(envelope.range || rangeParam
        ? { range: (envelope.range || rangeParam || '').toUpperCase() }
        : {}),
    };
  }

  // Priority 2: Workspace file reference (`?open=...`)
  const openPath = search.get('open')?.trim();
  if (openPath) {
    const sheetParam = search.get('sheet')?.trim();
    const rangeParam = search.get('range')?.trim();
    return {
      kind: 'workspace',
      path: openPath.replace(/^\/+/, ''),
      ...(sheetParam ? { sheet: sheetParam } : {}),
      ...(rangeParam ? { range: rangeParam.toUpperCase() } : {}),
    };
  }

  return null;
}

export function clearShareUrlFromAddressBar(): void {
  if (typeof window === 'undefined') return;
  try {
    const u = new URL(window.location.href);
    const hadShareParams =
      u.searchParams.has('open') ||
      u.searchParams.has('sheet') ||
      u.searchParams.has('range') ||
      u.searchParams.has('protocol') ||
      u.hash.startsWith(`#${SHARE_HASH_PREFIX}`);
    if (!hadShareParams) return;
    u.searchParams.delete('open');
    u.searchParams.delete('sheet');
    u.searchParams.delete('range');
    u.searchParams.delete('protocol');
    if (u.hash.startsWith(`#${SHARE_HASH_PREFIX}`)) {
      u.hash = '';
    }
    window.history.replaceState(null, '', u.toString());
  } catch {
    // Ignore history API restrictions
  }
}

// --- Deep-Link Navigation Helpers ---

export function findSheetByName(sheets: SheetData[], targetName?: string): SheetData | null {
  if (!targetName || sheets.length === 0) return null;
  const trimmed = targetName.trim();
  if (!trimmed) return null;
  const exact = sheets.find((s) => s.name === trimmed);
  if (exact) return exact;
  const lower = trimmed.toLowerCase();
  return sheets.find((s) => s.name.trim().toLowerCase() === lower) ?? null;
}

export function parseShareRange(
  rangeStr: string | undefined,
  rowCount: number,
  colCount: number,
): SelectionRange | null {
  if (!rangeStr) return null;
  const trimmed = rangeStr.trim().toUpperCase();
  if (!trimmed) return null;
  const [startRaw, endRaw] = trimmed.split(':');
  const startRef = parseCellRef(startRaw || '');
  if (!startRef) return null;
  const endRef = endRaw ? parseCellRef(endRaw) : startRef;
  if (!endRef) return null;

  const clampRow = (r: number) => Math.max(0, Math.min(Math.max(0, rowCount - 1), r));
  const clampCol = (c: number) => Math.max(0, Math.min(Math.max(0, colCount - 1), c));

  return {
    start: { row: clampRow(startRef.row), col: clampCol(startRef.col) },
    end: { row: clampRow(endRef.row), col: clampCol(endRef.col) },
  };
}

export function makeUniqueCopyName(originalName: string, existingNames: Iterable<string>): string {
  const existing = new Set(Array.from(existingNames, (n) => n.toLowerCase()));
  const extMatch = originalName.match(/(\.(?:lgrid\.json|sheet\.json|lgrid|csv|tsv))$/i);
  const ext = extMatch ? extMatch[1] : '.lgrid.json';
  const base = (extMatch ? originalName.slice(0, -ext.length) : originalName).trim() || 'Shared Sheet';

  const firstCandidate = `${base} (Copy)${ext}`;
  if (!existing.has(firstCandidate.toLowerCase())) return firstCandidate;

  let i = 2;
  while (i < 1000) {
    const candidate = `${base} (Copy ${i})${ext}`;
    if (!existing.has(candidate.toLowerCase())) return candidate;
    i++;
  }
  return `${base} (${Date.now()})${ext}`;
}
