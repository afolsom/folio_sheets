import type { CellCommentMessage, CellCommentThread, SheetData, WorkbookData } from './types';

export const COMMENT_AUTHOR_STORAGE_KEY = 'foliosheets-comment-author';
export const MAX_COMMENT_AUTHOR_LENGTH = 80;
export const MAX_COMMENT_TEXT_LENGTH = 4000;

export function createCommentId(prefix: 'cmt' | 'msg' = 'msg'): string {
  return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export function loadSavedCommentAuthor(): string {
  try {
    const raw = window.localStorage.getItem(COMMENT_AUTHOR_STORAGE_KEY);
    return raw ? raw.trim().slice(0, MAX_COMMENT_AUTHOR_LENGTH) : '';
  } catch {
    return '';
  }
}

export function saveCommentAuthor(author: string): void {
  const cleaned = author.trim().slice(0, MAX_COMMENT_AUTHOR_LENGTH);
  try {
    if (cleaned) {
      window.localStorage.setItem(COMMENT_AUTHOR_STORAGE_KEY, cleaned);
    } else {
      window.localStorage.removeItem(COMMENT_AUTHOR_STORAGE_KEY);
    }
  } catch {
    // Ignore storage errors in restricted environments
  }
}

const A1_KEY_RE = /^([A-Za-z]{1,3})(\d{1,6})$/;

function colLettersToIdx(letters: string): number {
  const upper = letters.toUpperCase();
  let result = 0;
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

function idxToColLetters(col: number): string {
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function parseCommentKey(key: string): { row: number; col: number } | null {
  const m = key.trim().match(A1_KEY_RE);
  if (!m) return null;
  const col = colLettersToIdx(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (row < 0 || col < 0 || col > 16383) return null;
  return { row, col };
}

function makeCommentKey(row: number, col: number): string {
  return `${idxToColLetters(col)}${row + 1}`;
}

export function sanitizeSheetComments(
  raw: unknown,
): Record<string, CellCommentThread> | undefined {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return undefined;
  const out: Record<string, CellCommentThread> = {};

  for (const [rawKey, rawThread] of Object.entries(raw as Record<string, unknown>)) {
    const coords = parseCommentKey(rawKey);
    if (!coords) continue;
    if (!rawThread || typeof rawThread !== 'object' || Array.isArray(rawThread)) continue;

    const tr = rawThread as Record<string, unknown>;
    if (!Array.isArray(tr.messages)) continue;

    const cleanMessages: CellCommentMessage[] = [];
    for (const rawMsg of tr.messages) {
      if (!rawMsg || typeof rawMsg !== 'object' || Array.isArray(rawMsg)) continue;
      const mr = rawMsg as Record<string, unknown>;
      if (typeof mr.text !== 'string') continue;
      const text = mr.text.trim().slice(0, MAX_COMMENT_TEXT_LENGTH);
      if (!text) continue;
      const author =
        typeof mr.author === 'string' && mr.author.trim()
          ? mr.author.trim().slice(0, MAX_COMMENT_AUTHOR_LENGTH)
          : undefined;
      const createdAt =
        typeof mr.createdAt === 'string' && mr.createdAt
          ? mr.createdAt
          : new Date().toISOString();
      const updatedAt =
        typeof mr.updatedAt === 'string' && mr.updatedAt ? mr.updatedAt : undefined;
      const id =
        typeof mr.id === 'string' && mr.id.trim() ? mr.id.trim() : createCommentId('msg');

      cleanMessages.push({
        id,
        text,
        ...(author ? { author } : {}),
        createdAt,
        ...(updatedAt ? { updatedAt } : {}),
      });
    }

    if (cleanMessages.length === 0) continue;

    const canonicalKey = makeCommentKey(coords.row, coords.col);
    const id =
      typeof tr.id === 'string' && tr.id.trim() ? tr.id.trim() : createCommentId('cmt');
    const createdAt =
      typeof tr.createdAt === 'string' && tr.createdAt
        ? tr.createdAt
        : cleanMessages[0].createdAt;
    const resolved = Boolean(tr.resolved);
    const resolvedAt =
      resolved && typeof tr.resolvedAt === 'string' && tr.resolvedAt
        ? tr.resolvedAt
        : undefined;
    const resolvedBy =
      resolved && typeof tr.resolvedBy === 'string' && tr.resolvedBy.trim()
        ? tr.resolvedBy.trim().slice(0, MAX_COMMENT_AUTHOR_LENGTH)
        : undefined;

    out[canonicalKey] = {
      id,
      createdAt,
      resolved,
      ...(resolvedAt ? { resolvedAt } : {}),
      ...(resolvedBy ? { resolvedBy } : {}),
      messages: cleanMessages,
    };
  }

  return Object.keys(out).length > 0 ? out : undefined;
}

export function shiftCommentsOnInsertRow(
  comments: Record<string, CellCommentThread> | undefined,
  insertAt: number,
  count: number,
): Record<string, CellCommentThread> | undefined {
  if (!comments) return undefined;
  const out: Record<string, CellCommentThread> = {};
  for (const [k, thread] of Object.entries(comments)) {
    const ref = parseCommentKey(k);
    if (!ref) continue;
    const nr = ref.row >= insertAt ? ref.row + count : ref.row;
    out[makeCommentKey(nr, ref.col)] = thread;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

export function shiftCommentsOnDeleteRows(
  comments: Record<string, CellCommentThread> | undefined,
  delSet: Set<number>,
  countBefore: (row: number) => number,
): Record<string, CellCommentThread> | undefined {
  if (!comments) return undefined;
  const out: Record<string, CellCommentThread> = {};
  for (const [k, thread] of Object.entries(comments)) {
    const ref = parseCommentKey(k);
    if (!ref || delSet.has(ref.row)) continue;
    out[makeCommentKey(ref.row - countBefore(ref.row), ref.col)] = thread;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

export function shiftCommentsOnInsertCol(
  comments: Record<string, CellCommentThread> | undefined,
  insertAt: number,
  count: number,
): Record<string, CellCommentThread> | undefined {
  if (!comments) return undefined;
  const out: Record<string, CellCommentThread> = {};
  for (const [k, thread] of Object.entries(comments)) {
    const ref = parseCommentKey(k);
    if (!ref) continue;
    const nc = ref.col >= insertAt ? ref.col + count : ref.col;
    out[makeCommentKey(ref.row, nc)] = thread;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

export function shiftCommentsOnDeleteCols(
  comments: Record<string, CellCommentThread> | undefined,
  delSet: Set<number>,
  countBefore: (col: number) => number,
): Record<string, CellCommentThread> | undefined {
  if (!comments) return undefined;
  const out: Record<string, CellCommentThread> = {};
  for (const [k, thread] of Object.entries(comments)) {
    const ref = parseCommentKey(k);
    if (!ref || delSet.has(ref.col)) continue;
    out[makeCommentKey(ref.row, ref.col - countBefore(ref.col))] = thread;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

export function countOpenSheetComments(sheet: SheetData | null | undefined): number {
  if (!sheet?.comments) return 0;
  let count = 0;
  for (const thread of Object.values(sheet.comments)) {
    if (thread && !thread.resolved && thread.messages.length > 0) count += 1;
  }
  return count;
}

export function countOpenWorkbookComments(workbook: WorkbookData | null | undefined): number {
  if (!workbook) return 0;
  let count = 0;
  for (const s of workbook.sheets) {
    if (s.dashboard) continue;
    count += countOpenSheetComments(s);
  }
  return count;
}

export function formatCommentTimestamp(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  const diffMs = Date.now() - date.getTime();
  if (diffMs < 45_000) return 'Just now';
  const diffMin = Math.floor(diffMs / 60_000);
  if (diffMin < 60) return `${diffMin}m ago`;
  const diffHr = Math.floor(diffMin / 60);
  if (diffHr < 24) return `${diffHr}h ago`;
  const diffDay = Math.floor(diffHr / 24);
  if (diffDay < 7) return `${diffDay}d ago`;
  return date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
}

export function formatCommentFullDate(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  return date.toLocaleString(undefined, {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
    hour: 'numeric',
    minute: '2-digit',
  });
}

export function getThreadLastActivityIso(thread: CellCommentThread): string {
  const last = thread.messages[thread.messages.length - 1];
  return last?.updatedAt ?? last?.createdAt ?? thread.createdAt;
}
