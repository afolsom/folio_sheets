import type { CellData, EvalValue, SheetData, WorkbookData } from './types';

const ALLOWED_LINK_PROTOCOLS = new Set(['http:', 'https:', 'mailto:', 'tel:']);
const CONTROL_CHAR_RE = /[\u0000-\u001f\u007f]/;
const EXPLICIT_SCHEME_RE = /^[a-z][a-z0-9+.-]*:/i;
const BARE_DOMAIN_RE = /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,}(?:[/:?#].*)?$/i;
const AUTO_URL_RE = /^(?:https?:\/\/\S+|www\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.[a-z0-9-]{2,}\S*|mailto:[^\s@]+@[^\s@]+\.[^\s@]+|tel:[+\d().\-\s]{5,})$/i;

/**
 * Validates and normalizes a URL string for safe rendering in `<a href>`.
 * Allows only `http:`, `https:`, `mailto:`, and `tel:` schemes.
 * Returns null for empty, malformed, or unsafe URLs (e.g. `javascript:`, `data:`).
 */
export function sanitizeCellLinkUrl(input: string | undefined | null): string | null {
  if (typeof input !== 'string') return null;
  const trimmed = input.trim();
  if (!trimmed || CONTROL_CHAR_RE.test(trimmed)) return null;

  let candidate = trimmed;
  if (/^www\./i.test(candidate) && !EXPLICIT_SCHEME_RE.test(candidate)) {
    candidate = `https://${candidate}`;
  }

  try {
    const parsed = new URL(candidate);
    if (!ALLOWED_LINK_PROTOCOLS.has(parsed.protocol)) {
      return null;
    }
    return parsed.href;
  } catch {
    return null;
  }
}

/**
 * Normalizes user input from the Insert/Edit Link modal.
 * Adds `https://` for bare domains like `example.com/path`, then strictly validates the URL.
 */
export function normalizeLinkInputUrl(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed || CONTROL_CHAR_RE.test(trimmed)) return null;
  if (EXPLICIT_SCHEME_RE.test(trimmed)) {
    return sanitizeCellLinkUrl(trimmed);
  }
  if (/^www\./i.test(trimmed) || BARE_DOMAIN_RE.test(trimmed)) {
    return sanitizeCellLinkUrl(`https://${trimmed}`);
  }
  return null;
}

/**
 * Auto-detects if an entire cell text string is a safe, clickable URL.
 */
export function detectFullCellUrl(text: string): string | null {
  const trimmed = text.trim();
  if (!trimmed || /\s/.test(trimmed.replace(/^tel:/i, ''))) {
    // Allow spaces only in tel: links
    if (!/^tel:/i.test(trimmed)) return null;
  }
  if (!AUTO_URL_RE.test(trimmed)) return null;
  return sanitizeCellLinkUrl(trimmed);
}

/**
 * Extracts the top-level first argument string of a `=HYPERLINK(arg1, ...)` formula.
 * Handles string literals (with escaped quotes `""`) and single-cell references (`A1`, `Sheet2!B3`).
 */
export function extractHyperlinkFormulaUrl(
  rawFormula: string,
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): string | null {
  const trimmed = rawFormula.trim();
  const m = trimmed.match(/^=\s*HYPERLINK\s*\(([\s\S]*)\)\s*$/i);
  if (!m) return null;
  const inner = m[1];

  // Read first top-level comma-separated argument respecting quotes and nested parens
  let arg = '';
  let inQuotes = false;
  let depth = 0;
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i];
    if (ch === '"') {
      if (inQuotes && inner[i + 1] === '"') {
        arg += '""';
        i++;
        continue;
      }
      inQuotes = !inQuotes;
      arg += ch;
      continue;
    }
    if (!inQuotes) {
      if (ch === '(') depth++;
      else if (ch === ')') depth = Math.max(0, depth - 1);
      else if (ch === ',' && depth === 0) break;
    }
    arg += ch;
  }

  const firstArg = arg.trim();
  if (!firstArg) return null;

  // String literal: "https://example.com"
  if (firstArg.startsWith('"') && firstArg.endsWith('"') && firstArg.length >= 2) {
    const unescaped = firstArg.slice(1, -1).replace(/""/g, '"');
    return sanitizeCellLinkUrl(unescaped);
  }

  // Simple same-sheet or cross-sheet cell reference: A1, $A$1, Sheet2!B3, 'My Sheet'!C4
  const refMatch = firstArg.match(/^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_]+))!)?\$?([A-Z]+)\$?([0-9]+)$/i);
  if (refMatch) {
    const sheetNameRaw = refMatch[1] ? refMatch[1].replace(/''/g, "'") : refMatch[2];
    const addr = `${refMatch[3].toUpperCase()}${refMatch[4]}`;
    const targetSheet = sheetNameRaw
      ? workbook?.sheets.find((s) => s.name.toLowerCase() === sheetNameRaw.toLowerCase())
      : sheet;
    if (!targetSheet) return null;
    const evalMap =
      targetSheet.id === sheet.id ? evaluated : evalCache?.get(targetSheet.id) ?? undefined;
    const ev = evalMap?.[addr];
    if (typeof ev === 'string') return sanitizeCellLinkUrl(ev);
    const rawRef = targetSheet.cells[addr]?.raw;
    if (rawRef && !rawRef.startsWith('=')) return sanitizeCellLinkUrl(rawRef);
  }

  return null;
}

export interface ResolvedCellLink {
  url: string;
  source: 'explicit' | 'formula' | 'auto';
}

/**
 * Resolves the safe clickable link for a spreadsheet cell, checking in order:
 * 1. Explicit `cell.link` metadata
 * 2. `=HYPERLINK(url, [label])` formula target
 * 3. Auto-detected full-cell URL text (non-formula cells)
 */
export function resolveCellLink(
  cell: CellData | undefined,
  displayText: string,
  sheet: SheetData,
  evaluated: Record<string, EvalValue>,
  workbook?: WorkbookData,
  evalCache?: Map<string, Record<string, EvalValue>>,
): ResolvedCellLink | null {
  if (cell?.link) {
    const safe = sanitizeCellLinkUrl(cell.link);
    if (safe) return { url: safe, source: 'explicit' };
  }

  const raw = cell?.raw ?? '';
  if (raw.startsWith('=')) {
    const formulaUrl = extractHyperlinkFormulaUrl(raw, sheet, evaluated, workbook, evalCache);
    if (formulaUrl) return { url: formulaUrl, source: 'formula' };
    return null;
  }

  const autoFromDisplay = detectFullCellUrl(displayText);
  if (autoFromDisplay) return { url: autoFromDisplay, source: 'auto' };

  if (raw && raw !== displayText) {
    const autoFromRaw = detectFullCellUrl(raw);
    if (autoFromRaw) return { url: autoFromRaw, source: 'auto' };
  }

  return null;
}
