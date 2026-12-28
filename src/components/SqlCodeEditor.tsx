import {
  ChevronDown,
  ChevronUp,
  Replace,
  Search,
  X,
} from 'lucide-react';
import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react';
import {
  type SqlAutocompleteResult,
  type SqlSuggestion,
  getSqlAutocomplete,
} from '../spreadsheet/sqlAutocomplete';
import {
  type SqlTokenType,
  formatSql,
  toggleSqlLineComments,
  tokenizeSql,
} from '../spreadsheet/sqlHighlight';
import type { SqliteTableInfo } from '../spreadsheet/sqliteClient';
import {
  type CaretCoords,
  SqlAutocompletePopup,
  getTextareaCaretCoords,
} from './SqlAutocompletePopup';

export interface SqlCodeEditorHandle {
  focus: () => void;
  insertAtCursor: (text: string) => void;
  getSelectionText: () => string;
  getCursorPosition: () => number;
  openFind: () => void;
}

export interface SqlCodeEditorProps {
  value: string;
  onChange: (next: string) => void;
  tables?: SqliteTableInfo[];
  dark?: boolean;
  fontSize?: number;
  wordWrap?: boolean;
  readOnly?: boolean;
  placeholder?: string;
  errorLine?: number | null;
  onRun?: (selectedText: string) => void;
  onRunAll?: () => void;
  onSave?: () => void;
  onCursorChange?: (info: { line: number; col: number; selectedChars: number }) => void;
}

const DARK_TOKEN_CLASSES: Record<SqlTokenType, string> = {
  keyword: 'text-sky-300 font-semibold',
  function: 'text-amber-300',
  string: 'text-emerald-300',
  identifier: 'text-teal-200',
  number: 'text-violet-300',
  comment: 'text-slate-500 italic',
  param: 'text-rose-300',
  operator: 'text-cyan-300',
  punctuation: 'text-slate-400',
  text: 'text-slate-100',
};

const LIGHT_TOKEN_CLASSES: Record<SqlTokenType, string> = {
  keyword: 'text-blue-700 font-semibold',
  function: 'text-amber-700',
  string: 'text-emerald-700',
  identifier: 'text-teal-800',
  number: 'text-violet-700',
  comment: 'text-slate-400 italic',
  param: 'text-rose-700',
  operator: 'text-cyan-700',
  punctuation: 'text-slate-500',
  text: 'text-slate-900',
};

const HIGHLIGHT_CHAR_LIMIT = 40_000;

function countLines(text: string): number {
  let count = 1;
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) === 10) count++;
  }
  return count;
}

function computeLineCol(text: string, pos: number): { line: number; col: number } {
  const clamped = Math.max(0, Math.min(text.length, pos));
  let line = 1;
  let lastNl = -1;
  for (let i = 0; i < clamped; i++) {
    if (text.charCodeAt(i) === 10) {
      line++;
      lastNl = i;
    }
  }
  return { line, col: clamped - lastNl };
}

export const SqlCodeEditor = forwardRef<SqlCodeEditorHandle, SqlCodeEditorProps>(
  (
    {
      value,
      onChange,
      tables = [],
      dark = true,
      fontSize = 13,
      wordWrap = false,
      readOnly = false,
      placeholder = '-- Write SQLite SQL here (Ctrl+Enter to run, Ctrl+Space for autocomplete)…',
      errorLine = null,
      onRun,
      onRunAll,
      onSave,
      onCursorChange,
    },
    ref,
  ) => {
    const textareaRef = useRef<HTMLTextAreaElement>(null);
    const preRef = useRef<HTMLPreElement>(null);
    const gutterRef = useRef<HTMLDivElement>(null);
    const acBlurTimerRef = useRef<number | null>(null);

    const [activeLine, setActiveLine] = useState(1);
    const [sqlAc, setSqlAc] = useState<{
      result: SqlAutocompleteResult;
      activeIndex: number;
      coords: CaretCoords;
      containerWidth: number;
    } | null>(null);

    // Find & Replace bar state
    const [findOpen, setFindOpen] = useState(false);
    const [findQuery, setFindQuery] = useState('');
    const [replaceQuery, setReplaceQuery] = useState('');
    const [caseSensitive, setCaseSensitive] = useState(false);
    const [showReplace, setShowReplace] = useState(false);
    const [currentMatchIdx, setCurrentMatchIdx] = useState(0);
    const findInputRef = useRef<HTMLInputElement>(null);

    const shouldHighlight = value.length <= HIGHLIGHT_CHAR_LIMIT;
    const tokens = useMemo(
      () => (shouldHighlight ? tokenizeSql(value) : []),
      [value, shouldHighlight],
    );
    const lineCount = useMemo(() => countLines(value), [value]);
    const tokenClasses = dark ? DARK_TOKEN_CLASSES : LIGHT_TOKEN_CLASSES;
    const lineHeightPx = Math.round(fontSize * 1.6);

    const highlightedNodes = useMemo(() => {
      if (value.length === 0) {
        return (
          <span className={dark ? 'text-slate-600 italic' : 'text-slate-400 italic'}>
            {placeholder}
          </span>
        );
      }
      if (!shouldHighlight) {
        return <span className={dark ? 'text-slate-100' : 'text-slate-900'}>{value}</span>;
      }
      return tokens.map((tok, i) => (
        <span key={i} className={tokenClasses[tok.type]}>
          {tok.value}
        </span>
      ));
    }, [value, shouldHighlight, tokens, tokenClasses, dark, placeholder]);

    const syncScroll = useCallback(() => {
      const ta = textareaRef.current;
      if (!ta) return;
      if (preRef.current) {
        preRef.current.scrollTop = ta.scrollTop;
        preRef.current.scrollLeft = ta.scrollLeft;
      }
      if (gutterRef.current) {
        gutterRef.current.scrollTop = ta.scrollTop;
      }
    }, []);

    useEffect(() => {
      syncScroll();
    }, [wordWrap, fontSize, syncScroll]);

    const reportCursor = useCallback(
      (ta: HTMLTextAreaElement | null) => {
        if (!ta) return;
        const { line, col } = computeLineCol(ta.value, ta.selectionStart);
        setActiveLine(line);
        onCursorChange?.({
          line,
          col,
          selectedChars: Math.max(0, ta.selectionEnd - ta.selectionStart),
        });
      },
      [onCursorChange],
    );

    const refreshAutocomplete = useCallback(
      (text: string, cursor: number, _manual = false) => {
        if (readOnly || tables.length === 0) {
          setSqlAc(null);
          return;
        }
        const ta = textareaRef.current;
        if (!ta) return;
        const ac = getSqlAutocomplete(text, cursor, tables);
        if (!ac || ac.items.length === 0) {
          setSqlAc(null);
          return;
        }
        const coords = getTextareaCaretCoords(ta, cursor);
        setSqlAc((prev) => ({
          result: ac,
          activeIndex:
            prev && prev.result.contextLabel === ac.contextLabel
              ? Math.min(prev.activeIndex, ac.items.length - 1)
              : 0,
          coords,
          containerWidth: ta.clientWidth,
        }));
      },
      [readOnly, tables],
    );

    const applyAutocomplete = useCallback(
      (item: SqlSuggestion) => {
        const ta = textareaRef.current;
        if (!ta) return;
        const before = value.slice(0, item.replaceStart);
        const after = value.slice(item.replaceEnd);
        const nextVal = before + item.insertText + after;
        const nextCaret = before.length + item.insertText.length;
        onChange(nextVal);
        window.requestAnimationFrame(() => {
          const el = textareaRef.current;
          if (!el) return;
          el.focus();
          el.setSelectionRange(nextCaret, nextCaret);
          reportCursor(el);
          syncScroll();
          if (item.keepOpen) {
            refreshAutocomplete(nextVal, nextCaret, true);
          } else {
            setSqlAc(null);
          }
        });
      },
      [value, onChange, reportCursor, syncScroll, refreshAutocomplete],
    );

    const setCaretAndValue = useCallback(
      (nextVal: string, nextStart: number, nextEnd = nextStart) => {
        onChange(nextVal);
        window.requestAnimationFrame(() => {
          const el = textareaRef.current;
          if (!el) return;
          el.focus();
          el.setSelectionRange(nextStart, nextEnd);
          reportCursor(el);
          syncScroll();
        });
      },
      [onChange, reportCursor, syncScroll],
    );

    useImperativeHandle(
      ref,
      () => ({
        focus: () => textareaRef.current?.focus(),
        insertAtCursor: (text: string) => {
          const ta = textareaRef.current;
          if (!ta) {
            onChange(value ? `${value}${text}` : text);
            return;
          }
          const start = ta.selectionStart ?? value.length;
          const end = ta.selectionEnd ?? start;
          const nextVal = value.slice(0, start) + text + value.slice(end);
          setCaretAndValue(nextVal, start + text.length);
        },
        getSelectionText: () => {
          const ta = textareaRef.current;
          if (!ta) return '';
          if (ta.selectionEnd > ta.selectionStart) {
            return ta.value.slice(ta.selectionStart, ta.selectionEnd);
          }
          return '';
        },
        getCursorPosition: () => textareaRef.current?.selectionStart ?? value.length,
        openFind: () => {
          setFindOpen(true);
          window.requestAnimationFrame(() => {
            findInputRef.current?.focus();
            findInputRef.current?.select();
          });
        },
      }),
      [value, onChange, setCaretAndValue],
    );

    useEffect(() => {
      return () => {
        if (acBlurTimerRef.current !== null) {
          window.clearTimeout(acBlurTimerRef.current);
        }
      };
    }, []);

    // Find matches
    const matches = useMemo(() => {
      if (!findOpen || !findQuery) return [] as Array<{ start: number; end: number }>;
      const hay = caseSensitive ? value : value.toLowerCase();
      const needle = caseSensitive ? findQuery : findQuery.toLowerCase();
      const out: Array<{ start: number; end: number }> = [];
      let idx = 0;
      while (idx <= hay.length - needle.length && out.length < 500) {
        const hit = hay.indexOf(needle, idx);
        if (hit === -1) break;
        out.push({ start: hit, end: hit + needle.length });
        idx = hit + Math.max(1, needle.length);
      }
      return out;
    }, [findOpen, findQuery, caseSensitive, value]);

    const jumpToMatch = useCallback(
      (idx: number) => {
        if (matches.length === 0) return;
        const safeIdx = ((idx % matches.length) + matches.length) % matches.length;
        setCurrentMatchIdx(safeIdx);
        const m = matches[safeIdx];
        const ta = textareaRef.current;
        if (!ta) return;
        ta.setSelectionRange(m.start, m.end);
        reportCursor(ta);
        // Scroll approximately to match line
        const { line } = computeLineCol(value, m.start);
        const targetTop = Math.max(0, (line - 4) * lineHeightPx);
        ta.scrollTop = targetTop;
        syncScroll();
      },
      [matches, value, lineHeightPx, reportCursor, syncScroll],
    );

    const handleReplaceCurrent = () => {
      if (readOnly || matches.length === 0) return;
      const safeIdx = ((currentMatchIdx % matches.length) + matches.length) % matches.length;
      const m = matches[safeIdx];
      const next = value.slice(0, m.start) + replaceQuery + value.slice(m.end);
      setCaretAndValue(next, m.start, m.start + replaceQuery.length);
    };

    const handleReplaceAll = () => {
      if (readOnly || matches.length === 0) return;
      let out = '';
      let cursor = 0;
      for (const m of matches) {
        out += value.slice(cursor, m.start) + replaceQuery;
        cursor = m.end;
      }
      out += value.slice(cursor);
      setCaretAndValue(out, 0, 0);
    };

    const handleKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
      const ta = e.currentTarget;
      const mod = e.ctrlKey || e.metaKey;

      // Autocomplete navigation takes priority when popup is visible
      if (sqlAc && sqlAc.result.items.length > 0) {
        if (e.key === 'ArrowDown') {
          e.preventDefault();
          setSqlAc((prev) =>
            prev
              ? { ...prev, activeIndex: (prev.activeIndex + 1) % prev.result.items.length }
              : null,
          );
          return;
        }
        if (e.key === 'ArrowUp') {
          e.preventDefault();
          setSqlAc((prev) =>
            prev
              ? {
                  ...prev,
                  activeIndex:
                    (prev.activeIndex - 1 + prev.result.items.length) %
                    prev.result.items.length,
                }
              : null,
          );
          return;
        }
        if (e.key === 'Enter' || e.key === 'Tab') {
          e.preventDefault();
          const chosen = sqlAc.result.items[sqlAc.activeIndex] ?? sqlAc.result.items[0];
          if (chosen) applyAutocomplete(chosen);
          return;
        }
        if (e.key === 'Escape') {
          e.preventDefault();
          setSqlAc(null);
          return;
        }
      }

      if (mod && e.key === ' ') {
        e.preventDefault();
        refreshAutocomplete(ta.value, ta.selectionStart, true);
        return;
      }

      if (mod && e.key.toLowerCase() === 's') {
        e.preventDefault();
        onSave?.();
        return;
      }

      if (mod && e.shiftKey && e.key === 'Enter') {
        e.preventDefault();
        onRunAll?.();
        return;
      }

      if (mod && e.key === 'Enter') {
        e.preventDefault();
        const sel =
          ta.selectionEnd > ta.selectionStart
            ? ta.value.slice(ta.selectionStart, ta.selectionEnd)
            : '';
        onRun?.(sel);
        return;
      }

      if (mod && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        if (e.shiftKey) {
          if (!readOnly) {
            const formatted = formatSql(value);
            if (formatted && formatted !== value) {
              setCaretAndValue(formatted, 0, 0);
            }
          }
        } else {
          setShowReplace(false);
          setFindOpen(true);
          const sel = ta.value.slice(ta.selectionStart, ta.selectionEnd);
          if (sel && !sel.includes('\n')) setFindQuery(sel);
          window.requestAnimationFrame(() => {
            findInputRef.current?.focus();
            findInputRef.current?.select();
          });
        }
        return;
      }

      if (mod && e.key.toLowerCase() === 'h' && !readOnly) {
        e.preventDefault();
        setShowReplace(true);
        setFindOpen(true);
        window.requestAnimationFrame(() => findInputRef.current?.focus());
        return;
      }

      if (mod && e.key === '/' && !readOnly) {
        e.preventDefault();
        const toggled = toggleSqlLineComments(value, ta.selectionStart, ta.selectionEnd);
        setCaretAndValue(toggled.value, toggled.nextStart, toggled.nextEnd);
        return;
      }

      if (mod && e.key.toLowerCase() === 'd' && !readOnly) {
        e.preventDefault();
        const ls = value.lastIndexOf('\n', Math.max(0, ta.selectionStart - 1)) + 1;
        let le = value.indexOf('\n', ta.selectionEnd);
        if (le === -1) le = value.length;
        const lineText = value.slice(ls, le);
        const nextVal = value.slice(0, le) + '\n' + lineText + value.slice(le);
        setCaretAndValue(
          nextVal,
          ta.selectionStart + lineText.length + 1,
          ta.selectionEnd + lineText.length + 1,
        );
        return;
      }

      // Alt+ArrowUp / Alt+ArrowDown to move current line (preserving selection)
      if (e.altKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown') && !readOnly) {
        e.preventDefault();
        const lines = value.split('\n');
        const selLen = Math.max(0, ta.selectionEnd - ta.selectionStart);
        const { line } = computeLineCol(value, ta.selectionStart);
        const idx = line - 1;
        if (e.key === 'ArrowUp' && idx > 0) {
          [lines[idx - 1], lines[idx]] = [lines[idx], lines[idx - 1]];
          const nextVal = lines.join('\n');
          const offset = lines[idx].length + 1;
          const nextStart = Math.max(0, ta.selectionStart - offset);
          setCaretAndValue(nextVal, nextStart, Math.min(nextVal.length, nextStart + selLen));
        } else if (e.key === 'ArrowDown' && idx < lines.length - 1) {
          [lines[idx + 1], lines[idx]] = [lines[idx], lines[idx + 1]];
          const nextVal = lines.join('\n');
          const offset = lines[idx].length + 1;
          const nextStart = Math.min(nextVal.length, ta.selectionStart + offset);
          setCaretAndValue(nextVal, nextStart, Math.min(nextVal.length, nextStart + selLen));
        }
        return;
      }

      // Tab / Shift+Tab indent & outdent
      if (e.key === 'Tab' && !readOnly) {
        e.preventDefault();
        const start = ta.selectionStart;
        const end = ta.selectionEnd;
        const hasNewline = value.slice(start, end).includes('\n');
        if (!hasNewline && !e.shiftKey) {
          const nextVal = value.slice(0, start) + '  ' + value.slice(end);
          setCaretAndValue(nextVal, start + 2);
          return;
        }
        const ls = value.lastIndexOf('\n', Math.max(0, start - 1)) + 1;
        let le = value.indexOf('\n', end > start && value[end - 1] === '\n' ? end - 1 : end);
        if (le === -1) le = value.length;
        const block = value.slice(ls, le);
        const lines = block.split('\n');
        let deltaStart = 0;
        let deltaTotal = 0;
        const nextLines = lines.map((ln, idx) => {
          if (e.shiftKey) {
            const rem = ln.startsWith('  ') ? 2 : ln.startsWith(' ') || ln.startsWith('\t') ? 1 : 0;
            if (idx === 0) deltaStart = -rem;
            deltaTotal -= rem;
            return ln.slice(rem);
          } else {
            if (idx === 0) deltaStart = 2;
            deltaTotal += 2;
            return `  ${ln}`;
          }
        });
        const nextVal = value.slice(0, ls) + nextLines.join('\n') + value.slice(le);
        setCaretAndValue(nextVal, Math.max(ls, start + deltaStart), Math.max(ls, end + deltaTotal));
        return;
      }

      // Auto-indent on Enter
      if (e.key === 'Enter' && !mod && !readOnly) {
        const start = ta.selectionStart;
        const end = ta.selectionEnd;
        const ls = value.lastIndexOf('\n', Math.max(0, start - 1)) + 1;
        const currentLine = value.slice(ls, start);
        const indentMatch = currentLine.match(/^([ \t]*)/);
        const baseIndent = indentMatch ? indentMatch[1] : '';
        const extra = currentLine.trimEnd().endsWith('(') ? '  ' : '';
        if (baseIndent || extra) {
          e.preventDefault();
          const insert = `\n${baseIndent}${extra}`;
          const nextVal = value.slice(0, start) + insert + value.slice(end);
          setCaretAndValue(nextVal, start + insert.length);
        }
      }
    };

    const gutterWidth = Math.max(40, String(lineCount).length * 9 + 22);

    const sharedCodeStyle: React.CSSProperties = {
      fontSize: `${fontSize}px`,
      lineHeight: `${lineHeightPx}px`,
      tabSize: 2,
      paddingTop: '12px',
      paddingBottom: '24px',
      paddingLeft: '14px',
      paddingRight: '18px',
      fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, "Liberation Mono", "Courier New", monospace',
      whiteSpace: wordWrap ? 'pre-wrap' : 'pre',
      overflowWrap: wordWrap ? 'break-word' : 'normal',
      wordBreak: 'normal',
    };

    return (
      <div
        className={`relative flex flex-1 min-h-0 flex-col overflow-hidden ${
          dark ? 'bg-[#020617] text-slate-100' : 'bg-white text-slate-900'
        }`}
      >
        {/* Find & Replace Overlay Bar */}
        {findOpen && (
          <div
            className={`flex flex-wrap items-center gap-1.5 border-b px-2.5 py-1.5 text-xs shrink-0 ${
              dark
                ? 'border-[#1e293b] bg-[#0f172a] text-slate-200'
                : 'border-slate-200 bg-slate-50 text-slate-700'
            }`}
          >
            <div className="relative flex items-center">
              <Search className="pointer-events-none absolute left-2 h-3 w-3 text-slate-400" />
              <input
                ref={findInputRef}
                type="text"
                value={findQuery}
                onChange={(e) => {
                  setFindQuery(e.target.value);
                  setCurrentMatchIdx(0);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Escape') {
                    e.stopPropagation();
                    setFindOpen(false);
                    textareaRef.current?.focus();
                  } else if (e.key === 'Enter') {
                    e.preventDefault();
                    jumpToMatch(e.shiftKey ? currentMatchIdx - 1 : currentMatchIdx + 1);
                  }
                }}
                placeholder="Find…"
                className={`h-7 w-44 rounded border pl-6 pr-2 text-xs outline-none ${
                  dark
                    ? 'border-[#334155] bg-[#020617] text-slate-100 placeholder:text-slate-500 focus:border-emerald-500'
                    : 'border-slate-300 bg-white text-slate-900 placeholder:text-slate-400 focus:border-[#0D6E52]'
                }`}
              />
            </div>

            <button
              type="button"
              onClick={() => setCaseSensitive((v) => !v)}
              title="Match case"
              className={`h-7 rounded border px-2 font-mono text-[11px] font-semibold cursor-pointer ${
                caseSensitive
                  ? dark
                    ? 'border-[#0D6E52] bg-[#0D6E52]/20 text-emerald-400'
                    : 'border-[#0D6E52] bg-[#ECFDF5] text-[#065F46]'
                  : dark
                    ? 'border-[#334155] bg-[#1e293b] text-slate-400 hover:text-slate-200'
                    : 'border-slate-200 bg-white text-slate-500 hover:text-slate-900'
              }`}
            >
              Aa
            </button>

            <span className="text-[11px] tabular-nums text-slate-400 min-w-[46px] text-center">
              {findQuery
                ? matches.length === 0
                  ? '0/0'
                  : `${(currentMatchIdx % matches.length) + 1}/${matches.length}`
                : ''}
            </span>

            <button
              type="button"
              disabled={matches.length === 0}
              onClick={() => jumpToMatch(currentMatchIdx - 1)}
              className="rounded p-1 hover:bg-slate-500/20 disabled:opacity-30 cursor-pointer"
              title="Previous match"
              aria-label="Previous match"
            >
              <ChevronUp className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              disabled={matches.length === 0}
              onClick={() => jumpToMatch(currentMatchIdx + 1)}
              className="rounded p-1 hover:bg-slate-500/20 disabled:opacity-30 cursor-pointer"
              title="Next match"
              aria-label="Next match"
            >
              <ChevronDown className="h-3.5 w-3.5" />
            </button>

            {!readOnly && (
              <button
                type="button"
                onClick={() => setShowReplace((v) => !v)}
                className={`rounded p-1 cursor-pointer ${
                  showReplace
                    ? dark
                      ? 'bg-emerald-500/20 text-emerald-400'
                      : 'bg-[#ECFDF5] text-[#065F46]'
                    : 'hover:bg-slate-500/20'
                }`}
                title="Toggle replace"
                aria-label="Toggle replace"
              >
                <Replace className="h-3.5 w-3.5" />
              </button>
            )}

            {showReplace && !readOnly && (
              <>
                <input
                  type="text"
                  value={replaceQuery}
                  onChange={(e) => setReplaceQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Escape') {
                      e.stopPropagation();
                      setFindOpen(false);
                    } else if (e.key === 'Enter') {
                      e.preventDefault();
                      handleReplaceCurrent();
                    }
                  }}
                  placeholder="Replace with…"
                  className={`h-7 w-40 rounded border px-2 text-xs outline-none ${
                    dark
                      ? 'border-[#334155] bg-[#020617] text-slate-100 placeholder:text-slate-500 focus:border-emerald-500'
                      : 'border-slate-300 bg-white text-slate-900 placeholder:text-slate-400 focus:border-[#0D6E52]'
                  }`}
                />
                <button
                  type="button"
                  disabled={matches.length === 0}
                  onClick={handleReplaceCurrent}
                  className={`h-7 rounded border px-2 text-[11px] font-medium disabled:opacity-35 cursor-pointer ${
                    dark
                      ? 'border-[#334155] bg-[#1e293b] hover:bg-[#334155]'
                      : 'border-slate-300 bg-white hover:bg-slate-100'
                  }`}
                >
                  Replace
                </button>
                <button
                  type="button"
                  disabled={matches.length === 0}
                  onClick={handleReplaceAll}
                  className={`h-7 rounded border px-2 text-[11px] font-medium disabled:opacity-35 cursor-pointer ${
                    dark
                      ? 'border-[#334155] bg-[#1e293b] hover:bg-[#334155]'
                      : 'border-slate-300 bg-white hover:bg-slate-100'
                  }`}
                >
                  All
                </button>
              </>
            )}

            <button
              type="button"
              onClick={() => {
                setFindOpen(false);
                textareaRef.current?.focus();
              }}
              className={`ml-auto rounded p-1 text-slate-400 hover:bg-slate-500/20 cursor-pointer ${
                dark ? 'hover:text-slate-200' : 'hover:text-slate-700'
              }`}
              title="Close find bar"
              aria-label="Close find bar"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        )}

        {/* Code Area: Gutter + Highlighted Pre + Transparent Textarea */}
        <div className="relative flex flex-1 min-h-0 overflow-hidden">
          {/* Line Number Gutter */}
          <div
            ref={gutterRef}
            aria-hidden="true"
            style={{ width: `${gutterWidth}px` }}
            className={`shrink-0 overflow-hidden border-r select-none text-right font-mono ${
              dark
                ? 'border-[#1e293b] bg-[#0b1220] text-slate-500'
                : 'border-slate-200 bg-slate-50 text-slate-400'
            }`}
          >
            <div style={{ paddingTop: '12px', paddingBottom: '24px' }}>
              {Array.from({ length: lineCount }, (_, i) => {
                const ln = i + 1;
                const isActive = ln === activeLine;
                const isErr = errorLine === ln;
                return (
                  <div
                    key={ln}
                    style={{
                      height: `${lineHeightPx}px`,
                      lineHeight: `${lineHeightPx}px`,
                      fontSize: `${Math.max(11, fontSize - 1)}px`,
                    }}
                    className={`pr-2.5 tabular-nums ${
                      isErr
                        ? 'bg-red-500/25 text-red-400 font-bold'
                        : isActive
                          ? dark
                            ? 'bg-[#1e293b] text-emerald-400 font-semibold'
                            : 'bg-emerald-50 text-[#065F46] font-semibold'
                          : ''
                    }`}
                  >
                    {ln}
                  </div>
                );
              })}
            </div>
          </div>

          {/* Editor Overlay Container */}
          <div className="relative flex-1 min-w-0 min-h-0 overflow-hidden">
            {/* Syntax-Highlighted Backdrop */}
            <pre
              ref={preRef}
              aria-hidden="true"
              style={sharedCodeStyle}
              className="pointer-events-none absolute inset-0 m-0 overflow-hidden select-none"
            >
              {highlightedNodes}
              {'\n'}
            </pre>

            {/* Transparent Interactive Textarea */}
            <textarea
              ref={textareaRef}
              value={value}
              readOnly={readOnly}
              spellCheck={false}
              autoCapitalize="off"
              autoComplete="off"
              autoCorrect="off"
              wrap={wordWrap ? 'soft' : 'off'}
              aria-label="SQL code editor"
              onChange={(e) => {
                const next = e.target.value;
                onChange(next);
                reportCursor(e.target);
                refreshAutocomplete(next, e.target.selectionStart, false);
              }}
              onScroll={syncScroll}
              onClick={(e) => reportCursor(e.currentTarget)}
              onKeyUp={(e) => {
                if (
                  e.key === 'ArrowLeft' ||
                  e.key === 'ArrowRight' ||
                  e.key === 'ArrowUp' ||
                  e.key === 'ArrowDown' ||
                  e.key === 'Home' ||
                  e.key === 'End'
                ) {
                  reportCursor(e.currentTarget);
                }
              }}
              onSelect={(e) => reportCursor(e.currentTarget)}
              onKeyDown={handleKeyDown}
              onBlur={() => {
                acBlurTimerRef.current = window.setTimeout(() => setSqlAc(null), 150);
              }}
              style={{
                ...sharedCodeStyle,
                color: 'transparent',
                caretColor: dark ? '#34d399' : '#0D6E52',
                background: 'transparent',
              }}
              className={`absolute inset-0 h-full w-full resize-none border-0 outline-none overflow-auto grid-scroll ${
                dark ? 'selection:bg-emerald-500/35' : 'selection:bg-[#0D6E52]/20'
              }`}
            />

            {/* Live SQLite Autocomplete Popup */}
            {sqlAc && (
              <SqlAutocompletePopup
                result={sqlAc.result}
                activeIndex={sqlAc.activeIndex}
                coords={sqlAc.coords}
                containerWidth={sqlAc.containerWidth}
                onSelect={applyAutocomplete}
                onHover={(idx) =>
                  setSqlAc((prev) => (prev ? { ...prev, activeIndex: idx } : null))
                }
              />
            )}
          </div>
        </div>
      </div>
    );
  },
);

SqlCodeEditor.displayName = 'SqlCodeEditor';
