import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  cellKey,
  colIndexToLetter,
  formatDisplayValue,
  isErrorValue,
  normalizeRange,
  parseCellRef,
} from '../spreadsheet/formulaEngine';
import type {
  CellAddress,
  EvalValue,
  NormalizedRange,
  SelectionRange,
  SheetData,
  SpillRangeInfo,
} from '../spreadsheet/types';

const FORMULA_REF_COLORS = [
  '#2563EB',
  '#D97706',
  '#7C3AED',
  '#E11D48',
  '#0284C7',
  '#059669',
];

interface RefHighlight extends NormalizedRange {
  color: string;
}

function parseFormulaRefHighlights(
  formula: string,
  spillRanges: Record<string, SpillRangeInfo>,
): RefHighlight[] {
  if (!formula.startsWith('=')) return [];
  const highlights: RefHighlight[] = [];
  const seen = new Map<string, string>();
  // Match string literals (to skip) OR single/range/spill(#) cell references (not followed by '(')
  const re =
    /("[^"]*")|(\$?[A-Za-z]{1,3}\$?\d{1,6})(?::(\$?[A-Za-z]{1,3}\$?\d{1,6})|(#))?(?!\s*\()/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(formula)) !== null) {
    if (match[1]) continue; // skip quoted string literals
    const startRef = parseCellRef(match[2]);
    if (!startRef) continue;
    const isSpillRef = match[4] === '#';
    const anchorKey = cellKey(startRef.row, startRef.col);
    const spill = isSpillRef ? spillRanges[anchorKey] : undefined;
    const endRef = !isSpillRef && match[3] ? parseCellRef(match[3]) : startRef;
    if (!endRef) continue;
    const token = match[0].toUpperCase();
    let color = seen.get(token);
    if (!color) {
      color = FORMULA_REF_COLORS[seen.size % FORMULA_REF_COLORS.length];
      seen.set(token, color);
    }
    if (spill) {
      highlights.push({
        minRow: spill.minRow,
        maxRow: spill.maxRow,
        minCol: spill.minCol,
        maxCol: spill.maxCol,
        color,
      });
    } else {
      highlights.push({
        minRow: Math.min(startRef.row, endRef.row),
        maxRow: Math.max(startRef.row, endRef.row),
        minCol: Math.min(startRef.col, endRef.col),
        maxCol: Math.max(startRef.col, endRef.col),
        color,
      });
    }
  }
  return highlights;
}

interface SpreadsheetGridProps {
  sheet: SheetData;
  evaluated: Record<string, EvalValue>;
  spilledFrom: Record<string, string>;
  spillRanges: Record<string, SpillRangeInfo>;
  spillErrors: Record<string, string>;
  selection: SelectionRange;
  editingCell: CellAddress | null;
  editValue: string;
  pendingCaret: { pos: number; seq: number; target: 'cell' | 'bar' } | null;
  onSelect: (range: SelectionRange) => void;
  onStartEdit: (addr: CellAddress, initialValue?: string) => void;
  onEditChange: (value: string) => void;
  onCellInputFocus: () => void;
  onCellCaretChange: (start: number, end: number) => void;
  onFormulaCellPointerDown: (addr: CellAddress, shiftKey: boolean) => void;
  onFormulaCellPointerDrag: (addr: CellAddress) => void;
  onFormulaCellPointerEnd: () => void;
  onCommitEdit: (move?: 'down' | 'up' | 'right' | 'left' | 'stay') => void;
  onCancelEdit: () => void;
  onEditKeyDown?: (e: React.KeyboardEvent<HTMLInputElement>) => boolean;
  onResizeCol: (col: number, width: number) => void;
  onFillRange: (source: NormalizedRange, target: NormalizedRange) => void;
  onRequestExpandRows: () => void;
  onRequestExpandCols: () => void;
}

export const SpreadsheetGrid: React.FC<SpreadsheetGridProps> = ({
  sheet,
  evaluated,
  spilledFrom,
  spillRanges,
  spillErrors,
  selection,
  editingCell,
  editValue,
  pendingCaret,
  onSelect,
  onStartEdit,
  onEditChange,
  onCellInputFocus,
  onCellCaretChange,
  onFormulaCellPointerDown,
  onFormulaCellPointerDrag,
  onFormulaCellPointerEnd,
  onCommitEdit,
  onCancelEdit,
  onEditKeyDown,
  onResizeCol,
  onFillRange,
  onRequestExpandRows,
  onRequestExpandCols,
}) => {
  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const [draggingSelect, setDraggingSelect] = useState(false);
  const [draggingFormulaRef, setDraggingFormulaRef] = useState(false);
  const [fillTarget, setFillTarget] = useState<NormalizedRange | null>(null);
  const [isDraggingFill, setIsDraggingFill] = useState(false);
  const resizingRef = useRef<{ col: number; startX: number; startW: number } | null>(null);

  const isFormulaMode = editingCell !== null && editValue.startsWith('=');
  const refHighlights = useMemo(
    () => (isFormulaMode ? parseFormulaRefHighlights(editValue, spillRanges) : []),
    [isFormulaMode, editValue, spillRanges],
  );

  // Highlight the full dynamic array spill boundary when the active cell is an anchor or spilled child
  const activeSpillRange = useMemo(() => {
    const activeKey = cellKey(selection.start.row, selection.start.col);
    if (spillRanges[activeKey]) return spillRanges[activeKey];
    const owner = spilledFrom[activeKey];
    if (owner && spillRanges[owner]) return spillRanges[owner];
    return null;
  }, [selection.start.row, selection.start.col, spillRanges, spilledFrom]);

  const norm = useMemo(() => normalizeRange(selection), [selection]);
  const cols = useMemo(() => Array.from({ length: sheet.colCount }, (_, i) => i), [sheet.colCount]);
  const rows = useMemo(() => Array.from({ length: sheet.rowCount }, (_, i) => i), [sheet.rowCount]);

  useEffect(() => {
    if (editingCell && inputRef.current) {
      inputRef.current.focus();
      const len = inputRef.current.value.length;
      inputRef.current.setSelectionRange(len, len);
      onCellCaretChange(len, len);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editingCell]);

  // Restore focus and caret inside inline cell editor after clicking a formula reference
  useEffect(() => {
    if (pendingCaret && pendingCaret.target === 'cell' && inputRef.current) {
      inputRef.current.focus();
      inputRef.current.setSelectionRange(pendingCaret.pos, pendingCaret.pos);
    }
  }, [pendingCaret]);

  // Keep active cell scrolled into view when navigating via keyboard
  useEffect(() => {
    if (!containerRef.current) return;
    const key = cellKey(selection.start.row, selection.start.col);
    const el = containerRef.current.querySelector(`[data-cell="${key}"]`) as HTMLElement | null;
    if (el) {
      el.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }, [selection.start.row, selection.start.col]);

  useEffect(() => {
    const handlePointerUp = () => {
      if (isDraggingFill && fillTarget) {
        onFillRange(norm, fillTarget);
      }
      if (draggingFormulaRef) {
        setDraggingFormulaRef(false);
        onFormulaCellPointerEnd();
      }
      setDraggingSelect(false);
      setIsDraggingFill(false);
      setFillTarget(null);
      resizingRef.current = null;
    };

    const handlePointerMove = (e: MouseEvent) => {
      if (resizingRef.current) {
        const delta = e.clientX - resizingRef.current.startX;
        const nextW = Math.max(56, Math.min(480, Math.round(resizingRef.current.startW + delta)));
        onResizeCol(resizingRef.current.col, nextW);
      }
    };

    window.addEventListener('mouseup', handlePointerUp);
    window.addEventListener('mousemove', handlePointerMove);
    return () => {
      window.removeEventListener('mouseup', handlePointerUp);
      window.removeEventListener('mousemove', handlePointerMove);
    };
  }, [isDraggingFill, fillTarget, norm, draggingFormulaRef, onFillRange, onResizeCol, onFormulaCellPointerEnd]);

  const getColWidth = (col: number) => sheet.colWidths[col] ?? DEFAULT_COL_WIDTH;
  const getRowHeight = (row: number) => sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT;

  const isCellSelected = (r: number, c: number) =>
    r >= norm.minRow && r <= norm.maxRow && c >= norm.minCol && c <= norm.maxCol;

  const isCellInFill = (r: number, c: number) => {
    if (!fillTarget) return false;
    return (
      r >= fillTarget.minRow &&
      r <= fillTarget.maxRow &&
      c >= fillTarget.minCol &&
      c <= fillTarget.maxCol &&
      !isCellSelected(r, c)
    );
  };

  const handleCellMouseDown = (e: React.MouseEvent, r: number, c: number) => {
    if (e.button !== 0) return;
    const isEditingThis = editingCell && editingCell.row === r && editingCell.col === c;
    if (isEditingThis) return;

    // When editing a formula, clicking another cell inserts/updates its reference
    // without blurring the formula input or leaving edit mode.
    if (isFormulaMode) {
      e.preventDefault();
      onFormulaCellPointerDown({ row: r, col: c }, e.shiftKey);
      if (!e.shiftKey) {
        setDraggingFormulaRef(true);
      }
      return;
    }

    if (editingCell) {
      onCommitEdit('stay');
    }

    if (e.shiftKey) {
      e.preventDefault();
      onSelect({ start: selection.start, end: { row: r, col: c } });
    } else {
      onSelect({ start: { row: r, col: c }, end: { row: r, col: c } });
      setDraggingSelect(true);
    }
  };

  const handleCellMouseEnter = (r: number, c: number) => {
    if (draggingFormulaRef) {
      onFormulaCellPointerDrag({ row: r, col: c });
    } else if (draggingSelect) {
      onSelect({ start: selection.start, end: { row: r, col: c } });
    } else if (isDraggingFill) {
      // Snap fill extension strictly vertical or horizontal from source range
      const dRowDown = r - norm.maxRow;
      const dRowUp = norm.minRow - r;
      const dColRight = c - norm.maxCol;
      const dColLeft = norm.minCol - c;
      const maxVert = Math.max(dRowDown, dRowUp, 0);
      const maxHoriz = Math.max(dColRight, dColLeft, 0);
      if (maxVert >= maxHoriz) {
        setFillTarget({
          minRow: Math.min(norm.minRow, r),
          maxRow: Math.max(norm.maxRow, r),
          minCol: norm.minCol,
          maxCol: norm.maxCol,
        });
      } else {
        setFillTarget({
          minRow: norm.minRow,
          maxRow: norm.maxRow,
          minCol: Math.min(norm.minCol, c),
          maxCol: Math.max(norm.maxCol, c),
        });
      }
    }
  };

  const totalWidth = 48 + cols.reduce((sum, c) => sum + getColWidth(c), 0);
  const frozenRowHeight = sheet.frozenRows > 0 ? getRowHeight(0) : 0;

  return (
    <div
      ref={containerRef}
      className="relative flex-1 overflow-auto bg-white grid-scroll select-none"
    >
      <table
        className="border-separate border-spacing-0 table-fixed"
        style={{ width: `${totalWidth}px` }}
      >
        <colgroup>
          <col style={{ width: 48 }} />
          {cols.map((c) => (
            <col key={c} style={{ width: getColWidth(c) }} />
          ))}
        </colgroup>

        <thead className="sticky top-0 z-20">
          <tr>
            <th
              className="sticky left-0 z-30 h-7 w-12 border-b border-r border-slate-200 bg-slate-100 text-[11px] font-medium text-slate-400"
              onClick={() =>
                onSelect({
                  start: { row: 0, col: 0 },
                  end: { row: sheet.rowCount - 1, col: sheet.colCount - 1 },
                })
              }
              title="Select all cells"
            />
            {cols.map((c) => {
              const colSelected = c >= norm.minCol && c <= norm.maxCol;
              return (
                <th
                  key={c}
                  className={`relative h-7 border-b border-r border-slate-200 text-center text-[11px] font-semibold transition-colors cursor-pointer ${
                    colSelected
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200/70'
                  }`}
                  onClick={() =>
                    onSelect({
                      start: { row: 0, col: c },
                      end: { row: sheet.rowCount - 1, col: c },
                    })
                  }
                >
                  {colIndexToLetter(c)}
                  <span
                    className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-[#0D6E52]/60"
                    onMouseDown={(e) => {
                      e.stopPropagation();
                      e.preventDefault();
                      resizingRef.current = {
                        col: c,
                        startX: e.clientX,
                        startW: getColWidth(c),
                      };
                    }}
                  />
                </th>
              );
            })}
          </tr>
        </thead>

        <tbody>
          {rows.map((r) => {
            const rowSelected = r >= norm.minRow && r <= norm.maxRow;
            const rowH = getRowHeight(r);
            const isFrozenRow = r < sheet.frozenRows;
            const stickyTop = isFrozenRow ? 28 + (r === 0 ? 0 : frozenRowHeight) : undefined;

            return (
              <tr key={r} style={{ height: rowH }}>
                {/* Row Number Header */}
                <th
                  className={`sticky left-0 border-b border-r border-slate-200 text-center font-mono text-[11px] font-medium tabular-nums cursor-pointer ${
                    isFrozenRow ? 'z-20' : 'z-10'
                  } ${
                    rowSelected
                      ? 'bg-[#D1FAE5] text-[#065F46]'
                      : 'bg-slate-100 text-slate-500 hover:bg-slate-200/70'
                  }`}
                  style={isFrozenRow ? { top: stickyTop } : undefined}
                  onClick={() =>
                    onSelect({
                      start: { row: r, col: 0 },
                      end: { row: r, col: sheet.colCount - 1 },
                    })
                  }
                >
                  {r + 1}
                </th>

                {cols.map((c) => {
                  const k = cellKey(r, c);
                  const cell = sheet.cells[k];
                  const style = cell?.style;
                  const val = evaluated[k] ?? null;
                  const isErr = isErrorValue(val);
                  const isActive = selection.start.row === r && selection.start.col === c;
                  const isEditing =
                    editingCell !== null && editingCell.row === r && editingCell.col === c;
                  const selected = isCellSelected(r, c);
                  const inFill = isCellInFill(r, c);
                  const isRangeCorner = r === norm.maxRow && c === norm.maxCol && !editingCell;
                  const isMulti = norm.minRow !== norm.maxRow || norm.minCol !== norm.maxCol;

                  const align =
                    style?.align ??
                    (typeof val === 'number' || typeof val === 'boolean' ? 'right' : 'left');

                  const textDecoration = [
                    style?.underline ? 'underline' : '',
                    style?.strikethrough ? 'line-through' : '',
                  ]
                    .filter(Boolean)
                    .join(' ');

                  const isSpillChild = k in spilledFrom;
                  const isSpillAnchor = k in spillRanges;
                  const spillErrMsg = spillErrors[k];
                  const inActiveSpill =
                    activeSpillRange !== null &&
                    r >= activeSpillRange.minRow &&
                    r <= activeSpillRange.maxRow &&
                    c >= activeSpillRange.minCol &&
                    c <= activeSpillRange.maxCol;

                  const tdStyle: React.CSSProperties = {
                    backgroundColor:
                      isActive && !isMulti
                        ? style?.bg || '#FFFFFF'
                        : selected && !isEditing
                          ? style?.bg
                            ? style.bg
                            : '#ECFDF5'
                          : style?.bg || '#FFFFFF',
                    color: isErr
                      ? '#DC2626'
                      : style?.color || (isSpillChild ? '#334155' : '#0F172A'),
                    textAlign: align,
                    fontWeight: style?.bold ? 600 : 400,
                    fontStyle: style?.italic ? 'italic' : 'normal',
                    textDecoration: textDecoration || undefined,
                    borderTopColor: style?.borders?.top,
                    borderTopWidth: style?.borders?.top ? '1px' : undefined,
                    borderRightColor: style?.borders?.right,
                    borderRightWidth: style?.borders?.right ? '1px' : undefined,
                    borderBottomColor: isFrozenRow
                      ? '#94A3B8'
                      : style?.borders?.bottom,
                    borderBottomWidth:
                      style?.borders?.bottom === '#0F172A'
                        ? '2px'
                        : style?.borders?.bottom || isFrozenRow
                          ? '1px'
                          : undefined,
                    borderLeftColor: style?.borders?.left,
                    borderLeftWidth: style?.borders?.left ? '1px' : undefined,
                    top: isFrozenRow ? stickyTop : undefined,
                  };

                  // Highlight outer edges of selection range cleanly
                  const selTop = selected && r === norm.minRow;
                  const selBottom = selected && r === norm.maxRow;
                  const selLeft = selected && c === norm.minCol;
                  const selRight = selected && c === norm.maxCol;

                  // Highlight cells referenced inside the active formula
                  const matchedRef =
                    !isEditing && refHighlights.length > 0
                      ? refHighlights.find(
                          (h) =>
                            r >= h.minRow &&
                            r <= h.maxRow &&
                            c >= h.minCol &&
                            c <= h.maxCol,
                        )
                      : undefined;

                  const display = formatDisplayValue(val, style);
                  const cellTitle = spillErrMsg
                    ? `#SPILL! — ${spillErrMsg}`
                    : isSpillChild
                      ? `Spilled from ${spilledFrom[k]}`
                      : undefined;

                  return (
                    <td
                      key={c}
                      data-cell={k}
                      title={cellTitle}
                      onMouseDown={(e) => handleCellMouseDown(e, r, c)}
                      onMouseEnter={() => handleCellMouseEnter(r, c)}
                      onDoubleClick={() => {
                        if (!isFormulaMode) onStartEdit({ row: r, col: c });
                      }}
                      style={tdStyle}
                      className={`relative border-b border-r border-slate-200 px-2 py-0 text-[13px] leading-tight align-middle tabular-nums ${
                        isFrozenRow ? 'sticky z-[15]' : ''
                      } ${style?.wrap ? 'whitespace-normal break-words py-1' : 'whitespace-nowrap overflow-hidden text-ellipsis'} ${
                        isErr ? 'font-medium' : ''
                      } ${inFill ? 'bg-emerald-50/70' : ''} ${
                        isFormulaMode && !isEditing ? 'cursor-crosshair' : ''
                      }`}
                    >
                      {isEditing ? (
                        <input
                          ref={inputRef}
                          value={editValue}
                          onFocus={onCellInputFocus}
                          onChange={(e) => {
                            onEditChange(e.target.value);
                            onCellCaretChange(
                              e.target.selectionStart ?? e.target.value.length,
                              e.target.selectionEnd ?? e.target.value.length,
                            );
                          }}
                          onSelect={(e) => {
                            const el = e.currentTarget;
                            onCellCaretChange(
                              el.selectionStart ?? el.value.length,
                              el.selectionEnd ?? el.value.length,
                            );
                          }}
                          onKeyDown={(e) => {
                            if (onEditKeyDown?.(e)) return;
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              onCommitEdit(e.shiftKey ? 'up' : 'down');
                            } else if (e.key === 'Tab') {
                              e.preventDefault();
                              onCommitEdit(e.shiftKey ? 'left' : 'right');
                            } else if (e.key === 'Escape') {
                              e.preventDefault();
                              onCancelEdit();
                            }
                          }}
                          className="absolute inset-0 z-30 h-full w-full bg-white px-2 text-[13px] text-slate-900 font-mono outline-2 outline-[#0D6E52] -outline-offset-2 select-text"
                        />
                      ) : (
                        <span className="block w-full overflow-hidden text-ellipsis min-h-[1em]">
                          {display}
                        </span>
                      )}

                      {/* Dynamic array spill range outline when active cell is inside it */}
                      {inActiveSpill && activeSpillRange && !isEditing && (
                        <>
                          {r === activeSpillRange.minRow && (
                            <span className="pointer-events-none absolute inset-x-0 top-0 h-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {r === activeSpillRange.maxRow && (
                            <span className="pointer-events-none absolute inset-x-0 bottom-0 h-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {c === activeSpillRange.minCol && (
                            <span className="pointer-events-none absolute inset-y-0 left-0 w-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                          {c === activeSpillRange.maxCol && (
                            <span className="pointer-events-none absolute inset-y-0 right-0 w-[1.5px] bg-[#0284C7]/75 z-[9]" />
                          )}
                        </>
                      )}

                      {/* Subtle anchor dot indicator on cells that spill a dynamic array */}
                      {isSpillAnchor && !isEditing && (
                        <span
                          className="pointer-events-none absolute right-[2px] top-[2px] h-1 w-1 rounded-full bg-[#0284C7]/70 z-[11]"
                          aria-hidden="true"
                        />
                      )}

                      {/* Crisp selection box borders */}
                      {selected && !isEditing && (
                        <>
                          {selTop && <span className="pointer-events-none absolute inset-x-0 top-0 h-[2px] bg-[#0D6E52] z-10" />}
                          {selBottom && <span className="pointer-events-none absolute inset-x-0 bottom-0 h-[2px] bg-[#0D6E52] z-10" />}
                          {selLeft && <span className="pointer-events-none absolute inset-y-0 left-0 w-[2px] bg-[#0D6E52] z-10" />}
                          {selRight && <span className="pointer-events-none absolute inset-y-0 right-0 w-[2px] bg-[#0D6E52] z-10" />}
                        </>
                      )}

                      {/* Formula Reference Highlight Overlay */}
                      {matchedRef && (
                        <span
                          className="pointer-events-none absolute inset-0 z-[12]"
                          style={{
                            backgroundColor: `${matchedRef.color}14`,
                            borderTop:
                              r === matchedRef.minRow ? `2px dashed ${matchedRef.color}` : undefined,
                            borderBottom:
                              r === matchedRef.maxRow ? `2px dashed ${matchedRef.color}` : undefined,
                            borderLeft:
                              c === matchedRef.minCol ? `2px dashed ${matchedRef.color}` : undefined,
                            borderRight:
                              c === matchedRef.maxCol ? `2px dashed ${matchedRef.color}` : undefined,
                          }}
                        />
                      )}

                      {/* Range Fill Overlay Outline */}
                      {inFill && (
                        <span className="pointer-events-none absolute inset-0 border border-dashed border-[#0D6E52] z-10" />
                      )}

                      {/* Fill Handle (Drag bottom-right corner to autofill / shift formulas) */}
                      {isRangeCorner && (
                        <span
                          onMouseDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            setIsDraggingFill(true);
                            setFillTarget(norm);
                          }}
                          className="absolute -bottom-[4px] -right-[4px] z-20 h-[9px] w-[9px] cursor-crosshair border border-white bg-[#0D6E52] rounded-[1px]"
                          title="Drag to fill values or formulas"
                        />
                      )}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>

      {/* Subtle expand controls at bottom of sheet */}
      <div className="sticky left-0 flex items-center gap-3 px-4 py-3 text-xs text-slate-500 border-t border-slate-100 bg-slate-50/70">
        <button
          type="button"
          onClick={onRequestExpandRows}
          className="rounded-md border border-slate-200 bg-white px-2.5 py-1 font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
        >
          + 25 rows
        </button>
        <button
          type="button"
          onClick={onRequestExpandCols}
          className="rounded-md border border-slate-200 bg-white px-2.5 py-1 font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
        >
          + 5 columns
        </button>
        <span className="text-slate-400">
          {sheet.rowCount} rows · {sheet.colCount} columns
        </span>
      </div>
    </div>
  );
};
