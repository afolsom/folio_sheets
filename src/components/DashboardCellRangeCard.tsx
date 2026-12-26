import React, { useMemo } from 'react';
import { isTemporalFormat } from '../spreadsheet/dateFunctions';
import {
  cellKey,
  colIndexToLetter,
  formatDisplayValue,
  isErrorValue,
} from '../spreadsheet/formulaEngine';
import {
  getTableColumnFormat,
  getTableTheme,
  isTableColumnCalculated,
} from '../spreadsheet/tableUtils';
import type {
  DashboardCellRange,
  EvalValue,
  NormalizedRange,
  SheetData,
  SheetTable,
} from '../spreadsheet/types';
import { TableFormatIcon, getTableFormatMeta } from './TableColumnFormatPopover';

interface DashboardCellRangeCardProps {
  sheet: SheetData;
  cellRange: DashboardCellRange;
  evalValues: Record<string, EvalValue>;
  hiddenRows?: Set<number>;
  compact?: boolean;
}

const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 26;
const MAX_RENDER_ROWS = 200;
const MAX_RENDER_COLS = 40;

interface ClippedMerge {
  anchorRow: number;
  anchorCol: number;
  rowSpan: number;
  colSpan: number;
}

function clampRange(range: NormalizedRange, sheet: SheetData): NormalizedRange {
  const maxSheetRow = Math.max(0, sheet.rowCount - 1);
  const maxSheetCol = Math.max(0, sheet.colCount - 1);
  const minRow = Math.max(0, Math.min(maxSheetRow, Math.min(range.minRow, range.maxRow)));
  const maxRow = Math.max(minRow, Math.min(maxSheetRow, Math.max(range.minRow, range.maxRow)));
  const minCol = Math.max(0, Math.min(maxSheetCol, Math.min(range.minCol, range.maxCol)));
  const maxCol = Math.max(minCol, Math.min(maxSheetCol, Math.max(range.minCol, range.maxCol)));
  return { minRow, maxRow, minCol, maxCol };
}

function buildClippedMerges(
  merges: NormalizedRange[] | undefined,
  viewRange: NormalizedRange,
): {
  anchors: Map<string, ClippedMerge>;
  covered: Set<string>;
} {
  const anchors = new Map<string, ClippedMerge>();
  const covered = new Set<string>();
  if (!merges || merges.length === 0) return { anchors, covered };

  for (const m of merges) {
    if (
      m.maxRow < viewRange.minRow ||
      m.minRow > viewRange.maxRow ||
      m.maxCol < viewRange.minCol ||
      m.minCol > viewRange.maxCol
    ) {
      continue;
    }
    const r0 = Math.max(m.minRow, viewRange.minRow);
    const r1 = Math.min(m.maxRow, viewRange.maxRow);
    const c0 = Math.max(m.minCol, viewRange.minCol);
    const c1 = Math.min(m.maxCol, viewRange.maxCol);
    const rowSpan = r1 - r0 + 1;
    const colSpan = c1 - c0 + 1;
    if (rowSpan <= 1 && colSpan <= 1) continue;
    anchors.set(cellKey(r0, c0), {
      anchorRow: r0,
      anchorCol: c0,
      rowSpan,
      colSpan,
    });
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        if (r === r0 && c === c0) continue;
        covered.add(cellKey(r, c));
      }
    }
  }

  return { anchors, covered };
}

export const DashboardCellRangeCard = React.memo<DashboardCellRangeCardProps>(
  ({ sheet, cellRange, evalValues, hiddenRows }) => {
    const showGridHeaders = Boolean(cellRange.showGridHeaders);
    const showGridlines = cellRange.showGridlines !== false;
    const fitWidth = cellRange.fitWidth !== false;

    const {
      viewRange,
      truncatedRows,
      truncatedCols,
      rows,
      hiddenInViewCount,
      cols,
      colWidths,
      totalWidth,
      clippedMerges,
      tablesByRow,
    } = useMemo(() => {
      const clamped = clampRange(cellRange.range, sheet);
      const totalRows = clamped.maxRow - clamped.minRow + 1;
      const totalCols = clamped.maxCol - clamped.minCol + 1;
      const maxRow = Math.min(clamped.maxRow, clamped.minRow + MAX_RENDER_ROWS - 1);
      const maxCol = Math.min(clamped.maxCol, clamped.minCol + MAX_RENDER_COLS - 1);
      const vr: NormalizedRange = {
        minRow: clamped.minRow,
        maxRow,
        minCol: clamped.minCol,
        maxCol,
      };

      const rowList: number[] = [];
      let hiddenCount = 0;
      for (let r = vr.minRow; r <= vr.maxRow; r++) {
        if (hiddenRows && hiddenRows.has(r)) {
          hiddenCount += 1;
          continue;
        }
        rowList.push(r);
      }
      const colList: number[] = [];
      for (let c = vr.minCol; c <= vr.maxCol; c++) colList.push(c);

      const widths = colList.map((c) => Math.max(36, sheet.colWidths[c] ?? DEFAULT_COL_WIDTH));
      const sumW = widths.reduce((acc, w) => acc + w, 0) || 1;

      const rowTableMap = new Map<number, SheetTable[]>();
      if (sheet.tables && sheet.tables.length > 0) {
        for (const t of sheet.tables) {
          if (t.range.maxRow < vr.minRow || t.range.minRow > vr.maxRow) continue;
          if (t.range.maxCol < vr.minCol || t.range.minCol > vr.maxCol) continue;
          const r0 = Math.max(vr.minRow, t.range.minRow);
          const r1 = Math.min(vr.maxRow, t.range.maxRow);
          for (let r = r0; r <= r1; r++) {
            const existing = rowTableMap.get(r);
            if (existing) existing.push(t);
            else rowTableMap.set(r, [t]);
          }
        }
      }

      return {
        viewRange: vr,
        truncatedRows: totalRows > MAX_RENDER_ROWS,
        truncatedCols: totalCols > MAX_RENDER_COLS,
        rows: rowList,
        hiddenInViewCount: hiddenCount,
        cols: colList,
        colWidths: widths,
        totalWidth: sumW,
        clippedMerges: buildClippedMerges(sheet.merges, vr),
        tablesByRow: rowTableMap,
      };
    }, [sheet, cellRange.range, hiddenRows]);

    const gridlineColor = showGridlines ? 'var(--fs-chart-grid, #E2E8F0)' : 'transparent';

    return (
      <div className="flex h-full w-full min-h-0 flex-col overflow-hidden bg-white">
        <div className="flex-1 min-h-0 overflow-auto grid-scroll">
          <table
            className={`border-collapse ${fitWidth ? 'w-full table-fixed' : 'table-fixed'}`}
            style={fitWidth ? undefined : { width: totalWidth + (showGridHeaders ? 36 : 0) }}
          >
            <colgroup>
              {showGridHeaders && <col style={{ width: 36 }} />}
              {cols.map((c, idx) => (
                <col
                  key={c}
                  style={
                    fitWidth
                      ? { width: `${(colWidths[idx] / totalWidth) * 100}%` }
                      : { width: colWidths[idx] }
                  }
                />
              ))}
            </colgroup>

            {showGridHeaders && (
              <thead>
                <tr>
                  <th
                    className="sticky top-0 left-0 z-20 border-b border-r border-slate-200 bg-slate-100 text-[10px] font-medium text-slate-500 h-6"
                    aria-label="Corner"
                  />
                  {cols.map((c) => (
                    <th
                      key={`ch-${c}`}
                      className="sticky top-0 z-10 border-b border-r border-slate-200 bg-slate-100 px-1.5 text-center text-[10px] font-semibold text-slate-600 h-6 select-none"
                    >
                      {colIndexToLetter(c)}
                    </th>
                  ))}
                </tr>
              </thead>
            )}

            <tbody>
              {rows.map((r) => {
                const rowHeight = Math.max(22, sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT);
                const rowTables = tablesByRow.get(r);

                return (
                  <tr key={`r-${r}`} style={{ height: rowHeight }}>
                    {showGridHeaders && (
                      <th className="sticky left-0 z-10 border-b border-r border-slate-200 bg-slate-100 px-1 text-center text-[10px] font-medium text-slate-500 tabular-nums select-none">
                        {r + 1}
                      </th>
                    )}

                    {cols.map((c) => {
                      const k = cellKey(r, c);
                      if (clippedMerges.covered.has(k)) return null;

                      const merge = clippedMerges.anchors.get(k);
                      const mergeEndRow = merge ? merge.anchorRow + merge.rowSpan - 1 : r;
                      const mergeEndCol = merge ? merge.anchorCol + merge.colSpan - 1 : c;

                      const cell = sheet.cells[k];
                      const style = cell?.style;
                      const hasEval = k in evalValues;
                      const val: EvalValue = hasEval
                        ? evalValues[k]
                        : cell && cell.raw !== ''
                          ? cell.raw
                          : null;
                      const isErr = isErrorValue(val);
                      const display = formatDisplayValue(val, style);
                      const temporalFmt = isTemporalFormat(style?.numFormat);

                      const align =
                        style?.align ??
                        (typeof val === 'number' || typeof val === 'boolean' || temporalFmt
                          ? 'right'
                          : 'left');

                      const textDecoration = [
                        style?.underline ? 'underline' : '',
                        style?.strikethrough ? 'line-through' : '',
                      ]
                        .filter(Boolean)
                        .join(' ');

                      const cellTable =
                        rowTables && rowTables.length > 0
                          ? rowTables.find((t) => c >= t.range.minCol && c <= t.range.maxCol)
                          : undefined;
                      const tableTheme = cellTable ? getTableTheme(cellTable.style) : undefined;
                      const isTableHeaderCell = Boolean(
                        cellTable && cellTable.hasHeaders && r === cellTable.range.minRow,
                      );
                      const isTableCalcHeaderCell = Boolean(
                        isTableHeaderCell && cellTable && isTableColumnCalculated(cellTable, c),
                      );
                      const tableColFormat =
                        isTableHeaderCell && cellTable
                          ? getTableColumnFormat(cellTable, c)
                          : undefined;
                      const isTableTotalsCell = Boolean(
                        cellTable && cellTable.showTotalsRow && r === cellTable.range.maxRow,
                      );
                      const isTableStripedRow = Boolean(
                        cellTable &&
                          !isTableHeaderCell &&
                          !isTableTotalsCell &&
                          cellTable.bandedRows !== false &&
                          (r -
                            (cellTable.hasHeaders
                              ? cellTable.range.minRow + 1
                              : cellTable.range.minRow)) %
                            2 ===
                            1,
                      );
                      const isTableTopEdge = Boolean(cellTable && r === cellTable.range.minRow);
                      const isTableBottomEdge = Boolean(
                        cellTable && mergeEndRow === cellTable.range.maxRow,
                      );
                      const isTableLeftEdge = Boolean(cellTable && c === cellTable.range.minCol);
                      const isTableRightEdge = Boolean(
                        cellTable && mergeEndCol === cellTable.range.maxCol,
                      );

                      const tableDefaultBg =
                        cellTable && tableTheme
                          ? isTableHeaderCell
                            ? isTableCalcHeaderCell
                              ? tableTheme.headerBorder
                              : tableTheme.headerBg
                            : isTableTotalsCell
                              ? `var(--fs-tbl-${tableTheme.id}-totals, ${tableTheme.totalsBg})`
                              : isTableStripedRow
                                ? `var(--fs-tbl-${tableTheme.id}-stripe, ${tableTheme.stripeBg})`
                                : 'var(--fs-cell-bg, #FFFFFF)'
                          : undefined;

                      const tableDefaultText =
                        cellTable && tableTheme && isTableHeaderCell
                          ? tableTheme.headerText
                          : undefined;

                      const resolvedBg =
                        style?.bg || tableDefaultBg || 'var(--fs-cell-bg, #FFFFFF)';

                      const borderTopColor =
                        style?.borders?.top ||
                        (isTableTopEdge && tableTheme
                          ? tableTheme.outerBorder
                          : isTableTotalsCell && tableTheme
                            ? tableTheme.totalsBorder
                            : r === viewRange.minRow && !showGridHeaders && !showGridlines
                              ? 'transparent'
                              : gridlineColor);

                      const borderRightColor =
                        style?.borders?.right ||
                        (isTableRightEdge && tableTheme ? tableTheme.outerBorder : gridlineColor);

                      const borderBottomColor =
                        style?.borders?.bottom ||
                        (isTableBottomEdge && tableTheme
                          ? tableTheme.outerBorder
                          : isTableHeaderCell && tableTheme
                            ? tableTheme.headerBorder
                            : gridlineColor);

                      const borderLeftColor =
                        style?.borders?.left ||
                        (isTableLeftEdge && tableTheme ? tableTheme.outerBorder : gridlineColor);

                      const tdStyle: React.CSSProperties = {
                        backgroundColor: resolvedBg,
                        backgroundImage:
                          isTableCalcHeaderCell && !style?.bg
                            ? 'repeating-linear-gradient(-45deg, transparent, transparent 5px, rgba(255,255,255,0.09) 5px, rgba(255,255,255,0.09) 7px)'
                            : undefined,
                        color: isErr
                          ? isTableHeaderCell
                            ? '#FECACA'
                            : style?.bg
                              ? '#DC2626'
                              : 'var(--fs-cell-err-text, #DC2626)'
                          : style?.color ||
                            tableDefaultText ||
                            (style?.bg ? '#0F172A' : 'var(--fs-cell-text, #0F172A)'),
                        textAlign: align,
                        fontWeight:
                          style?.bold !== undefined
                            ? style.bold
                              ? 600
                              : 400
                            : isTableHeaderCell || isTableTotalsCell
                              ? 600
                              : 400,
                        fontStyle: style?.italic ? 'italic' : 'normal',
                        textDecoration: textDecoration || undefined,
                        borderTop: `1px solid ${borderTopColor}`,
                        borderRight: `1px solid ${borderRightColor}`,
                        borderBottom: `1px solid ${borderBottomColor}`,
                        borderLeft: `1px solid ${borderLeftColor}`,
                        whiteSpace: style?.wrap ? 'pre-wrap' : 'nowrap',
                        overflow: 'hidden',
                        textOverflow: style?.wrap ? 'clip' : 'ellipsis',
                        verticalAlign: merge ? 'middle' : style?.wrap ? 'top' : 'middle',
                      };

                      return (
                        <td
                          key={k}
                          rowSpan={merge?.rowSpan}
                          colSpan={merge?.colSpan}
                          style={tdStyle}
                          className={`px-2 py-1 text-[11px] leading-snug ${
                            typeof val === 'number' || temporalFmt ? 'tabular-nums' : ''
                          }`}
                          title={display || undefined}
                        >
                          {isTableHeaderCell && (tableColFormat || isTableCalcHeaderCell) ? (
                            <span
                              className={`inline-flex w-full min-w-0 items-center gap-1 overflow-hidden ${
                                align === 'right'
                                  ? 'justify-end'
                                  : align === 'center'
                                    ? 'justify-center'
                                    : 'justify-start'
                              }`}
                            >
                              {tableColFormat && (
                                <span
                                  className={`inline-flex shrink-0 items-center justify-center rounded-[3px] ${
                                    style?.bg
                                      ? 'h-[14px] min-w-[14px] px-[2px] border border-current/30 opacity-85'
                                      : 'h-[14px] min-w-[14px] px-[2px] bg-white/20 text-white ring-1 ring-inset ring-white/30'
                                  }`}
                                  title={`Format: ${getTableFormatMeta(tableColFormat).label}`}
                                  aria-hidden="true"
                                >
                                  <TableFormatIcon
                                    format={tableColFormat}
                                    className="h-[9px] w-[9px]"
                                  />
                                </span>
                              )}
                              {isTableCalcHeaderCell && (
                                <span
                                  className={`inline-flex shrink-0 items-center justify-center rounded-[3px] px-[3px] py-[1px] font-mono text-[8.5px] font-bold italic leading-none tracking-tight ${
                                    style?.bg
                                      ? 'border border-current/30 opacity-85'
                                      : 'bg-white/18 text-white ring-1 ring-inset ring-white/30'
                                  }`}
                                  aria-hidden="true"
                                >
                                  fx
                                </span>
                              )}
                              <span className="min-w-0 truncate">{display}</span>
                            </span>
                          ) : (
                            display
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {(truncatedRows || truncatedCols || hiddenInViewCount > 0) && (
          <div className="shrink-0 border-t border-slate-200 bg-slate-50 px-2.5 py-1 text-[10px] text-slate-500">
            {hiddenInViewCount > 0
              ? `Filtered · ${hiddenInViewCount} ${hiddenInViewCount === 1 ? 'row' : 'rows'} hidden by dashboard filter.`
              : `Showing first ${rows.length} rows × ${cols.length} columns for fast display.`}
          </div>
        )}
      </div>
    );
  },
);
