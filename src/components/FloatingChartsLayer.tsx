import { Copy, GripHorizontal, Pencil, Trash2 } from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  clampChartLayout,
  extractChartDataset,
  resolveChartLayout,
} from '../spreadsheet/chartUtils';
import { formatRangeLabel } from '../spreadsheet/formulaEngine';
import type {
  ChartLayout,
  EvalValue,
  SheetChart,
  SheetData,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartRenderer } from './ChartRenderer';

const EMPTY_EVAL: Record<string, EvalValue> = {};

interface FloatingChartsLayerProps {
  sheet: SheetData;
  evaluated: Record<string, EvalValue>;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  /** When true (e.g. range picking), charts fade slightly and let pointer clicks pass through to cells */
  disabled?: boolean;
  /** Grid CSS zoom multiplier (e.g. 1 = 100%, 1.25 = 125%) so drags track the cursor 1:1 */
  zoom?: number;
  selectedChartId: string | null;
  onSelectChart: (chartId: string) => void;
  onEditChart: (chartId: string) => void;
  onDuplicateChart: (chartId: string) => void;
  onDeleteChart: (chartId: string) => void;
  onCommitChartLayout: (chartId: string, layout: ChartLayout) => void;
  onChartContextMenu?: (e: React.MouseEvent, chartId: string) => void;
}

interface ActiveDragState {
  id: string;
  mode: 'move' | 'resize';
  pointerId: number;
  startClientX: number;
  startClientY: number;
  initialLayout: ChartLayout;
  liveLayout: ChartLayout;
}

interface FloatingChartCardProps {
  chart: SheetChart;
  sheet: SheetData;
  evaluated: Record<string, EvalValue>;
  workbook?: WorkbookData;
  evalCache?: Map<string, Record<string, EvalValue>>;
  sourceLabelPrefix?: string;
  layout: ChartLayout;
  isSelected: boolean;
  isDragging: boolean;
  isConfirmingDelete: boolean;
  onSelect: () => void;
  onEdit: () => void;
  onDuplicate: () => void;
  onRequestDelete: () => void;
  onConfirmDelete: () => void;
  onCancelDelete: () => void;
  onPointerStart: (
    e: React.PointerEvent,
    mode: 'move' | 'resize',
    initialLayout: ChartLayout,
  ) => void;
  onContextMenu?: (e: React.MouseEvent) => void;
}

const FloatingChartCard: React.FC<FloatingChartCardProps> = React.memo(
  ({
    chart,
    sheet,
    evaluated,
    workbook,
    evalCache,
    sourceLabelPrefix = '',
    layout,
    isSelected,
    isDragging,
    isConfirmingDelete,
    onSelect,
    onEdit,
    onDuplicate,
    onRequestDelete,
    onConfirmDelete,
    onCancelDelete,
    onPointerStart,
    onContextMenu,
  }) => {
    const dataset = useMemo(
      () => extractChartDataset(sheet, evaluated, chart, workbook, evalCache),
      [sheet, evaluated, chart, workbook, evalCache],
    );

    const rangeLabel = useMemo(() => {
      if (chart.dataMode === 'series') {
        const count = chart.seriesConfigs?.length ?? 0;
        return count === 1 ? '1 series' : `${count} series`;
      }
      if (chart.dataMode === 'table-aggregate') {
        return chart.tableAggregate?.tableName
          ? `${chart.tableAggregate.tableName} (calc)`
          : 'Table calc';
      }
      return `${sourceLabelPrefix}${formatRangeLabel({
        start: { row: chart.range.minRow, col: chart.range.minCol },
        end: { row: chart.range.maxRow, col: chart.range.maxCol },
      })}`;
    }, [
      chart.dataMode,
      chart.seriesConfigs?.length,
      chart.tableAggregate?.tableName,
      sourceLabelPrefix,
      chart.range.minRow,
      chart.range.minCol,
      chart.range.maxRow,
      chart.range.maxCol,
    ]);

    const chartForRender = useMemo(
      () => (chart.title ? { ...chart, title: '' } : chart),
      [chart],
    );

    return (
      <div
        data-chart-card={chart.id}
        onMouseDown={(e) => {
          e.stopPropagation();
          onSelect();
        }}
        onTouchStart={(e) => {
          e.stopPropagation();
          onSelect();
        }}
        onClick={(e) => {
          e.stopPropagation();
        }}
        onDoubleClick={(e) => {
          e.stopPropagation();
        }}
        onContextMenu={(e) => {
          if (!onContextMenu) return;
          e.preventDefault();
          e.stopPropagation();
          onSelect();
          onContextMenu(e);
        }}
        style={{
          left: `${layout.x}px`,
          top: `${layout.y}px`,
          width: `${layout.width}px`,
          height: `${layout.height}px`,
          zIndex: isSelected ? 1000 : (layout.zIndex ?? 11),
        }}
        className={`group pointer-events-auto absolute top-0 left-0 flex flex-col overflow-hidden rounded-lg border bg-white select-none transition-shadow duration-150 ${
          isSelected
            ? 'border-[#0D6E52] ring-1 ring-[#0D6E52]/25 shadow-md'
            : 'border-slate-200 shadow-sm hover:border-slate-300 hover:shadow-md'
        } ${isDragging ? 'cursor-grabbing shadow-lg' : ''}`}
      >
        {/* Slim draggable header bar */}
        <div
          onPointerDown={(e) => {
            if (e.button !== 0 && e.pointerType === 'mouse') return;
            if ((e.target as HTMLElement).closest('button')) return;
            onPointerStart(e, 'move', layout);
          }}
          onDoubleClick={(e) => {
            if ((e.target as HTMLElement).closest('button')) return;
            e.stopPropagation();
            onEdit();
          }}
          className={`flex h-8 shrink-0 items-center justify-between gap-2 border-b px-2 touch-none ${
            isSelected
              ? 'border-emerald-200/80 bg-[#ECFDF5]/60 cursor-grab active:cursor-grabbing'
              : 'border-slate-100 bg-slate-50/70 cursor-grab active:cursor-grabbing'
          }`}
        >
          <div className="flex min-w-0 items-center gap-1.5">
            <GripHorizontal
              className={`h-3.5 w-3.5 shrink-0 ${
                isSelected ? 'text-[#0D6E52]/70' : 'text-slate-400'
              }`}
              aria-hidden="true"
            />
            <span className="truncate text-xs font-semibold text-slate-800">
              {chart.title.trim() || 'Untitled chart'}
            </span>
            {isSelected && (
              <>
                <span aria-hidden="true" className="text-slate-300 shrink-0">
                  ·
                </span>
                <span className="font-mono text-[10px] text-slate-500 tabular-nums whitespace-nowrap shrink-0">
                  {rangeLabel}
                </span>
              </>
            )}
          </div>

          <div
            className={`flex shrink-0 items-center gap-0.5 transition-opacity duration-150 ${
              isSelected || isConfirmingDelete
                ? 'opacity-100'
                : 'opacity-100 sm:opacity-0 sm:group-hover:opacity-100 sm:group-focus-within:opacity-100'
            }`}
          >
            {isConfirmingDelete ? (
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onConfirmDelete();
                  }}
                  className="rounded bg-red-600 px-1.5 py-0.5 text-[11px] font-medium text-white hover:bg-red-700 whitespace-nowrap cursor-pointer"
                >
                  Delete
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onCancelDelete();
                  }}
                  className="rounded px-1.5 py-0.5 text-[11px] font-medium text-slate-600 hover:bg-slate-200/80 whitespace-nowrap cursor-pointer"
                >
                  Cancel
                </button>
              </div>
            ) : (
              <>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onEdit();
                  }}
                  title="Edit chart"
                  aria-label="Edit chart"
                  className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-500 hover:bg-slate-200/70 hover:text-[#0D6E52] cursor-pointer"
                >
                  <Pencil className="h-3 w-3" />
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDuplicate();
                  }}
                  title="Duplicate chart"
                  aria-label="Duplicate chart"
                  className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-500 hover:bg-slate-200/70 hover:text-slate-900 cursor-pointer"
                >
                  <Copy className="h-3 w-3" />
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onRequestDelete();
                  }}
                  title="Delete chart"
                  aria-label="Delete chart"
                  className="inline-flex h-6 w-6 items-center justify-center rounded text-slate-500 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                >
                  <Trash2 className="h-3 w-3" />
                </button>
              </>
            )}
          </div>
        </div>

        {/* Live SVG Chart Body */}
        <div className="relative flex-1 min-h-0 p-2 bg-white">
          <ChartRenderer
            chart={chartForRender}
            dataset={dataset}
            compact
            emptyAction={
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onEdit();
                }}
                className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] cursor-pointer"
              >
                Edit range
              </button>
            }
          />
        </div>

        {/* Bottom-right resize handle (generous hit area for touch) */}
        <div
          onPointerDown={(e) => {
            if (e.button !== 0 && e.pointerType === 'mouse') return;
            onPointerStart(e, 'resize', layout);
          }}
          title="Drag to resize chart"
          aria-label="Resize chart"
          role="separator"
          className={`absolute bottom-0 right-0 z-10 flex h-7 w-7 items-end justify-end p-1.5 cursor-nwse-resize touch-none transition-opacity duration-150 ${
            isSelected
              ? 'opacity-100'
              : 'opacity-70 sm:opacity-0 sm:group-hover:opacity-100'
          }`}
        >
          <span
            className={`h-2.5 w-2.5 border-r-2 border-b-2 rounded-br-[2px] ${
              isSelected ? 'border-[#0D6E52]' : 'border-slate-400'
            }`}
          />
        </div>
      </div>
    );
  },
);
FloatingChartCard.displayName = 'FloatingChartCard';

export const FloatingChartsLayer: React.FC<FloatingChartsLayerProps> = ({
  sheet,
  evaluated,
  workbook,
  evalCache,
  disabled = false,
  zoom = 1,
  selectedChartId,
  onSelectChart,
  onEditChart,
  onDuplicateChart,
  onDeleteChart,
  onCommitChartLayout,
  onChartContextMenu,
}) => {
  const charts = sheet.charts ?? [];
  const [drag, setDrag] = useState<ActiveDragState | null>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const dragRef = useRef<ActiveDragState | null>(null);
  dragRef.current = drag;
  const zoomRef = useRef(zoom);
  zoomRef.current = zoom > 0 ? zoom : 1;
  const commitRef = useRef(onCommitChartLayout);
  commitRef.current = onCommitChartLayout;

  const isDraggingAny = drag !== null;

  useEffect(() => {
    if (!isDraggingAny) return;
    const onMove = (e: PointerEvent) => {
      const active = dragRef.current;
      if (!active || e.pointerId !== active.pointerId) return;
      e.preventDefault();
      const scale = zoomRef.current;
      const dx = (e.clientX - active.startClientX) / scale;
      const dy = (e.clientY - active.startClientY) / scale;
      const next =
        active.mode === 'move'
          ? clampChartLayout({
              ...active.initialLayout,
              x: active.initialLayout.x + dx,
              y: active.initialLayout.y + dy,
            })
          : clampChartLayout({
              ...active.initialLayout,
              width: active.initialLayout.width + dx,
              height: active.initialLayout.height + dy,
            });
      setDrag((prev) => (prev ? { ...prev, liveLayout: next } : null));
    };

    const onEnd = (e: PointerEvent) => {
      const active = dragRef.current;
      if (!active || e.pointerId !== active.pointerId) return;
      const { id, initialLayout, liveLayout } = active;
      setDrag(null);
      const changed =
        liveLayout.x !== initialLayout.x ||
        liveLayout.y !== initialLayout.y ||
        liveLayout.width !== initialLayout.width ||
        liveLayout.height !== initialLayout.height;
      if (changed) {
        commitRef.current(id, liveLayout);
      }
    };

    window.addEventListener('pointermove', onMove, { passive: false });
    window.addEventListener('pointerup', onEnd);
    window.addEventListener('pointercancel', onEnd);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onEnd);
      window.removeEventListener('pointercancel', onEnd);
    };
  }, [isDraggingAny]);

  const resolvedLayouts = useMemo(() => {
    const map = new Map<string, ChartLayout>();
    charts.forEach((c, idx) => {
      map.set(c.id, resolveChartLayout(sheet, c, idx, charts));
    });
    return map;
  }, [charts, sheet]);

  if (charts.length === 0) return null;

  return (
    <div
      className={`pointer-events-none absolute top-0 left-0 z-[19] transition-opacity duration-150 ${
        disabled ? 'opacity-45 [&_[data-chart-card]]:!pointer-events-none' : ''
      }`}
    >
      {charts.map((chart) => {
        const baseLayout = resolvedLayouts.get(chart.id)!;
        const activeLayout = drag?.id === chart.id ? drag.liveLayout : baseLayout;
        const resolvedSheet =
          chart.sourceSheetId && workbook
            ? workbook.sheets.find((s) => s.id === chart.sourceSheetId && !s.dashboard) ?? sheet
            : sheet;
        const resolvedEval =
          resolvedSheet.id === sheet.id ? evaluated : (evalCache?.get(resolvedSheet.id) ?? EMPTY_EVAL);
        const sourcePrefix =
          resolvedSheet.id !== sheet.id ? `${resolvedSheet.name}!` : '';
        return (
          <FloatingChartCard
            key={chart.id}
            chart={chart}
            sheet={resolvedSheet}
            evaluated={resolvedEval}
            workbook={workbook}
            evalCache={evalCache}
            sourceLabelPrefix={sourcePrefix}
            layout={activeLayout}
            isSelected={!disabled && selectedChartId === chart.id}
            isDragging={drag?.id === chart.id}
            isConfirmingDelete={!disabled && confirmDeleteId === chart.id}
            onSelect={() => {
              if (disabled) return;
              if (selectedChartId !== chart.id) {
                setConfirmDeleteId(null);
                onSelectChart(chart.id);
              }
            }}
            onEdit={() => {
              if (disabled) return;
              setConfirmDeleteId(null);
              onEditChart(chart.id);
            }}
            onDuplicate={() => {
              if (disabled) return;
              setConfirmDeleteId(null);
              onDuplicateChart(chart.id);
            }}
            onRequestDelete={() => {
              if (!disabled) setConfirmDeleteId(chart.id);
            }}
            onConfirmDelete={() => {
              setConfirmDeleteId(null);
              onDeleteChart(chart.id);
            }}
            onCancelDelete={() => setConfirmDeleteId(null)}
            onPointerStart={(e, mode, initialLayout) => {
              if (disabled) return;
              e.stopPropagation();
              e.preventDefault();
              onSelectChart(chart.id);
              setConfirmDeleteId(null);
              setDrag({
                id: chart.id,
                mode,
                pointerId: e.pointerId,
                startClientX: e.clientX,
                startClientY: e.clientY,
                initialLayout,
                liveLayout: initialLayout,
              });
            }}
            onContextMenu={
              !disabled && onChartContextMenu
                ? (e) => onChartContextMenu(e, chart.id)
                : undefined
            }
          />
        );
      })}
    </div>
  );
};
