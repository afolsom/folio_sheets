import {
  AlertTriangle,
  BarChart3,
  Columns2,
  ExternalLink,
  GripVertical,
  LayoutDashboard,
  LayoutGrid,
  PanelLeftClose,
  PanelLeftOpen,
  Plus,
  Rows2,
  TableProperties,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { extractChartDataset } from '../spreadsheet/chartUtils';
import { evaluateSheetWithSpills } from '../spreadsheet/formulaEngine';
import { computePivotTable } from '../spreadsheet/pivotTableUtils';
import type {
  DashboardConfig,
  DashboardLayoutMode,
  DashboardWidgetRef,
  EvalValue,
  SheetChart,
  SheetData,
  SheetPivotTable,
  WorkbookData,
} from '../spreadsheet/types';
import { ChartRenderer } from './ChartRenderer';

interface DashboardViewProps {
  sheet: SheetData;
  dashboard: DashboardConfig;
  workbook: WorkbookData;
  onUpdateDashboard: (updater: (prev: DashboardConfig) => DashboardConfig) => void;
  onJumpToWidget: (ref: DashboardWidgetRef) => void;
}

interface LibraryItem {
  key: string;
  ref: DashboardWidgetRef;
  title: string;
  sheetName: string;
  subtitle: string;
}

const DRAG_WIDGET_MIME = 'application/x-foliosheets-widget';
const DRAG_SLOT_MIME = 'application/x-foliosheets-slot';

function slotCountForLayout(layout: DashboardLayoutMode): number {
  return layout === '2x2' ? 4 : 2;
}

function widgetRefKey(ref: DashboardWidgetRef): string {
  return ref.kind === 'chart'
    ? `chart:${ref.sheetId}:${ref.chartId}`
    : `pivot:${ref.sheetId}:${ref.pivotId}`;
}

function normalizeSlots(slots: (DashboardWidgetRef | null)[], minLen = 4): (DashboardWidgetRef | null)[] {
  const out = [...slots];
  while (out.length < minLen) out.push(null);
  return out;
}

const DashboardPivotCardBody: React.FC<{
  pivot: SheetPivotTable;
  workbook: WorkbookData;
  evalCache: Map<string, Record<string, EvalValue>>;
}> = ({ pivot, workbook, evalCache }) => {
  const result = useMemo(
    () => computePivotTable(pivot, workbook, evalCache),
    [pivot, workbook, evalCache],
  );

  if (result.source.isMissing) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-red-600">
        <AlertTriangle className="h-5 w-5 mb-1.5 opacity-80" />
        <p className="font-medium">Source data missing</p>
        <p className="text-[11px] text-slate-500 mt-0.5">
          {result.source.missingReason ?? 'Update the pivot table source.'}
        </p>
      </div>
    );
  }

  if (!result.hasAnyConfig) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
        <TableProperties className="h-6 w-6 mb-1.5 text-slate-300" />
        <p className="font-medium text-slate-700">Pivot table not configured</p>
        <p className="text-[11px] mt-0.5">Open this pivot on its sheet to add rows, columns, or values.</p>
      </div>
    );
  }

  if (result.dataRows.length === 0) {
    return (
      <div className="flex h-full min-h-[120px] flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
        No matching rows for current filters.
      </div>
    );
  }

  const rowLabelColCount = Math.max(
    result.activeRowFields.length,
    result.dataRows.length > 0 && result.activeColFields.length === 0 && result.activeValues.length > 0
      ? 1
      : 0,
  );
  const rowHeaders =
    result.activeRowFields.length > 0
      ? result.activeRowFields
      : rowLabelColCount === 1
        ? ['Summary']
        : [];
  const colHeaderDepth = result.colHeaderRows.length;

  return (
    <div className="h-full w-full overflow-auto">
      <table className="w-full border-collapse text-[11px]">
        <thead className="sticky top-0 z-10">
          {colHeaderDepth > 0 ? (
            result.colHeaderRows.map((hRow, level) => (
              <tr key={level}>
                {level === 0 &&
                  rowHeaders.map((rh, ri) => (
                    <th
                      key={`rh-${ri}`}
                      rowSpan={colHeaderDepth}
                      className="border-b-2 border-r border-[#0D6E52] bg-[#ECFDF5] px-2.5 py-1.5 text-left font-bold text-[#065F46] whitespace-nowrap align-bottom"
                    >
                      {rh}
                    </th>
                  ))}
                {hRow.map((cell, ci) => (
                  <th
                    key={ci}
                    colSpan={cell.colSpan}
                    className={`border-b px-2.5 py-1.5 font-semibold whitespace-nowrap ${
                      level === colHeaderDepth - 1
                        ? 'border-b-2 border-[#0D6E52]'
                        : 'border-slate-200'
                    } ${cell.colSpan > 1 ? 'text-center' : 'text-right'} ${
                      cell.isTotal
                        ? 'bg-slate-100 text-slate-800 border-l border-slate-300'
                        : 'bg-[#ECFDF5] text-[#065F46] border-l border-slate-200/70'
                    }`}
                  >
                    {cell.label}
                  </th>
                ))}
              </tr>
            ))
          ) : (
            <tr>
              {rowHeaders.map((rh, ri) => (
                <th
                  key={`rh-only-${ri}`}
                  className="border-b-2 border-r border-[#0D6E52] bg-[#ECFDF5] px-2.5 py-1.5 text-left font-bold text-[#065F46] whitespace-nowrap"
                >
                  {rh}
                </th>
              ))}
            </tr>
          )}
        </thead>
        <tbody>
          {result.dataRows.map((row, ri) => (
            <tr key={row.key} className={ri % 2 === 1 ? 'bg-slate-50/70' : 'bg-white'}>
              {rowLabelColCount > 0 &&
                row.rowValues.map((rv, ci) => (
                  <td
                    key={`rl-${ci}`}
                    className={`border-b border-r border-slate-200 px-2.5 py-1 font-medium text-slate-800 whitespace-nowrap ${
                      rv === '(Blank)' ? 'italic text-slate-400' : ''
                    }`}
                  >
                    {rv}
                  </td>
                ))}
              {row.displayValues.map((dv, vi) => {
                const isTotalCol = result.colDescriptors[vi]?.isTotalCol;
                return (
                  <td
                    key={vi}
                    className={`border-b border-slate-200 px-2.5 py-1 text-right font-mono tabular-nums whitespace-nowrap ${
                      isTotalCol
                        ? 'border-l border-slate-300 bg-slate-100/80 font-semibold text-slate-900'
                        : 'border-l border-slate-100 text-slate-700'
                    }`}
                  >
                    {dv}
                  </td>
                );
              })}
            </tr>
          ))}
          {result.grandTotalRow && (
            <tr className="bg-slate-100 font-semibold text-slate-900">
              {rowLabelColCount > 0 &&
                result.grandTotalRow.rowValues.map((rv, ci) => (
                  <td
                    key={`gt-rl-${ci}`}
                    className="border-t-2 border-r border-slate-400 px-2.5 py-1.5 whitespace-nowrap"
                  >
                    {rv}
                  </td>
                ))}
              {result.grandTotalRow.displayValues.map((dv, vi) => {
                const isTotalCol = result.colDescriptors[vi]?.isTotalCol;
                return (
                  <td
                    key={`gt-v-${vi}`}
                    className={`border-t-2 border-slate-400 px-2.5 py-1.5 text-right font-mono tabular-nums whitespace-nowrap ${
                      isTotalCol
                        ? 'border-l border-slate-300 bg-slate-200'
                        : 'border-l border-slate-200'
                    }`}
                  >
                    {dv}
                  </td>
                );
              })}
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
};

export const DashboardView: React.FC<DashboardViewProps> = ({
  sheet,
  dashboard,
  workbook,
  onUpdateDashboard,
  onJumpToWidget,
}) => {
  const [libraryOpen, setLibraryOpen] = useState(true);
  const [dragOverSlot, setDragOverSlot] = useState<number | null>(null);
  const [draggingFromSlot, setDraggingFromSlot] = useState<number | null>(null);
  const [pickerSlotIndex, setPickerSlotIndex] = useState<number | null>(null);
  const pickerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (pickerSlotIndex === null) return;
    const onDocDown = (e: MouseEvent) => {
      if (pickerRef.current && !pickerRef.current.contains(e.target as Node)) {
        setPickerSlotIndex(null);
      }
    };
    document.addEventListener('mousedown', onDocDown);
    return () => document.removeEventListener('mousedown', onDocDown);
  }, [pickerSlotIndex]);

  // Evaluate referenced sheets once per render (memoized to workbook identity so edits auto-update every widget live!)
  const evalCache = useMemo(() => {
    const cache = new Map<string, Record<string, EvalValue>>();
    for (const s of workbook.sheets) {
      if ((s.charts && s.charts.length > 0) || (s.pivots && s.pivots.length > 0)) {
        cache.set(s.id, evaluateSheetWithSpills(s, workbook).values);
      }
    }
    return cache;
  }, [workbook]);

  // Build live object catalog (all charts + pivot tables across workbook)
  const library = useMemo<LibraryItem[]>(() => {
    const items: LibraryItem[] = [];
    for (const s of workbook.sheets) {
      for (const ch of s.charts ?? []) {
        items.push({
          key: `chart:${s.id}:${ch.id}`,
          ref: { kind: 'chart', sheetId: s.id, chartId: ch.id },
          title: ch.title.trim() || 'Untitled chart',
          sheetName: s.name,
          subtitle: `${ch.type.charAt(0).toUpperCase()}${ch.type.slice(1)} chart`,
        });
      }
      for (const p of s.pivots ?? []) {
        items.push({
          key: `pivot:${s.id}:${p.id}`,
          ref: { kind: 'pivot', sheetId: s.id, pivotId: p.id },
          title: p.name.trim() || 'Pivot Table',
          sheetName: s.name,
          subtitle: p.source.kind === 'table' ? 'Pivot (table-linked)' : 'Pivot (range-linked)',
        });
      }
    }
    return items;
  }, [workbook.sheets]);

  const visibleCount = slotCountForLayout(dashboard.layout);
  const paddedSlots = normalizeSlots(dashboard.slots, Math.max(4, visibleCount));
  const visibleSlots = paddedSlots.slice(0, visibleCount);
  const placedKeys = useMemo(
    () =>
      new Set(
        visibleSlots.filter((s): s is DashboardWidgetRef => s !== null).map(widgetRefKey),
      ),
    [visibleSlots],
  );

  const setLayout = (layout: DashboardLayoutMode) => {
    onUpdateDashboard((prev) => ({
      ...prev,
      layout,
      slots: normalizeSlots(prev.slots, 4),
    }));
  };

  const assignWidgetToSlot = (slotIdx: number, ref: DashboardWidgetRef) => {
    onUpdateDashboard((prev) => {
      const next = normalizeSlots(prev.slots, 4);
      next[slotIdx] = ref;
      return { ...prev, slots: next };
    });
    setPickerSlotIndex(null);
  };

  const clearSlot = (slotIdx: number) => {
    onUpdateDashboard((prev) => {
      const next = normalizeSlots(prev.slots, 4);
      next[slotIdx] = null;
      return { ...prev, slots: next };
    });
  };

  const swapSlots = (fromIdx: number, toIdx: number) => {
    if (fromIdx === toIdx) return;
    onUpdateDashboard((prev) => {
      const next = normalizeSlots(prev.slots, 4);
      const tmp = next[fromIdx];
      next[fromIdx] = next[toIdx];
      next[toIdx] = tmp;
      return { ...prev, slots: next };
    });
  };

  const addToNextOpenSlot = (ref: DashboardWidgetRef) => {
    const openIdx = visibleSlots.findIndex((s) => s === null);
    if (openIdx >= 0) {
      assignWidgetToSlot(openIdx, ref);
    } else {
      assignWidgetToSlot(visibleCount - 1, ref);
    }
  };

  const resolveWidget = (
    ref: DashboardWidgetRef,
  ):
    | { ok: true; kind: 'chart'; sheet: SheetData; chart: SheetChart }
    | { ok: true; kind: 'pivot'; sheet: SheetData; pivot: SheetPivotTable }
    | { ok: false; label: string } => {
    const ownerSheet = workbook.sheets.find((s) => s.id === ref.sheetId);
    if (ref.kind === 'chart') {
      const chart =
        ownerSheet?.charts?.find((c) => c.id === ref.chartId) ??
        workbook.sheets.flatMap((s) => s.charts ?? []).find((c) => c.id === ref.chartId);
      const actualSheet =
        ownerSheet && ownerSheet.charts?.some((c) => c.id === ref.chartId)
          ? ownerSheet
          : workbook.sheets.find((s) => s.charts?.some((c) => c.id === ref.chartId));
      if (!chart || !actualSheet) return { ok: false, label: 'Chart was deleted or moved.' };
      return { ok: true, kind: 'chart', sheet: actualSheet, chart };
    }
    const pivot =
      ownerSheet?.pivots?.find((p) => p.id === ref.pivotId) ??
      workbook.sheets.flatMap((s) => s.pivots ?? []).find((p) => p.id === ref.pivotId);
    const actualSheet =
      ownerSheet && ownerSheet.pivots?.some((p) => p.id === ref.pivotId)
        ? ownerSheet
        : workbook.sheets.find((s) => s.pivots?.some((p) => p.id === ref.pivotId));
    if (!pivot || !actualSheet) return { ok: false, label: 'Pivot table was deleted.' };
    return { ok: true, kind: 'pivot', sheet: actualSheet, pivot };
  };

  const gridClass =
    dashboard.layout === '2-vertical'
      ? 'grid-cols-1 md:grid-cols-2 grid-rows-2 md:grid-rows-1'
      : dashboard.layout === '2-horizontal'
        ? 'grid-cols-1 grid-rows-2'
        : 'grid-cols-1 md:grid-cols-2 grid-rows-4 md:grid-rows-2';

  const handleLibraryDragStart = (e: React.DragEvent, ref: DashboardWidgetRef) => {
    setDraggingFromSlot(null);
    e.dataTransfer.effectAllowed = 'copy';
    e.dataTransfer.setData(DRAG_WIDGET_MIME, JSON.stringify(ref));
    e.dataTransfer.setData('text/plain', widgetRefKey(ref));
  };

  const handleSlotDragStart = (e: React.DragEvent, slotIdx: number) => {
    setDraggingFromSlot(slotIdx);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData(DRAG_SLOT_MIME, String(slotIdx));
    e.dataTransfer.setData('text/plain', `slot:${slotIdx}`);
  };

  const handleSlotDragOver = (e: React.DragEvent, slotIdx: number) => {
    if (
      e.dataTransfer.types.includes(DRAG_WIDGET_MIME) ||
      e.dataTransfer.types.includes(DRAG_SLOT_MIME)
    ) {
      e.preventDefault();
      e.dataTransfer.dropEffect = e.dataTransfer.types.includes(DRAG_SLOT_MIME) ? 'move' : 'copy';
      if (dragOverSlot !== slotIdx) setDragOverSlot(slotIdx);
    }
  };

  const handleSlotDrop = (e: React.DragEvent, slotIdx: number) => {
    e.preventDefault();
    setDragOverSlot(null);
    const slotRaw = e.dataTransfer.getData(DRAG_SLOT_MIME);
    if (slotRaw !== '') {
      const fromIdx = Number(slotRaw);
      if (Number.isInteger(fromIdx) && fromIdx >= 0) {
        swapSlots(fromIdx, slotIdx);
      }
      setDraggingFromSlot(null);
      return;
    }
    const widgetRaw = e.dataTransfer.getData(DRAG_WIDGET_MIME);
    if (widgetRaw) {
      try {
        const ref = JSON.parse(widgetRaw) as DashboardWidgetRef;
        if (ref && (ref.kind === 'chart' || ref.kind === 'pivot')) {
          assignWidgetToSlot(slotIdx, ref);
        }
      } catch {
        // Ignore malformed drop payload
      }
    }
  };

  const chartsList = library.filter((i) => i.ref.kind === 'chart');
  const pivotsList = library.filter((i) => i.ref.kind === 'pivot');
  const filledCount = visibleSlots.filter(Boolean).length;

  return (
    <div className="flex flex-1 min-h-0 flex-col bg-slate-50 overflow-hidden">
      {/* Dashboard Top Bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-3.5 py-2 shrink-0">
        <div className="flex items-center gap-2.5 min-w-0">
          <button
            type="button"
            onClick={() => setLibraryOpen((o) => !o)}
            className="inline-flex h-8 w-8 sm:h-7 sm:w-7 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer shrink-0"
            title={libraryOpen ? 'Hide object library' : 'Show object library'}
            aria-label={libraryOpen ? 'Hide object library' : 'Show object library'}
          >
            {libraryOpen ? (
              <PanelLeftClose className="h-3.5 w-3.5" />
            ) : (
              <PanelLeftOpen className="h-3.5 w-3.5" />
            )}
          </button>
          <div className="flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
            <LayoutDashboard className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            <h2 className="truncate text-sm font-semibold text-slate-900 leading-tight">
              {sheet.name}
            </h2>
            <p className="text-[10px] text-slate-500 leading-tight">
              {filledCount} of {visibleCount} grid spaces filled · auto-updates live
            </p>
          </div>
        </div>

        {/* Layout Mode Switcher */}
        <div
          className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-100 p-0.5 shrink-0"
          role="group"
          aria-label="Dashboard grid layout"
        >
          {(
            [
              { id: '2-vertical', label: '2 Vertical', Icon: Columns2 },
              { id: '2-horizontal', label: '2 Horizontal', Icon: Rows2 },
              { id: '2x2', label: '2×2 Grid', Icon: LayoutGrid },
            ] as const
          ).map(({ id, label, Icon }) => {
            const active = dashboard.layout === id;
            return (
              <button
                key={id}
                type="button"
                onClick={() => setLayout(id)}
                className={`inline-flex h-7 items-center gap-1.5 rounded-md px-2.5 text-xs font-medium transition-colors cursor-pointer whitespace-nowrap ${
                  active
                    ? 'bg-white text-[#065F46] shadow-sm border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900 border border-transparent'
                }`}
                aria-pressed={active}
                title={`Switch layout to ${label}`}
              >
                <Icon className="h-3.5 w-3.5" />
                <span className="hidden sm:inline">{label}</span>
              </button>
            );
          })}
        </div>
      </div>

      {/* Main Split: Object Library + Snap Grid */}
      <div className="flex flex-1 min-h-0 overflow-hidden relative">
        {libraryOpen && (
          <aside className="w-64 max-w-[85vw] shrink-0 border-r border-slate-200 bg-white flex flex-col min-h-0 overflow-hidden absolute inset-y-0 left-0 z-20 shadow-xl md:static md:shadow-none">
            <div className="flex items-center justify-between border-b border-slate-200 px-3 py-2.5 shrink-0">
              <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                Objects ({library.length})
              </span>
              <button
                type="button"
                onClick={() => setLibraryOpen(false)}
                className="rounded p-0.5 text-slate-400 hover:text-slate-700 cursor-pointer md:hidden"
                aria-label="Close library"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="flex-1 min-h-0 overflow-y-auto p-2.5 space-y-4">
              {library.length === 0 ? (
                <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50 px-3 py-5 text-center text-xs text-slate-500">
                  Create a chart or pivot table on any worksheet tab, then drag it here.
                </div>
              ) : (
                <>
                  {/* Charts */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-1.5 px-1 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                      <BarChart3 className="h-3 w-3" />
                      Charts ({chartsList.length})
                    </div>
                    {chartsList.length === 0 ? (
                      <div className="px-2 py-1.5 text-[11px] text-slate-400">No charts yet</div>
                    ) : (
                      chartsList.map((item) => {
                        const placed = placedKeys.has(item.key);
                        return (
                          <div
                            key={item.key}
                            draggable
                            onDragStart={(e) => handleLibraryDragStart(e, item.ref)}
                            onClick={() => addToNextOpenSlot(item.ref)}
                            className="group flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 hover:border-[#0D6E52] hover:bg-[#ECFDF5]/60 cursor-grab active:cursor-grabbing transition-colors"
                            title="Drag onto a grid slot, or click to add"
                          >
                            <GripVertical className="h-3.5 w-3.5 text-slate-300 group-hover:text-[#0D6E52] shrink-0" />
                            <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                            <div className="min-w-0 flex-1">
                              <div className="truncate text-xs font-semibold text-slate-800">
                                {item.title}
                              </div>
                              <div className="truncate text-[10px] text-slate-500">
                                {item.sheetName} · {item.subtitle}
                              </div>
                            </div>
                            {placed && (
                              <span className="h-1.5 w-1.5 rounded-full bg-[#0D6E52] shrink-0" title="Placed on this dashboard" />
                            )}
                          </div>
                        );
                      })
                    )}
                  </div>

                  {/* Pivot Tables */}
                  <div className="space-y-1.5">
                    <div className="flex items-center gap-1.5 px-1 text-[10px] font-bold uppercase tracking-wider text-slate-500">
                      <TableProperties className="h-3 w-3" />
                      Pivot Tables ({pivotsList.length})
                    </div>
                    {pivotsList.length === 0 ? (
                      <div className="px-2 py-1.5 text-[11px] text-slate-400">
                        No pivot tables yet
                      </div>
                    ) : (
                      pivotsList.map((item) => {
                        const placed = placedKeys.has(item.key);
                        return (
                          <div
                            key={item.key}
                            draggable
                            onDragStart={(e) => handleLibraryDragStart(e, item.ref)}
                            onClick={() => addToNextOpenSlot(item.ref)}
                            className="group flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 hover:border-[#0D6E52] hover:bg-[#ECFDF5]/60 cursor-grab active:cursor-grabbing transition-colors"
                            title="Drag onto a grid slot, or click to add"
                          >
                            <GripVertical className="h-3.5 w-3.5 text-slate-300 group-hover:text-[#0D6E52] shrink-0" />
                            <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                            <div className="min-w-0 flex-1">
                              <div className="truncate text-xs font-semibold text-slate-800">
                                {item.title}
                              </div>
                              <div className="truncate text-[10px] text-slate-500">
                                {item.sheetName} · {item.subtitle}
                              </div>
                            </div>
                            {placed && (
                              <span className="h-1.5 w-1.5 rounded-full bg-[#0D6E52] shrink-0" title="Placed on this dashboard" />
                            )}
                          </div>
                        );
                      })
                    )}
                  </div>
                </>
              )}
              <p className="px-1 text-[10px] text-slate-400 leading-snug">
                Drag items into any grid slot, or drag between slots to swap positions.
              </p>
            </div>
          </aside>
        )}

        {/* Snap Grid Canvas */}
        <div className={`grid flex-1 min-h-0 min-w-0 gap-3 p-3 overflow-auto ${gridClass}`}>
          {visibleSlots.map((slotRef, idx) => {
            const isOver = dragOverSlot === idx;
            const isDragging = draggingFromSlot === idx;

            if (!slotRef) {
              return (
                <div
                  key={idx}
                  onDragOver={(e) => handleSlotDragOver(e, idx)}
                  onDragLeave={() => {
                    if (dragOverSlot === idx) setDragOverSlot(null);
                  }}
                  onDrop={(e) => handleSlotDrop(e, idx)}
                  className={`relative flex min-h-[220px] flex-col items-center justify-center rounded-xl border-2 border-dashed p-5 text-center transition-colors ${
                    isOver
                      ? 'border-[#0D6E52] bg-[#ECFDF5] ring-4 ring-[#0D6E52]/15'
                      : 'border-slate-300 bg-white/65 hover:border-slate-400'
                  }`}
                >
                  <LayoutGrid
                    className={`h-7 w-7 mb-2 ${isOver ? 'text-[#0D6E52]' : 'text-slate-300'}`}
                  />
                  <p className={`text-xs font-semibold ${isOver ? 'text-[#065F46]' : 'text-slate-600'}`}>
                    {isOver ? 'Drop to snap into slot' : 'Drop a chart or pivot table'}
                  </p>
                  <p className="text-[11px] text-slate-400 mt-0.5">Slot {idx + 1}</p>

                  {library.length > 0 && (
                    <div className="relative mt-3" ref={pickerSlotIndex === idx ? pickerRef : undefined}>
                      <button
                        type="button"
                        onClick={() =>
                          setPickerSlotIndex((cur) => (cur === idx ? null : idx))
                        }
                        className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#065F46] cursor-pointer"
                      >
                        <Plus className="h-3 w-3" />
                        Add object
                      </button>

                      {pickerSlotIndex === idx && (
                        <div className="absolute left-1/2 -translate-x-1/2 top-full mt-1.5 z-30 w-56 rounded-lg border border-slate-200 bg-white p-1.5 shadow-xl text-left max-h-56 overflow-y-auto">
                          {library.map((item) => (
                            <button
                              key={item.key}
                              type="button"
                              onClick={() => assignWidgetToSlot(idx, item.ref)}
                              className="flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-xs text-slate-700 hover:bg-[#ECFDF5] hover:text-[#065F46] cursor-pointer"
                            >
                              {item.ref.kind === 'chart' ? (
                                <BarChart3 className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                              ) : (
                                <TableProperties className="h-3.5 w-3.5 shrink-0 text-[#0D6E52]" />
                              )}
                              <div className="min-w-0">
                                <div className="truncate font-medium">{item.title}</div>
                                <div className="truncate text-[10px] text-slate-400">
                                  {item.sheetName}
                                </div>
                              </div>
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              );
            }

            const resolved = resolveWidget(slotRef);

            return (
              <div
                key={idx}
                draggable
                onDragStart={(e) => handleSlotDragStart(e, idx)}
                onDragEnd={() => {
                  setDraggingFromSlot(null);
                  setDragOverSlot(null);
                }}
                onDragOver={(e) => handleSlotDragOver(e, idx)}
                onDragLeave={() => {
                  if (dragOverSlot === idx) setDragOverSlot(null);
                }}
                onDrop={(e) => handleSlotDrop(e, idx)}
                className={`flex min-h-[220px] flex-col rounded-xl border bg-white shadow-sm overflow-hidden transition-all ${
                  isOver
                    ? 'border-[#0D6E52] ring-4 ring-[#0D6E52]/20'
                    : 'border-slate-200'
                } ${isDragging ? 'opacity-50' : ''}`}
              >
                {/* Widget Card Header (drag handle to swap slots) */}
                <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-2 shrink-0 cursor-grab active:cursor-grabbing">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <GripVertical className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                    {slotRef.kind === 'chart' ? (
                      <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    ) : (
                      <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
                    )}
                    <span className="truncate text-xs font-semibold text-slate-900">
                      {resolved.ok
                        ? resolved.kind === 'chart'
                          ? resolved.chart.title.trim() || 'Untitled chart'
                          : resolved.pivot.name
                        : 'Missing object'}
                    </span>
                    {resolved.ok && (
                      <span className="hidden sm:inline-block rounded bg-slate-200/70 px-1.5 py-0.5 text-[10px] font-medium text-slate-600 shrink-0">
                        {resolved.sheet.name}
                      </span>
                    )}
                  </div>
                  <div className="flex items-center gap-1 shrink-0">
                    {resolved.ok && (
                      <button
                        type="button"
                        onClick={() => onJumpToWidget(slotRef)}
                        className="rounded p-1 text-slate-400 hover:bg-slate-200/70 hover:text-[#065F46] cursor-pointer"
                        title={`Go to ${resolved.sheet.name}`}
                        aria-label={`Go to ${resolved.sheet.name}`}
                      >
                        <ExternalLink className="h-3.5 w-3.5" />
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => clearSlot(idx)}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 cursor-pointer"
                      title="Remove from slot"
                      aria-label="Remove from slot"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                {/* Live Widget Card Body */}
                <div className="flex-1 min-h-0 overflow-hidden p-2">
                  {!resolved.ok ? (
                    <div className="flex h-full flex-col items-center justify-center p-4 text-center text-xs text-slate-500">
                      <AlertTriangle className="h-6 w-6 text-amber-400 mb-1.5" />
                      <p className="font-medium text-slate-700">{resolved.label}</p>
                      <button
                        type="button"
                        onClick={() => clearSlot(idx)}
                        className="mt-2 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                      >
                        Clear slot
                      </button>
                    </div>
                  ) : resolved.kind === 'chart' ? (
                    <div className="h-full w-full min-h-[160px]">
                      <ChartRenderer
                        chart={resolved.chart}
                        dataset={extractChartDataset(
                          resolved.sheet,
                          evalCache.get(resolved.sheet.id) ?? {},
                          resolved.chart,
                        )}
                        compact
                      />
                    </div>
                  ) : (
                    <DashboardPivotCardBody
                      pivot={resolved.pivot}
                      workbook={workbook}
                      evalCache={evalCache}
                    />
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
};
