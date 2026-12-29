import {
  AlertCircle,
  BarChart3,
  Check,
  Download,
  FileImage,
  FileText,
  Gauge,
  Grid3x3,
  Loader2,
  TableProperties,
  Type,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  computeCanvasBounds,
  ensureCanvasPlacements,
  placementToPixels,
} from '../spreadsheet/dashboardCanvas';
import type {
  DashboardCellRange,
  DashboardInsight,
  DashboardKpi,
  DashboardLayoutMode,
  DashboardTextBox,
  DashboardWidgetRef,
  SheetChart,
  SheetData,
  SheetPivotTable,
} from '../spreadsheet/types';
import { DashboardTextBoxCard } from './DashboardTextBoxCard';

export type DashboardExportFormat = 'pdf' | 'png' | 'jpg';

export type ExportResolvedWidget =
  | {
      ok: true;
      kind: 'chart';
      isInline: boolean;
      sheet: SheetData;
      chart: SheetChart;
    }
  | {
      ok: true;
      kind: 'pivot';
      isInline: boolean;
      sheet: SheetData;
      pivot: SheetPivotTable;
    }
  | {
      ok: true;
      kind: 'text-box';
      isInline: true;
      inlineId: string;
      textBox: DashboardTextBox;
    }
  | {
      ok: true;
      kind: 'cell-range';
      isInline: true;
      inlineId: string;
      sheet: SheetData;
      cellRange: DashboardCellRange;
      hiddenRows?: Set<number>;
    }
  | {
      ok: true;
      kind: 'kpi';
      isInline: true;
      inlineId: string;
      sheet: SheetData | null;
      kpi: DashboardKpi;
    }
  | { ok: false; label: string };

interface DashboardExportModalProps {
  open: boolean;
  dashboardName: string;
  insights: DashboardInsight[];
  resolveWidget: (ref: DashboardWidgetRef) => ExportResolvedWidget;
  renderChartBody: (chart: SheetChart, sheet: SheetData) => React.ReactNode;
  renderPivotBody: (pivot: SheetPivotTable) => React.ReactNode;
  renderCellRangeBody: (
    sheet: SheetData,
    cellRange: DashboardCellRange,
    hiddenRows?: Set<number>,
  ) => React.ReactNode;
  renderKpiBody: (kpi: DashboardKpi) => React.ReactNode;
  onClose: () => void;
  onComplete?: (message: string) => void;
}

const EXPORT_STAGE_W = 1280;
const EXPORT_STAGE_H = 720;
const LIGHT_PRINT_VARS: React.CSSProperties = {
  colorScheme: 'light',
  width: EXPORT_STAGE_W,
  height: EXPORT_STAGE_H,
  ['--fs-cell-bg' as string]: '#ffffff',
  ['--fs-cell-text' as string]: '#0f172a',
  ['--fs-cell-spill-text' as string]: '#334155',
  ['--fs-cell-err-text' as string]: '#dc2626',
  ['--fs-chart-bg' as string]: '#ffffff',
  ['--fs-chart-title' as string]: '#0f172a',
  ['--fs-chart-label' as string]: '#475569',
  ['--fs-chart-muted' as string]: '#64748b',
  ['--fs-chart-grid' as string]: '#e2e8f0',
  ['--fs-chart-zero' as string]: '#94a3b8',
  ['--fs-chart-value' as string]: '#334155',
};

const noop = () => {};

function slotCountForLayout(layout: DashboardLayoutMode): number {
  if (layout === '2x2') return 4;
  if (layout === 'canvas') return 0;
  return 2;
}

function layoutLabel(layout: DashboardLayoutMode): string {
  if (layout === '2-vertical') return '2 Vertical';
  if (layout === '2-horizontal') return '2 Horizontal';
  if (layout === 'canvas') return 'Canvas';
  return '2×2 Grid';
}

function sanitizeFileSegment(raw: string, fallback: string): string {
  const cleaned = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return cleaned || fallback;
}

function triggerDataUrlDownload(dataUrl: string, filename: string) {
  const a = document.createElement('a');
  a.href = dataUrl;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
}

function nextPaintFrames(count = 2): Promise<void> {
  return new Promise((resolve) => {
    let remaining = count;
    const step = () => {
      remaining -= 1;
      if (remaining <= 0) resolve();
      else requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  });
}

function waitMs(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

export const DashboardExportModal: React.FC<DashboardExportModalProps> = ({
  open,
  dashboardName,
  insights,
  resolveWidget,
  renderChartBody,
  renderPivotBody,
  renderCellRangeBody,
  renderKpiBody,
  onClose,
  onComplete,
}) => {
  const [format, setFormat] = useState<DashboardExportFormat>('pdf');
  const [selectedSet, setSelectedSet] = useState<Set<string>>(() => new Set());
  const [status, setStatus] = useState<'idle' | 'exporting' | 'error'>('idle');
  const [progress, setProgress] = useState<{ current: number; total: number; label: string }>({
    current: 0,
    total: 0,
    label: '',
  });
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [stageInsight, setStageInsight] = useState<{
    insight: DashboardInsight;
    pageNum: number;
    pageTotal: number;
  } | null>(null);

  const stageRef = useRef<HTMLDivElement>(null);
  const wasOpenRef = useRef(false);

  // Reset modal selection and status each time the modal opens
  useEffect(() => {
    if (open && !wasOpenRef.current) {
      setFormat('pdf');
      setSelectedSet(new Set(insights.map((ins) => ins.id)));
      setStatus('idle');
      setErrorMessage(null);
      setStageInsight(null);
    }
    wasOpenRef.current = open;
  }, [open, insights]);

  // Escape closes modal when idle
  useEffect(() => {
    if (!open || status === 'exporting') return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [open, status, onClose]);

  const orderedSelected = useMemo(
    () => insights.filter((ins) => selectedSet.has(ins.id)),
    [insights, selectedSet],
  );

  if (!open) return null;

  const allSelected = insights.length > 0 && orderedSelected.length === insights.length;
  const isExporting = status === 'exporting';

  const toggleInsight = (id: string) => {
    setSelectedSet((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const captureStage = async (
    targetFormat: DashboardExportFormat,
    htmlToImage: typeof import('html-to-image'),
  ): Promise<string> => {
    const node = stageRef.current;
    if (!node) throw new Error('Export canvas could not be initialized.');

    const baseOpts = {
      width: EXPORT_STAGE_W,
      height: EXPORT_STAGE_H,
      pixelRatio: 2,
      backgroundColor: '#ffffff',
      cacheBust: false,
      style: {
        position: 'static',
        left: '0px',
        top: '0px',
        visibility: 'visible',
        opacity: '1',
        transform: 'none',
      },
    };

    const run = (skipFonts: boolean) => {
      if (targetFormat === 'jpg') {
        return htmlToImage.toJpeg(node, { ...baseOpts, quality: 0.94, skipFonts });
      }
      return htmlToImage.toPng(node, { ...baseOpts, skipFonts });
    };

    try {
      return await run(false);
    } catch {
      // Cross-origin font stylesheets can raise CORS SecurityError; retry without font embedding.
      return await run(true);
    }
  };

  const handleExport = async () => {
    if (orderedSelected.length === 0 || isExporting) return;

    setStatus('exporting');
    setErrorMessage(null);
    setProgress({
      current: 0,
      total: orderedSelected.length,
      label: orderedSelected[0].name,
    });

    const htmlEl = document.documentElement;
    const hadDarkMode = htmlEl.classList.contains('dark');
    const safeDashName = sanitizeFileSegment(dashboardName, 'dashboard');

    try {
      const [htmlToImage, jsPdfMod] = await Promise.all([
        import('html-to-image'),
        format === 'pdf' ? import('jspdf') : Promise.resolve(null),
      ]);

      if (document.fonts?.ready) {
        await document.fonts.ready;
      }

      // Force FolioSheets light print theme on the live document during offscreen capture
      // so all Tailwind dark overrides and SVG CSS custom properties resolve to crisp light values.
      if (hadDarkMode) {
        htmlEl.classList.remove('dark');
      }

      const pdf =
        format === 'pdf' && jsPdfMod
          ? new jsPdfMod.jsPDF({
              orientation: 'landscape',
              unit: 'pt',
              format: 'letter',
              compress: true,
            })
          : null;

      for (let i = 0; i < orderedSelected.length; i++) {
        const ins = orderedSelected[i];
        setProgress({
          current: i + 1,
          total: orderedSelected.length,
          label: ins.name,
        });
        setStageInsight({
          insight: ins,
          pageNum: i + 1,
          pageTotal: orderedSelected.length,
        });

        await nextPaintFrames(3);
        const dataUrl = await captureStage(format, htmlToImage);

        if (pdf) {
          const pageW = pdf.internal.pageSize.getWidth();
          const pageH = pdf.internal.pageSize.getHeight();
          const margin = 16;
          const availW = pageW - margin * 2;
          const availH = pageH - margin * 2;
          const aspect = EXPORT_STAGE_W / EXPORT_STAGE_H;
          let drawW = availW;
          let drawH = drawW / aspect;
          if (drawH > availH) {
            drawH = availH;
            drawW = drawH * aspect;
          }
          const x = (pageW - drawW) / 2;
          const y = (pageH - drawH) / 2;
          if (i > 0) pdf.addPage('letter', 'landscape');
          pdf.addImage(dataUrl, 'PNG', x, y, drawW, drawH, undefined, 'FAST');
        } else {
          const ext = format === 'jpg' ? 'jpg' : 'png';
          const safeInsName = sanitizeFileSegment(ins.name, `insight-${i + 1}`);
          const suffix =
            orderedSelected.length > 1
              ? `${String(i + 1).padStart(2, '0')}-${safeInsName}`
              : safeInsName;
          triggerDataUrlDownload(dataUrl, `${safeDashName}-${suffix}.${ext}`);
          if (i < orderedSelected.length - 1) {
            await waitMs(220);
          }
        }
      }

      if (pdf) {
        pdf.save(`${safeDashName}-insights.pdf`);
      }

      const count = orderedSelected.length;
      const fmtUpper = format.toUpperCase();
      onComplete?.(
        `Exported ${count} Insight ${count === 1 ? 'page' : 'pages'} as ${fmtUpper}`,
      );
      setStageInsight(null);
      setStatus('idle');
      onClose();
    } catch (err) {
      setStageInsight(null);
      setStatus('error');
      setErrorMessage(
        err instanceof Error ? err.message : 'Something went wrong while generating the export.',
      );
    } finally {
      if (hadDarkMode) {
        htmlEl.classList.add('dark');
      }
      setStageInsight(null);
    }
  };

  const renderExportCard = (slotRef: DashboardWidgetRef, key: string, extraStyle?: React.CSSProperties) => {
    const resolved = resolveWidget(slotRef);
    return (
      <section
        key={key}
        style={extraStyle}
        className="flex min-h-0 min-w-0 flex-col rounded-xl border border-slate-200 bg-white shadow-xs overflow-hidden"
      >
        <div className="flex items-center gap-2 border-b border-slate-200 bg-slate-50 px-3.5 py-2 shrink-0">
          {slotRef.kind === 'chart' || slotRef.kind === 'inline-chart' ? (
            <BarChart3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          ) : slotRef.kind === 'text-box' ? (
            <Type className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          ) : slotRef.kind === 'cell-range' ? (
            <Grid3x3 className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          ) : slotRef.kind === 'kpi' ? (
            <Gauge className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          ) : (
            <TableProperties className="h-3.5 w-3.5 text-[#0D6E52] shrink-0" />
          )}
          <span className="truncate text-xs font-semibold text-slate-900">
            {resolved.ok
              ? resolved.kind === 'chart'
                ? resolved.chart.title.trim() || 'Untitled chart'
                : resolved.kind === 'text-box'
                  ? resolved.textBox.title.trim() || 'Notes'
                  : resolved.kind === 'cell-range'
                    ? resolved.cellRange.title.trim() || 'Cell range'
                    : resolved.kind === 'kpi'
                      ? resolved.kpi.title.trim() || 'Key Metric'
                      : resolved.pivot.name
              : 'Missing object'}
          </span>
          {resolved.ok && resolved.kind !== 'text-box' && resolved.sheet && (
            <span className="ml-auto shrink-0 rounded bg-[#ECFDF5] px-1.5 py-0.5 text-[10px] font-medium text-[#065F46]">
              {resolved.sheet.name}
            </span>
          )}
        </div>

        <div
          className={`flex-1 min-h-0 flex flex-col overflow-hidden ${
            resolved.ok &&
            (resolved.kind === 'text-box' ||
              resolved.kind === 'cell-range' ||
              resolved.kind === 'kpi')
              ? ''
              : 'p-2.5'
          }`}
        >
          {!resolved.ok ? (
            <div className="flex h-full items-center justify-center p-4 text-xs text-slate-500">
              {resolved.label}
            </div>
          ) : resolved.kind === 'text-box' ? (
            <DashboardTextBoxCard
              textBox={resolved.textBox}
              isEditing={false}
              onStartEdit={noop}
              onStopEdit={noop}
              onChange={noop}
            />
          ) : resolved.kind === 'cell-range' ? (
            renderCellRangeBody(resolved.sheet, resolved.cellRange, resolved.hiddenRows)
          ) : resolved.kind === 'kpi' ? (
            renderKpiBody(resolved.kpi)
          ) : resolved.kind === 'chart' ? (
            renderChartBody(resolved.chart, resolved.sheet)
          ) : (
            renderPivotBody(resolved.pivot)
          )}
        </div>
      </section>
    );
  };

  const renderExportGrid = (entry: {
    insight: DashboardInsight;
    pageNum: number;
    pageTotal: number;
  }) => {
    const { insight, pageNum, pageTotal } = entry;

    if (insight.layout === 'canvas') {
      const placements = ensureCanvasPlacements(insight.slots, insight.placements, 'canvas');
      const bounds = computeCanvasBounds(insight.slots, placements);
      const bodyW = EXPORT_STAGE_W - 40;
      const bodyH = EXPORT_STAGE_H - 72 - 36;
      const scale = Math.min(bodyW / bounds.stageW, bodyH / bounds.stageH);
      const scaledW = Math.round(bounds.stageW * scale);
      const scaledH = Math.round(bounds.stageH * scale);

      return (
        <div
          className="flex flex-col bg-white text-slate-900 overflow-hidden"
          style={{ ...LIGHT_PRINT_VARS, width: EXPORT_STAGE_W, height: EXPORT_STAGE_H }}
        >
          <header className="flex items-center justify-between gap-4 border-b-2 border-[#0D6E52] px-8 py-4 shrink-0 bg-white">
            <h1 className="truncate text-[26px] font-bold tracking-tight text-slate-900 leading-tight">
              {insight.name}
            </h1>
            <span className="shrink-0 text-sm font-semibold text-slate-500 tabular-nums">
              Page {pageNum} of {pageTotal}
            </span>
          </header>

          <main className="flex flex-1 min-h-0 items-center justify-center bg-slate-50 p-4 overflow-hidden">
            <div style={{ width: scaledW, height: scaledH }} className="relative shrink-0">
              <div
                style={{
                  width: bounds.stageW,
                  height: bounds.stageH,
                  transform: `scale(${scale})`,
                  transformOrigin: 'top left',
                }}
                className="relative"
              >
                {insight.slots.map((slotRef, idx) => {
                  if (!slotRef) return null;
                  const p = placements[String(idx)];
                  if (!p) return null;
                  const px = placementToPixels(p);
                  return renderExportCard(slotRef, `canvas-slot-${idx}`, {
                    position: 'absolute',
                    left: px.left,
                    top: px.top,
                    width: px.width,
                    height: px.height,
                    zIndex: p.zIndex,
                  });
                })}
              </div>
            </div>
          </main>
        </div>
      );
    }

    const count = slotCountForLayout(insight.layout);
    const slots = [...insight.slots];
    while (slots.length < count) slots.push(null);
    const visible = slots.slice(0, count);

    const gridCols = insight.layout === '2-horizontal' ? '1fr' : '1fr 1fr';
    const gridRows = insight.layout === '2-vertical' ? '1fr' : '1fr 1fr';

    return (
      <div
        className="flex flex-col bg-white text-slate-900 overflow-hidden"
        style={LIGHT_PRINT_VARS}
      >
        {/* Clean Light Print Header: Insight Name + Page Number */}
        <header className="flex items-center justify-between gap-4 border-b-2 border-[#0D6E52] px-8 py-4 shrink-0 bg-white">
          <h1 className="truncate text-[26px] font-bold tracking-tight text-slate-900 leading-tight">
            {insight.name}
          </h1>
          <span className="shrink-0 text-sm font-semibold text-slate-500 tabular-nums">
            Page {pageNum} of {pageTotal}
          </span>
        </header>

        {/* Insight Widget Grid (chrome-free) */}
        <main
          className="flex-1 min-h-0 p-6 bg-slate-50"
          style={{
            display: 'grid',
            gridTemplateColumns: gridCols,
            gridTemplateRows: gridRows,
            gap: '18px',
          }}
        >
          {visible.map((slotRef, idx) => {
            if (!slotRef) {
              return <div key={`empty-${idx}`} aria-hidden="true" />;
            }
            return renderExportCard(slotRef, `slot-${idx}`);
          })}
        </main>
      </div>
    );
  };

  return (
    <>
      <div
        className={`fixed inset-0 z-50 flex items-center justify-center p-4 ${
          isExporting ? 'bg-slate-900/90' : 'bg-slate-900/45 backdrop-blur-[1px]'
        }`}
        onClick={() => {
          if (!isExporting) onClose();
        }}
        role="dialog"
        aria-modal="true"
        aria-labelledby="dashboard-export-title"
      >
        <div
          className="w-full max-w-lg rounded-2xl border border-slate-200 bg-white shadow-2xl overflow-hidden flex flex-col max-h-[88vh]"
          onClick={(e) => e.stopPropagation()}
        >
          {/* Modal Header */}
          <div className="flex items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5 shrink-0">
            <div className="flex items-center gap-2.5 min-w-0">
              <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#065F46]">
                <Download className="h-4 w-4" />
              </div>
              <div className="min-w-0">
                <h2
                  id="dashboard-export-title"
                  className="truncate text-sm font-semibold text-slate-900"
                >
                  Export {dashboardName}
                </h2>
                <p className="text-[11px] text-slate-500">
                  Clean light print layout · Insight name header &amp; page numbers
                </p>
              </div>
            </div>
            <button
              type="button"
              disabled={isExporting}
              onClick={onClose}
              className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-40 cursor-pointer"
              aria-label="Close export dialog"
            >
              <X className="h-4 w-4" />
            </button>
          </div>

          {/* Modal Body */}
          <div className="flex-1 min-h-0 overflow-y-auto px-5 py-4 space-y-5">
            {/* Format Picker */}
            <div className="space-y-2">
              <div className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                File format
              </div>
              <div className="grid grid-cols-3 gap-2" role="radiogroup" aria-label="Export file format">
                {(
                  [
                    {
                      id: 'pdf',
                      label: 'PDF',
                      sub: 'Landscape pages',
                      Icon: FileText,
                    },
                    {
                      id: 'png',
                      label: 'PNG',
                      sub: 'Sharp image/page',
                      Icon: FileImage,
                    },
                    {
                      id: 'jpg',
                      label: 'JPG',
                      sub: 'Compact image/page',
                      Icon: FileImage,
                    },
                  ] as const
                ).map(({ id, label, sub, Icon }) => {
                  const active = format === id;
                  return (
                    <button
                      key={id}
                      type="button"
                      role="radio"
                      aria-checked={active}
                      disabled={isExporting}
                      onClick={() => setFormat(id)}
                      className={`flex flex-col items-start gap-1 rounded-xl border px-3 py-2.5 text-left transition-colors cursor-pointer disabled:opacity-60 ${
                        active
                          ? 'border-[#0D6E52] bg-[#ECFDF5] ring-2 ring-[#0D6E52]/15'
                          : 'border-slate-200 bg-white hover:border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex w-full items-center justify-between">
                        <Icon
                          className={`h-4 w-4 ${active ? 'text-[#065F46]' : 'text-slate-400'}`}
                        />
                        {active && <Check className="h-3.5 w-3.5 text-[#065F46]" />}
                      </div>
                      <span
                        className={`text-xs font-semibold ${
                          active ? 'text-[#065F46]' : 'text-slate-800'
                        }`}
                      >
                        {label}
                      </span>
                      <span className="text-[10px] text-slate-500 leading-tight">{sub}</span>
                    </button>
                  );
                })}
              </div>
              <p className="text-[11px] text-slate-500">
                {format === 'pdf'
                  ? 'Combines selected Insights into one Landscape PDF with one page per Insight.'
                  : `Downloads a separate ${format.toUpperCase()} image file for each selected Insight.`}
              </p>
            </div>

            {/* Insight Checklist */}
            <div className="space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="text-[11px] font-bold uppercase tracking-wider text-slate-500">
                  Insight pages ({orderedSelected.length} of {insights.length})
                </span>
                <div className="inline-flex items-center gap-2 text-[11px]">
                  <button
                    type="button"
                    disabled={isExporting || allSelected}
                    onClick={() => setSelectedSet(new Set(insights.map((ins) => ins.id)))}
                    className="font-medium text-[#065F46] hover:underline disabled:opacity-40 cursor-pointer"
                  >
                    Select all
                  </button>
                  <span className="text-slate-300" aria-hidden="true">
                    ·
                  </span>
                  <button
                    type="button"
                    disabled={isExporting || orderedSelected.length === 0}
                    onClick={() => setSelectedSet(new Set())}
                    className="font-medium text-slate-600 hover:underline disabled:opacity-40 cursor-pointer"
                  >
                    Clear
                  </button>
                </div>
              </div>

              <div className="rounded-xl border border-slate-200 divide-y divide-slate-100 overflow-hidden bg-white max-h-60 overflow-y-auto">
                {insights.map((ins) => {
                  const checked = selectedSet.has(ins.id);
                  const pageIndex = checked
                    ? orderedSelected.findIndex((item) => item.id === ins.id) + 1
                    : null;
                  const isCanvasLayout = ins.layout === 'canvas';
                  const visibleCount = slotCountForLayout(ins.layout);
                  const filled = isCanvasLayout
                    ? ins.slots.filter(Boolean).length
                    : ins.slots.slice(0, visibleCount).filter(Boolean).length;

                  return (
                    <label
                      key={ins.id}
                      className={`flex items-center gap-3 px-3 py-2.5 text-xs transition-colors select-none ${
                        isExporting ? 'cursor-default opacity-75' : 'cursor-pointer hover:bg-slate-50'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        disabled={isExporting}
                        onChange={() => toggleInsight(ins.id)}
                        className="h-4 w-4 rounded border-slate-300 text-[#0D6E52] accent-[#0D6E52] cursor-pointer"
                      />
                      <div className="min-w-0 flex-1">
                        <div className="truncate font-semibold text-slate-800">{ins.name}</div>
                        <div className="text-[10px] text-slate-500">
                          {layoutLabel(ins.layout)} ·{' '}
                          {isCanvasLayout
                            ? `${filled} ${filled === 1 ? 'card' : 'cards'}`
                            : `${filled} of ${visibleCount} spaces filled`}
                        </div>
                      </div>
                      {pageIndex !== null && (
                        <span className="shrink-0 rounded bg-[#ECFDF5] px-1.5 py-0.5 text-[10px] font-semibold text-[#065F46] tabular-nums">
                          Page {pageIndex}
                        </span>
                      )}
                    </label>
                  );
                })}
              </div>
            </div>

            {/* Exporting Progress */}
            {isExporting && (
              <div className="rounded-xl border border-emerald-200 bg-[#ECFDF5] p-3 space-y-2">
                <div className="flex items-center gap-2 text-xs font-semibold text-[#065F46]">
                  <Loader2 className="h-4 w-4 animate-spin shrink-0" />
                  <span className="truncate">
                    Rendering {progress.current} of {progress.total}: {progress.label}
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-white overflow-hidden">
                  <div
                    className="h-full bg-[#0D6E52] transition-all duration-200"
                    style={{
                      width: `${
                        progress.total > 0
                          ? Math.max(8, Math.round((progress.current / progress.total) * 100))
                          : 0
                      }%`,
                    }}
                  />
                </div>
              </div>
            )}

            {/* Error Notice */}
            {status === 'error' && errorMessage && (
              <div className="flex items-start gap-2 rounded-xl border border-red-200 bg-red-50 px-3 py-2.5 text-xs text-red-700">
                <AlertCircle className="h-4 w-4 shrink-0 mt-0.5" />
                <div className="min-w-0">
                  <div className="font-semibold">Export failed</div>
                  <div className="text-[11px] mt-0.5 break-words">{errorMessage}</div>
                </div>
              </div>
            )}
          </div>

          {/* Modal Footer */}
          <div className="flex items-center justify-end gap-2 border-t border-slate-200 bg-slate-50 px-5 py-3 shrink-0">
            <button
              type="button"
              disabled={isExporting}
              onClick={onClose}
              className="h-8 rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-45 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={isExporting || orderedSelected.length === 0}
              onClick={handleExport}
              className="inline-flex h-8 items-center gap-1.5 rounded-lg bg-[#0D6E52] px-4 text-xs font-semibold text-white hover:bg-[#0A5842] disabled:opacity-45 disabled:cursor-not-allowed cursor-pointer"
            >
              {isExporting ? (
                <>
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  Exporting…
                </>
              ) : (
                <>
                  <Download className="h-3.5 w-3.5" />
                  {status === 'error' ? 'Retry' : 'Export'}{' '}
                  {orderedSelected.length > 0 ? `${format.toUpperCase()}` : ''}
                </>
              )}
            </button>
          </div>
        </div>
      </div>

      {/* Offscreen Landscape Light Print Stage */}
      {stageInsight && (
        <div
          aria-hidden="true"
          className="fixed top-0 pointer-events-none select-none overflow-hidden"
          style={{ left: -20000, width: EXPORT_STAGE_W, height: EXPORT_STAGE_H, zIndex: -1 }}
        >
          <div ref={stageRef} style={{ width: EXPORT_STAGE_W, height: EXPORT_STAGE_H }}>
            {renderExportGrid(stageInsight)}
          </div>
        </div>
      )}
    </>
  );
};
