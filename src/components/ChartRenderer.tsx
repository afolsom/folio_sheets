import React, { useId, useMemo, useState } from 'react';
import {
  type ChartDataset,
  computeNiceAxisScale,
  formatAxisTick,
  formatTooltipValue,
  getPaletteColors,
} from '../spreadsheet/chartUtils';
import type { SheetChart } from '../spreadsheet/types';

interface ChartRendererProps {
  chart: SheetChart;
  dataset: ChartDataset;
  svgRef?: React.RefObject<SVGSVGElement | null>;
  compact?: boolean;
  emptyAction?: React.ReactNode;
}

interface TooltipState {
  label: string;
  seriesName?: string;
  axisTag?: string;
  valueText: string;
  color: string;
  xPct: number;
  yPct: number;
}

const VB_W = 640;
const VB_H = 380;

function truncateLabel(text: string, maxLen: number): string {
  if (text.length <= maxLen) return text;
  return `${text.slice(0, Math.max(1, maxLen - 1))}…`;
}

function describeArcSlice(
  cx: number,
  cy: number,
  outerR: number,
  innerR: number,
  startAngle: number,
  endAngle: number,
): string {
  const x1 = cx + outerR * Math.cos(startAngle);
  const y1 = cy + outerR * Math.sin(startAngle);
  const x2 = cx + outerR * Math.cos(endAngle);
  const y2 = cy + outerR * Math.sin(endAngle);
  const largeArc = endAngle - startAngle > Math.PI ? 1 : 0;

  if (innerR <= 0) {
    return `M ${cx} ${cy} L ${x1} ${y1} A ${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2} Z`;
  }

  const ix1 = cx + innerR * Math.cos(endAngle);
  const iy1 = cy + innerR * Math.sin(endAngle);
  const ix2 = cx + innerR * Math.cos(startAngle);
  const iy2 = cy + innerR * Math.sin(startAngle);

  return [
    `M ${x1} ${y1}`,
    `A ${outerR} ${outerR} 0 ${largeArc} 1 ${x2} ${y2}`,
    `L ${ix1} ${iy1}`,
    `A ${innerR} ${innerR} 0 ${largeArc} 0 ${ix2} ${iy2}`,
    'Z',
  ].join(' ');
}

export const ChartRenderer: React.FC<ChartRendererProps> = ({
  chart,
  dataset,
  svgRef,
  compact = false,
  emptyAction,
}) => {
  const [tooltip, setTooltip] = useState<TooltipState | null>(null);
  const reactId = useId();
  const plotClipId = `chart-plot-clip-${reactId.replace(/[^a-zA-Z0-9_-]/g, '')}`;

  const scale = useMemo(
    () => computeNiceAxisScale(dataset.minValue, dataset.maxValue, 5),
    [dataset.minValue, dataset.maxValue],
  );

  const leftScale = useMemo(
    () =>
      computeNiceAxisScale(dataset.leftMinValue, dataset.leftMaxValue, 5, {
        min: chart.yAxisMin,
        max: chart.yAxisMax,
      }),
    [dataset.leftMinValue, dataset.leftMaxValue, chart.yAxisMin, chart.yAxisMax],
  );

  const rightScale = useMemo(
    () =>
      computeNiceAxisScale(dataset.rightMinValue, dataset.rightMaxValue, 5, {
        min: chart.yRightAxisMin,
        max: chart.yRightAxisMax,
      }),
    [dataset.rightMinValue, dataset.rightMaxValue, chart.yRightAxisMin, chart.yRightAxisMax],
  );

  const pieColors = useMemo(
    () => getPaletteColors(chart.palette, undefined, Math.max(2, dataset.categories.length)),
    [chart.palette, dataset.categories.length],
  );

  const pieData = useMemo(() => {
    const firstSeries = dataset.series[0];
    if (!firstSeries) return { slices: [], total: 0 };
    const positive = dataset.categories
      .map((label, idx) => ({
        label,
        value: Math.max(0, firstSeries.values[idx] ?? 0),
        color: pieColors[idx % pieColors.length],
      }))
      .filter((item) => item.value > 0);
    const total = positive.reduce((sum, item) => sum + item.value, 0);
    return { slices: positive, total };
  }, [dataset, pieColors]);

  if (!dataset.hasData) {
    return (
      <div
        className={`flex h-full flex-col items-center justify-center rounded-lg border border-dashed border-slate-200 bg-slate-50/70 text-center ${
          compact ? 'min-h-[120px] p-3' : 'min-h-[260px] p-6'
        }`}
      >
        <p className={`${compact ? 'text-xs' : 'text-sm'} font-medium text-slate-700`}>
          No numeric data in this range
        </p>
        <p className={`mt-1 ${compact ? 'text-[11px]' : 'text-xs'} text-slate-500 max-w-[260px]`}>
          {compact
            ? 'Update the cells or edit the chart range.'
            : 'Select a range with numbers (for example, labels in column A and values in column B).'}
        </p>
        {emptyAction && <div className="mt-2.5">{emptyAction}</div>}
      </div>
    );
  }

  const isPie = chart.type === 'pie';
  const isHorizontalBar = chart.type === 'bar' || chart.type === 'stacked-bar';
  const isStackedBar = chart.type === 'stacked-bar';
  const isCartesianVertical =
    chart.type === 'column' ||
    chart.type === 'line' ||
    chart.type === 'area' ||
    chart.type === 'combo';
  const hasDualAxis = chart.type === 'combo' && dataset.hasRightAxis;
  const showLeftAxis = isCartesianVertical
    ? chart.type !== 'combo' || dataset.hasLeftAxis || !dataset.hasRightAxis
    : true;
  const showRightAxis = chart.type === 'combo' && dataset.hasRightAxis;
  const showAxisInTooltip = showLeftAxis && showRightAxis;

  const showLegend =
    chart.showLegend && (isPie ? pieData.slices.length > 0 : dataset.series.length > 0);

  const titleOffset = chart.title.trim() ? 38 : 16;
  const legendItems = isPie
    ? pieData.slices.slice(0, 12).map((s) => ({ label: s.label, color: s.color, marker: 'rect' as const }))
    : dataset.series.map((s) => ({
        label: hasDualAxis && s.yAxis === 'right' ? `${s.name} (R)` : s.name,
        color: s.color,
        marker:
          chart.type === 'combo'
            ? s.renderType === 'line'
              ? ('line' as const)
              : ('rect' as const)
            : ('rect' as const),
      }));

  const padLeft =
    isHorizontalBar
      ? 112
      : !showLeftAxis && showRightAxis
        ? 24
        : chart.yLabel
          ? 72
          : 56;
  const padRight =
    isHorizontalBar
      ? 44
      : showRightAxis
        ? chart.yRightLabel
          ? 72
          : 56
        : 24;
  const padTop = titleOffset + 12;
  const padBottom = (chart.xLabel ? 58 : 42) + (showLegend ? 28 : 4);
  const plotW = VB_W - padLeft - padRight;
  const plotH = VB_H - padTop - padBottom;

  const barSpan = Math.max(1e-9, scale.max - scale.min);
  const leftSpan = Math.max(1e-9, leftScale.max - leftScale.min);
  const rightSpan = Math.max(1e-9, rightScale.max - rightScale.min);

  const leftValueToY = (v: number) => padTop + plotH - ((v - leftScale.min) / leftSpan) * plotH;
  const rightValueToY = (v: number) => padTop + plotH - ((v - rightScale.min) / rightSpan) * plotH;
  const valueToX = (v: number) => padLeft + ((v - scale.min) / barSpan) * plotW;

  const leftZeroY = leftValueToY(Math.max(leftScale.min, Math.min(leftScale.max, 0)));
  const rightZeroY = rightValueToY(Math.max(rightScale.min, Math.min(rightScale.max, 0)));
  const zeroX = valueToX(Math.max(scale.min, Math.min(scale.max, 0)));

  const gridScale = showLeftAxis ? leftScale : rightScale;
  const gridValueToY = showLeftAxis ? leftValueToY : rightValueToY;

  const numCats = dataset.categories.length;
  const numSeries = dataset.series.length;
  const labelSkip = Math.max(1, Math.ceil(numCats / (isHorizontalBar ? 14 : 10)));

  const setTip = (
    svgX: number,
    svgY: number,
    label: string,
    valueText: string,
    color: string,
    seriesName?: string,
    axisTag?: string,
  ) => {
    setTooltip({
      xPct: Math.max(12, Math.min(88, (svgX / VB_W) * 100)),
      yPct: Math.max(10, Math.min(86, (svgY / VB_H) * 100)),
      label,
      seriesName,
      axisTag,
      valueText,
      color,
    });
  };

  return (
    <div
      className="relative w-full h-full flex items-center justify-center select-none"
      onMouseLeave={() => setTooltip(null)}
    >
      <svg
        ref={svgRef}
        viewBox={`0 0 ${VB_W} ${VB_H}`}
        preserveAspectRatio="xMidYMid meet"
        className={`w-full block rounded-lg bg-white ${compact ? 'h-full' : 'h-auto max-h-full'}`}
        role="img"
        aria-label={chart.title || `${chart.type} chart`}
        style={{ fontFamily: 'system-ui, -apple-system, BlinkMacSystemFont, sans-serif' }}
      >
        <rect x={0} y={0} width={VB_W} height={VB_H} fill="var(--fs-chart-bg, #FFFFFF)" />

        {/* Title */}
        {chart.title.trim() && (
          <text
            x={VB_W / 2}
            y={26}
            textAnchor="middle"
            fontSize={15}
            fontWeight={600}
            fill="var(--fs-chart-title, #0F172A)"
          >
            {truncateLabel(chart.title.trim(), 56)}
          </text>
        )}

        {/* PIE / DONUT */}
        {isPie && (() => {
          if (pieData.total <= 0) {
            return (
              <text x={VB_W / 2} y={VB_H / 2} textAnchor="middle" fontSize={13} fill="var(--fs-chart-muted, #64748B)">
                Pie charts require positive numeric values.
              </text>
            );
          }
          const cx = VB_W / 2;
          const availH = VB_H - titleOffset - (showLegend ? 46 : 20);
          const outerR = Math.min(plotW * 0.34, availH * 0.43);
          const innerR = chart.donut ? outerR * 0.56 : 0;
          const cy = titleOffset + availH / 2 + 4;

          let angle = -Math.PI / 2;
          return (
            <g>
              {pieData.slices.map((slice, idx) => {
                const frac = slice.value / pieData.total;
                const sweep = frac * Math.PI * 2;
                const start = angle;
                const end = angle + sweep;
                angle = end;
                const mid = start + sweep / 2;
                const isSingle = frac >= 0.9999;
                const lx = cx + (outerR * (chart.donut ? 0.78 : 0.62)) * Math.cos(mid);
                const ly = cy + (outerR * (chart.donut ? 0.78 : 0.62)) * Math.sin(mid);
                const pctStr = `${Math.round(frac * 100)}%`;

                return (
                  <g key={`${slice.label}-${idx}`}>
                    {isSingle ? (
                      chart.donut ? (
                        <circle
                          cx={cx}
                          cy={cy}
                          r={(outerR + innerR) / 2}
                          fill="none"
                          stroke={slice.color}
                          strokeWidth={outerR - innerR}
                          className="cursor-pointer transition-opacity hover:opacity-90"
                          onMouseMove={() =>
                            setTip(cx, cy - outerR * 0.5, slice.label, `${formatTooltipValue(slice.value)} (100%)`, slice.color)
                          }
                        />
                      ) : (
                        <circle
                          cx={cx}
                          cy={cy}
                          r={outerR}
                          fill={slice.color}
                          className="cursor-pointer transition-opacity hover:opacity-90"
                          onMouseMove={() =>
                            setTip(cx, cy, slice.label, `${formatTooltipValue(slice.value)} (100%)`, slice.color)
                          }
                        />
                      )
                    ) : (
                      <path
                        d={describeArcSlice(cx, cy, outerR, innerR, start, end)}
                        fill={slice.color}
                        stroke="var(--fs-chart-bg, #FFFFFF)"
                        strokeWidth={2}
                        className="cursor-pointer transition-opacity hover:opacity-85"
                        onMouseMove={() =>
                          setTip(
                            lx,
                            ly,
                            slice.label,
                            `${formatTooltipValue(slice.value)} (${pctStr})`,
                            slice.color,
                          )
                        }
                      />
                    )}
                    {chart.showValues && frac >= 0.06 && (
                      <text
                        x={lx}
                        y={ly + 4}
                        textAnchor="middle"
                        fontSize={11}
                        fontWeight={600}
                        fill="#FFFFFF"
                        pointerEvents="none"
                      >
                        {pctStr}
                      </text>
                    )}
                  </g>
                );
              })}

              {chart.donut && (
                <g pointerEvents="none">
                  <text
                    x={cx}
                    y={cy - 2}
                    textAnchor="middle"
                    fontSize={11}
                    fill="var(--fs-chart-muted, #64748B)"
                  >
                    Total
                  </text>
                  <text
                    x={cx}
                    y={cy + 16}
                    textAnchor="middle"
                    fontSize={16}
                    fontWeight={700}
                    fill="var(--fs-chart-title, #0F172A)"
                  >
                    {formatAxisTick(pieData.total)}
                  </text>
                </g>
              )}
            </g>
          );
        })()}

        {/* VERTICAL COLUMN / LINE / AREA / COMBO */}
        {isCartesianVertical && (() => {
          const resolveRenderType = (s: (typeof dataset.series)[number]) =>
            chart.type === 'combo' ? s.renderType : chart.type === 'line' ? 'line' : chart.type === 'area' ? 'area' : 'column';

          const areaSeries = dataset.series
            .map((s, idx) => ({ s, idx, kind: resolveRenderType(s) }))
            .filter((entry) => entry.kind === 'area');
          const columnSeries = dataset.series
            .map((s, idx) => ({ s, idx, kind: resolveRenderType(s) }))
            .filter((entry) => entry.kind === 'column');
          const lineSeries = dataset.series
            .map((s, idx) => ({ s, idx, kind: resolveRenderType(s) }))
            .filter((entry) => entry.kind === 'line');

          const getY = (axis: 'left' | 'right', val: number) =>
            axis === 'right' ? rightValueToY(val) : leftValueToY(val);
          const getZeroY = (axis: 'left' | 'right') =>
            axis === 'right' ? rightZeroY : leftZeroY;

          const colCount = columnSeries.length;
          const groupW = plotW / Math.max(1, numCats);
          const innerW = groupW * 0.72;
          const barGap = colCount > 1 ? 3 : 0;
          const barW = Math.max(4, (innerW - barGap * (colCount - 1)) / Math.max(1, colCount));

          const renderLineOrArea = (
            entry: { s: (typeof dataset.series)[number]; idx: number; kind: 'line' | 'area' },
          ) => {
            const { s: series, idx: sIdx, kind } = entry;
            const zeroY = getZeroY(series.yAxis);
            const points = series.values
              .map((val, cIdx) => {
                if (val === null) return null;
                return {
                  x: padLeft + (cIdx + 0.5) * (plotW / Math.max(1, numCats)),
                  y: getY(series.yAxis, val),
                  val,
                  cat: dataset.categories[cIdx],
                };
              })
              .filter((p): p is NonNullable<typeof p> => p !== null);

            if (points.length === 0) return null;
            const linePath = points
              .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x} ${p.y}`)
              .join(' ');
            const areaPath =
              kind === 'area'
                ? `${linePath} L ${points[points.length - 1].x} ${zeroY} L ${points[0].x} ${zeroY} Z`
                : '';

            const axisScale = series.yAxis === 'right' ? rightScale : leftScale;
            return (
              <g key={`${kind}-${series.id ?? series.name}-${sIdx}`}>
                <g clipPath={`url(#${plotClipId})`}>
                  {kind === 'area' && (
                    <path d={areaPath} fill={series.color} fillOpacity={0.14} pointerEvents="none" />
                  )}
                  <path
                    d={linePath}
                    fill="none"
                    stroke={series.color}
                    strokeWidth={2.5}
                    strokeLinejoin="round"
                    strokeLinecap="round"
                    pointerEvents="none"
                  />
                  {points.map((p, i) => (
                    <circle
                      key={i}
                      cx={p.x}
                      cy={p.y}
                      r={4}
                      fill="var(--fs-chart-bg, #FFFFFF)"
                      stroke={series.color}
                      strokeWidth={2.2}
                      className="cursor-pointer"
                      onMouseMove={() =>
                        setTip(
                          p.x,
                          Math.max(padTop, Math.min(padTop + plotH, p.y)),
                          p.cat,
                          formatTooltipValue(p.val),
                          series.color,
                          numSeries > 1 ? series.name : undefined,
                          showAxisInTooltip ? (series.yAxis === 'right' ? 'Right axis' : 'Left axis') : undefined,
                        )
                      }
                    />
                  ))}
                </g>
                {chart.showValues &&
                  points.map((p, i) => {
                    if (p.val < axisScale.min || p.val > axisScale.max) return null;
                    return (
                      <text
                        key={`lv-${i}`}
                        x={p.x}
                        y={Math.max(padTop + 10, p.y - 9)}
                        textAnchor="middle"
                        fontSize={10}
                        fontWeight={500}
                        fill="var(--fs-chart-value, #334155)"
                        pointerEvents="none"
                      >
                        {formatAxisTick(p.val)}
                      </text>
                    );
                  })}
              </g>
            );
          };

          return (
            <g>
              <defs>
                <clipPath id={plotClipId}>
                  <rect x={padLeft} y={padTop} width={plotW} height={plotH} />
                </clipPath>
              </defs>
              {/* Horizontal gridlines */}
              {gridScale.ticks.map((tick) => {
                const y = gridValueToY(tick);
                const isZero = tick === 0;
                if (!chart.showGridlines && !isZero) return null;
                return (
                  <line
                    key={`grid-${tick}`}
                    x1={padLeft}
                    y1={y}
                    x2={padLeft + plotW}
                    y2={y}
                    stroke={isZero ? 'var(--fs-chart-zero, #94A3B8)' : 'var(--fs-chart-grid, #E2E8F0)'}
                    strokeWidth={isZero ? 1.2 : 1}
                  />
                );
              })}

              {/* Left Y-axis ticks */}
              {showLeftAxis &&
                leftScale.ticks.map((tick) => {
                  const y = leftValueToY(tick);
                  return (
                    <text
                      key={`lt-${tick}`}
                      x={padLeft - 8}
                      y={y + 4}
                      textAnchor="end"
                      fontSize={11}
                      fill="var(--fs-chart-muted, #64748B)"
                    >
                      {formatAxisTick(tick)}
                    </text>
                  );
                })}

              {/* Right Y-axis ticks */}
              {showRightAxis &&
                rightScale.ticks.map((tick) => {
                  const y = rightValueToY(tick);
                  return (
                    <text
                      key={`rt-${tick}`}
                      x={padLeft + plotW + 8}
                      y={y + 4}
                      textAnchor="start"
                      fontSize={11}
                      fill="var(--fs-chart-muted, #64748B)"
                    >
                      {formatAxisTick(tick)}
                    </text>
                  );
                })}

              {/* X-axis category labels */}
              {dataset.categories.map((cat, idx) => {
                if (idx % labelSkip !== 0 && idx !== numCats - 1) return null;
                const cx = padLeft + (idx + 0.5) * (plotW / Math.max(1, numCats));
                return (
                  <text
                    key={`${cat}-${idx}`}
                    x={cx}
                    y={padTop + plotH + 18}
                    textAnchor="middle"
                    fontSize={11}
                    fill="var(--fs-chart-label, #475569)"
                  >
                    {truncateLabel(cat, numCats > 8 ? 10 : 14)}
                  </text>
                );
              })}

              {/* Axis labels */}
              {showLeftAxis && chart.yLabel && (
                <text
                  x={16}
                  y={padTop + plotH / 2}
                  textAnchor="middle"
                  fontSize={11}
                  fontWeight={500}
                  fill="var(--fs-chart-label, #475569)"
                  transform={`rotate(-90 16 ${padTop + plotH / 2})`}
                >
                  {truncateLabel(chart.yLabel, 32)}
                </text>
              )}
              {showRightAxis && chart.yRightLabel && (
                <text
                  x={VB_W - 14}
                  y={padTop + plotH / 2}
                  textAnchor="middle"
                  fontSize={11}
                  fontWeight={500}
                  fill="var(--fs-chart-label, #475569)"
                  transform={`rotate(90 ${VB_W - 14} ${padTop + plotH / 2})`}
                >
                  {truncateLabel(chart.yRightLabel, 32)}
                </text>
              )}
              {chart.xLabel && (
                <text
                  x={padLeft + plotW / 2}
                  y={padTop + plotH + 38}
                  textAnchor="middle"
                  fontSize={11}
                  fontWeight={500}
                  fill="var(--fs-chart-label, #475569)"
                >
                  {truncateLabel(chart.xLabel, 48)}
                </text>
              )}

              {/* Layer 1: Areas (back) */}
              {areaSeries.map((entry) => renderLineOrArea(entry as { s: typeof entry.s; idx: number; kind: 'area' }))}

              {/* Layer 2: Columns (middle, grouped only across column-type series) */}
              {columnSeries.map((entry, colOrderIdx) => {
                const { s: series, idx: sIdx } = entry;
                const zeroY = getZeroY(series.yAxis);
                const axisScale = series.yAxis === 'right' ? rightScale : leftScale;
                return (
                  <g key={`col-${series.id ?? series.name}-${sIdx}`}>
                    {series.values.map((val, cIdx) => {
                      if (val === null) return null;
                      const groupX = padLeft + cIdx * groupW + (groupW - innerW) / 2;
                      const bx = groupX + colOrderIdx * (barW + barGap);
                      const yTop = val >= 0 ? getY(series.yAxis, val) : zeroY;
                      const yBot = val >= 0 ? zeroY : getY(series.yAxis, val);
                      const bh = Math.max(1.5, yBot - yTop);
                      const valInRange = val >= axisScale.min && val <= axisScale.max;
                      const tipY = Math.max(padTop, Math.min(padTop + plotH, val >= 0 ? yTop : yBot));
                      return (
                        <g key={`${sIdx}-${cIdx}`}>
                          <rect
                            clipPath={`url(#${plotClipId})`}
                            x={bx}
                            y={yTop}
                            width={barW}
                            height={bh}
                            rx={Math.min(3, barW / 3)}
                            fill={series.color}
                            className="cursor-pointer transition-opacity hover:opacity-80"
                            onMouseMove={() =>
                              setTip(
                                bx + barW / 2,
                                tipY,
                                dataset.categories[cIdx],
                                formatTooltipValue(val),
                                series.color,
                                numSeries > 1 ? series.name : undefined,
                                showAxisInTooltip ? (series.yAxis === 'right' ? 'Right axis' : 'Left axis') : undefined,
                              )
                            }
                          />
                          {chart.showValues && valInRange && (
                            <text
                              x={bx + barW / 2}
                              y={val >= 0 ? Math.max(padTop + 10, yTop - 5) : Math.min(padTop + plotH - 2, yBot + 12)}
                              textAnchor="middle"
                              fontSize={10}
                              fontWeight={500}
                              fill="var(--fs-chart-value, #334155)"
                              pointerEvents="none"
                            >
                              {formatAxisTick(val)}
                            </text>
                          )}
                        </g>
                      );
                    })}
                  </g>
                );
              })}

              {/* Layer 3: Lines + markers (top) */}
              {lineSeries.map((entry) => renderLineOrArea(entry as { s: typeof entry.s; idx: number; kind: 'line' }))}
            </g>
          );
        })()}

        {/* HORIZONTAL BAR / STACKED BAR */}
        {isHorizontalBar && (
          <g>
            <defs>
              <clipPath id={plotClipId}>
                <rect x={padLeft} y={padTop} width={plotW} height={plotH} />
              </clipPath>
            </defs>

            {/* Vertical gridlines & X ticks */}
            {scale.ticks.map((tick) => {
              const x = valueToX(tick);
              const isZero = tick === 0;
              return (
                <g key={tick}>
                  {(chart.showGridlines || isZero) && (
                    <line
                      x1={x}
                      y1={padTop}
                      x2={x}
                      y2={padTop + plotH}
                      stroke={isZero ? 'var(--fs-chart-zero, #94A3B8)' : 'var(--fs-chart-grid, #E2E8F0)'}
                      strokeWidth={isZero ? 1.2 : 1}
                    />
                  )}
                  <text
                    x={x}
                    y={padTop + plotH + 17}
                    textAnchor="middle"
                    fontSize={11}
                    fill="var(--fs-chart-muted, #64748B)"
                  >
                    {formatAxisTick(tick)}
                  </text>
                </g>
              );
            })}

            {chart.xLabel && (
              <text
                x={padLeft + plotW / 2}
                y={padTop + plotH + 37}
                textAnchor="middle"
                fontSize={11}
                fontWeight={500}
                fill="var(--fs-chart-label, #475569)"
              >
                {truncateLabel(chart.xLabel, 48)}
              </text>
            )}

            {/* Category labels & horizontal bars */}
            {dataset.categories.map((cat, cIdx) => {
              const groupH = plotH / Math.max(1, numCats);
              const innerH = groupH * 0.7;
              const centerY = padTop + (cIdx + 0.5) * groupH;

              if (isStackedBar) {
                const barH = Math.min(38, Math.max(6, innerH));
                const by = centerY - barH / 2;
                let posOffset = 0;
                let negOffset = 0;
                let posTotal = 0;
                let negTotal = 0;
                for (const s of dataset.series) {
                  const v = s.values[cIdx];
                  if (v === null || v === undefined || !Number.isFinite(v)) continue;
                  if (v >= 0) posTotal += v;
                  else negTotal += v;
                }
                const segments: Array<{
                  sIdx: number;
                  seriesName: string;
                  color: string;
                  val: number;
                  xLeft: number;
                  xRight: number;
                  bw: number;
                  catTotal: number;
                }> = [];
                for (let sIdx = 0; sIdx < dataset.series.length; sIdx++) {
                  const series = dataset.series[sIdx];
                  const val = series.values[cIdx];
                  if (val === null || val === undefined || !Number.isFinite(val) || val === 0) continue;
                  let startVal: number;
                  let endVal: number;
                  if (val >= 0) {
                    startVal = posOffset;
                    endVal = posOffset + val;
                    posOffset = endVal;
                  } else {
                    endVal = negOffset;
                    startVal = negOffset + val;
                    negOffset = startVal;
                  }
                  const rawLeft = valueToX(startVal);
                  const rawRight = valueToX(endVal);
                  const bw = Math.max(0, rawRight - rawLeft);
                  if (bw <= 0) continue;
                  segments.push({
                    sIdx,
                    seriesName: series.name,
                    color: series.color,
                    val,
                    xLeft: rawLeft,
                    xRight: rawRight,
                    bw,
                    catTotal: val >= 0 ? posTotal : negTotal,
                  });
                }

                const showPosTotal =
                  chart.showValues && posTotal > 0 && posTotal >= scale.min && posTotal <= scale.max;
                const showNegTotal =
                  chart.showValues && negTotal < 0 && negTotal >= scale.min && negTotal <= scale.max;

                return (
                  <g key={`${cat}-${cIdx}`}>
                    {(cIdx % labelSkip === 0 || cIdx === numCats - 1) && (
                      <text
                        x={padLeft - 8}
                        y={centerY + 4}
                        textAnchor="end"
                        fontSize={11}
                        fill="var(--fs-chart-label, #475569)"
                      >
                        {truncateLabel(cat, 15)}
                      </text>
                    )}
                    <g clipPath={`url(#${plotClipId})`}>
                      {segments.map((seg) => {
                        const visLeft = Math.max(padLeft, seg.xLeft);
                        const visRight = Math.min(padLeft + plotW, seg.xRight);
                        const visW = Math.max(0, visRight - visLeft);
                        const tipX = Math.max(padLeft, Math.min(padLeft + plotW, (seg.xLeft + seg.xRight) / 2));
                        const tipText =
                          numSeries > 1
                            ? `${formatTooltipValue(seg.val)} (total ${formatTooltipValue(seg.catTotal)})`
                            : formatTooltipValue(seg.val);
                        return (
                          <g key={`${seg.sIdx}-${cIdx}`}>
                            <rect
                              x={seg.xLeft}
                              y={by}
                              width={Math.max(1, seg.bw)}
                              height={barH}
                              fill={seg.color}
                              stroke="var(--fs-chart-bg, #FFFFFF)"
                              strokeWidth={segments.length > 1 ? 0.75 : 0}
                              className="cursor-pointer transition-opacity hover:opacity-85"
                              onMouseMove={() =>
                                setTip(
                                  tipX,
                                  by + barH / 2,
                                  cat,
                                  tipText,
                                  seg.color,
                                  numSeries > 1 ? seg.seriesName : undefined,
                                )
                              }
                            />
                            {chart.showValues && numSeries > 1 && visW >= 32 && barH >= 14 && (
                              <text
                                x={(visLeft + visRight) / 2}
                                y={by + barH / 2 + 3.5}
                                textAnchor="middle"
                                fontSize={9.5}
                                fontWeight={600}
                                fill="#FFFFFF"
                                pointerEvents="none"
                              >
                                {formatAxisTick(seg.val)}
                              </text>
                            )}
                          </g>
                        );
                      })}
                    </g>
                    {showPosTotal && (
                      <text
                        x={Math.min(VB_W - 6, valueToX(posTotal) + 5)}
                        y={centerY + 3.5}
                        textAnchor="start"
                        fontSize={10}
                        fontWeight={600}
                        fill="var(--fs-chart-value, #334155)"
                        pointerEvents="none"
                      >
                        {formatAxisTick(posTotal)}
                      </text>
                    )}
                    {showNegTotal && (
                      <text
                        x={Math.max(padLeft + 2, valueToX(negTotal) - 5)}
                        y={centerY + 3.5}
                        textAnchor="end"
                        fontSize={10}
                        fontWeight={600}
                        fill="var(--fs-chart-value, #334155)"
                        pointerEvents="none"
                      >
                        {formatAxisTick(negTotal)}
                      </text>
                    )}
                  </g>
                );
              }

              const barGap = numSeries > 1 ? 2 : 0;
              const barH = Math.max(4, (innerH - barGap * (numSeries - 1)) / Math.max(1, numSeries));

              return (
                <g key={`${cat}-${cIdx}`}>
                  {(cIdx % labelSkip === 0 || cIdx === numCats - 1) && (
                    <text
                      x={padLeft - 8}
                      y={centerY + 4}
                      textAnchor="end"
                      fontSize={11}
                      fill="var(--fs-chart-label, #475569)"
                    >
                      {truncateLabel(cat, 15)}
                    </text>
                  )}
                  {dataset.series.map((series, sIdx) => {
                    const val = series.values[cIdx];
                    if (val === null) return null;
                    const by = padTop + cIdx * groupH + (groupH - innerH) / 2 + sIdx * (barH + barGap);
                    const xLeft = val >= 0 ? zeroX : valueToX(val);
                    const xRight = val >= 0 ? valueToX(val) : zeroX;
                    const bw = Math.max(1.5, xRight - xLeft);
                    const tipX = Math.max(padLeft, Math.min(padLeft + plotW, xRight));
                    const valInRange = val >= scale.min && val <= scale.max;
                    return (
                      <g key={`${sIdx}-${cIdx}`}>
                        <rect
                          clipPath={`url(#${plotClipId})`}
                          x={xLeft}
                          y={by}
                          width={bw}
                          height={barH}
                          rx={Math.min(3, barH / 3)}
                          fill={series.color}
                          className="cursor-pointer transition-opacity hover:opacity-80"
                          onMouseMove={() =>
                            setTip(
                              tipX,
                              by + barH / 2,
                              cat,
                              formatTooltipValue(val),
                              series.color,
                              numSeries > 1 ? series.name : undefined,
                            )
                          }
                        />
                        {chart.showValues && valInRange && (
                          <text
                            x={val >= 0 ? xRight + 5 : xLeft - 5}
                            y={by + barH / 2 + 3.5}
                            textAnchor={val >= 0 ? 'start' : 'end'}
                            fontSize={10}
                            fontWeight={500}
                            fill="var(--fs-chart-value, #334155)"
                            pointerEvents="none"
                          >
                            {formatAxisTick(val)}
                          </text>
                        )}
                      </g>
                    );
                  })}
                </g>
              );
            })}
          </g>
        )}

        {/* Legend */}
        {showLegend && (() => {
          const y = VB_H - 12;
          const visible = legendItems.slice(0, 6);
          const itemW = Math.min(118, (VB_W - 40) / Math.max(1, visible.length));
          const maxChars = Math.max(6, Math.floor((itemW - 22) / 5.8));
          const totalW = itemW * visible.length;
          const startX = (VB_W - totalW) / 2;
          return (
            <g>
              {visible.map((item, idx) => {
                const x = startX + idx * itemW;
                return (
                  <g key={`${item.label}-${idx}`}>
                    {item.marker === 'line' ? (
                      <g>
                        <line
                          x1={x}
                          y1={y - 3}
                          x2={x + 12}
                          y2={y - 3}
                          stroke={item.color}
                          strokeWidth={2.5}
                          strokeLinecap="round"
                        />
                        <circle
                          cx={x + 6}
                          cy={y - 3}
                          r={2.5}
                          fill="var(--fs-chart-bg, #FFFFFF)"
                          stroke={item.color}
                          strokeWidth={1.5}
                        />
                      </g>
                    ) : (
                      <rect x={x} y={y - 8} width={10} height={10} rx={2} fill={item.color} />
                    )}
                    <text x={x + 15} y={y} fontSize={10.5} fill="var(--fs-chart-label, #475569)">
                      {truncateLabel(item.label, maxChars)}
                    </text>
                  </g>
                );
              })}
            </g>
          );
        })()}
      </svg>

      {/* Hover Tooltip */}
      {tooltip && (
        <div
          className="pointer-events-none absolute z-10 -translate-x-1/2 -translate-y-[115%] rounded-md bg-slate-900/95 px-2.5 py-1.5 text-[11px] text-white shadow-lg whitespace-nowrap"
          style={{ left: `${tooltip.xPct}%`, top: `${tooltip.yPct}%` }}
        >
          <div className="flex items-center gap-1.5 font-medium">
            <span
              className="h-2 w-2 rounded-sm shrink-0"
              style={{ backgroundColor: tooltip.color }}
            />
            <span>{tooltip.label}</span>
          </div>
          <div className="mt-0.5 text-slate-300 tabular-nums">
            {tooltip.seriesName ? `${tooltip.seriesName}: ` : ''}
            <span className="font-semibold text-white">{tooltip.valueText}</span>
            {tooltip.axisTag && (
              <span className="ml-1.5 text-[10px] text-slate-400">· {tooltip.axisTag}</span>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
