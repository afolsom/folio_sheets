import React, { useMemo, useState } from 'react';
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

  const scale = useMemo(
    () => computeNiceAxisScale(dataset.minValue, dataset.maxValue, 5),
    [dataset.minValue, dataset.maxValue],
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
  const showLegend =
    chart.showLegend && (isPie ? pieData.slices.length > 0 : dataset.series.length > 0);

  const titleOffset = chart.title.trim() ? 38 : 16;
  const legendItems = isPie
    ? pieData.slices.slice(0, 12).map((s) => ({ label: s.label, color: s.color }))
    : dataset.series.map((s) => ({ label: s.name, color: s.color }));

  const padLeft = chart.type === 'bar' ? 112 : chart.yLabel ? 72 : 56;
  const padRight = chart.type === 'bar' ? 38 : 24;
  const padTop = titleOffset + 12;
  const padBottom = (chart.xLabel ? 58 : 42) + (showLegend ? 28 : 4);
  const plotW = VB_W - padLeft - padRight;
  const plotH = VB_H - padTop - padBottom;

  const span = Math.max(1e-9, scale.max - scale.min);
  const valueToY = (v: number) => padTop + plotH - ((v - scale.min) / span) * plotH;
  const valueToX = (v: number) => padLeft + ((v - scale.min) / span) * plotW;
  const zeroY = valueToY(Math.max(scale.min, Math.min(scale.max, 0)));
  const zeroX = valueToX(Math.max(scale.min, Math.min(scale.max, 0)));

  const numCats = dataset.categories.length;
  const numSeries = dataset.series.length;
  const labelSkip = Math.max(1, Math.ceil(numCats / (chart.type === 'bar' ? 14 : 10)));

  const setTip = (
    svgX: number,
    svgY: number,
    label: string,
    valueText: string,
    color: string,
    seriesName?: string,
  ) => {
    setTooltip({
      xPct: Math.max(12, Math.min(88, (svgX / VB_W) * 100)),
      yPct: Math.max(10, Math.min(86, (svgY / VB_H) * 100)),
      label,
      seriesName,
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

        {/* VERTICAL COLUMN / LINE / AREA */}
        {(chart.type === 'column' || chart.type === 'line' || chart.type === 'area') && (
          <g>
            {/* Horizontal gridlines & Y ticks */}
            {scale.ticks.map((tick) => {
              const y = valueToY(tick);
              const isZero = tick === 0;
              return (
                <g key={tick}>
                  {(chart.showGridlines || isZero) && (
                    <line
                      x1={padLeft}
                      y1={y}
                      x2={padLeft + plotW}
                      y2={y}
                      stroke={isZero ? 'var(--fs-chart-zero, #94A3B8)' : 'var(--fs-chart-grid, #E2E8F0)'}
                      strokeWidth={isZero ? 1.2 : 1}
                    />
                  )}
                  <text
                    x={padLeft - 8}
                    y={y + 4}
                    textAnchor="end"
                    fontSize={11}
                    fill="var(--fs-chart-muted, #64748B)"
                  >
                    {formatAxisTick(tick)}
                  </text>
                </g>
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
            {chart.yLabel && (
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

            {/* Column bars */}
            {chart.type === 'column' && (() => {
              const groupW = plotW / Math.max(1, numCats);
              const innerW = groupW * 0.72;
              const barGap = numSeries > 1 ? 3 : 0;
              const barW = Math.max(4, (innerW - barGap * (numSeries - 1)) / Math.max(1, numSeries));
              return dataset.series.map((series, sIdx) => (
                <g key={series.name}>
                  {series.values.map((val, cIdx) => {
                    if (val === null) return null;
                    const groupX = padLeft + cIdx * groupW + (groupW - innerW) / 2;
                    const bx = groupX + sIdx * (barW + barGap);
                    const yTop = val >= 0 ? valueToY(val) : zeroY;
                    const yBot = val >= 0 ? zeroY : valueToY(val);
                    const bh = Math.max(1.5, yBot - yTop);
                    return (
                      <g key={`${sIdx}-${cIdx}`}>
                        <rect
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
                              yTop,
                              dataset.categories[cIdx],
                              formatTooltipValue(val),
                              series.color,
                              numSeries > 1 ? series.name : undefined,
                            )
                          }
                        />
                        {chart.showValues && (
                          <text
                            x={bx + barW / 2}
                            y={val >= 0 ? yTop - 5 : yBot + 12}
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
              ));
            })()}

            {/* Line & Area series */}
            {(chart.type === 'line' || chart.type === 'area') &&
              dataset.series.map((series, sIdx) => {
                const points = series.values
                  .map((val, cIdx) => {
                    if (val === null) return null;
                    return {
                      x: padLeft + (cIdx + 0.5) * (plotW / Math.max(1, numCats)),
                      y: valueToY(val),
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
                  chart.type === 'area'
                    ? `${linePath} L ${points[points.length - 1].x} ${zeroY} L ${points[0].x} ${zeroY} Z`
                    : '';

                return (
                  <g key={`${series.name}-${sIdx}`}>
                    {chart.type === 'area' && (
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
                      <g key={i}>
                        <circle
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
                              p.y,
                              p.cat,
                              formatTooltipValue(p.val),
                              series.color,
                              numSeries > 1 ? series.name : undefined,
                            )
                          }
                        />
                        {chart.showValues && (
                          <text
                            x={p.x}
                            y={p.y - 9}
                            textAnchor="middle"
                            fontSize={10}
                            fontWeight={500}
                            fill="var(--fs-chart-value, #334155)"
                            pointerEvents="none"
                          >
                            {formatAxisTick(p.val)}
                          </text>
                        )}
                      </g>
                    ))}
                  </g>
                );
              })}
          </g>
        )}

        {/* HORIZONTAL BAR */}
        {chart.type === 'bar' && (
          <g>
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
              const barGap = numSeries > 1 ? 2 : 0;
              const barH = Math.max(4, (innerH - barGap * (numSeries - 1)) / Math.max(1, numSeries));
              const centerY = padTop + (cIdx + 0.5) * groupH;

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
                    return (
                      <g key={`${sIdx}-${cIdx}`}>
                        <rect
                          x={xLeft}
                          y={by}
                          width={bw}
                          height={barH}
                          rx={Math.min(3, barH / 3)}
                          fill={series.color}
                          className="cursor-pointer transition-opacity hover:opacity-80"
                          onMouseMove={() =>
                            setTip(
                              xRight,
                              by + barH / 2,
                              cat,
                              formatTooltipValue(val),
                              series.color,
                              numSeries > 1 ? series.name : undefined,
                            )
                          }
                        />
                        {chart.showValues && (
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
          const itemW = Math.min(110, (VB_W - 40) / Math.max(1, visible.length));
          const totalW = itemW * visible.length;
          const startX = (VB_W - totalW) / 2;
          return (
            <g>
              {visible.map((item, idx) => {
                const x = startX + idx * itemW;
                return (
                  <g key={`${item.label}-${idx}`}>
                    <rect x={x} y={y - 8} width={10} height={10} rx={2} fill={item.color} />
                    <text x={x + 14} y={y} fontSize={10.5} fill="var(--fs-chart-label, #475569)">
                      {truncateLabel(item.label, 12)}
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
          </div>
        </div>
      )}
    </div>
  );
};
