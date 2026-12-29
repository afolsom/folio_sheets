import React, { useEffect, useState } from 'react';
import type { SheetChart } from '../spreadsheet/types';

function parseOptionalNumber(raw: string): number | undefined {
  const trimmed = raw.trim();
  if (trimmed === '' || trimmed === '-' || trimmed === '.' || trimmed === '-.') {
    return undefined;
  }
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : undefined;
}

interface AxisBoundsControlProps {
  idPrefix: string;
  label: string;
  minValue?: number;
  maxValue?: number;
  chartId: string;
  strictOrder: boolean;
  helperText: string;
  errorText: string;
  onChangeMin: (val: number | undefined) => void;
  onChangeMax: (val: number | undefined) => void;
  onReset: () => void;
}

const AxisBoundsControl: React.FC<AxisBoundsControlProps> = ({
  idPrefix,
  label,
  minValue,
  maxValue,
  chartId,
  strictOrder,
  helperText,
  errorText,
  onChangeMin,
  onChangeMax,
  onReset,
}) => {
  const [minText, setMinText] = useState<string>(() =>
    typeof minValue === 'number' && Number.isFinite(minValue) ? String(minValue) : '',
  );
  const [maxText, setMaxText] = useState<string>(() =>
    typeof maxValue === 'number' && Number.isFinite(maxValue) ? String(maxValue) : '',
  );

  // Sync text inputs when switching charts or when draft bounds are cleared/reset externally
  useEffect(() => {
    const extMin = typeof minValue === 'number' && Number.isFinite(minValue) ? String(minValue) : '';
    setMinText((prev) => {
      const parsedPrev = parseOptionalNumber(prev);
      if (parsedPrev === minValue) return prev;
      return extMin;
    });
  }, [chartId, minValue]);

  useEffect(() => {
    const extMax = typeof maxValue === 'number' && Number.isFinite(maxValue) ? String(maxValue) : '';
    setMaxText((prev) => {
      const parsedPrev = parseOptionalNumber(prev);
      if (parsedPrev === maxValue) return prev;
      return extMax;
    });
  }, [chartId, maxValue]);

  const hasAnyBound =
    minValue !== undefined || maxValue !== undefined || minText !== '' || maxText !== '';
  const invalidBounds =
    typeof minValue === 'number' &&
    typeof maxValue === 'number' &&
    (strictOrder ? minValue >= maxValue : minValue > maxValue);

  return (
    <div className="col-span-2 mt-1">
      <div className="flex items-center justify-between mb-1">
        <span className="text-[11px] font-medium text-slate-500">{label}</span>
        {hasAnyBound && (
          <button
            type="button"
            onClick={() => {
              setMinText('');
              setMaxText('');
              onReset();
            }}
            className="text-[10px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
          >
            Reset to auto
          </button>
        )}
      </div>
      <div className="grid grid-cols-2 gap-2">
        <div>
          <label htmlFor={`${idPrefix}-min`} className="sr-only">
            {label} min
          </label>
          <input
            id={`${idPrefix}-min`}
            type="text"
            inputMode="decimal"
            value={minText}
            onChange={(e) => {
              const value = e.target.value;
              setMinText(value);
              onChangeMin(parseOptionalNumber(value));
            }}
            placeholder="Min (auto)"
            className={`w-full rounded-lg border bg-slate-50/70 px-2 py-1 text-base sm:text-xs tabular-nums text-slate-900 outline-none focus:bg-white ${
              invalidBounds
                ? 'border-red-400 focus:border-red-500'
                : 'border-slate-200 focus:border-[#0D6E52]'
            }`}
          />
        </div>
        <div>
          <label htmlFor={`${idPrefix}-max`} className="sr-only">
            {label} max
          </label>
          <input
            id={`${idPrefix}-max`}
            type="text"
            inputMode="decimal"
            value={maxText}
            onChange={(e) => {
              const value = e.target.value;
              setMaxText(value);
              onChangeMax(parseOptionalNumber(value));
            }}
            placeholder="Max (auto)"
            className={`w-full rounded-lg border bg-slate-50/70 px-2 py-1 text-base sm:text-xs tabular-nums text-slate-900 outline-none focus:bg-white ${
              invalidBounds
                ? 'border-red-400 focus:border-red-500'
                : 'border-slate-200 focus:border-[#0D6E52]'
            }`}
          />
        </div>
      </div>
      {invalidBounds ? (
        <p className="mt-1 text-[10px] text-red-600">{errorText}</p>
      ) : (
        <p className="mt-1 text-[10px] text-slate-400">{helperText}</p>
      )}
    </div>
  );
};

interface ChartYAxisBoundsProps {
  draft: SheetChart;
  hasRightAxis: boolean;
  onChange: React.Dispatch<React.SetStateAction<SheetChart>>;
  idPrefix: string;
}

export const ChartYAxisBounds: React.FC<ChartYAxisBoundsProps> = ({
  draft,
  hasRightAxis,
  onChange,
  idPrefix,
}) => {
  return (
    <>
      <AxisBoundsControl
        idPrefix={`${idPrefix}-y`}
        label={hasRightAxis ? 'Left Y-axis range' : 'Y-axis range'}
        minValue={draft.yAxisMin}
        maxValue={draft.yAxisMax}
        chartId={draft.id}
        strictOrder
        helperText="Set numeric bounds to zoom the vertical value axis."
        errorText="Y-axis min must be less than max."
        onChangeMin={(parsed) =>
          onChange((prev) => {
            if (parsed === undefined) {
              if (prev.yAxisMin === undefined) return prev;
              const { yAxisMin: _omit, ...rest } = prev;
              void _omit;
              return rest;
            }
            return { ...prev, yAxisMin: parsed };
          })
        }
        onChangeMax={(parsed) =>
          onChange((prev) => {
            if (parsed === undefined) {
              if (prev.yAxisMax === undefined) return prev;
              const { yAxisMax: _omit, ...rest } = prev;
              void _omit;
              return rest;
            }
            return { ...prev, yAxisMax: parsed };
          })
        }
        onReset={() =>
          onChange((prev) => {
            if (prev.yAxisMin === undefined && prev.yAxisMax === undefined) return prev;
            const { yAxisMin: _omitMin, yAxisMax: _omitMax, ...rest } = prev;
            void _omitMin;
            void _omitMax;
            return rest;
          })
        }
      />
      {hasRightAxis && (
        <AxisBoundsControl
          idPrefix={`${idPrefix}-yright`}
          label="Right Y-axis range"
          minValue={draft.yRightAxisMin}
          maxValue={draft.yRightAxisMax}
          chartId={draft.id}
          strictOrder
          helperText="Set numeric bounds for the secondary right Y-axis."
          errorText="Right Y-axis min must be less than max."
          onChangeMin={(parsed) =>
            onChange((prev) => {
              if (parsed === undefined) {
                if (prev.yRightAxisMin === undefined) return prev;
                const { yRightAxisMin: _omit, ...rest } = prev;
                void _omit;
                return rest;
              }
              return { ...prev, yRightAxisMin: parsed };
            })
          }
          onChangeMax={(parsed) =>
            onChange((prev) => {
              if (parsed === undefined) {
                if (prev.yRightAxisMax === undefined) return prev;
                const { yRightAxisMax: _omit, ...rest } = prev;
                void _omit;
                return rest;
              }
              return { ...prev, yRightAxisMax: parsed };
            })
          }
          onReset={() =>
            onChange((prev) => {
              if (prev.yRightAxisMin === undefined && prev.yRightAxisMax === undefined) {
                return prev;
              }
              const { yRightAxisMin: _omitMin, yRightAxisMax: _omitMax, ...rest } = prev;
              void _omitMin;
              void _omitMax;
              return rest;
            })
          }
        />
      )}
    </>
  );
};
