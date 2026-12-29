import React, { useEffect, useState } from 'react';
import type { SheetChart } from '../spreadsheet/types';

interface ChartXAxisBoundsProps {
  draft: SheetChart;
  onChange: React.Dispatch<React.SetStateAction<SheetChart>>;
  idPrefix: string;
}

function parseOptionalNumber(raw: string): number | undefined {
  const trimmed = raw.trim();
  if (trimmed === '' || trimmed === '-' || trimmed === '.' || trimmed === '-.') {
    return undefined;
  }
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : undefined;
}

export const ChartXAxisBounds: React.FC<ChartXAxisBoundsProps> = ({
  draft,
  onChange,
  idPrefix,
}) => {
  const isHorizontalBar = draft.type === 'bar' || draft.type === 'stacked-bar';
  const [minText, setMinText] = useState<string>(() =>
    typeof draft.xAxisMin === 'number' && Number.isFinite(draft.xAxisMin)
      ? String(draft.xAxisMin)
      : '',
  );
  const [maxText, setMaxText] = useState<string>(() =>
    typeof draft.xAxisMax === 'number' && Number.isFinite(draft.xAxisMax)
      ? String(draft.xAxisMax)
      : '',
  );

  // Sync text inputs when switching charts or when draft bounds are cleared/reset externally
  useEffect(() => {
    const extMin =
      typeof draft.xAxisMin === 'number' && Number.isFinite(draft.xAxisMin)
        ? String(draft.xAxisMin)
        : '';
    setMinText((prev) => {
      const parsedPrev = parseOptionalNumber(prev);
      if (parsedPrev === draft.xAxisMin) return prev;
      return extMin;
    });
  }, [draft.id, draft.xAxisMin]);

  useEffect(() => {
    const extMax =
      typeof draft.xAxisMax === 'number' && Number.isFinite(draft.xAxisMax)
        ? String(draft.xAxisMax)
        : '';
    setMaxText((prev) => {
      const parsedPrev = parseOptionalNumber(prev);
      if (parsedPrev === draft.xAxisMax) return prev;
      return extMax;
    });
  }, [draft.id, draft.xAxisMax]);

  const hasAnyBound = draft.xAxisMin !== undefined || draft.xAxisMax !== undefined || minText !== '' || maxText !== '';
  const invalidBounds =
    typeof draft.xAxisMin === 'number' &&
    typeof draft.xAxisMax === 'number' &&
    (isHorizontalBar ? draft.xAxisMin >= draft.xAxisMax : draft.xAxisMin > draft.xAxisMax);

  const handleMinChange = (value: string) => {
    setMinText(value);
    const parsed = parseOptionalNumber(value);
    onChange((prev) => {
      if (parsed === undefined) {
        if (prev.xAxisMin === undefined) return prev;
        const { xAxisMin: _omit, ...rest } = prev;
        void _omit;
        return rest;
      }
      return { ...prev, xAxisMin: parsed };
    });
  };

  const handleMaxChange = (value: string) => {
    setMaxText(value);
    const parsed = parseOptionalNumber(value);
    onChange((prev) => {
      if (parsed === undefined) {
        if (prev.xAxisMax === undefined) return prev;
        const { xAxisMax: _omit, ...rest } = prev;
        void _omit;
        return rest;
      }
      return { ...prev, xAxisMax: parsed };
    });
  };

  const handleReset = () => {
    setMinText('');
    setMaxText('');
    onChange((prev) => {
      if (prev.xAxisMin === undefined && prev.xAxisMax === undefined) return prev;
      const { xAxisMin: _omitMin, xAxisMax: _omitMax, ...rest } = prev;
      void _omitMin;
      void _omitMax;
      return rest;
    });
  };

  return (
    <div className="col-span-2 mt-1">
      <div className="flex items-center justify-between mb-1">
        <span className="text-[11px] font-medium text-slate-500">X-axis range</span>
        {hasAnyBound && (
          <button
            type="button"
            onClick={handleReset}
            className="text-[10px] font-medium text-[#0D6E52] hover:underline cursor-pointer"
          >
            Reset to auto
          </button>
        )}
      </div>
      <div className="grid grid-cols-2 gap-2">
        <div>
          <label
            htmlFor={`${idPrefix}-xmin`}
            className="sr-only"
          >
            X-axis min
          </label>
          <input
            id={`${idPrefix}-xmin`}
            type="text"
            inputMode="decimal"
            value={minText}
            onChange={(e) => handleMinChange(e.target.value)}
            placeholder="Min (auto)"
            className={`w-full rounded-lg border bg-slate-50/70 px-2 py-1 text-base sm:text-xs tabular-nums text-slate-900 outline-none focus:bg-white ${
              invalidBounds
                ? 'border-red-400 focus:border-red-500'
                : 'border-slate-200 focus:border-[#0D6E52]'
            }`}
          />
        </div>
        <div>
          <label
            htmlFor={`${idPrefix}-xmax`}
            className="sr-only"
          >
            X-axis max
          </label>
          <input
            id={`${idPrefix}-xmax`}
            type="text"
            inputMode="decimal"
            value={maxText}
            onChange={(e) => handleMaxChange(e.target.value)}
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
        <p className="mt-1 text-[10px] text-red-600">
          {isHorizontalBar
            ? 'X-axis min must be less than max.'
            : 'X-axis min must be less than or equal to max.'}
        </p>
      ) : (
        <p className="mt-1 text-[10px] text-slate-400">
          {isHorizontalBar
            ? 'Set numeric bounds to zoom the horizontal value axis.'
            : 'Filters numeric categories, or 1-based position for text labels.'}
        </p>
      )}
    </div>
  );
};
