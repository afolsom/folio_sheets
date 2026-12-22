import {
  BookOpen,
  Check,
  Code2,
  Copy,
  Keyboard,
  Search,
  Sparkles,
  X,
} from 'lucide-react';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  FORMULA_DOCS,
  type FormulaCategory,
  type FormulaDoc,
  formatParamSignature,
} from '../spreadsheet/formulaDocs';
import { KeyboardShortcutsContent } from './KeyboardShortcutsModal';

export type DocsTab = 'features' | 'functions' | 'shortcuts';

interface FeatureGuide {
  id: string;
  title: string;
  category: string;
  summary: string;
  steps: string[];
  tips?: string[];
}

const FEATURE_GUIDES: FeatureGuide[] = [
  {
    id: 'data-entry',
    title: 'Data Entry Launcher',
    category: 'Data Entry',
    summary:
      'Jump straight into adding records from the sidebar without hunting through menus.',
    steps: [
      'Click the green Data Entry button near the top of the file sidebar.',
      'Choose Table Forms to open the Add Row form for your active or first structured table (or Create Table if none exist yet).',
      'Choose SQLite Editor to open or create a SQLite database, edit rows directly, or pull query results into a worksheet.',
    ],
    tips: [
      'Each option shows your live table or database status so you can pick the right workflow in one click.',
    ],
  },
  {
    id: 'structured-tables',
    title: 'Structured Tables & Forms',
    category: 'Tables',
    summary:
      'Turn any range into a named table with form-based row entry, dropdown value lists, and automatic expansion.',
    steps: [
      'Click the Table button in the toolbar (or Data Entry in the sidebar) to create a table via form or convert the selected cell range.',
      'Use Add Row to enter records cleanly. Columns with existing values automatically present a dropdown so entries stay consistent—switch to "Type custom" anytime to add a new value.',
      'Use Add Field to append a column, or click inside a table header row and press the small + button on its right edge to quickly add a column right on the sheet.',
      'Open Manage to rename tables (which updates structured formula references across all sheets), adjust range, change styles, toggle banded rows or totals, or convert back to a normal range.',
    ],
    tips: [
      'Typing, pasting, or autofilling directly beneath a table (when no totals row is enabled) automatically extends the table range to include the new rows.',
      'Deleting a single column inside a table preserves the table and removes only that column’s field.',
    ],
  },
  {
    id: 'calculated-fields',
    title: 'Calculated Fields',
    category: 'Tables',
    summary:
      'Mark table columns as calculated so forms skip them and formulas automatically carry down to new rows.',
    steps: [
      'When adding a column in Table → Add Field, check "Calculated field (skip in data entry form)" and optionally enter a starter formula (for example =B2*C2).',
      'For an existing column, open Table → Manage, toggle "Mark calculated" next to the field, review or edit the formula template, and click Apply down to fill existing rows.',
      'In the Add Row form, calculated fields appear as a read-only fx preview showing the exact formula that will be generated for the next row.',
    ],
    tips: [
      'Whenever you add a row via the form, quick-add, or by entering data below a table, formulas shift relative row references automatically.',
      'Editing a formula directly inside a calculated column on the grid updates its template for future rows.',
    ],
  },
  {
    id: 'sqlite-editor',
    title: 'SQLite Database Editor',
    category: 'Data Entry',
    summary:
      'Work with real SQLite .db / .sqlite files offline right in the browser and sync results into sheets.',
    steps: [
      'Click SQLite in the toolbar (or Data Entry → SQLite Editor in the sidebar) to connect a local database file, open one from your workspace, or create a new database.',
      'Browse tables, edit records, or run custom SQL queries inside the editor.',
      'Insert query results into the active sheet or a new sheet as a structured table so formulas and charts can reference them.',
    ],
    tips: [
      'Tables created from SQLite queries remember their source query so you can refresh them in place later.',
    ],
  },
  {
    id: 'formulas-refs',
    title: 'Formulas & Structured References',
    category: 'Formulas',
    summary:
      'Write spreadsheet formulas with live autocomplete, argument hints, click-to-pick references, dynamic arrays, and Table[Field] notation.',
    steps: [
      'Start any cell with = to launch function autocomplete and live argument signatures.',
      'While editing a formula, click or drag cells on the grid to insert their A1 references without losing focus.',
      'Reference structured table columns by name using TableName[FieldName] (for example =SUM(Sales[Amount])). Copy references directly from Table → Manage.',
    ],
    tips: [
      'Click any function name in the autocomplete popup or signature bar to jump straight to its full entry in the Functions tab.',
      'Dynamic array functions such as FILTER, SORT, UNIQUE, and SEQUENCE automatically spill into adjacent empty cells.',
    ],
  },
  {
    id: 'dates-timestamps',
    title: 'Dates, Timestamps & Date Picker',
    category: 'Formatting',
    summary:
      'Format cells as dates, date & time, or timestamps with quick entry shortcuts and an in-cell date picker.',
    steps: [
      'Select cells, rows, or columns and choose Date, Date & Time, or Timestamp from the number format menu in the toolbar.',
      'Double-click any date-formatted cell to open the visual date picker and select or adjust the value.',
      'Press Ctrl+; (Cmd+; on Mac) to insert today’s date, or Ctrl+Shift+; to insert the current time.',
    ],
  },
  {
    id: 'filtering-sorting',
    title: 'Filtering & Sorting',
    category: 'Analysis',
    summary:
      'Filter ranges without shifting the grid down, and sort columns cleanly in ascending or descending order.',
    steps: [
      'Select a range or click inside a table, then click Filter in the toolbar to enable per-column filter popovers.',
      'When filtering is active, the Filter toolbar button displays the filtered range and active column filter count without adding extra banner rows above the grid.',
      'Click any header filter icon to pick specific values, or use the Sort controls in the toolbar to reorder rows.',
    ],
  },
  {
    id: 'rows-cols-context',
    title: 'Multi-Row/Column Selection & Context Menus',
    category: 'Editing',
    summary:
      'Select multiple rows or columns at once, resize cleanly on mouse or touch, and use right-click menus across the entire workspace.',
    steps: [
      'Click row numbers or column letters to select entire rows or columns. Use Shift+Click for ranges, Ctrl/Cmd+Click to toggle individual headers, or drag across headers.',
      'Drag the border between headers (mouse or touch) to resize row heights or column widths without jumping horizontally.',
      'Right-click cells, column or row headers, the top-left corner, worksheet tabs, floating charts, or sidebar files and folders for context-aware actions.',
    ],
    tips: [
      'Multi-row and multi-column selections apply formatting and delete commands across all selected headers at once.',
    ],
  },
  {
    id: 'charts',
    title: 'Charts & Floating Visuals',
    category: 'Visuals',
    summary:
      'Create interactive charts directly over your spreadsheet and arrange them freely.',
    steps: [
      'Select a data range (or click inside a contiguous data region) and click Charts in the toolbar.',
      'Choose from column, bar, line, area, pie, donut, or scatter charts and customize titles, legends, colors, gridlines, and data labels.',
      'Drag chart cards anywhere on the canvas, resize them from the corner handle, or right-click a chart to edit, duplicate, or delete it.',
    ],
  },
  {
    id: 'sheets-workspace',
    title: 'Worksheets, Split Screen & Offline Sync',
    category: 'Workspace',
    summary:
      'Organize workbooks with draggable sheet tabs, side-by-side split view, local folder sync, and offline PWA support.',
    steps: [
      'Drag bottom worksheet tabs left or right on desktop—or press and hold briefly on touch screens—to reorder them. Right-click a tab to rename, duplicate, add, or delete.',
      'Drag any spreadsheet file from the sidebar onto the left or right edge of the canvas to open two workbooks side by side.',
      'Use the root folder switcher at the top of the sidebar to keep files in the offline Browser Workspace or connect up to 5 local disk folders (Chrome and Edge).',
    ],
    tips: [
      'All workbooks and calculations run locally with no account required, and the app can be installed for offline use.',
    ],
  },
];

const CATEGORIES: Array<'All' | FormulaCategory> = [
  'All',
  'Dynamic Array',
  'Logical',
  'Math',
  'Stats',
  'Text',
  'Date',
  'Lookup',
];

const SORTED_DOCS: FormulaDoc[] = [...FORMULA_DOCS].sort((a, b) => a.name.localeCompare(b.name));

interface FunctionDocsModalProps {
  open: boolean;
  /** Optional tab to open initially (defaults to 'functions') */
  initialTab?: DocsTab;
  /** Optional function name to jump straight to when opening */
  initialFunctionName?: string | null;
  /** True when the user is currently editing a formula/cell (hides overwrite Insert button) */
  isEditing?: boolean;
  onInsertExample?: (example: string) => void;
  onClose: () => void;
}

export const FunctionDocsModal: React.FC<FunctionDocsModalProps> = ({
  open,
  initialTab,
  initialFunctionName,
  isEditing = false,
  onInsertExample,
  onClose,
}) => {
  const [activeTab, setActiveTab] = useState<DocsTab>(initialTab ?? 'functions');

  // Features tab state
  const [featureSearch, setFeatureSearch] = useState('');
  const [selectedFeatureId, setSelectedFeatureId] = useState<string>(
    FEATURE_GUIDES[0]?.id ?? 'data-entry',
  );
  const [mobileShowFeatureDetail, setMobileShowFeatureDetail] = useState(false);

  // Functions tab state
  const [search, setSearch] = useState('');
  const [category, setCategory] = useState<'All' | FormulaCategory>('All');
  const [selectedName, setSelectedName] = useState<string>(FORMULA_DOCS[0]?.name ?? 'IF');
  const [copied, setCopied] = useState(false);
  const [mobileShowDetail, setMobileShowDetail] = useState(false);

  const searchInputRef = useRef<HTMLInputElement>(null);
  const featureSearchRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);

  // Sync tab & selection whenever modal opens (or caller switches tab/function)
  useEffect(() => {
    if (!open) return;
    setCopied(false);

    const targetTab: DocsTab = initialTab ?? 'functions';
    setActiveTab(targetTab);

    if (initialFunctionName) {
      const target = SORTED_DOCS.find(
        (d) => d.name.toUpperCase() === initialFunctionName.toUpperCase(),
      );
      if (target) {
        setSearch('');
        setCategory('All');
        setSelectedName(target.name);
        setMobileShowDetail(true);
        return;
      }
    }

    setMobileShowDetail(false);
    setMobileShowFeatureDetail(false);

    const t = window.setTimeout(() => {
      if (targetTab === 'functions') searchInputRef.current?.focus();
      else if (targetTab === 'features') featureSearchRef.current?.focus();
    }, 30);
    return () => window.clearTimeout(t);
  }, [open, initialTab, initialFunctionName]);

  // Capture Escape so closing docs never cancels an active formula edit behind it
  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => document.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose]);

  const filteredFeatures = useMemo(() => {
    const q = featureSearch.trim().toLowerCase();
    if (!q) return FEATURE_GUIDES;
    return FEATURE_GUIDES.filter(
      (g) =>
        g.title.toLowerCase().includes(q) ||
        g.category.toLowerCase().includes(q) ||
        g.summary.toLowerCase().includes(q) ||
        g.steps.some((s) => s.toLowerCase().includes(q)) ||
        (g.tips?.some((t) => t.toLowerCase().includes(q)) ?? false),
    );
  }, [featureSearch]);

  const activeFeature = useMemo(
    () => filteredFeatures.find((g) => g.id === selectedFeatureId) ?? filteredFeatures[0],
    [filteredFeatures, selectedFeatureId],
  );

  const filteredDocs = useMemo(() => {
    const q = search.trim().toLowerCase();
    return SORTED_DOCS.filter((fn) => {
      if (category !== 'All' && fn.category !== category) return false;
      if (!q) return true;
      if (fn.name.toLowerCase().includes(q)) return true;
      if (fn.category.toLowerCase().includes(q)) return true;
      if (fn.summary.toLowerCase().includes(q)) return true;
      if (fn.example.toLowerCase().includes(q)) return true;
      return fn.params.some(
        (p) => p.name.toLowerCase().includes(q) || p.desc.toLowerCase().includes(q),
      );
    });
  }, [search, category]);

  const activeDoc: FormulaDoc | undefined = useMemo(() => {
    const found = filteredDocs.find((d) => d.name === selectedName);
    return found ?? filteredDocs[0];
  }, [filteredDocs, selectedName]);

  // Scroll selected function into view in the sidebar list
  useEffect(() => {
    if (!open || activeTab !== 'functions' || !activeDoc || !listRef.current) return;
    const btn = listRef.current.querySelector(
      `[data-doc-fn="${activeDoc.name}"]`,
    ) as HTMLElement | null;
    if (btn) {
      btn.scrollIntoView({ block: 'nearest' });
    }
  }, [open, activeTab, activeDoc]);

  // Reset copy feedback when switching functions
  useEffect(() => {
    setCopied(false);
  }, [activeDoc?.name]);

  if (!open) return null;

  const handleCopyExample = async () => {
    if (!activeDoc) return;
    try {
      await navigator.clipboard.writeText(activeDoc.example);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1600);
    } catch {
      // Fallback ignored in restricted contexts
    }
  };

  const subtitle =
    activeTab === 'features'
      ? `${filteredFeatures.length} of ${FEATURE_GUIDES.length} feature guides`
      : activeTab === 'functions'
        ? `${filteredDocs.length} of ${FORMULA_DOCS.length} functions`
        : 'Keyboard navigation, editing, and formatting shortcuts';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onClick={onClose}
    >
      <div
        role="dialog"
        aria-modal="true"
        aria-labelledby="documentation-modal-title"
        className="flex h-[88vh] sm:h-[82vh] max-h-[760px] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-slate-200 bg-slate-50/70 px-4 py-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] text-[#0D6E52]">
              <BookOpen className="h-4 w-4" />
            </div>
            <div className="min-w-0">
              <h2 id="documentation-modal-title" className="text-sm font-semibold text-slate-900">
                Documentation
              </h2>
              <p className="text-[11px] text-slate-500 tabular-nums truncate">{subtitle}</p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close documentation"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Navigation Tabs */}
        <div
          role="tablist"
          aria-label="Documentation sections"
          className="flex items-center gap-1 overflow-x-auto border-b border-slate-200 bg-slate-50/80 px-4 pt-2 shrink-0"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'functions'}
            onClick={() => setActiveTab('functions')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              activeTab === 'functions'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Code2 className="h-3.5 w-3.5" />
            Functions
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'features'}
            onClick={() => setActiveTab('features')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              activeTab === 'features'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Sparkles className="h-3.5 w-3.5" />
            Features
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeTab === 'shortcuts'}
            onClick={() => setActiveTab('shortcuts')}
            className={`inline-flex shrink-0 items-center gap-1.5 whitespace-nowrap rounded-t-md border-b-2 px-3 py-2 text-xs font-medium transition-colors cursor-pointer ${
              activeTab === 'shortcuts'
                ? 'border-[#0D6E52] bg-white text-[#065F46]'
                : 'border-transparent text-slate-600 hover:text-slate-900'
            }`}
          >
            <Keyboard className="h-3.5 w-3.5" />
            Shortcuts
          </button>
        </div>

        {/* ---------------- TAB: FEATURES ---------------- */}
        {activeTab === 'features' && (
          <>
            <div className="border-b border-slate-200 bg-white px-4 py-2.5 shrink-0">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  ref={featureSearchRef}
                  type="text"
                  value={featureSearch}
                  onChange={(e) => {
                    setFeatureSearch(e.target.value);
                    setMobileShowFeatureDetail(false);
                  }}
                  placeholder="Search features and instructions…"
                  className="w-full rounded-lg border border-slate-200 bg-slate-50/70 py-1.5 pl-8 pr-8 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 outline-none focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-[#0D6E52]/15"
                />
                {featureSearch && (
                  <button
                    type="button"
                    onClick={() => setFeatureSearch('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                    aria-label="Clear feature search"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            </div>

            <div className="flex flex-1 min-h-0 overflow-hidden">
              <div
                className={`${
                  mobileShowFeatureDetail ? 'hidden sm:block' : 'block'
                } w-full sm:w-64 shrink-0 overflow-y-auto border-r border-slate-200 bg-slate-50/40 p-1.5 grid-scroll`}
              >
                {filteredFeatures.length === 0 ? (
                  <div className="px-3 py-8 text-center text-xs text-slate-500">
                    No features match “{featureSearch}”.
                  </div>
                ) : (
                  <ul className="space-y-0.5">
                    {filteredFeatures.map((guide) => {
                      const isActive = activeFeature?.id === guide.id;
                      return (
                        <li key={guide.id}>
                          <button
                            type="button"
                            onClick={() => {
                              setSelectedFeatureId(guide.id);
                              setMobileShowFeatureDetail(true);
                            }}
                            className={`flex w-full items-center justify-between gap-2 rounded-lg px-2.5 py-2 sm:py-1.5 text-left transition-colors cursor-pointer ${
                              isActive
                                ? 'bg-[#ECFDF5] text-[#065F46]'
                                : 'text-slate-700 hover:bg-slate-100'
                            }`}
                          >
                            <div className="min-w-0">
                              <div
                                className={`text-xs truncate ${
                                  isActive
                                    ? 'font-semibold text-[#065F46]'
                                    : 'font-medium text-slate-900'
                                }`}
                              >
                                {guide.title}
                              </div>
                              <div className="text-[10px] text-slate-500 truncate">
                                {guide.category}
                              </div>
                            </div>
                          </button>
                        </li>
                      );
                    })}
                  </ul>
                )}
              </div>

              <div
                className={`${
                  mobileShowFeatureDetail ? 'block' : 'hidden sm:block'
                } flex-1 overflow-y-auto bg-white p-4 sm:p-6 grid-scroll`}
              >
                {!activeFeature ? (
                  <div className="flex h-full items-center justify-center text-xs text-slate-400">
                    Select a feature to read its guide.
                  </div>
                ) : (
                  <div className="space-y-5 max-w-2xl">
                    <button
                      type="button"
                      onClick={() => setMobileShowFeatureDetail(false)}
                      className="sm:hidden inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                    >
                      ← Back to list
                    </button>

                    <div>
                      <div className="flex flex-wrap items-center gap-2">
                        <h3 className="text-lg font-semibold text-slate-900">
                          {activeFeature.title}
                        </h3>
                        <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-600">
                          {activeFeature.category}
                        </span>
                      </div>
                      <p className="mt-2 text-sm leading-relaxed text-slate-600">
                        {activeFeature.summary}
                      </p>
                    </div>

                    <section>
                      <h4 className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                        How to use
                      </h4>
                      <ol className="space-y-2.5 rounded-lg border border-slate-200 bg-slate-50/40 p-3.5 sm:p-4">
                        {activeFeature.steps.map((step, idx) => (
                          <li key={idx} className="flex items-start gap-2.5 text-xs sm:text-[13px] leading-relaxed text-slate-700">
                            <span className="mt-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-full bg-[#ECFDF5] font-mono text-[10px] font-semibold text-[#065F46] tabular-nums">
                              {idx + 1}
                            </span>
                            <span>{step}</span>
                          </li>
                        ))}
                      </ol>
                    </section>

                    {activeFeature.tips && activeFeature.tips.length > 0 && (
                      <section>
                        <h4 className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                          Tips
                        </h4>
                        <ul className="space-y-1.5 rounded-lg border border-emerald-200/80 bg-[#ECFDF5]/55 p-3.5 text-xs leading-relaxed text-[#065F46]">
                          {activeFeature.tips.map((tip, idx) => (
                            <li key={idx} className="flex items-start gap-2">
                              <span className="mt-1.5 h-1.5 w-1.5 shrink-0 rounded-full bg-[#0D6E52]" />
                              <span>{tip}</span>
                            </li>
                          ))}
                        </ul>
                      </section>
                    )}

                    <div className="flex flex-wrap items-center gap-3 border-t border-slate-100 pt-3 text-xs">
                      <button
                        type="button"
                        onClick={() => setActiveTab('functions')}
                        className="font-medium text-[#0D6E52] hover:underline cursor-pointer"
                      >
                        Browse formula functions →
                      </button>
                      <button
                        type="button"
                        onClick={() => setActiveTab('shortcuts')}
                        className="font-medium text-slate-600 hover:text-[#0D6E52] hover:underline cursor-pointer"
                      >
                        View keyboard shortcuts →
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </>
        )}

        {/* ---------------- TAB: FUNCTIONS ---------------- */}
        {activeTab === 'functions' && (
          <>
            {/* Search & Category Filters */}
            <div className="border-b border-slate-200 bg-white px-4 py-2.5 shrink-0 space-y-2">
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={search}
                  onChange={(e) => {
                    setSearch(e.target.value);
                    setMobileShowDetail(false);
                  }}
                  placeholder="Search functions by name, description, or argument…"
                  className="w-full rounded-lg border border-slate-200 bg-slate-50/70 py-1.5 pl-8 pr-8 text-base sm:text-xs text-slate-900 placeholder:text-slate-400 outline-none focus:border-[#0D6E52] focus:bg-white focus:ring-2 focus:ring-[#0D6E52]/15"
                />
                {search && (
                  <button
                    type="button"
                    onClick={() => setSearch('')}
                    className="absolute right-2 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:bg-slate-200/70 hover:text-slate-700 cursor-pointer"
                    aria-label="Clear search"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1.5 overflow-x-auto pb-0.5 grid-scroll">
                {CATEGORIES.map((cat) => {
                  const active = category === cat;
                  return (
                    <button
                      key={cat}
                      type="button"
                      onClick={() => {
                        setCategory(cat);
                        setMobileShowDetail(false);
                      }}
                      className={`shrink-0 rounded-md px-2.5 py-1 text-[11px] font-medium transition-colors cursor-pointer ${
                        active
                          ? 'bg-[#D1FAE5] text-[#065F46]'
                          : 'bg-slate-100 text-slate-600 hover:bg-slate-200/80 hover:text-slate-900'
                      }`}
                    >
                      {cat}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Body Split Pane */}
            <div className="flex flex-1 min-h-0 overflow-hidden">
              {/* Function List Sidebar */}
              <div
                ref={listRef}
                className={`${
                  mobileShowDetail ? 'hidden sm:block' : 'block'
                } w-full sm:w-64 shrink-0 overflow-y-auto border-r border-slate-200 bg-slate-50/40 p-1.5 grid-scroll`}
              >
                {filteredDocs.length === 0 ? (
                  <div className="px-3 py-8 text-center text-xs text-slate-500">
                    No functions match “{search}”.
                  </div>
                ) : (
                  <ul className="space-y-0.5">
                    {filteredDocs.map((fn) => {
                      const isActive = activeDoc?.name === fn.name;
                      return (
                        <li key={fn.name}>
                          <button
                            type="button"
                            data-doc-fn={fn.name}
                            onClick={() => {
                              setSelectedName(fn.name);
                              setMobileShowDetail(true);
                            }}
                            className={`flex w-full items-center justify-between gap-2 rounded-lg px-2.5 py-2 sm:py-1.5 text-left transition-colors cursor-pointer ${
                              isActive
                                ? 'bg-[#ECFDF5] text-[#065F46]'
                                : 'text-slate-700 hover:bg-slate-100'
                            }`}
                          >
                            <div className="min-w-0">
                              <div
                                className={`font-mono text-xs truncate ${
                                  isActive
                                    ? 'font-semibold text-[#065F46]'
                                    : 'font-medium text-slate-900'
                                }`}
                              >
                                {fn.name}
                              </div>
                              <div className="text-[10px] text-slate-500 truncate">
                                {fn.summary}
                              </div>
                            </div>
                            <span
                              className={`shrink-0 text-[10px] ${
                                isActive ? 'text-[#0D6E52]' : 'text-slate-400'
                              }`}
                            >
                              {fn.category === 'Dynamic Array' ? 'Array' : fn.category}
                            </span>
                          </button>
                        </li>
                      );
                    })}
                  </ul>
                )}
              </div>

              {/* Selected Function Details */}
              <div
                className={`${
                  mobileShowDetail ? 'block' : 'hidden sm:block'
                } flex-1 overflow-y-auto bg-white p-4 sm:p-6 grid-scroll`}
              >
                {!activeDoc ? (
                  <div className="flex h-full items-center justify-center text-xs text-slate-400">
                    Select a function to view its documentation.
                  </div>
                ) : (
                  <div className="space-y-5 max-w-2xl">
                    {/* Mobile back link */}
                    <button
                      type="button"
                      onClick={() => setMobileShowDetail(false)}
                      className="sm:hidden inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                    >
                      ← Back to list
                    </button>

                    {/* Title & Summary */}
                    <div>
                      <div className="flex flex-wrap items-center gap-2">
                        <h3 className="font-mono text-xl font-bold text-slate-900">
                          {activeDoc.name}
                        </h3>
                        <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-600">
                          {activeDoc.category}
                        </span>
                      </div>
                      <p className="mt-2 text-sm leading-relaxed text-slate-600">
                        {activeDoc.summary}
                      </p>
                    </div>

                    {/* Syntax */}
                    <section>
                      <h4 className="mb-1.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                        Syntax
                      </h4>
                      <div className="rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2.5 font-mono text-xs sm:text-[13px] text-slate-800 break-words leading-relaxed">
                        <span className="font-semibold text-[#065F46]">{activeDoc.name}</span>
                        <span className="text-slate-400">(</span>
                        {activeDoc.params.length === 0 ? (
                          <span className="text-slate-400 italic">no arguments</span>
                        ) : (
                          activeDoc.params.map((p, idx) => (
                            <React.Fragment key={p.name}>
                              {idx > 0 && <span className="text-slate-400">, </span>}
                              <span
                                className={
                                  p.optional ? 'text-slate-500' : 'text-slate-900 font-medium'
                                }
                              >
                                {formatParamSignature(p)}
                              </span>
                            </React.Fragment>
                          ))
                        )}
                        <span className="text-slate-400">)</span>
                      </div>
                    </section>

                    {/* Arguments */}
                    <section>
                      <h4 className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                        Arguments
                      </h4>
                      {activeDoc.params.length === 0 ? (
                        <p className="text-xs text-slate-500">
                          This function takes no arguments.
                        </p>
                      ) : (
                        <div className="divide-y divide-slate-100 rounded-lg border border-slate-200">
                          {activeDoc.params.map((param, idx) => (
                            <div
                              key={param.name}
                              className="flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-3 px-3.5 py-2.5 text-xs"
                            >
                              <div className="flex items-baseline gap-2 sm:w-44 shrink-0">
                                <span className="w-4 font-mono text-[10px] text-slate-400 tabular-nums shrink-0">
                                  {idx + 1}.
                                </span>
                                <span className="font-mono font-semibold text-slate-900 break-words">
                                  {param.name}
                                </span>
                              </div>
                              <div className="flex-1 pl-6 sm:pl-0">
                                <p className="text-slate-600 leading-relaxed">{param.desc}</p>
                                <div className="mt-1 flex items-center gap-2 text-[10px]">
                                  <span
                                    className={
                                      param.optional
                                        ? 'font-medium text-slate-400'
                                        : 'font-semibold text-[#0D6E52]'
                                    }
                                  >
                                    {param.optional ? 'Optional' : 'Required'}
                                  </span>
                                  {param.repeatable && (
                                    <span className="text-slate-400">· Repeatable</span>
                                  )}
                                </div>
                              </div>
                            </div>
                          ))}
                        </div>
                      )}
                    </section>

                    {/* Example */}
                    <section>
                      <h4 className="mb-1.5 text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                        Example
                      </h4>
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 rounded-lg border border-emerald-200/80 bg-[#ECFDF5]/60 px-3.5 py-2.5">
                        <code className="font-mono text-xs sm:text-[13px] font-medium text-[#065F46] break-all">
                          {activeDoc.example}
                        </code>
                        <div className="flex items-center gap-1.5 shrink-0">
                          <button
                            type="button"
                            onClick={() => void handleCopyExample()}
                            className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-[#0D6E52] hover:text-[#0D6E52] transition-colors cursor-pointer"
                          >
                            {copied ? (
                              <>
                                <Check className="h-3 w-3 text-[#0D6E52]" />
                                Copied
                              </>
                            ) : (
                              <>
                                <Copy className="h-3 w-3" />
                                Copy
                              </>
                            )}
                          </button>
                          {!isEditing && onInsertExample && (
                            <button
                              type="button"
                              onClick={() => {
                                onInsertExample(activeDoc.example);
                                onClose();
                              }}
                              className="inline-flex items-center gap-1 rounded-md bg-[#0D6E52] px-2.5 py-1 text-[11px] font-medium text-white hover:bg-[#09533E] transition-colors cursor-pointer"
                            >
                              Insert
                            </button>
                          )}
                        </div>
                      </div>
                    </section>
                  </div>
                )}
              </div>
            </div>
          </>
        )}

        {/* ---------------- TAB: SHORTCUTS ---------------- */}
        {activeTab === 'shortcuts' && (
          <div className="flex-1 overflow-y-auto p-4 sm:p-6 grid-scroll">
            <KeyboardShortcutsContent />
          </div>
        )}
      </div>
    </div>
  );
};
