export type ChangelogCategory = 'All' | 'Tables & Data' | 'Analysis' | 'Dashboards';

export interface ChangelogEntry {
  id: string;
  title: string;
  date: string;
  category: Exclude<ChangelogCategory, 'All'>;
  summary: string;
  highlights: string[];
}

export const CHANGELOG_CATEGORIES: ChangelogCategory[] = [
  'All',
  'Tables & Data',
  'Analysis',
  'Dashboards',
];

export const CHANGELOG_ENTRIES: ChangelogEntry[] = [
  {
    id: 'pivot-row-shift',
    title: 'Pivot Tables Shift on Row Insert & Delete',
    date: 'Dec 27, 2026',
    category: 'Analysis',
    summary:
      'Pivot tables now move and update their bounds and range-based sources automatically when rows are inserted or deleted, matching column behavior.',
    highlights: [
      'Shifts pivot anchors and rendered bounds down or up when inserting or deleting rows above them.',
      'Expands, shifts, or clamps range-based data sources—including cross-sheet references—without moving pivots on unrelated sheets.',
      'Cleanly clears previous bounds if all previously rendered rows are deleted.',
    ],
  },
  {
    id: 'sql-ide-and-files',
    title: 'Offline SQLite IDE & .sql Query Files',
    date: 'Dec 27, 2026',
    category: 'Tables & Data',
    summary:
      'Write, organize, and run standalone .sql files directly in FolioSheets with a full offline SQLite IDE—no account or server required.',
    highlights: [
      'Syntax-highlighted SQL editor with autocomplete, query formatting (Ctrl/Cmd+Shift+F), Find & Replace, line moving, commenting, word wrap, and adjustable font size.',
      'Includes Schema, Snippets, and History sidebar tabs plus a resizable query output viewer with search, sorting, pagination, click-to-copy field names, and CSV/JSON export.',
      'Choose any workspace or local .sql file to insert query output into a workbook or link it as a table’s saved refresh query.',
    ],
  },
  {
    id: 'sqlite-duplicate-column-warning',
    title: 'Duplicate Field Warnings for SQLite Table Inserts',
    date: 'Dec 27, 2026',
    category: 'Tables & Data',
    summary:
      'Added clear warnings before inserting SQLite query output as a workbook table when multiple columns share the same name.',
    highlights: [
      'Detects duplicate output field names and shows counts (for example, name ×2) across SQLite Explorer, SQL IDE, and .sql file run/link dialogs.',
      'Requires confirmation before inserting duplicate-named columns as a structured table so formulas, filters, and pivots stay reliable.',
    ],
  },
  {
    id: 'dashboard-presentation-mode',
    title: 'Dashboard Presentation Mode',
    date: 'Dec 27, 2026',
    category: 'Dashboards',
    summary:
      'Present dashboard Insight pages full screen like slides with creation tools tucked out of the way.',
    highlights: [
      'Click Present in the dashboard header to enter full-screen slide mode and hide editing and creation controls.',
      'Step smoothly between Insight pages using the bottom slide navigation bar or keyboard controls, with an optional read-only filter toggle during presentations.',
      'Automatically exits full screen cleanly when switching away or pressing Esc.',
    ],
  },
  {
    id: 'conditional-formatting',
    title: 'Conditional Formatting',
    date: 'Dec 27, 2026',
    category: 'Analysis',
    summary:
      'Highlight patterns, outliers, and thresholds directly on the grid with a full set of visual conditional formatting rules.',
    highlights: [
      'Supports Cell value rules, Compare to cell rules (relative references that carry down with each row), Color scales, and in-cell Data bars.',
      'Includes Duplicate rows, Duplicate values, and Unique values highlighting with customizable colors and rule enable/disable, duplicate, and ordering controls.',
      'Shows the active rule count directly on the Conditional toolbar button.',
    ],
  },
  {
    id: 'metric-row-filters-toolbar',
    title: 'Row-Level Metric Filtering & Toolbar Layout',
    date: 'Dec 27, 2026',
    category: 'Tables & Data',
    summary:
      'Expanded Saved Table Metrics and aggregate formulas with conditional row-level filtering and grouped key data tools on the second toolbar row.',
    highlights: [
      'Added SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVGIF/AVERAGEIF, AVGIFS/AVERAGEIFS, MINIFS, MAXIFS, and DISTINCTIFS/COUNTDISTINCTIFS for saved metrics and calculated fields.',
      'Moved Filter & Sort and Docs onto the second toolbar row alongside Tables, Dropdowns, Conditional, .sql file runner, Charts, Pivots, and Names.',
    ],
  },
  {
    id: 'home-hub',
    title: 'Workspace Home Page & Embedded Docs',
    date: 'Dec 26, 2026',
    category: 'Tables & Data',
    summary:
      'Added a dedicated home screen on launch to switch between Browser Workspace and saved local folders, review recent updates, and browse documentation.',
    highlights: [
      'Lists Browser Workspace and all saved local root folders (up to 5) with one-click connect, re-link, and remove controls.',
      'Includes a Connect local folder action right on launch, plus a quick return to Home from the workspace header logo.',
      'Embeds the full Features, Functions, and Shortcuts documentation directly alongside the changelog.',
    ],
  },
  {
    id: 'table-header-calc-toggle',
    title: 'Table Header Calculated Field Toggle & Pivot Stability',
    date: 'Dec 26, 2026',
    category: 'Tables & Data',
    summary:
      'Streamlined table column settings and hardened pivot placement near sheet boundaries.',
    highlights: [
      'Moved "Convert to calculated field" / "Convert to standard field" into the table header column settings menu and removed it from the right-click menu.',
      'Improved pivot copy default placement to check the full projected footprint so pasted copies never overlap the original or neighboring pivots near the right edge.',
      'Guaranteed unique IDs when cloning multi-value pivots and kept the pivot modal stable against background updates.',
    ],
  },
  {
    id: 'copy-paste-pivots',
    title: 'Copy & Paste Pivot Tables',
    date: 'Dec 26, 2026',
    category: 'Analysis',
    summary:
      'Duplicate existing pivot tables onto any sheet cell or new worksheet tab while keeping every setting intact.',
    highlights: [
      'Added a Copy button next to Move inside the Pivot Editor drawer and a "Copy & paste pivot table…" option in the pivot right-click menu.',
      'Preserves data source, rows, columns, filters, value aggregations, sorting, totals, and calculated fields.',
      'Supports visual cell picking, overlap checks, and pasting directly onto a + New worksheet tab.',
    ],
  },
  {
    id: 'kpi-table-calculations',
    title: 'KPI Table Calculations & Saved Metrics Integration',
    date: 'Dec 25, 2026',
    category: 'Dashboards',
    summary:
      'Upgraded dashboard KPI cards to share the same aggregate-first calculation engine used by pivot tables and Table-mode charts.',
    highlights: [
      'Switch between Field aggregations, inline calculated Formulas with live previews, and one-click Saved metrics inside KPI settings.',
      'Supports custom divide-by-zero / error fallback text without wrapping non-numeric messages in prefixes or suffixes.',
      'Updated metric usage tracking and live reference syncing to include dashboard KPI cards and submetrics.',
    ],
  },
  {
    id: 'saved-table-metrics',
    title: 'Saved Table Metrics',
    date: 'Dec 25, 2026',
    category: 'Tables & Data',
    summary:
      'Define reusable aggregate formulas once on a structured table and share them across pivots, charts, and KPI cards.',
    highlights: [
      'Added a dedicated Metrics tab inside Table → Manage to create, edit, and delete saved table metrics.',
      'Shows live usage counts across pivot tables, Table-mode charts, and dashboard KPI cards.',
      'Renaming or editing a metric automatically updates every linked visual across the workbook.',
    ],
  },
  {
    id: 'chart-table-calculated-fields',
    title: 'Table-Mode Calculated Fields in Charts',
    date: 'Dec 24, 2026',
    category: 'Analysis',
    summary:
      'Added a third Table data mode inside chart settings alongside Quick range and Custom series.',
    highlights: [
      'Pick a structured table, X-axis field, optional Series split field, and X-axis sort order (A → Z or Z → A).',
      'Compute chart series values using pivot-style aggregations, inline formulas, or saved table metrics directly inside chart settings.',
      'Charts stay live as rows are appended to the structured table or when linked metrics change.',
    ],
  },
  {
    id: 'named-ranges-manager',
    title: 'Named Ranges & Name Manager',
    date: 'Dec 24, 2026',
    category: 'Tables & Data',
    summary:
      'Create workbook-wide named ranges, manage them in one place, and reuse them directly inside formulas.',
    highlights: [
      'Open Name Manager via the Names button in the toolbar, or right-click a selection and choose "Define named range…".',
      'Rename ranges to update formula references automatically, edit references via text or visual range picking, and track live usage.',
      'Named ranges persist with each workbook across sessions.',
    ],
  },
  {
    id: 'sqlite-relational-map',
    title: 'SQLite Explorer, Relational Map & Send to SQLite',
    date: 'Dec 23, 2026',
    category: 'Tables & Data',
    summary:
      'Inspect, edit, visualize, and sync real SQLite databases offline directly inside FolioSheets.',
    highlights: [
      'Open .db and .sqlite files offline in the browser, run SQL queries, and push results into sheets as structured tables.',
      'Visualize foreign-key relationships in the Relational Map and send workbook tables or ranges straight into new or existing SQLite tables.',
    ],
  },
  {
    id: 'dashboards-insights-export',
    title: 'Multi-Page Dashboards, Insights & Export',
    date: 'Dec 22, 2026',
    category: 'Dashboards',
    summary:
      'Build presentation-ready dashboards combining charts, pivot tables, KPI cards, live cell ranges, and rich text boxes.',
    highlights: [
      'Arrange slots with 2 Vertical, 2 Horizontal, or 2×2 Grid layouts and drag cards between slots to reorder.',
      'Organize multiple Insight pages and export selected pages as crisp Landscape PDF, PNG, or JPG files.',
    ],
  },
];
