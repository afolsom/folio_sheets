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
