export type HorizontalAlign = 'left' | 'center' | 'right';

export type NumberFormatType =
  | 'auto'
  | 'number'
  | 'integer'
  | 'currency'
  | 'percent'
  | 'date'
  | 'datetime'
  | 'time'
  | 'timestamp'
  | 'text';

export type BorderPreset = 'none' | 'all' | 'outer' | 'bottom' | 'thick-bottom' | 'top-bottom';

export interface CellBorders {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
}

export interface CellStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  align?: HorizontalAlign;
  color?: string;
  bg?: string;
  wrap?: boolean;
  numFormat?: NumberFormatType;
  decimals?: number;
  currencySymbol?: string;
  borders?: CellBorders;
}

export interface DropdownOption {
  id: string;
  label: string;
  /** Optional color preset ID (e.g. 'emerald', 'sky', 'amber', 'rose') */
  color?: string;
}

export interface CellDropdown {
  id: string;
  name: string;
  options: DropdownOption[];
}

export interface CellData {
  raw: string;
  style?: CellStyle;
  /** Optional reference to a workbook-level CellDropdown definition */
  dropdownId?: string;
  /** Optional validated hyperlink URL attached to the cell (http/https/mailto/tel) */
  link?: string;
}

export interface CellCommentMessage {
  id: string;
  text: string;
  /** Optional author display name stored directly with the message for file portability */
  author?: string;
  createdAt: string;
  updatedAt?: string;
}

export interface CellCommentThread {
  id: string;
  createdAt: string;
  resolved: boolean;
  resolvedAt?: string;
  resolvedBy?: string;
  messages: CellCommentMessage[];
}

export interface SheetSqlSource {
  query: string;
  fileName: string;
  sourcePath: string | null;
  lastRefreshedAt: string;
  /** Optional linked structured table ID on the owning sheet */
  tableId?: string;
  /** Optional linked structured table name (fallback if ID is missing) */
  tableName?: string;
  /** Optional workspace path to a saved .sql query file whose live contents drive refresh */
  sqlFilePath?: string | null;
  /** Optional display name of the linked .sql file */
  sqlFileName?: string;
}

export interface SheetAutoFilter {
  range: NormalizedRange;
  /** Map of 0-based column index to allowed display values ('' = blanks). Omitted key = unfiltered column. */
  columns: Record<number, string[]>;
}

export type ChartType = 'column' | 'bar' | 'stacked-bar' | 'line' | 'area' | 'pie' | 'combo';

export type ChartSeriesRenderType = 'column' | 'line' | 'area';

export type ChartAxisSide = 'left' | 'right';

export interface ChartAxisRangeConfig {
  /** Optional workbook sheet ID where axis labels live (omitted = chart's owning/default sheet) */
  sourceSheetId?: string;
  range: NormalizedRange;
  /** Whether the first cell in the range is a header label to skip */
  hasHeader?: boolean;
}

export interface ChartSeriesConfig {
  id: string;
  name?: string;
  /** Optional workbook sheet ID where series values live (omitted = chart's owning/default sheet) */
  sourceSheetId?: string;
  range?: NormalizedRange;
  /** Whether the first cell in the range is a header label used as the default series name */
  hasHeader?: boolean;
  /** Visual type used for this series in combo charts */
  renderType?: ChartSeriesRenderType;
  /** Target Y-axis side for this series */
  yAxis?: ChartAxisSide;
  /** Optional per-series color override */
  color?: string;
}

export type ChartPaletteId = 'emerald' | 'ocean' | 'sunset' | 'slate' | 'berry' | 'earth';

export interface ChartLayout {
  x: number;
  y: number;
  width: number;
  height: number;
  zIndex?: number;
}

export interface ChartTableValueConfig extends PivotValueField {
  /** Visual type used for this value field in combo charts */
  renderType?: ChartSeriesRenderType;
  /** Target Y-axis side for this value field */
  yAxis?: ChartAxisSide;
  /** Optional color override (used when no Series split field is set) */
  color?: string;
}

export interface ChartTableAggregateConfig {
  /** Optional workbook sheet ID holding the structured table */
  tableSheetId?: string;
  /** Structured table ID */
  tableId: string;
  /** Fallback table name in case the table ID changes */
  tableName?: string;
  /** Table column used for X-axis categories */
  xAxisField: string;
  /** Optional table column to split series names dynamically (like pivot columns) */
  seriesField?: string;
  /** Pivot-style aggregated fields and calculated formula fields */
  values: ChartTableValueConfig[];
  /** Optional X-axis category sort order */
  sortRows?: PivotRowSort;
  /** Optional Series split sort order */
  sortCols?: PivotColSort;
  /** Optional filter rules applied before aggregating */
  filters?: PivotFilterField[];
  /** Optional cap on X-axis categories after sorting (0/undefined = all) */
  topN?: number;
}

export interface SheetChart {
  id: string;
  title: string;
  type: ChartType;
  /** Optional workbook sheet ID where chart data lives (omitted = owning sheet) */
  sourceSheetId?: string;
  range: NormalizedRange;
  firstRowHeader: boolean;
  /** When true in Quick range mode, rows are plotted as series and columns as categories */
  switchRowsCols?: boolean;
  /** When true, include points whose X-axis label cell is blank or evaluates to "". Defaults to false. */
  includeBlankX?: boolean;
  /** When true, include series whose header cell is blank or evaluates to "". Defaults to false. */
  includeBlankSeries?: boolean;
  /** 'range' (single range), 'series' (custom X/Y ranges), or 'table-aggregate' (pivot-style calculated table chart) */
  dataMode?: 'range' | 'series' | 'table-aggregate';
  /** Optional custom X-axis label range (used in 'series' mode) */
  xAxisRange?: ChartAxisRangeConfig;
  /** Per-series definitions (full ranges in 'series' mode, or visual/axis/color overrides in 'range' mode) */
  seriesConfigs?: ChartSeriesConfig[];
  /** Structured table aggregation & calculated-field configuration (used in 'table-aggregate' mode) */
  tableAggregate?: ChartTableAggregateConfig;
  palette: ChartPaletteId;
  /** Optional single-color override used for single-series charts (column/bar/line/area) */
  accentColor?: string;
  showLegend: boolean;
  showGridlines: boolean;
  showValues: boolean;
  donut?: boolean;
  xLabel?: string;
  yLabel?: string;
  /** Optional label for the secondary right Y-axis when any series uses yAxis: 'right' */
  yRightLabel?: string;
  /** Optional minimum left/primary Y-axis bound on vertical cartesian charts */
  yAxisMin?: number;
  /** Optional maximum left/primary Y-axis bound on vertical cartesian charts */
  yAxisMax?: number;
  /** Optional minimum secondary right Y-axis bound on combo charts */
  yRightAxisMin?: number;
  /** Optional maximum secondary right Y-axis bound on combo charts */
  yRightAxisMax?: number;
  /** Optional floating card position & size over the spreadsheet canvas */
  layout?: ChartLayout;
}

export type TableStyleId = 'emerald' | 'slate' | 'ocean' | 'amber' | 'rose' | 'indigo';

export interface TableCalculatedField {
  /** Formula template starting with '=' (relative references shift per target row) */
  formula?: string;
  /** 0-indexed sheet row where the formula template was authored */
  baseRow?: number;
}

export interface TableMetric {
  id: string;
  name: string;
  /** Pivot/chart formula expression referencing bracketed source fields, e.g. ([Revenue] - [Cost]) / [Revenue] */
  formula: string;
  /** Optional display number format preset */
  numFormat?: NumberFormatType;
  /** Display text shown when the metric hits divide-by-zero or an error (defaults to blank) */
  errorFallback?: string;
}

export interface SheetTable {
  id: string;
  /** Unique workbook-wide identifier used in structured formula references (e.g. Sales[Amount]) */
  name: string;
  /** Full table range including header row (minRow) and optional totals row (maxRow) */
  range: NormalizedRange;
  /** Header row lives at range.minRow */
  hasHeaders: boolean;
  /** Optional summary/totals row at range.maxRow */
  showTotalsRow?: boolean;
  /** Alternating subtle row shading (default true) */
  bandedRows?: boolean;
  /** Color theme for header, borders, and banding (default 'emerald') */
  style?: TableStyleId;
  /** Optional SQL query source powering this table so Refresh updates it in place */
  sqlSource?: SheetSqlSource;
  /** Map of table-relative column offset (col - range.minCol) to calculated field metadata */
  calculatedFields?: Record<number, TableCalculatedField>;
  /** Reusable saved metrics usable as calculated values in pivot tables and table-aggregate charts */
  metrics?: TableMetric[];
  /** Map of table-relative column offset (col - range.minCol) to enforced column format type */
  columnFormats?: Record<number, NumberFormatType>;
  /** Map of table-relative column offset (col - range.minCol) to an explicit workbook CellDropdown ID */
  columnDropdowns?: Record<number, string>;
}

export type PivotAggFn =
  | 'sum'
  | 'count'
  | 'counta'
  | 'average'
  | 'min'
  | 'max'
  | 'median'
  | 'product'
  | 'distinct';

export type PivotShowAs = 'value' | 'pct_total' | 'pct_row' | 'pct_col';

export type PivotRowSort = 'asc' | 'desc' | 'value_asc' | 'value_desc';

export type PivotColSort = 'asc' | 'desc';

export type PivotSource =
  | {
      kind: 'table';
      sheetId: string;
      tableId: string;
      /** Fallback table name in case the table ID changes */
      tableName?: string;
    }
  | {
      kind: 'range';
      sheetId: string;
      range: NormalizedRange;
      hasHeaders: boolean;
    };

export interface PivotValueField {
  id: string;
  field: string;
  agg: PivotAggFn;
  label?: string;
  showAs?: PivotShowAs;
  numFormat?: NumberFormatType;
  /** 'calculated' evaluates `formula` over bucket aggregates; omitted/'field' aggregates `field` */
  kind?: 'field' | 'calculated';
  /** Expression referencing bracketed source fields, e.g. ([Revenue] - [Cost]) / [Revenue] */
  formula?: string;
  /** Display text shown when a calculated field hits divide-by-zero or an error (defaults to blank) */
  errorFallback?: string;
  /** Optional link to a saved TableMetric.id on the source structured table */
  metricId?: string;
}

export interface PivotFilterField {
  field: string;
  /** null means all values allowed; string[] restricts to matching formatted values ('' = blank) */
  allowedValues: string[] | null;
}

export interface SheetPivotTable {
  id: string;
  name: string;
  /** Top-left worksheet cell where the pivot table results start */
  anchor: CellAddress;
  /** Bounding box of cells currently owned/populated by this pivot table */
  lastBounds?: NormalizedRange;
  source: PivotSource;
  rows: string[];
  columns: string[];
  filters: PivotFilterField[];
  values: PivotValueField[];
  showRowTotals: boolean;
  showColTotals: boolean;
  sortRows?: PivotRowSort;
  sortCols?: PivotColSort;
}

export type DashboardLayoutMode = '2-vertical' | '2-horizontal' | '2x2' | 'canvas';

export interface DashboardCanvasPlacement {
  /** 0-based column index on the 24-column flexible grid */
  x: number;
  /** 0-based row index on the flexible grid */
  y: number;
  /** Width in grid columns (minimum 2) */
  w: number;
  /** Height in grid rows (minimum 2) */
  h: number;
  /** Layer order for overlapping cards (higher sits on top) */
  zIndex: number;
}

export type DashboardTextSize = 'sm' | 'base' | 'lg' | 'xl' | '2xl';
export type DashboardTextAlign = 'left' | 'center' | 'right';
export type DashboardTextVAlign = 'top' | 'middle' | 'bottom';

export interface DashboardTextFormat {
  fontSize?: DashboardTextSize;
  align?: DashboardTextAlign;
  valign?: DashboardTextVAlign;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  textColor?: string;
  bgColor?: string;
}

export interface DashboardTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
}

export interface DashboardTextBlock {
  type: 'p' | 'h1' | 'h2' | 'ul' | 'ol';
  runs: DashboardTextRun[];
  items?: DashboardTextRun[][];
}

export interface DashboardTextBox {
  title: string;
  text: string;
  blocks?: DashboardTextBlock[];
  format: DashboardTextFormat;
}

export interface DashboardCellRange {
  title: string;
  sourceSheetId: string;
  sourceTableId?: string;
  range: NormalizedRange;
  showGridHeaders?: boolean;
  showGridlines?: boolean;
  fitWidth?: boolean;
}

export type DashboardKpiFunction =
  | 'sum'
  | 'average'
  | 'count'
  | 'counta'
  | 'min'
  | 'max'
  | 'median'
  | 'first'
  | 'last';

export type DashboardKpiNumberFormat =
  | 'auto'
  | 'number'
  | 'integer'
  | 'currency'
  | 'percent'
  | 'compact';

export type DashboardKpiAccent = 'emerald' | 'ocean' | 'amber' | 'rose' | 'slate';

export type DashboardKpiAlign = 'left' | 'center';

export interface DashboardKpiMetricConfig {
  label?: string;
  sourceKind: 'table' | 'range';
  sourceSheetId: string;
  sourceTableId?: string;
  /** 0-based column index within the structured table (undefined = entire data range) */
  tableColumnIndex?: number;
  /** Pivot/chart-style calculated value for structured table sources (supports field agg, formula, or saved metricId) */
  tableValue?: PivotValueField;
  /** Optional pivot-style row filters applied before aggregating structured table sources */
  filters?: PivotFilterField[];
  range: NormalizedRange;
  fn: DashboardKpiFunction;
  format: DashboardKpiNumberFormat;
  decimals?: number;
  currencySymbol?: string;
  prefix?: string;
  suffix?: string;
}

export interface DashboardKpi {
  title: string;
  subtitle: string;
  metric: DashboardKpiMetricConfig;
  submetric?: DashboardKpiMetricConfig | null;
  showSubmetric?: boolean;
  accent: DashboardKpiAccent;
  align: DashboardKpiAlign;
}

export type DashboardWidgetRef =
  | {
      kind: 'chart';
      sheetId: string;
      chartId: string;
    }
  | {
      kind: 'pivot';
      sheetId: string;
      pivotId: string;
    }
  | {
      kind: 'inline-chart';
      id: string;
      sourceSheetId: string;
      sourceTableId?: string;
      chart: SheetChart;
    }
  | {
      kind: 'inline-pivot';
      id: string;
      pivot: SheetPivotTable;
    }
  | {
      kind: 'text-box';
      id: string;
      textBox: DashboardTextBox;
    }
  | {
      kind: 'cell-range';
      id: string;
      cellRange: DashboardCellRange;
    }
  | {
      kind: 'kpi';
      id: string;
      kpi: DashboardKpi;
    };

export interface DashboardInsight {
  id: string;
  name: string;
  layout: DashboardLayoutMode;
  slots: (DashboardWidgetRef | null)[];
  /** Optional flexible grid coordinates keyed by stringified slot index when layout === 'canvas' */
  placements?: Record<string, DashboardCanvasPlacement>;
}

export interface DashboardTableFilter {
  tableId: string;
  tableSheetId: string;
  tableName: string;
  field: string;
  /** `null` = all values allowed (no restriction); array = allowlist */
  allowedValues: string[] | null;
}

export interface DashboardConfig {
  /** Mirrors the currently active Insight layout for backward compatibility */
  layout: DashboardLayoutMode;
  /** Mirrors the currently active Insight slots for backward compatibility */
  slots: (DashboardWidgetRef | null)[];
  /** Mirrors the currently active Insight placements when layout === 'canvas' */
  placements?: Record<string, DashboardCanvasPlacement>;
  /** Ordered collection of report Insight pages inside this dashboard tab */
  insights?: DashboardInsight[];
  activeInsightId?: string;
  /** Optional dashboard-wide table filters applied live to all matching widgets */
  filters?: DashboardTableFilter[];
}

export interface SheetTextBox {
  id: string;
  textBox: DashboardTextBox;
  layout: ChartLayout;
}

export interface SheetData {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  cells: Record<string, CellData>;
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  frozenRows: number;
  frozenCols?: number;
  showGridlines?: boolean;
  showHeaders?: boolean;
  sqlSource?: SheetSqlSource;
  autoFilter?: SheetAutoFilter;
  charts?: SheetChart[];
  textBoxes?: SheetTextBox[];
  merges?: NormalizedRange[];
  tables?: SheetTable[];
  pivots?: SheetPivotTable[];
  dashboard?: DashboardConfig;
  conditionalFormats?: ConditionalFormatRule[];
  /** Optional threaded cell comments keyed by A1 cell address (e.g. "B14"), stored separately from cell values */
  comments?: Record<string, CellCommentThread>;
}

export interface ConditionalFormatStyle {
  bg?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
}

export type ConditionalCellOperator =
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'eq'
  | 'neq'
  | 'between'
  | 'not_between'
  | 'contains'
  | 'not_contains'
  | 'starts_with'
  | 'ends_with'
  | 'is_blank'
  | 'is_not_blank';

export type ConditionalColorScalePreset =
  | 'green-yellow-red'
  | 'red-yellow-green'
  | 'white-green'
  | 'white-blue'
  | 'white-red'
  | 'blue-white-red';

export type ConditionalRuleKind =
  | 'cell-value'
  | 'compare-cell'
  | 'duplicate-values'
  | 'duplicate-rows'
  | 'unique-values'
  | 'color-scale'
  | 'data-bar';

export interface ConditionalFormatRule {
  id: string;
  name?: string;
  enabled: boolean;
  range: NormalizedRange;
  kind: ConditionalRuleKind;
  operator?: ConditionalCellOperator;
  value?: string;
  value2?: string;
  /** Reference cell anchor for 'compare-cell' rules (offsets carry down/across from range top-left) */
  refCell?: CellAddress;
  /** Optional sheet ID when refCell lives on a different sheet than the formatted range */
  refSheetId?: string;
  /** Optional workbook named range/cell name used for 'compare-cell' rules */
  refNamedRange?: string;
  refLockRow?: boolean;
  refLockCol?: boolean;
  style?: ConditionalFormatStyle;
  colorScale?: {
    preset: ConditionalColorScalePreset;
    minColor: string;
    midColor?: string;
    maxColor: string;
  };
  dataBar?: {
    color: string;
    negativeColor?: string;
    min?: number;
    max?: number;
    gradient?: boolean;
  };
}

export interface NamedRange {
  id: string;
  name: string;
  sheetId: string;
  range: NormalizedRange;
  comment?: string;
}

export interface NamedFunctionParam {
  name: string;
  description?: string;
  optional?: boolean;
}

export interface NamedFunction {
  id: string;
  name: string;
  /** Ordered argument names used inside the body formula */
  params: NamedFunctionParam[];
  /** Reusable formula expression body (stored without leading '=') */
  body: string;
  description?: string;
  createdAt?: string;
  updatedAt?: string;
}

export interface CustomFormTableBinding {
  sheetId: string;
  tableId: string;
}

export interface CustomFormTargetField {
  sheetId: string;
  tableId: string;
  /** 0-based absolute column index on the sheet */
  col: number;
  /** Stored header label used for display and fallback lookup if columns shift */
  fieldName: string;
}

export interface CustomFormInput {
  id: string;
  /** User-facing label shown in the form */
  label: string;
  /** One or more table fields populated by this single input (linked when length > 1) */
  targets: CustomFormTargetField[];
  /** Optional dropdown override; otherwise inherits the first bound target column dropdown */
  dropdownId?: string;
  required?: boolean;
  placeholder?: string;
}

export interface CustomDataEntryForm {
  id: string;
  name: string;
  description?: string;
  /** Ordered list of structured tables that receive a row when submitted */
  tables: CustomFormTableBinding[];
  /** Ordered list of form inputs (inputs with multiple targets link values across tables) */
  inputs: CustomFormInput[];
  createdAt: string;
  updatedAt: string;
}

export type ProtectionScope = 'workbook' | 'sheet' | 'range';

export interface SheetProtectionPassword {
  algorithm: 'sha256';
  salt: string;
  hash: string;
}

export interface ProtectionRule {
  id: string;
  scope: ProtectionScope;
  /** Optional display label (e.g. "Summary totals") */
  label?: string;
  /** Target sheet ID when scope is 'sheet' or 'range' */
  sheetId?: string;
  /** Target cell range when scope is 'range' */
  range?: NormalizedRange;
  /** Optional note shown when an edit is blocked */
  note?: string;
  /** True when the protection is actively enforced; false when temporarily unlocked */
  enabled: boolean;
  /** Optional salted SHA-256 password hash; omit for passwordless protection */
  password?: SheetProtectionPassword;
  createdAt: string;
  updatedAt: string;
}

export interface WorkbookData {
  format: 'ledgergrid';
  version: 1;
  sheets: SheetData[];
  activeSheetId: string;
  updatedAt: string;
  /** Reusable cell dropdown definitions shared across all sheets in this workbook */
  dropdowns?: CellDropdown[];
  /** Reusable named ranges shared across all sheets in this workbook */
  namedRanges?: NamedRange[];
  /** Reusable workbook-wide named functions (LAMBDA-backed custom formulas) */
  namedFunctions?: NamedFunction[];
  /** Reusable custom data entry forms spanning one or more structured tables */
  customForms?: CustomDataEntryForm[];
  /** Optional edit-protection rules covering the workbook, individual sheets, or cell ranges */
  protections?: ProtectionRule[];
}

export interface CellAddress {
  row: number; // 0-indexed
  col: number; // 0-indexed
}

export interface SelectionRange {
  start: CellAddress;
  end: CellAddress;
}

export interface NormalizedRange {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

export type EvalValue = string | number | boolean | null | { error: string };

export interface SpillRangeInfo {
  anchorKey: string;
  anchorRow: number;
  anchorCol: number;
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  formula: string;
}

export interface SheetEvalResult {
  values: Record<string, EvalValue>;
  spilledFrom: Record<string, string>;
  spillRanges: Record<string, SpillRangeInfo>;
  spillErrors: Record<string, string>;
}

export type StorageBackend = 'local' | 'browser';

export type FileKind = 'workbook' | 'csv' | 'tsv' | 'sqlite' | 'sql' | 'text';

export interface WorkspaceEntry {
  name: string;
  path: string; // forward-slash relative path from root, e.g. "Budget/2026.lgrid.json"
  type: 'file' | 'directory';
  size?: number;
  lastModified?: number;
  kind?: FileKind;
  children?: WorkspaceEntry[];
}

export interface OpenDocument {
  path: string;
  name: string;
  backend: StorageBackend;
  fileType: 'workbook' | 'csv' | 'tsv';
  workbook: WorkbookData;
  isDirty: boolean;
  lastSavedAt?: string;
  isPreview?: boolean;
}
