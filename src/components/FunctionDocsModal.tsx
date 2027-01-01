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

export const FEATURE_GUIDES: FeatureGuide[] = [
  {
    id: 'data-entry',
    title: 'Data Entry & SQLite Quick Launch',
    category: 'Data Entry',
    summary:
      'Jump straight into adding records or opening a SQLite database from the sidebar without hunting through menus.',
    steps: [
      'Click the green Data Entry button near the top of the file sidebar to launch Table Forms (Add Row for your active or first structured table, or Create Table if none exist yet).',
      'Click the SQLite button right next to Data Entry in the sidebar to connect a database file, open one from your workspace, or create a new database.',
    ],
    tips: [
      'Each launcher option reflects your live table or database status so you can jump into the right workflow in one click.',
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
      'Use Add Row to enter records cleanly. Fields linked to a dropdown show a dropdown picker (switch to "Type custom" anytime), while regular fields accept manual entry directly.',
      'Use Add Field to append a column, or click inside a table header row and press the small + button on its right edge to quickly add a column right on the sheet.',
      'Open Manage to rename tables (which updates structured formula references across all sheets), adjust range, change styles, toggle banded rows or totals, or convert back to a normal range.',
    ],
    tips: [
      'Typing, pasting, or autofilling directly beneath a table (when no totals row is enabled) automatically extends the table range to include the new rows.',
      'Deleting a single column inside a table preserves the table and removes only that column’s field.',
    ],
  },
  {
    id: 'custom-data-entry-forms',
    title: 'Custom Data Entry Forms',
    category: 'Tables',
    summary:
      'Build reusable forms that fill selected fields across one or more structured tables in one submission, with linked fields so shared values are entered only once.',
    steps: [
      'Open Data Entry → Custom Forms in the sidebar (or click Custom Forms inside the Tables modal) and select New Form.',
      'Give the form a name and optional description, then check every structured table across your workbook that should receive a new row when submitted.',
      'Click specific fields under Available fields to add (or + Add all) to build the form. Calculated fields are skipped automatically and shown as info notes since their formulas carry down on submit.',
      'When multiple selected tables share the same field names, click Link all matching fields to merge them into a single input—or use + Link field… on any input to link fields manually (even if column names differ). Use the unlink button on any chip to split a field back out.',
      'Optionally reorder inputs, mark fields as Required, or choose Auto dropdown, Manual text only, or a specific workbook dropdown override. Save the form, then use Submit & Add Another or Submit & Close.',
    ],
    tips: [
      'Every submission appends rows to all target tables in a single undoable step, expanding table ranges, preserving totals rows, applying column formats/dropdowns, and syncing pivot tables automatically.',
      'Saved custom forms are stored inside your .lgrid.json workbook file and remain available whenever you reopen it. If a linked table or column shifts position, fields match back cleanly by header name.',
    ],
  },
  {
    id: 'calculated-fields',
    title: 'Table Calculated Fields',
    category: 'Tables',
    summary:
      'Mark table columns as calculated so forms skip them and formulas automatically carry down to new rows.',
    steps: [
      'When adding a column in Table → Add Field, check "Calculated field (skip in data entry form)" and optionally enter a starter formula (for example =B2*C2).',
      'For an existing column, click the settings button inside the table header cell and choose "Convert to calculated field" (or "Convert to standard field" to revert). You can also toggle "Mark calculated" and edit the formula template inside Table → Manage, then click Apply down to fill existing rows.',
      'In the Add Row form, calculated fields appear as a read-only fx preview showing the exact formula that will be generated for the next row.',
    ],
    tips: [
      'Whenever you add a row via the form, quick-add, or by entering data below a table, formulas shift relative row references automatically.',
      'Editing a formula directly inside a calculated column on the grid updates its template for future rows.',
    ],
  },
  {
    id: 'saved-table-metrics',
    title: 'Saved Table Metrics',
    category: 'Tables',
    summary:
      'Define reusable aggregate formulas—including row-level conditional filters—once on a structured table and use them across pivot tables, Table-mode charts, and dashboard KPI cards.',
    steps: [
      'Open Table → Manage and switch to the Metrics tab, then create a metric with a name, aggregate-first formula (for example SUM([Profit])/SUM([Revenue])), number format, and optional error fallback text.',
      'Use row-level filter functions such as SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVGIF/AVERAGEIF, AVGIFS/AVERAGEIFS, MINIFS, MAXIFS, and DISTINCTIFS/COUNTDISTINCTIFS (with criteria strings or inline conditions like [Status] = "Paid") to aggregate only matching rows.',
      'You can also save a new or edited calculated field directly as a reusable metric while configuring a pivot table, a Table-mode chart, or a dashboard KPI card.',
      'Once saved, metrics appear as one-click chips inside Pivot Editors, Chart Table builders, and KPI card modals whenever that structured table is selected.',
    ],
    tips: [
      'Linked visuals update automatically whenever you rename a metric or edit its formula or format.',
      'Each saved metric shows live usage counts for pivots, charts, and KPIs so you know where it is referenced before editing or deleting.',
    ],
  },
  {
    id: 'sqlite-editor',
    title: 'SQLite Database Editor & Relational Map',
    category: 'Data Entry',
    summary:
      'Work with real SQLite .db / .sqlite files offline right in the browser, inspect table relationships, edit schemas, and sync query results into sheets.',
    steps: [
      'Click SQLite next to Data Entry in the sidebar (or Data Entry → SQLite Editor) to connect a local database file, open one from your workspace, or create a new database.',
      'Drag the sidebar divider to resize the table list (your width is saved), and click the fullscreen toggle in the modal header to maximize the larger SQLite editor across the screen.',
      'Browse tables, edit records, run custom SQL queries (or click Choose .sql file… to load a saved query file), or open Edit Table to adjust table schemas and configure relational lookup fields.',
      'Switch to Relational Map to visualize tables and their foreign-key connections, and click any table to jump into editing its schema.',
      'Insert query results into the active sheet or a new sheet as a structured table so formulas, pivots, and charts can reference them.',
    ],
    tips: [
      'Tables created from SQLite queries remember their source query (or linked .sql file) so you can edit or refresh them in place later.',
      'If a query output has duplicate field names (for example from an unaliased JOIN), FolioSheets warns you before inserting it as a structured table so formulas, filters, and pivots stay reliable.',
    ],
  },
  {
    id: 'sql-ide',
    title: 'SQLite IDE & .sql Query Files',
    category: 'Data Entry',
    summary:
      'Create, edit, organize, and execute standalone .sql files in a full offline SQLite IDE—including side-by-side split view with workbooks—then reuse them to insert or refresh workbook tables.',
    steps: [
      'Create or open any .sql file from the file sidebar (or drag a .sql file onto the left or right edge of the canvas for split screen alongside a workbook) to launch the built-in SQL IDE.',
      'Connect a SQLite database in the IDE header, then write queries with SQLite syntax highlighting, autocomplete (Ctrl/Cmd+Space), formatting (Ctrl/Cmd+Shift+F), Find & Replace, commenting (Ctrl/Cmd+/), line moving (Alt+ArrowUp/Down), word wrap, and adjustable font size.',
      'Use the resizable left sidebar tabs (width persists across sessions) to browse the database Schema, insert starter Snippets, or revisit recent query History.',
      'Run the selection or statement at the cursor with Ctrl/Cmd+Enter (or run all statements with Ctrl/Cmd+Shift+Enter). Drag the divider to resize the output viewer, search or sort results, paginate large outputs, click column headers to copy field names into the editor, or export to CSV/JSON.',
      'Inside a workbook, click the .sql button on the second toolbar row (or Choose .sql file… inside the query inspector) to run a .sql file into a sheet or link it as a table’s saved refresh query.',
    ],
    tips: [
      'The SQL IDE automatically follows the single app-wide Dark/Light toggle and single top-bar Save button (Ctrl/Cmd+S), while secondary split panes keep a compact Save button on their header for unsaved side edits.',
      'Everything works completely offline with no account sign-in required; .sql files save directly to your Browser Workspace or connected local folder.',
      'Duplicate field names in query output trigger a warning before inserting results as a structured table.',
    ],
  },
  {
    id: 'send-to-sqlite',
    title: 'Send Workbook Data to SQLite',
    category: 'Data Entry',
    summary:
      'Push a structured table, selected table cells, or any worksheet range straight into a new or existing SQLite database table.',
    steps: [
      'Right-click inside a structured table and choose Send table to SQLite… (or Send selected cells to SQLite… when a subset is selected). For regular cells, select a range and right-click → Send range to SQLite…. You can also click Send to SQLite… inside Table → Manage.',
      'Choose your target Database file—an open local session, an existing .db file in your workspace, or + Create new .db file…—and select either Create new table or Insert into existing.',
      'In Create new table mode, rename columns, adjust inferred SQLite data types, uncheck Use to skip columns, and toggle Add auto-increment id PK (or set your own PK and Not null constraints). In Insert into existing mode, map each database column to a source column or leave it as (skip / default).',
      'Review the import options (Skip completely empty rows, Treat blank cells as NULL, Format date cells as text) and check the live 5-row Preview.',
      'Click Create table & insert (or Insert N rows). Once finished, click Open in SQLite Explorer to inspect or query the data, or Done to return to your sheet.',
    ],
    tips: [
      'When sending a subset of rows inside a structured table, FolioSheets automatically keeps the table’s header row for column names and mapping.',
      'Required columns that are left unmapped during Insert into existing show a warning highlight so you can match them before inserting.',
    ],
  },
  {
    id: 'pivot-tables',
    title: 'Pivot Tables',
    category: 'Analysis',
    summary:
      'Summarize large ranges or structured tables into interactive cross-tabs with sorting, filters, grand totals, and CSV export.',
    steps: [
      'Select a range or click inside a structured table, then click Pivot in the toolbar to create a pivot table on the worksheet (or add one directly inside a Dashboard).',
      'In the Pivot Editor drawer, add source fields to Rows, Columns, Filters, and Values.',
      'Choose an aggregation for each value (Sum, Average, Count, CountA, Min, Max, Median, Product, or Count unique), adjust number formatting, or display values as % of grand total, row total, or column total.',
      'Sort rows and columns A–Z or Z–A, toggle grand totals, or click Export CSV to download the summarized table.',
      'Click Move or Copy in the Pivot Editor drawer (or right-click a pivot table) to relocate or paste a full duplicate—preserving source, rows, columns, filters, values, sorting, and calculated fields—onto any sheet cell or a + New worksheet tab.',
    ],
    tips: [
      'Pivot outputs are written as real numeric cells on the sheet, so charts and formulas can reference them directly.',
      'Clicking another pivot table while the Pivot Editor drawer is open automatically switches the settings panel to the newly selected pivot.',
      'Pivot anchors, rendered bounds, and range-based sources (including cross-sheet references) automatically shift when rows or columns are inserted or deleted.',
      'When pasting a copy, FolioSheets automatically suggests an open location and checks the full footprint so you do not overwrite the original or neighboring pivots.',
      'Duplicating a worksheet automatically copies all pivot tables on that tab and rebinds their same-sheet source ranges to the new sheet.',
      'Worksheet pivot tables automatically adapt to both Light Mode and Dark Mode.',
    ],
  },
  {
    id: 'pivot-calculated-fields',
    title: 'Pivot Calculated Fields',
    category: 'Analysis',
    summary:
      'Create custom formula columns inside any pivot table using field chips, aggregate-first math, common functions, and divide-by-zero fallbacks.',
    steps: [
      'Open the Pivot Editor drawer and click + Calculated inside the Values section.',
      'Give the field a name, then build your expression in the formula bar by clicking source-field chips (inserted as [FieldName]) and quick-insert operator or function buttons.',
      'Check the live validation message and grand-total preview as you type, and pick a Number Format such as Currency or Percent.',
      'Optionally set "If error / ÷0" to custom text (for example N/A); leave it empty to display a blank cell on divide-by-zero or calculation errors.',
      'For structured table sources, click a saved metric chip to insert it in one click, or save a calculated field back to the table’s Saved Metrics so pivots, charts, and KPI cards stay in sync.',
    ],
    tips: [
      'Formulas evaluate aggregate-first: unwrapped [Field] defaults to SUM([Field]) for each group. Wrap with AVG, COUNT, MIN, MAX, MEDIAN, PRODUCT, or DISTINCT to override.',
      'Supports arithmetic (+ - * / ^), comparisons (= <> != < <= > >=), and functions including IF (short-circuiting), IFERROR, COALESCE, AND, OR, NOT, ABS, ROUND, ROUNDUP, ROUNDDOWN, INT, FLOOR, CEIL/CEILING, MOD, SQRT, and POW.',
      'Calculated fields save automatically with your workbook and work in worksheet pivots, Dashboard pivots, CSV exports, and pivot charts.',
    ],
  },
  {
    id: 'dashboards-insights',
    title: 'Dashboards, Insights, Presentation & Export',
    category: 'Visuals',
    summary:
      'Build multi-page presentation dashboards combining charts, pivot tables, rich text boxes, and live cell ranges, present them full screen as slides, or export them as PDF or images.',
    steps: [
      'Click + Dashboard in the bottom tab bar (next to the blue + Sheet button) to add a dashboard tab to your workbook.',
      'Choose a layout mode in the dashboard header: 2 Vertical, 2 Horizontal, 2×2 Grid, or Canvas (for unlimited objects on a flexible 24-column snap grid that auto-scales to always fit your screen).',
      'Fill any empty slot—or add freely in Canvas mode—using New chart, New pivot, KPI card, Cell range, Text box, or Add existing (to link charts and pivot tables already on your worksheets).',
      'In fixed layouts, drag items between slots to swap positions. In Canvas mode, drag anywhere on the stage, resize from the edges or corner handle, and overlap cards freely (with Bring to front / Send to back controls).',
      'Use the Insights pager below the header to create multiple pages—click Prev/Next to step through pages, double-click an Insight tab to rename it, drag tabs to reorder them, or use the tab menu to duplicate or delete pages.',
      'Click Present in the dashboard header to enter full-screen Presentation Mode—authoring tools hide automatically so you can click between Insight pages like slides (and optionally toggle read-only dashboard filters). Press Esc or Exit to return.',
      'Click Export to pick which Insight pages to include and download them as a single Landscape PDF (one page per Insight) or as PNG or JPG images.',
    ],
    tips: [
      'Switching an existing 2 Vertical, 2 Horizontal, or 2×2 Grid page to Canvas automatically converts its cards into matching positions, and extra cards remain preserved if you switch back.',
      'Dashboard-owned New chart and New pivot cards live directly inside the dashboard without cluttering your worksheets, and inline pivots open the full Pivot Editor drawer (including calculated fields).',
      'Cell range cards link to a structured table or A1 range and let you toggle gridlines, row/column headers, and Fit width.',
      'Text box cards support headings, bulleted and numbered lists, bold/italic/underline/strikethrough, alignment, and custom text or background colors.',
      'Exports automatically render in crisp light print styling even when you are using Dark Mode.',
    ],
  },
  {
    id: 'kpi-cards',
    title: 'Dashboard KPI Cards',
    category: 'Visuals',
    summary:
      'Highlight headline numbers on any dashboard using live cell ranges, structured table aggregations, pivot-style calculated formulas, or saved table metrics.',
    steps: [
      'Click KPI in the dashboard header (or select KPI card inside an empty slot) to create a metric card.',
      'Choose a Cell range source or a Structured table source. For tables, switch between Field aggregations (Sum, Average, Count, Min, Max, and more), custom inline Formula expressions, or one-click Saved metrics.',
      'Optionally enable a secondary submetric, customize the KPI title, number format, and accent theme, and save inline formulas directly as reusable table metrics.',
    ],
    tips: [
      'Table KPI formulas use the exact same aggregate-first calculation engine as pivot tables and Table-mode charts, including divide-by-zero and error fallback text.',
    ],
  },
  {
    id: 'formulas-refs',
    title: 'Formulas, Dynamic Arrays & Structured References',
    category: 'Formulas',
    summary:
      'Write spreadsheet formulas with live autocomplete, argument hints, click-to-pick references, nested {...} array literals, dynamic arrays, and Table[Field] notation.',
    steps: [
      'Start any cell with = to launch function autocomplete and live argument signatures.',
      'While editing a formula, click or drag cells on the grid to insert their A1 references without losing focus.',
      'Compose inline arrays using {...} with commas (,) to join side by side and semicolons (;) to stack vertically. You can nest {...} literals, cell ranges, or expressions inside one another (for example ={{1, 2}, {3, 4}} or =FLATTEN({{1, 2}, {3, 4}}, A1:B3)).',
      'Reference structured table columns by name using TableName[FieldName] (for example =SUM(Sales[Amount])). Copy references directly from Table → Manage.',
    ],
    tips: [
      'Click any function name in the autocomplete popup or signature bar to jump straight to its full entry in the Functions tab.',
      'Dynamic array functions such as FILTER, SORT, UNIQUE, SEQUENCE, FLATTEN, HSTACK, and VSTACK automatically spill into adjacent empty cells.',
      'When nested {...} literals, HSTACK, or VSTACK combine uneven rows or columns, missing slots are padded with #N/A (arrays exceeding 50,000 cells return #NUM!).',
    ],
  },
  {
    id: 'named-ranges',
    title: 'Named Ranges & Name Manager',
    category: 'Formulas',
    summary:
      'Give cells or ranges readable names you can reuse in formulas across the workbook, then rename or repoint them anytime.',
    steps: [
      'Click Names in the toolbar to open the Name Manager (or select cells, right-click, and choose Define named range…).',
      'Enter a name and assign its sheet and A1 reference directly or with the visual range picker.',
      'Type a named range directly into any formula across any worksheet—renaming a range or changing its reference in the Name Manager updates formulas automatically.',
    ],
    tips: [
      'When named ranges or named functions exist, the toolbar button displays the combined count as Names (N).',
      'Switch to the Named functions tab inside Name Manager to create reusable custom functions separately from named ranges.',
      'Named ranges are saved inside each workbook and retained across sessions.',
    ],
  },
  {
    id: 'named-functions-lambda',
    title: 'Named Functions, LET & LAMBDA',
    category: 'Formulas',
    summary:
      'Create reusable custom worksheet functions with optional parameters and use LET, LAMBDA, ISOMITTED, and dynamic array helpers directly in formulas.',
    steps: [
      'Click Names in the toolbar and switch to the Named functions tab to create, edit, rename, or delete custom functions for your workbook.',
      'Add required or optional parameters with descriptions, click any parameter chip to insert it into the body formula, and check the live syntax indicator before saving.',
      'Call your custom function anywhere in the workbook—it appears in formula autocomplete with live parameter signature hints.',
      'Use LET(name, value, ..., calculation) to simplify complex formulas, LAMBDA(params..., body)(args...) for inline anonymous logic, ISOMITTED(param) for optional arguments, and MAP, REDUCE, SCAN, BYROW, BYCOL, or MAKEARRAY to transform arrays (including shorthand built-in or named function names like BYROW(A1:C5, SUM)).',
    ],
    tips: [
      'Renaming a named function automatically updates direct calls and trailing eta-lambda helper arguments across cells, table calculated fields, and other named function bodies.',
      'Direct or mutual recursion, uncalled LAMBDA values, and runaway loops are safely guarded and return #CALC! or #NUM! instead of freezing the tab.',
      'Named functions are saved inside your .lgrid.json workbook file and validated automatically on import.',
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
    id: 'dropdowns',
    title: 'Dropdowns',
    category: 'Formatting',
    summary:
      'Create reusable, color-coded dropdown lists for worksheet cells and structured table columns to keep entries consistent and fast.',
    steps: [
      'Select one or more cells and click Dropdowns in the toolbar to open the dropdown manager (it shows your live dropdown count when lists exist).',
      'Click New dropdown, name your list, add options below it, and click the color swatch next to any option to pick its pill color.',
      'Click Apply to cell (or Apply to N cells) to assign the dropdown to your selection. Click a dropdown pill on the grid to choose an option, use Arrow keys + Enter, or click Type to enter a custom value or formula.',
      'In a structured table’s Add Row form, click Set as dropdown next to any field to bind an existing list or create a new one for every row in that column.',
    ],
    tips: [
      'Lists with more than 6 options automatically show a search box so you can filter choices quickly.',
      'Click Edit inside any open cell dropdown popover—or return to Dropdowns in the toolbar—to rename the list, recolor/rename/remove options, or see how many cells use it.',
      'To unlink a selection, open Dropdowns and click Remove dropdown from selection.',
      'Clear removes the cell’s current value without removing the dropdown itself.',
    ],
  },
  {
    id: 'freeze-panes',
    title: 'Freeze Rows & Columns',
    category: 'Editing',
    summary:
      'Lock both header rows and leading columns in place simultaneously while scrolling large sheets.',
    steps: [
      'Select the cell where you want scrolling to begin and click Freeze in the toolbar.',
      'Choose "Up to Row & Col" to lock both rows and columns at your active cell in one click, or adjust the row and column counts independently with the steppers, numeric inputs, or quick presets.',
      'You can also right-click row or column headers to freeze or unfreeze directly.',
    ],
    tips: [
      'Frozen row and column counts automatically adjust downward when frozen rows or columns are deleted.',
    ],
  },
  {
    id: 'view-options',
    title: 'View Options (Gridlines, Headers, Zoom & Sidebar)',
    category: 'Editing',
    summary:
      'Customize your spreadsheet workspace from the View menu on the first toolbar row.',
    steps: [
      'Click View on the first toolbar row (next to Freeze) to open the view options menu.',
      'Use the − / + controls, click the percentage readout to reset to 100%, or pick a quick preset (75%, 100%, 125%, or 150%) to zoom the grid from 50% to 200%.',
      'Toggle Gridlines and Row & column headers for the active sheet, show or hide the Formula bar or Files sidebar, or click Reset to restore defaults.',
    ],
    tips: [
      'Gridlines and header visibility are saved per sheet in your workbook—explicit cell borders, table borders, and frozen dividers remain visible when gridlines are hidden.',
      'Zoom and formula bar visibility preferences are remembered automatically across sessions, and dragging or resizing cells, charts, and text boxes stays aligned at every zoom level.',
    ],
  },
  {
    id: 'floating-text-boxes',
    title: 'Floating Text Boxes',
    category: 'Visuals',
    summary:
      'Add free-floating, draggable, and resizable rich-text notes directly onto any worksheet and copy them across tabs.',
    steps: [
      'Click Text Box on the second toolbar row (next to Pivot) to insert a floating text box onto the current worksheet.',
      'Type and format text with bold, italic, underline, strikethrough, headings (H1/H2), bullet or numbered lists, font size, alignment, vertical alignment, text color, background tint, and an editable title.',
      'Drag the header bar to reposition the text box and drag the bottom-right corner handle to resize it.',
      'Select a text box and press Ctrl/⌘+C (or use the copy button / right-click menu) to copy it, then press Ctrl/⌘+V or right-click → Paste text box on any sheet in your workbook. You can also cut, duplicate, and delete with full undo/redo.',
    ],
    tips: [
      'Floating text boxes are saved inside your .lgrid.json workbook and cloned automatically with fresh IDs when duplicating a sheet.',
      'While you are actively editing text inside a box, copy/paste and arrow keys operate strictly on the text rather than the underlying grid.',
    ],
  },
  {
    id: 'sheet-range-protection',
    title: 'Sheet, Range & Workbook Protection',
    category: 'Editing',
    summary:
      'Lock cell ranges, individual sheets, or the entire workbook to prevent accidental or unauthorized edits, with or without a password.',
    steps: [
      'To protect a range, select cells on the grid, right-click, and choose Protect range….',
      'To protect an entire sheet or the whole workbook, right-click any sheet tab at the bottom and choose Protect sheet… or Protect workbook….',
      'Click Protect on the second toolbar row at any time to view all rules, add new locks, edit notes or passwords, temporarily unlock/re-lock, or remove protections.',
      'Optionally add a label, warning note, and check "Require a password to unlock or remove" to protect the rule with a password.',
    ],
    tips: [
      'Passwords are stored as salted SHA-256 hashes inside the workbook—never as plain text.',
      'Protected sheet tabs display a small lock icon. Attempting to edit, clear, paste, move, format, sort, insert/delete rows or columns, modify text boxes, or rename/delete/reorder locked content opens an unlock prompt.',
      'Protected dashboards switch to read-only mode—you can still browse charts and insight pages, while editing or deleting widgets and metrics is blocked until unlocked.',
      'When a protection rule is unlocked, it stays in the Protect manager so you can re-lock it later in one click without re-entering its password.',
    ],
  },
  {
    id: 'conditional-formatting',
    title: 'Conditional Formatting',
    category: 'Formatting',
    summary:
      'Visually highlight thresholds, trends, duplicates, and relative cell comparisons directly on your worksheets.',
    steps: [
      'Select a range and click Conditional on the second toolbar row to open the conditional formatting manager (it shows your live rule count when rules exist).',
      'Pick a rule type: Cell value (compare to a number or text), Compare to cell (pick a cell directly or enter a named cell/range with relative offsets that carry down each row), Color scale (gradient heat map), Data bars (in-cell horizontal bars), Duplicate rows (highlight full matching rows), Duplicate values, or Unique values.',
      'Customize colors, thresholds, or the target comparison cell, then toggle rules on/off, duplicate them, or adjust the range anytime.',
    ],
    tips: [
      'Compare to cell rules support both standard relative A1 references (so comparing B2 to C2 across B2:B20 evaluates each row against its partner cell) and workbook named cells.',
      'Rules automatically shift when rows or columns are inserted or deleted.',
    ],
  },
  {
    id: 'filtering-sorting',
    title: 'Filter & Sort',
    category: 'Analysis',
    summary:
      'Filter ranges and sort columns ascending or descending from one unified menu on the second toolbar row.',
    steps: [
      'Select a range or click inside a table, then click Filter & Sort on the second toolbar row (grouped alongside Conditional, .sql, and Docs).',
      'Toggle filtering on to add per-column filter popovers, or sort the active column A–Z or Z–A directly from the same menu.',
      'When filtering is active, the Filter & Sort button displays the active filter count without adding extra banner rows above the grid.',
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
      'Multi-row and multi-column selections apply formatting, delete, and insert commands across all selected headers at once—inserting adds the exact number of rows or columns you have selected and shifts formulas, tables, pivots, merges, named ranges, and conditional rules.',
    ],
  },
  {
    id: 'cell-links',
    title: 'Editable & Clickable Cell Links',
    category: 'Editing',
    summary:
      'Add clickable web, email, and phone links inside cells using the toolbar, keyboard shortcut, auto-detected URLs, or the HYPERLINK() function.',
    steps: [
      'Select a cell and click the Link button on the first toolbar row (directly to the right of Merge), right-click the cell and choose Insert/Edit link, or press Ctrl/⌘+K.',
      'Enter optional display text and a destination URL (http://, https://, mailto:, or tel:). Check the live validation and safe link preview, then click Save.',
      'Alternatively, type a full URL directly into a cell for automatic detection, or write a formula such as =HYPERLINK("https://example.com", "Open site").',
      'When a linked cell is selected, use the floating Open, Copy, Edit, and Remove bar to launch, copy, modify, or unlink it without leaving the sheet.',
    ],
    tips: [
      'Only safe http:, https:, mailto:, and tel: links are permitted; unsafe schemes are blocked on both save and load.',
      'Explicit cell links stay intact when applying formatting, borders, dropdown changes, or internal copy/cut/paste.',
    ],
  },
  {
    id: 'find-replace',
    title: 'Find & Replace',
    category: 'Editing',
    summary:
      'Search and replace across a selection, the current sheet, chosen tabs, or the entire workbook with formula awareness, regex support, and a clickable match list.',
    steps: [
      'Press Ctrl/⌘+F or Ctrl/⌘+H (or click Find in the toolbar) to open the Find & Replace panel.',
      'Choose a scope: Selected range, This sheet, Selected sheets (with a sheet checklist), or Workbook.',
      'Use Look in to target Values only, Formulas only, or Values & formulas.',
      'Toggle Match case, Match entire cell, or Use regex (replacement supports $1, $2 capture groups), then click any row in the match list to jump straight to that cell.',
    ],
    tips: [
      'When Look in is set to Values only, formula cells are safely skipped during replace so you do not overwrite formulas accidentally.',
      'Use Replace or Replace All to update matches and undo anytime with Ctrl/⌘+Z.',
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
      'Switch between Quick range, Custom series, and Table modes. In Table mode, pick a structured table, choose an X-axis field (and optional Series split), sort X-axis A → Z or Z → A, and calculate values using aggregations, inline formulas, or saved table metrics.',
      'Choose from column, bar, stacked bar, line, area, pie, or combo charts and customize titles, legends, colors, gridlines, data labels, and numeric left/right Y-axis min/max bounds.',
      'Drag chart cards anywhere on the canvas, resize them from the corner handle, or right-click a chart to edit, duplicate, or delete it.',
    ],
    tips: [
      'By default, charts hide blank/empty/"" X-axis entries and series with blank headers—use the chart settings toggles whenever you want to include them.',
      'Chart cell ranges automatically shift when rows or columns are inserted or deleted.',
      'Duplicating a worksheet automatically copies all charts on that tab and rebinds their same-sheet ranges to the new sheet.',
      'Table-mode calculated charts stay live as your structured table grows or as linked saved metrics are updated.',
    ],
  },
  {
    id: 'sharing-links',
    title: 'Sharing & Snapshot Links',
    category: 'Workspace',
    summary:
      'Share links to local workspace files or send self-contained snapshots across devices with zero server uploads.',
    steps: [
      'Click Share in the top bar to open the Share dialog.',
      'Choose Workspace link to point directly to the file path in your browser workspace or connected folder.',
      'Choose Snapshot link to share across devices (such as desktop to phone). For multi-sheet workbooks, pick whether to include the entire workbook or just the active sheet.',
    ],
    tips: [
      'Snapshot data is stored in the link fragment (#share=), so it never gets uploaded to a server.',
    ],
  },
  {
    id: 'cell-comments',
    title: 'Threaded Cell Comments',
    category: 'Workspace',
    summary:
      'Attach threaded comments with replies, optional author names, and resolve/reopen status directly inside your workbook file so feedback travels with the sheet when you share it.',
    steps: [
      'Right-click any cell and choose Add comment, or select a cell and press Ctrl/⌘+Shift+M.',
      'Enter an optional author name (remembered locally and stored per message inside the file), type your note, and click Post (or press Ctrl/⌘+Enter).',
      'Hover over any cell with a corner triangle (emerald for open, slate for resolved) to preview the thread and quickly Reply or Resolve.',
      'Click Comments in the formatting toolbar to open the side panel, filter between Open, Resolved, and All across this sheet or the whole workbook, search by text/author/cell, and click any item to jump to its cell.',
    ],
    tips: [
      'Comments are saved inside .lgrid.json workbook files with no account required—anyone opening the file sees the full conversation history.',
      'Clearing cell contents, pasting values, or formatting never deletes a comment; delete threads explicitly from the popover or right-click menu.',
      'Inserting or deleting rows and columns automatically shifts comment coordinates to stay aligned with your data.',
    ],
  },
  {
    id: 'sheets-workspace',
    title: 'Worksheets, Split Screen, Dark Mode & Offline Sync',
    category: 'Workspace',
    summary:
      'Organize workbooks cleanly with draggable tabs, hidden file extensions, dark mode, split view, local folder sync, and offline PWA support.',
    steps: [
      'Use + Dashboard and the blue + Sheet buttons at the bottom of the workbook to add tabs. Drag tabs left or right on desktop—or press and hold briefly on touch screens—to reorder them.',
      'Drag any workbook or .sql file from the sidebar onto the left or right edge of the canvas to edit side by side. Both split panes show a slim header bar to swap sides, keep a pane full screen, or close either pane (closing the primary pane promotes the other file automatically), and you can also close split view from the sidebar.',
      'Use the Home button at the top left of the sidebar to return to the Home page, use the root folder switcher to open the offline Browser Workspace or connect up to 5 local folders (Chrome and Edge), and use the single top-bar toggle for Dark/Light mode and the single top Save button for your active file.',
    ],
    tips: [
      'On mobile, new sessions start on the Home page without prompting to reopen a previous folder—you only grant access when you pick a folder.',
      'Workbook file extensions are hidden in the sidebar for a cleaner list while remaining intact on disk so other apps can read them (.csv, .tsv, .db, and .sql extensions stay visible, and full names appear on hover).',
      'All workbooks and calculations run locally with no account required, and the app can be installed for offline use.',
    ],
  },
  {
    id: 'tutorial-starter-workspace',
    title: 'Tutorial Starter Workspace',
    category: 'Workspace',
    summary:
      'Explore FolioSheets hands-on using the built-in tutorial files included in the offline Browser Workspace.',
    steps: [
      'Open Browser Workspace from the Home page (or the sidebar root switcher) to browse the preloaded starter files.',
      'Open Welcome & Tutorial.lgrid.json and walk through its 7 tabs: Start Here (links, comments, and guided tour), Sales Data (SQL-linked structured table with calculated fields, saved metrics, and Order Status dropdowns), Analysis (pivot tables, stacked bar and combo charts, and conditional formatting), Assumptions & Lists (named ranges, dropdowns, and dynamic array formulas using structured references like SalesOrders[Category]), Executive Dashboard (3 Insight pages including a Canvas layout), Send New Table (create a new SQLite table from RegionalCampaigns), and Insert Into Existing (append validated NewCustomers rows into Data/Shop Metrics.db customers).',
      'Inspect Data/Shop Metrics.db in the SQLite Database Editor and open Queries/Sales Orders.sql or Queries/Regional Summary.sql in the SQL IDE—including side-by-side split view with the workbook.',
      'Check Templates/Project Tracker.csv for a ready-to-import CSV example.',
    ],
    tips: [
      'You can refresh the SalesOrders table on Sales Data directly from Queries/Sales Orders.sql after modifying data in Data/Shop Metrics.db.',
      'Existing custom files in your Browser Workspace are preserved whenever starter materials are updated.',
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

export interface DocsBrowserProps {
  /** 'modal' inside FunctionDocsModal, 'embedded' when rendered inline on Home page */
  variant?: 'modal' | 'embedded';
  /** Active signal used to reset tab/selection/focus when modal reopens */
  open?: boolean;
  /** Optional tab to open initially (defaults to 'functions') */
  initialTab?: DocsTab;
  /** Optional function name to jump straight to when opening */
  initialFunctionName?: string | null;
  /** True when the user is currently editing a formula/cell (hides overwrite Insert button) */
  isEditing?: boolean;
  onInsertExample?: (example: string) => void;
  onClose?: () => void;
}

export const DocsBrowser: React.FC<DocsBrowserProps> = ({
  variant = 'modal',
  open = true,
  initialTab,
  initialFunctionName,
  isEditing = false,
  onInsertExample,
  onClose,
}) => {
  const isEmbedded = variant === 'embedded';
  const [activeTab, setActiveTab] = useState<DocsTab>(
    initialTab ?? (isEmbedded ? 'features' : 'functions'),
  );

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
    if (!open || isEmbedded) return;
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
  }, [open, isEmbedded, initialTab, initialFunctionName]);

  // Capture Escape only in modal mode so closing docs never cancels an active formula edit behind it
  useEffect(() => {
    if (!open || isEmbedded || !onClose) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => document.removeEventListener('keydown', onKeyDown, true);
  }, [open, isEmbedded, onClose]);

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

  const content = (
    <div
      className={
        isEmbedded
          ? 'flex h-[680px] w-full flex-col overflow-hidden rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900'
          : 'flex h-[88vh] sm:h-[82vh] max-h-[760px] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl'
      }
      role={isEmbedded ? undefined : 'dialog'}
      aria-modal={isEmbedded ? undefined : 'true'}
      aria-labelledby={isEmbedded ? undefined : 'documentation-modal-title'}
      onClick={isEmbedded ? undefined : (e) => e.stopPropagation()}
    >
      {/* Header */}
      <div className="flex items-center justify-between gap-3 border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-900 px-4 py-3 shrink-0">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#ECFDF5] dark:bg-emerald-950/60 text-[#0D6E52] dark:text-emerald-400">
            <BookOpen className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            <h2
              id={isEmbedded ? undefined : 'documentation-modal-title'}
              className="text-sm font-semibold text-slate-900 dark:text-slate-100"
            >
              Documentation
            </h2>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 tabular-nums truncate">
              {subtitle}
            </p>
          </div>
        </div>

        {!isEmbedded && onClose && (
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-200 hover:text-slate-800 cursor-pointer"
            aria-label="Close documentation"
          >
            <X className="h-4 w-4" />
          </button>
        )}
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
                          {!isEditing && onInsertExample && !isEmbedded && (
                            <button
                              type="button"
                              onClick={() => {
                                onInsertExample(activeDoc.example);
                                onClose?.();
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
  );

  if (isEmbedded) {
    return content;
  }

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-2 sm:p-4"
      onClick={onClose}
    >
      {content}
    </div>
  );
};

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

export const FunctionDocsModal: React.FC<FunctionDocsModalProps> = (props) => (
  <DocsBrowser variant="modal" {...props} />
);
