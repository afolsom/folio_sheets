# FolioSheets

An offline-first, installable spreadsheet web app with no sign-in required. Connect a local folder on your computer to open, organize, move, and edit `.lgrid.json` workbooks and `.csv` / `.tsv` files directly from disk, or use the built-in browser workspace on mobile.

## Features

- **Offline-installable PWA** — click **Install** in the top bar to add FolioSheets to your desktop or home screen, with a single app-wide dark/light mode toggle (including the SQL IDE) and a single top-bar **Save** button for whichever workbook or `.sql` file is active.
- **Local folder sync & Home launcher** — start on the Home page (including on mobile without auto-prompting for previous folders), jump back anytime with the sidebar **Home** button, connect up to 5 local disk folders using the File System Access API (Chrome/Edge), or use the built-in Browser Workspace. Workbook extensions are hidden in the sidebar while remaining intact on disk.
- **Folder organization & unified split view** — browse subdirectories, create/rename/delete/move files via drag-and-drop or the `⋯` menu, reorder bottom tabs (`+ Dashboard` and `+ Sheet`), and drag **workbooks or `.sql` files** to the left or right edge for side-by-side editing with matching header bars to swap, expand, or close either pane (plus close controls in the sidebar).
- **Structured tables, forms, metrics & calculated columns** — turn any range into a named table with dropdown-assisted Add Row forms, `Table[Field]` structured references, auto-expanding rows, calculated columns, and reusable **Saved Table Metrics** with conditional row-level filtering (`SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `AVGIFS`, `MINIFS`, `MAXIFS`, `DISTINCTIFS`).
- **SQLite database editor, `.sql` IDE & export** — connect or create real `.db` / `.sqlite` files offline from **SQLite** in the sidebar with a larger fullscreen-capable modal and resizable sidebars, inspect the **Relational Map**, write and run standalone `.sql` files in the built-in offline SQL IDE (with syntax highlighting, autocomplete, formatting, Find & Replace, Schema/Snippets/History, duplicate-column warnings, and CSV/JSON export), and **Send to SQLite** directly from any table, selection, or range.
- **Pivot tables & calculated fields** — summarize ranges or tables across Rows, Columns, Filters, and Values with sorting, grand totals, `% of total/row/col` modes, copy & paste, auto-switching editor drawer when selecting another pivot, automatic shifting on row/column inserts and deletes, CSV export, and custom **Calculated Fields**.
- **Dashboards, charts & Presentation Mode** — build multi-page presentation dashboards (**+ Dashboard** with 2 Vertical, 2 Horizontal, 2×2 Grid, or unlimited auto-fit **Canvas** layouts with snap-grid drag, edge/corner resize, and card layering) with **New chart** (including Table mode and toggles for blank X-axis/series), **New pivot**, **KPI card**, **Cell range**, **Text box**, or **Add existing** widgets, present full screen as slides, and export selected Insights as light-themed Landscape PDF, PNG, or JPG.
- **Formulas, named ranges & conditional formatting** — full spreadsheet formula engine with autocomplete, click-to-pick references, `$` absolute refs, dynamic arrays (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `FLATTEN`, `HSTACK`, `VSTACK`), nested `{...}` array literals (joining with `,` horizontally and `;` vertically, with `#N/A` padding for uneven rows/columns), workbook-wide **Named Ranges**, and **Conditional Formatting** (cell value, compare to cell with picker & named cells, color scales, data bars, duplicates, and unique values).
- **Formatting, freezing, multi-insert & Filter & Sort** — simultaneous row **and** column freezing, unified **Filter & Sort** menu, full cell styling, borders, date picker, undo/redo, fill handle autofill, find & replace, and multi-row/column selection (inserting N rows or columns to match your selection count while shifting formulas, tables, pivots, merges, named ranges, and conditional rules).
- **Dropdowns** — reusable, color-coded dropdown lists for any cells or structured table columns (via **Dropdowns** in the toolbar or **Set as dropdown** in table forms), with live cell usage counts, keyboard navigation, automatic search filtering for lists over 6 options, and custom value entry.
- **Portable threaded cell comments** — right-click any cell (or press `Ctrl/⌘+Shift+M`) to add threaded comments with replies, optional author names, editing, and resolve/reopen status. Saved directly inside `.lgrid.json` workbooks so comments stay intact when shared, with hover preview cards, a searchable **Comments** side panel, automatic shifting on row/column inserts and deletes, and safe preservation when clearing cell values.
- **Sharing & CSV import/export** — create local **Workspace links** or self-contained `#share=` **Snapshot links** (never uploaded to a server), plus RFC 4180 CSV/TSV import and export.

## Publishing to GitHub Pages (Free)

This project is pre-configured for GitHub Pages with:
- `base: './'` in `vite.config.ts` so assets and service workers resolve on any subpath (`https://<username>.github.io/<repo>/`).
- `.github/workflows/deploy.yml` to build and deploy `dist/` automatically on pushes to `main`.

### Steps
1. Push this repository to GitHub (default branch `main`).
2. In your repository on GitHub, open **Settings → Pages**.
3. Under **Build and deployment → Source**, select **GitHub Actions**.
4. Push a commit (or manually run **Deploy to GitHub Pages** in the **Actions** tab). Your app will be published at `https://<username>.github.io/<repo>/`.

## Local Development

```bash
npm install
npm run dev
```

To build locally for production:

```bash
npm run build
```
