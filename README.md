# FolioSheets

An offline-first, installable spreadsheet web app with no sign-in required. Connect a local folder on your computer to open, organize, move, and edit `.lgrid.json` workbooks and `.csv` / `.tsv` files directly from disk, or use the built-in browser workspace on mobile.

## Features

- **Offline-installable PWA** — click **Install** in the top bar to add FolioSheets to your desktop or home screen, with full dark and light mode support.
- **Local folder sync & clean workspace** — connect up to 5 local disk folders using the File System Access API (Chrome/Edge) or use the built-in Browser Workspace on mobile. Workbook extensions are hidden in the sidebar while remaining intact on disk for other apps.
- **Folder organization & split view** — browse subdirectories, create/rename/delete/move files via drag-and-drop or the `⋯` menu, reorder bottom tabs (`+ Dashboard` and `+ Sheet`), and drag files to the left or right edge to edit side by side.
- **Structured tables, forms & calculated columns** — turn any range into a named table with dropdown-assisted Add Row forms, `Table[Field]` structured references, auto-expanding rows, and calculated columns whose formulas fill down automatically.
- **SQLite database editor & export** — connect or create real `.db` / `.sqlite` files offline from the **SQLite** button next to **Data Entry** in the sidebar, browse and edit records, inspect the **Relational Map**, edit schemas, sync saved SQL queries into worksheet tables, and **Send to SQLite** directly from any structured table, selection, or range (creating a new table or inserting into an existing one with type inference and column mapping).
- **Pivot tables & calculated fields** — summarize ranges or tables across Rows, Columns, Filters, and Values with sorting, grand totals, `% of total/row/col` modes, CSV export, and custom **Calculated Fields** (field chips + formula bar, aggregate-first evaluation, arithmetic & common functions, live preview, and blank/custom divide-by-zero fallbacks).
- **Dashboards, charts & Insights export** — build multi-page presentation dashboards (**+ Dashboard** with 2 Vertical, 2 Horizontal, or 2×2 Grid layouts) by adding **New chart**, **New pivot**, **Cell range**, **Text box**, or **Add existing** widgets, drag between slots to swap positions, organize/rename/reorder/duplicate **Insights** pages, and export selected Insights as light-themed Landscape PDF, PNG, or JPG.
- **Formulas & dynamic arrays** — full spreadsheet formula engine with autocomplete, click-to-pick references, `$` absolute refs, dynamic arrays (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`), lookup, math, stats, logical, text, and date/time functions.
- **Formatting, freezing & Filter & Sort** — simultaneous row **and** column freezing (up to any row and column via **Freeze** or header menus), unified **Filter & Sort** menu, full cell styling, borders, date picker, undo/redo, fill handle autofill, find & replace, and multi-row/column selection.
- **Dropdowns** — reusable, color-coded dropdown lists for any cells or structured table columns (via **Dropdowns** in the toolbar or **Set as dropdown** in table forms), with live cell usage counts, keyboard navigation, automatic search filtering for lists over 6 options, and custom value entry.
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
