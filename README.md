# FolioSheets

An offline-first, installable spreadsheet web app with no sign-in required. Connect a local folder on your computer to open, organize, move, and edit `.lgrid.json` workbooks and `.csv` / `.tsv` files directly from disk, or use the built-in browser workspace on mobile.

## Features

- **Offline-installable PWA** — click **Install** in the top bar to add FolioSheets to your desktop or home screen.
- **Local folder sync** — connect a folder on your machine using the File System Access API (Chrome/Edge). The folder handle is remembered in IndexedDB so FolioSheets re-opens it on return.
- **Folder organization** — browse subdirectories, create new files and folders, rename, delete, and move files via drag-and-drop or the `⋯` **Move to…** menu.
- **Formulas** — `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `COUNTIF`, `SUMIF`, `AVERAGEIF`, `MIN`, `MAX`, `MEDIAN`, `PRODUCT`, `SUMPRODUCT`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `ABS`, `SQRT`, `POWER`, `MOD`, `INT`, `FLOOR`, `CEIL`, `CONCAT`, `UPPER`, `LOWER`, `PROPER`, `TRIM`, `LEN`, `LEFT`, `RIGHT`, `MID`, `TODAY`, `NOW`, ranges (`A1:B10`), and `$` absolute references.
- **Formatting & editing** — bold, italic, underline, strikethrough, alignment, text/fill colors, borders, number/currency/percent formats, decimal controls, wrap text, sorting, frozen top row, undo/redo, fill handle autofill, copy/cut/paste, find & replace, and multi-sheet tabs.
- **CSV import & export** — RFC 4180 compliant import (save as file, add as sheet tab, or replace active sheet) and export (calculated values or raw formulas).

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
