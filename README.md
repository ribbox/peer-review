# Peer Review

Self-contained spreadsheet peer-review app for a corporate intranet. Upload a multi-sheet `.xlsx`, browse sheets, leave live comments, and propose changes in a dedicated **Suggestions** column. Reviewers identify themselves by display name only — no authentication.

## Requirements

- Node.js 18+ (no CDN or external UI libraries at runtime)

## Offline / corporate install

All runtime dependencies are vendored under `node_modules/` and locked in `package-lock.json`. On a machine with this folder:

```bash
npm start
```

No `npm install` is required if `node_modules` is present. If you need to reinstall from the lockfile (e.g. after editing dependencies on a networked machine):

```bash
npm ci
```

Then copy the whole repository (including `node_modules`) to the offline host.

## Run

```bash
git clone https://github.com/ribbox/peer-review.git
cd peer-review
npm start
```

Open **http://localhost:3847** (override with `PORT=8080 npm start`).

On first start, if no workbook is stored yet, the server builds a sample workbook from inspectable `sample/sample-data.json`.

## How it works

1. Enter a **display name** (stored in the browser for convenience).
2. **Upload** a `.xlsx` (or use the seeded sample). Sheets appear as tabs; the grid is read-only.
3. Click a **cell** or row number to select. Post a **comment** (cell or entire row). Everyone connected sees it over WebSockets.
4. Add a **suggestion** for the selected row — it lands in the trailing **Suggestions** column with your name, and updates live for all clients.
5. Workbook bytes, comments, and suggestions persist under `data/` on the server so all reviewers share one document.
6. **Download** exports the current grid (including the suggestions column).

## Project layout

```
.
  server/          Node HTTP + WebSocket API
  public/          Static UI (no CDN)
  sample/          Sample workbook
  data/            Runtime persistence (created on start; gitignored)
  node_modules/    Vendored dependencies
  package.json
```

## API (summary)

| Method | Path | Purpose |
|--------|------|---------|
| GET | `/api/document` | Current workbook model + comments + suggestions |
| POST | `/api/upload` | Multipart `.xlsx` upload (`file` field) |
| POST | `/api/comments` | Add a cell/row comment |
| POST | `/api/suggestions` | Add/replace a row suggestion for the author |
| GET | `/api/download` | Download workbook with suggestions column |
| WS | `/ws` | Live document / comment / suggestion / presence |

## Notes

- Access control is network reachability only.
- Uploading a new workbook keeps comments/suggestions only for sheet names that still exist.
- Optionally write a local `sample/sample-review.xlsx` with `npm run make-sample` (runtime does not require that file).
