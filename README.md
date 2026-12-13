# Peer Review

Self-contained peer-review app for a corporate intranet. Upload a multi-sheet `.xlsx` **or** a Word `.docx`, leave live comments, propose changes (suggestions column or paragraph rewrites), and tick per-reviewer OK marks. Reviewers identify themselves by display name only — no authentication.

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

Open **http://localhost:3847** (override with `PORT=8080 npm start`). The server binds **`0.0.0.0`** by default so other machines on the LAN can use `http://<host-ip>:3847` (for example `http://192.168.4.10:3847`). Override the bind address with `HOST` or `LISTEN_HOST` if needed.

On first start, if no workbook is stored yet, the server builds a sample workbook from inspectable `sample/sample-data.json`.

### Docker (corporate self-host)

Requires Docker 20.10+ and Compose v2. Builds the Node HTTP + WebSocket server (not the Grok Build Next host):

```bash
docker compose up --build -d
```

Compose publishes **`3847:3847`** on all host interfaces. Open **http://localhost:3847** on the Docker host, or `http://<host-lan-ip>:3847` from another device on the same network (for example `http://192.168.4.10:3847`). Workbook bytes and reviews persist in the `peer-review-data` volume (`/app/data` in the container). Override the published port with Compose port mapping if needed. Image sets `PEER_REVIEW_SELF_HOST=1` and `HOST=0.0.0.0` so the container stays in name-only intranet mode and accepts LAN connections.

#### Reverse proxy under a subpath (Caddy)

Asset, API, and WebSocket URLs are **relative**. Behind Caddy `handle_path` (prefix stripped before the container), set the public prefix so the server injects `<base href="/peer/">` and the browser still requests `/peer/...`:

```bash
PEER_REVIEW_BASE_PATH=/peer npm start
# or in compose.yaml:
# PEER_REVIEW_BASE_PATH: "/peer"
```

Example Caddy site snippet (no extra rewrite rules beyond `handle_path`):

```caddy
handle_path /peer* {
	reverse_proxy 127.0.0.1:3847
}
```

Leave `PEER_REVIEW_BASE_PATH` unset (or empty) when serving at the site root — no `<base>` tag is injected then, so relatives resolve from the page URL.

### Grok Build / Next hosting

Published apps use Next.js App Router API routes (`app/api/*`) plus Postgres (`cursor-app.json`). Locally you can exercise that path with:

```bash
npm run build
npm run start:web
```

Corporate self-host keeps `npm start` (Node HTTP + WebSocket, file-backed `data/`).

## How it works

1. Enter a **display name** (stored in the browser for convenience).
2. **New review** uploads a `.xlsx` or `.docx` into its own review session (spreadsheet sample is seeded on first self-host start). Run several reviews in parallel and switch them from the top-bar list. **Replace** swaps the file in the active review; **Delete** removes that review.
3. Sheets appear as tabs for workbooks; Word opens a read-only reading view with an outline (paragraphs, **tables**, **pictures**, and list/outline numbers).
4. Click a **cell**, **row**, or **paragraph** to select. Post a **comment** and pick a category: **`@min`** (minor), **`@maj`** (major), or **`@cmt`** (comment). Everyone on that review sees updates over WebSockets.
5. Tick **This line/paragraph is OK** — each reviewer has their own tick; several people can OK the same place. Coloured ✓ marks show on the row number or paragraph gutter.
6. Add a **suggestion** — for spreadsheets it lands in the **Suggestions** column; for Word it appears under the paragraph as a proposed rewrite.
7. Each review’s bytes, comments, suggestions, and row OK marks persist under `data/reviews/` (or the `reviews` table when using a database).
8. **Download** / **Export review** apply to the **active** review only.

## Exporting comments & suggestions

Use **Export review** in the top bar (appears once there is review activity), or call the API directly:

| Format | URL | Use when |
|--------|-----|----------|
| JSON | `/api/export?format=json` | Automation, archives, tooling |
| Excel | `/api/export?format=xlsx` | Spreadsheet handoff in corporate workflows |

JSON shape: each entry in `comments[]` includes `category` (`@min` / `@maj` / `@cmt`), comment fields, and a nested `suggestions[]` for that sheet + row. Suggestions on a row with no comments appear as `suggestionOnly` entries so they stay associated in the same list (never a disconnected top-level suggestions dump).

Excel: one row per comment; if several suggestions share the row, extra rows repeat under that comment with suggestion columns filled.

## Project layout

```
.
  server/          Node HTTP + WebSocket API
  public/          Static UI (no CDN)
  sample/          Sample workbook
  data/            Runtime persistence (created on start; gitignored)
  Dockerfile       Multi-stage image for corporate self-host
  compose.yaml     Local/intranet Compose stack + data volume
  node_modules/    Vendored dependencies
  package.json
```

## API (summary)

| Method | Path | Purpose |
|--------|------|---------|
| GET | `/api/reviews` | List concurrent reviews |
| DELETE | `/api/reviews/:id` | Delete a review (hosted: owner-only) |
| GET | `/api/document?reviewId=` | Document model + comments for one review |
| POST | `/api/upload` | Multipart `.xlsx`/`.docx` — creates a **new** review (or `?reviewId=` to replace) |
| POST | `/api/release-upload` | Disabled on hosted (ownership is not transferable) |
| POST | `/api/clear-review` | Clear comments/suggestions for a review (hosted: owner-only) |
| POST | `/api/comments` | Add a cell/row comment (`reviewId`, `category`: `min` / `maj` / `cmt`) |
| POST | `/api/suggestions` | Add/replace a row suggestion for the author |
| POST | `/api/oks` | Toggle this reviewer’s OK for a sheet row (`ok`: true/false) |
| GET | `/api/download?reviewId=` | Download workbook with suggestions column (rate-limited) |
| GET | `/api/export?format=json\|xlsx&reviewId=` | Export comments with nested suggestions (rate-limited) |
| WS | `/ws` | Live document / comment / suggestion / row OK / presence (per `reviewId` room) |

## Hosting modes

| Mode | How it is detected | Identity |
|------|--------------------|----------|
| Corporate self-host | `PEER_REVIEW_SELF_HOST=1` (`npm start` sets this) | Typed display name only |
| Grok Build / Cursor hosted | Self-host flag unset (default; fail closed) | Signed-in Cursor person required for document read/write and `/ws` |

On hosted apps there is no seeded sample (empty until someone uploads). Document load, writes, download, and export require a signed-in Cursor person (private or team visibility). The first uploader owns replace/clear rights; ownership cannot be released. Self-host keeps the sample seed and name-only access with no ownership lock.

## Notes

- Access control on self-host is network reachability only.
- **New review** keeps other reviews intact. **Replace** on an existing review clears that review’s comments/suggestions.
- `POST /api/clear-review` clears review data without replacing the file (hosted: review owner only).
- Cap: 40 concurrent reviews per server.
- WebSocket `/ws` caps concurrent connections and message size; hosted requires sign-in.
- Download/export endpoints are rate-limited (by signed-in subject on hosted) and short-cache rebuilt workbooks.
- Optionally write a local `sample/sample-review.xlsx` with `npm run make-sample` (runtime does not require that file).
