# AGENTS.md — Lightweight Office-Docs Search (docx/xlsx/pptx)

## Goal
A lightweight local app (single Python script) that scans a directory of **.docx, .xlsx, .pptx** files, extracts text, indexes it into a local SQLite database (FTS5), and provides a tiny browser UI to search and preview results.

## Why SQLite
SQLite is a single-file DB (`files.db`) that stores:
- document metadata (path, mtime, size, type)
- full-text index (FTS5) for fast search

No external DB server required.

## Constraints
- Keep it light:
  - Prefer **one** Python script: `office_search.py`
  - Use Python stdlib for the web UI: `http.server`
  - Use SQLite via stdlib `sqlite3`
- Non-stdlib deps are allowed **only for parsing Office files**:
  - `.docx`: `python-docx`
  - `.xlsx`: `openpyxl`
  - `.pptx`: `python-pptx`
- Localhost only (default bind `127.0.0.1`)
- Do not read/serve files outside the configured root directory.

## File text extraction rules
### DOCX
- Extract:
  - paragraph text
  - table cell text
- Join with newlines.

### XLSX
- Extract:
  - sheet name
  - cell values (strings/numbers/dates)
- Skip empty cells.
- Use `data_only=True` (values, not formulas) by default.
- Join as lines like: `Sheet1!A1: value`

### PPTX
- Extract:
  - slide title (if present)
  - text from all shapes that have text frames
- Join with lines like: `Slide 3: ...`

## Indexing rules
- Crawl recursively under `--root`.
- Only include `.docx .xlsx .pptx`.
- Skip very large files by default (e.g., `--max-size-mb 50`).
- Store metadata:
  - path (unique)
  - ext
  - mtime (int)
  - size (int)
- Incremental indexing:
  - If file new or (mtime/size) changed, re-extract and update.
  - If file missing, remove from DB.

## Search behavior
- Keyword AND search by default.
- Support phrase queries with quotes.
- Return:
  - path
  - snippet with match highlight (basic HTML)
- Limit default 50.

## UI behavior
- Single page `/`:
  - search box
  - optional filter by extension
  - results list with snippet
- Preview page `/file?path=...`:
  - shows extracted text (first N chars/lines)
  - shows metadata
- Optional button: “Reindex” calls `/reindex`.

## Safety
- Only bind to localhost.
- Only preview files that are indexed and inside root.
- HTML-escape everything.

## Deliverables
- `office_search.py` (single script)
- `requirements.txt`
- `README.md`
