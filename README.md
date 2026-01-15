# Lightweight Office Document Search (docx/xlsx/pptx)

## Install
```bash
python -m pip install -r requirements.txt
```

## Run
```bash
python office_search.py --root "/path/to/your/folder"
```

Then open http://127.0.0.1:8765

## CLI options
- `--db` (default `files.db`)
- `--port` (default `8765`)
- `--max-size-mb` (default `50`)
- `--limit` (default `50`)
- `--no-open`

## Usage notes
- Index stored in `files.db` by default.
- Only `.docx`, `.xlsx`, `.pptx` are indexed.
- Use the Reindex button (or `/reindex`) after you add/update files.
- The server only binds to `127.0.0.1` and only serves indexed content under `--root`.

## Troubleshooting
- If you see "SQLite FTS5 is not available", install a Python build with FTS5 enabled.
- If parsers are missing, run `python -m pip install -r requirements.txt`.
