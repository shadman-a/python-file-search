#!/usr/bin/env python3
import argparse
import html
import os
import re
import sqlite3
import sys
import time
import urllib.parse
import webbrowser
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, HTTPServer

try:
    from docx import Document
    from openpyxl import load_workbook
    from pptx import Presentation
except ImportError as exc:
    raise SystemExit(
        "Missing dependencies. Install with: python -m pip install -r requirements.txt"
    ) from exc


ALLOWED_EXTS = {"docx", "xlsx", "pptx"}
PREVIEW_LIMIT = 50000
SNIPPET_TOKENS = 20
HIGHLIGHT_START = "[[HIGHLIGHT_START]]"
HIGHLIGHT_END = "[[HIGHLIGHT_END]]"


STYLE = """
:root {
  --bg1: #f7f1e4;
  --bg2: #d9e6dd;
  --panel: #fff9ef;
  --ink: #1f1a16;
  --muted: #5e564e;
  --accent: #d17a22;
  --accent-2: #2e6f72;
  --border: #d2c7b6;
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  font-family: "Palatino Linotype", "Book Antiqua", Palatino, serif;
  color: var(--ink);
  background: linear-gradient(140deg, var(--bg1), var(--bg2));
  min-height: 100vh;
}

body::before {
  content: "";
  position: fixed;
  inset: 0;
  background-image:
    radial-gradient(circle at 15% 10%, rgba(255, 255, 255, 0.7), transparent 45%),
    radial-gradient(circle at 85% 20%, rgba(255, 255, 255, 0.5), transparent 40%),
    repeating-linear-gradient(135deg, rgba(0, 0, 0, 0.03) 0 1px, transparent 1px 18px);
  pointer-events: none;
  z-index: 0;
}

.page {
  position: relative;
  z-index: 1;
  max-width: 980px;
  margin: 0 auto;
  padding: 40px 24px 80px;
  animation: pageIn 500ms ease-out;
}

@keyframes pageIn {
  from { opacity: 0; transform: translateY(12px); }
  to { opacity: 1; transform: translateY(0); }
}

header {
  display: flex;
  flex-wrap: wrap;
  align-items: baseline;
  justify-content: space-between;
  gap: 12px;
}

h1 {
  margin: 0;
  font-family: "Trebuchet MS", "Lucida Grande", "Lucida Sans Unicode", sans-serif;
  font-size: 2rem;
  letter-spacing: 0.02em;
}

.subtitle {
  color: var(--muted);
  margin-top: 6px;
}

.panel {
  margin-top: 24px;
  background: var(--panel);
  border: 1px solid var(--border);
  border-radius: 16px;
  padding: 20px;
  box-shadow: 0 8px 24px rgba(0, 0, 0, 0.08);
}

form.search {
  display: grid;
  grid-template-columns: 1fr auto auto;
  gap: 12px;
  align-items: center;
}

input[type="text"], select {
  width: 100%;
  padding: 10px 12px;
  border-radius: 10px;
  border: 1px solid var(--border);
  background: #fff;
  font-size: 1rem;
}

button, .link-button {
  appearance: none;
  border: none;
  padding: 10px 16px;
  border-radius: 999px;
  background: var(--accent);
  color: #fff;
  font-weight: 700;
  cursor: pointer;
  text-decoration: none;
  display: inline-block;
  text-align: center;
}

.secondary {
  background: var(--accent-2);
}

.meta {
  margin-top: 12px;
  color: var(--muted);
  font-size: 0.95rem;
}

.results {
  margin-top: 20px;
  display: grid;
  gap: 16px;
}

.result {
  border: 1px solid var(--border);
  border-radius: 14px;
  padding: 14px 16px;
  background: #fff;
  animation: rise 300ms ease-out both;
  animation-delay: calc(var(--i) * 40ms);
}

@keyframes rise {
  from { opacity: 0; transform: translateY(8px); }
  to { opacity: 1; transform: translateY(0); }
}

.result a {
  color: var(--accent-2);
  text-decoration: none;
  font-weight: 700;
  word-break: break-all;
}

.snippet {
  margin-top: 8px;
  color: var(--ink);
  line-height: 1.5;
}

mark {
  background: #ffd38a;
  padding: 0 3px;
  border-radius: 4px;
}

.error {
  background: #fff2f2;
  border: 1px solid #e6b8b8;
  color: #7b2d2d;
  padding: 12px 14px;
  border-radius: 10px;
}

pre {
  white-space: pre-wrap;
  font-family: "Courier New", Courier, monospace;
  background: #fff;
  border: 1px solid var(--border);
  padding: 16px;
  border-radius: 12px;
  line-height: 1.4;
}

@media (max-width: 720px) {
  form.search {
    grid-template-columns: 1fr;
  }
  header {
    flex-direction: column;
    align-items: flex-start;
  }
}
"""


@dataclass(frozen=True)
class AppConfig:
    root: str
    db_path: str
    host: str
    port: int
    max_size_bytes: int
    default_limit: int


def get_connection(db_path: str) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    return conn


def init_db(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS files (
            path TEXT PRIMARY KEY,
            ext TEXT,
            mtime INTEGER,
            size INTEGER
        )
        """
    )
    try:
        conn.execute(
            "CREATE VIRTUAL TABLE IF NOT EXISTS files_fts USING fts5(path UNINDEXED, content)"
        )
    except sqlite3.OperationalError as exc:
        if "fts5" in str(exc).lower():
            raise RuntimeError(
                "SQLite FTS5 is not available. Use a Python build with SQLite FTS5 enabled."
            ) from exc
        raise
    conn.commit()


def is_under_root(path: str, root: str) -> bool:
    try:
        return os.path.commonpath([root, path]) == root
    except ValueError:
        return False


def iter_office_files(root: str):
    for dirpath, _, filenames in os.walk(root):
        for filename in filenames:
            ext = os.path.splitext(filename)[1].lower().lstrip(".")
            if ext not in ALLOWED_EXTS:
                continue
            full_path = os.path.join(dirpath, filename)
            real_path = os.path.realpath(full_path)
            if not is_under_root(real_path, root):
                continue
            yield real_path, ext


def extract_docx(path: str) -> str:
    doc = Document(path)
    parts = []
    for para in doc.paragraphs:
        if para.text:
            parts.append(para.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text:
                    parts.append(cell.text)
    return "\n".join(parts)


def extract_xlsx(path: str) -> str:
    wb = load_workbook(path, data_only=True, read_only=True)
    lines = []
    try:
        for ws in wb.worksheets:
            sheet_name = ws.title
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    lines.append(f"{sheet_name}!{cell.coordinate}: {cell.value}")
    finally:
        wb.close()
    return "\n".join(lines)


def extract_pptx(path: str) -> str:
    prs = Presentation(path)
    lines = []
    for idx, slide in enumerate(prs.slides, start=1):
        chunks = []
        title_shape = getattr(slide.shapes, "title", None)
        if title_shape is not None and title_shape.has_text_frame:
            title_text = " ".join(title_shape.text.split())
            if title_text:
                chunks.append(title_text)
        for shape in slide.shapes:
            if title_shape is not None and shape == title_shape:
                continue
            if not getattr(shape, "has_text_frame", False):
                continue
            text = " ".join(shape.text.split())
            if text:
                chunks.append(text)
        if chunks:
            lines.append(f"Slide {idx}: {' '.join(chunks)}")
    return "\n".join(lines)


def extract_text(path: str, ext: str) -> str:
    if ext == "docx":
        return extract_docx(path)
    if ext == "xlsx":
        return extract_xlsx(path)
    if ext == "pptx":
        return extract_pptx(path)
    return ""


def format_mtime(mtime: int) -> str:
    try:
        return time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(mtime))
    except Exception:
        return str(mtime)


def format_size(num_bytes: int) -> str:
    units = ["B", "KB", "MB", "GB", "TB"]
    size = float(num_bytes)
    for unit in units:
        if size < 1024.0:
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} {unit}"
        size /= 1024.0
    return f"{size:.1f} PB"


def split_query(query: str):
    return re.findall(r'"[^"]+"|\S+', query)


def escape_fts_token(token: str) -> str:
    if re.fullmatch(r"[A-Za-z0-9_]+", token):
        return token
    escaped = token.replace('"', '""')
    return f'"{escaped}"'


def build_fts_query(query: str) -> str:
    parts = split_query(query.strip())
    if not parts:
        return ""
    cleaned = []
    for part in parts:
        if len(part) >= 2 and part.startswith('"') and part.endswith('"'):
            cleaned.append(part)
        else:
            cleaned.append(escape_fts_token(part))
    return " AND ".join(cleaned)


def terms_for_highlight(query: str):
    terms = []
    for part in split_query(query):
        part = part.strip()
        if not part:
            continue
        if len(part) >= 2 and part.startswith('"') and part.endswith('"'):
            terms.append(part[1:-1])
        else:
            terms.append(part)
    return [term for term in terms if term]


def escape_snippet(snippet: str) -> str:
    escaped = html.escape(snippet)
    escaped = escaped.replace(html.escape(HIGHLIGHT_START), "<mark>")
    escaped = escaped.replace(html.escape(HIGHLIGHT_END), "</mark>")
    return escaped


def apply_highlight(text: str, terms) -> str:
    if not terms:
        return html.escape(text)
    highlighted = text
    for term in sorted(set(terms), key=len, reverse=True):
        if not term:
            continue
        pattern = re.compile(re.escape(term), re.IGNORECASE)
        highlighted = pattern.sub(
            lambda match: f"{HIGHLIGHT_START}{match.group(0)}{HIGHLIGHT_END}",
            highlighted,
        )
    return escape_snippet(highlighted)


def simple_snippet(content: str, terms, max_len: int = 240) -> str:
    if not content:
        return ""
    lowered = content.lower()
    positions = [
        lowered.find(term.lower()) for term in terms if term and term.lower() in lowered
    ]
    start = 0
    if positions:
        idx = min(positions)
        start = max(0, idx - 60)
    end = min(len(content), start + max_len)
    snippet = content[start:end]
    if start > 0:
        snippet = "..." + snippet
    if end < len(content):
        snippet = snippet + "..."
    return apply_highlight(snippet, terms)


def search_files(
    db_path: str,
    query: str,
    ext_filter: str,
    limit: int,
):
    fts_query = build_fts_query(query)
    if not fts_query:
        return []
    conn = get_connection(db_path)
    use_snippet = True
    params = [HIGHLIGHT_START, HIGHLIGHT_END, "...", SNIPPET_TOKENS, fts_query]
    sql = """
        SELECT files.path, files.ext, files.mtime, files.size,
               snippet(files_fts, 1, ?, ?, ?, ?) AS snip
        FROM files_fts
        JOIN files ON files.path = files_fts.path
        WHERE files_fts MATCH ?
    """
    if ext_filter:
        sql += " AND files.ext = ?"
        params.append(ext_filter)
    sql += " ORDER BY bm25(files_fts) LIMIT ?"
    params.append(limit)
    try:
        rows = conn.execute(sql, params).fetchall()
    except sqlite3.OperationalError as exc:
        if "snippet" not in str(exc).lower():
            conn.close()
            raise
        use_snippet = False
        params = [fts_query]
        sql = """
            SELECT files.path, files.ext, files.mtime, files.size, files_fts.content
            FROM files_fts
            JOIN files ON files.path = files_fts.path
            WHERE files_fts MATCH ?
        """
        if ext_filter:
            sql += " AND files.ext = ?"
            params.append(ext_filter)
        sql += " ORDER BY bm25(files_fts) LIMIT ?"
        params.append(limit)
        rows = conn.execute(sql, params).fetchall()
    results = []
    terms = terms_for_highlight(query)
    for row in rows:
        if use_snippet:
            snippet_html = escape_snippet(row["snip"] or "")
        else:
            snippet_html = simple_snippet(row["content"] or "", terms)
        results.append(
            {
                "path": row["path"],
                "ext": row["ext"],
                "mtime": row["mtime"],
                "size": row["size"],
                "snippet": snippet_html,
            }
        )
    conn.close()
    return results


def get_file_record(db_path: str, path: str):
    conn = get_connection(db_path)
    row = conn.execute(
        """
        SELECT files.path, files.ext, files.mtime, files.size, files_fts.content
        FROM files
        JOIN files_fts ON files_fts.path = files.path
        WHERE files.path = ?
        """,
        (path,),
    ).fetchone()
    conn.close()
    return row


def reindex(config: AppConfig):
    start_time = time.time()
    conn = get_connection(config.db_path)
    init_db(conn)
    existing = {
        row["path"]: (row["mtime"], row["size"])
        for row in conn.execute("SELECT path, mtime, size FROM files")
    }
    seen = set()
    stats = {
        "scanned": 0,
        "indexed": 0,
        "updated": 0,
        "skipped": 0,
        "removed": 0,
        "errors": 0,
    }
    for path, ext in iter_office_files(config.root):
        stats["scanned"] += 1
        try:
            st = os.stat(path)
        except OSError:
            stats["errors"] += 1
            continue
        if st.st_size > config.max_size_bytes:
            stats["skipped"] += 1
            continue
        seen.add(path)
        mtime = int(st.st_mtime)
        size = int(st.st_size)
        previous = existing.get(path)
        if previous and previous == (mtime, size):
            continue
        try:
            content = extract_text(path, ext)
        except Exception as exc:
            print(f"Error extracting {path}: {exc}", file=sys.stderr)
            stats["errors"] += 1
            continue
        conn.execute(
            """
            INSERT INTO files (path, ext, mtime, size)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(path) DO UPDATE SET
                ext = excluded.ext,
                mtime = excluded.mtime,
                size = excluded.size
            """,
            (path, ext, mtime, size),
        )
        conn.execute("DELETE FROM files_fts WHERE path = ?", (path,))
        conn.execute(
            "INSERT INTO files_fts (path, content) VALUES (?, ?)",
            (path, content),
        )
        if previous:
            stats["updated"] += 1
        else:
            stats["indexed"] += 1
    for path in set(existing.keys()) - seen:
        conn.execute("DELETE FROM files WHERE path = ?", (path,))
        conn.execute("DELETE FROM files_fts WHERE path = ?", (path,))
        stats["removed"] += 1
    conn.commit()
    conn.close()
    stats["duration"] = time.time() - start_time
    return stats


def html_page(title: str, body: str) -> str:
    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)}</title>
  <style>
{STYLE}
  </style>
</head>
<body>
  <div class="page">
    {body}
  </div>
</body>
</html>"""


def render_search_page(config: AppConfig, query: str, ext_filter: str, results, error):
    escaped_query = html.escape(query or "")
    ext_filter = ext_filter if ext_filter in ALLOWED_EXTS else ""
    options = [
        ("", "All types"),
        ("docx", "DOCX"),
        ("xlsx", "XLSX"),
        ("pptx", "PPTX"),
    ]
    options_html = "\n".join(
        f'<option value="{value}"{" selected" if value == ext_filter else ""}>{label}</option>'
        for value, label in options
    )
    summary = ""
    if query:
        summary = f"<div class=\"meta\">Results: {len(results)}</div>"
    else:
        summary = "<div class=\"meta\">Type a search to see results.</div>"
    error_html = f'<div class="error">{html.escape(error)}</div>' if error else ""
    if results:
        items = []
        for idx, row in enumerate(results):
            path = row["path"]
            link = "/file?path=" + urllib.parse.quote(path)
            meta = f"{row['ext'].upper()} | {format_size(row['size'])} | {format_mtime(row['mtime'])}"
            items.append(
                f"""
                <div class="result" style="--i:{idx}">
                  <div><a href="{link}">{html.escape(path)}</a></div>
                  <div class="meta">{html.escape(meta)}</div>
                  <div class="snippet">{row["snippet"]}</div>
                </div>
                """
            )
        results_html = "\n".join(items)
    else:
        results_html = "<div class=\"meta\">No matches yet.</div>" if query else ""
    body = f"""
    <header>
      <div>
        <h1>Lightweight Office Search</h1>
        <div class="subtitle">Search DOCX, XLSX, and PPTX files under {html.escape(config.root)}</div>
      </div>
      <form action="/reindex" method="post">
        <button class="secondary" type="submit">Reindex</button>
      </form>
    </header>
    <div class="panel">
      <form class="search" action="/" method="get">
        <input type="text" name="q" value="{escaped_query}" placeholder="Search terms or \"quoted phrase\"">
        <select name="ext">{options_html}</select>
        <button type="submit">Search</button>
      </form>
      {summary}
      {error_html}
      <div class="results">{results_html}</div>
    </div>
    """
    return html_page("Office Search", body)


def render_file_page(config: AppConfig, record, query_path: str):
    if record is None:
        body = f"""
        <header>
          <div>
            <h1>File Not Found</h1>
            <div class="subtitle">No indexed entry for {html.escape(query_path)}</div>
          </div>
          <a class="link-button secondary" href="/">Back to search</a>
        </header>
        """
        return html_page("File Not Found", body)
    content = record["content"] or ""
    preview = content[:PREVIEW_LIMIT]
    truncated = " (truncated)" if len(content) > PREVIEW_LIMIT else ""
    meta = [
        ("Path", record["path"]),
        ("Type", record["ext"].upper()),
        ("Modified", format_mtime(record["mtime"])),
        ("Size", format_size(record["size"])),
    ]
    meta_rows = "\n".join(
        f"<div><strong>{html.escape(label)}:</strong> {html.escape(str(value))}</div>"
        for label, value in meta
    )
    body = f"""
    <header>
      <div>
        <h1>Preview</h1>
        <div class="subtitle">{html.escape(record["path"])}</div>
      </div>
      <a class="link-button secondary" href="/">Back to search</a>
    </header>
    <div class="panel">
      {meta_rows}
      <div class="meta">Showing first {PREVIEW_LIMIT} characters{truncated}.</div>
      <pre>{html.escape(preview)}</pre>
    </div>
    """
    return html_page("Preview", body)


def render_reindex_page(config: AppConfig, stats):
    body = f"""
    <header>
      <div>
        <h1>Reindex Complete</h1>
        <div class="subtitle">Root: {html.escape(config.root)}</div>
      </div>
      <a class="link-button secondary" href="/">Back to search</a>
    </header>
    <div class="panel">
      <div><strong>Scanned:</strong> {stats['scanned']}</div>
      <div><strong>Indexed:</strong> {stats['indexed']}</div>
      <div><strong>Updated:</strong> {stats['updated']}</div>
      <div><strong>Skipped:</strong> {stats['skipped']}</div>
      <div><strong>Removed:</strong> {stats['removed']}</div>
      <div><strong>Errors:</strong> {stats['errors']}</div>
      <div><strong>Duration:</strong> {stats['duration']:.2f}s</div>
    </div>
    """
    return html_page("Reindex", body)


class OfficeSearchServer(HTTPServer):
    def __init__(self, server_address, handler_class, config: AppConfig):
        super().__init__(server_address, handler_class)
        self.config = config


class OfficeSearchHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        params = urllib.parse.parse_qs(parsed.query)
        if path == "/":
            self.handle_search(params)
            return
        if path == "/file":
            self.handle_file(params)
            return
        if path == "/reindex":
            self.handle_reindex()
            return
        self.send_error(404, "Not Found")

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/reindex":
            content_len = int(self.headers.get("Content-Length", "0"))
            if content_len:
                self.rfile.read(content_len)
            self.handle_reindex()
            return
        self.send_error(404, "Not Found")

    def handle_search(self, params):
        config = self.server.config
        query = params.get("q", [""])[0]
        ext_filter = params.get("ext", [""])[0].lower()
        limit_param = params.get("limit", [""])[0]
        limit = config.default_limit
        if limit_param:
            try:
                limit = max(1, min(int(limit_param), 200))
            except ValueError:
                limit = config.default_limit
        results = []
        error = ""
        if query.strip():
            try:
                results = search_files(config.db_path, query, ext_filter, limit)
            except sqlite3.OperationalError as exc:
                error = f"Search error: {exc}"
        html_doc = render_search_page(config, query, ext_filter, results, error)
        self.respond_html(html_doc)

    def handle_file(self, params):
        config = self.server.config
        raw_path = params.get("path", [""])[0]
        if not raw_path:
            self.send_error(400, "Missing path")
            return
        decoded = raw_path
        real_path = os.path.realpath(decoded)
        if not is_under_root(real_path, config.root):
            self.send_error(403, "Outside root")
            return
        record = get_file_record(config.db_path, real_path)
        html_doc = render_file_page(config, record, decoded)
        self.respond_html(html_doc)

    def handle_reindex(self):
        config = self.server.config
        stats = reindex(config)
        html_doc = render_reindex_page(config, stats)
        self.respond_html(html_doc)

    def respond_html(self, content: str):
        encoded = content.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(encoded)


def parse_args():
    parser = argparse.ArgumentParser(description="Lightweight Office document search.")
    parser.add_argument("--root", required=True, help="Root directory to scan")
    parser.add_argument("--db", default="files.db", help="SQLite database path")
    parser.add_argument("--port", type=int, default=8765, help="HTTP port")
    parser.add_argument("--max-size-mb", type=int, default=50, help="Max file size to index")
    parser.add_argument("--limit", type=int, default=50, help="Default search results limit")
    parser.add_argument("--no-open", action="store_true", help="Do not open a browser tab")
    return parser.parse_args()


def main():
    args = parse_args()
    root = os.path.realpath(args.root)
    if not os.path.isdir(root):
        raise SystemExit(f"Root must be a directory: {root}")
    db_path = os.path.abspath(args.db)
    max_size_bytes = max(1, args.max_size_mb) * 1024 * 1024
    default_limit = max(1, args.limit)
    config = AppConfig(
        root=root,
        db_path=db_path,
        host="127.0.0.1",
        port=args.port,
        max_size_bytes=max_size_bytes,
        default_limit=default_limit,
    )
    stats = reindex(config)
    print(
        "Indexed: scanned={scanned}, indexed={indexed}, updated={updated}, "
        "skipped={skipped}, removed={removed}, errors={errors}, duration={duration:.2f}s".format(
            **stats
        )
    )
    server = OfficeSearchServer((config.host, config.port), OfficeSearchHandler, config)
    url = f"http://{config.host}:{config.port}/"
    print(f"Serving on {url}")
    if not args.no_open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down.")


if __name__ == "__main__":
    main()
