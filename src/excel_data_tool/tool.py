import base64
import csv
import hashlib
import io
import os
import tempfile
from typing import Optional, Type, Union
from urllib.parse import urlparse

from crewai.tools import BaseTool
from pydantic import BaseModel, Field

_SCHEMA_SAMPLE_ROWS = 10
_ALLOWED_SQL_PREFIXES = ("SELECT", "WITH", "SHOW", "DESCRIBE", "EXPLAIN")
_MAX_RESULT_ROWS = 5_000
_MAX_DOWNLOAD_BYTES = 200 * 1024 * 1024  # 200 MB


class ExcelDataInput(BaseModel):
    url: Optional[str] = Field(
        default=None,
        description=(
            "HTTP/HTTPS URL of a remote .xlsx file to download and query. "
            "The file is cached in /tmp by content hash, so the same URL is "
            "not re-downloaded within a run."
        ),
    )
    file_path: Optional[str] = Field(
        default=None,
        description=(
            "Absolute path to a local .xlsx file. "
            "Use this when running locally."
        ),
    )
    file_content: Optional[str] = Field(
        default=None,
        description=(
            "Base64-encoded .xlsx content. Use this when the file was retrieved "
            "via read_file or a similar tool in Studio / cloud environments."
        ),
    )
    sheet_name: Union[str, int] = Field(
        default=0,
        description=(
            "Sheet to read: name as a string, or zero-based integer index. "
            "Default: first sheet (0)."
        ),
    )
    sql_query: Optional[str] = Field(
        default=None,
        description=(
            "SQL SELECT to run against the data. The table is always named 'data'. "
            "Omit this on the first call to get schema and sample rows, then pass "
            "your query on the second call using the column names you see."
        ),
    )


class ExcelDataTool(BaseTool):
    name: str = "excel_data"
    description: str = """
    Download and/or query an Excel (.xlsx) file using SQL.

    Accepts a file from any of three sources — pick exactly one:
      url          — remote file (http/https); downloaded to /tmp and cached by content
      file_path    — local file path (use when running locally)
      file_content — base64 file content (use in Studio after calling read_file)

    Always use this tool in two steps:

    STEP 1 — Inspect schema (call WITHOUT sql_query):
      Pass url, file_path, or file_content. Do NOT pass sql_query.
      Returns row count, column names, and the first 10 rows.
      Use the exact column names you see here when writing your query.

    STEP 2 — Query the data (call WITH sql_query):
      Pass the same source plus your SQL SELECT.
      The table is always named 'data'. Only SELECT statements are allowed.
      Returns the query result as CSV.

    Example (remote file):
      Call 1: excel_data(url="https://example.com/sales.xlsx")
      Response: File: sales.xlsx | Rows: 1,000 | Columns: Region, Product, Revenue, ...

      Call 2: excel_data(
                url="https://example.com/sales.xlsx",
                sql_query="SELECT Region, SUM(Revenue) AS Total_Revenue
                           FROM data
                           GROUP BY Region
                           ORDER BY Total_Revenue DESC"
              )
      Response: Region, Total_Revenue
                North America, 52004014.08
                ...

    Parameters:
      url          — remote .xlsx URL (downloaded once, cached for the run)
      file_path    — local file path
      file_content — base64 file content
      sheet_name   — sheet name or 0-based index, default 0 (first sheet)
      sql_query    — your SELECT statement (Step 2 only)

    One file per call.
    """
    args_schema: Type[BaseModel] = ExcelDataInput

    # ------------------------------------------------------------------
    # Entry point
    # ------------------------------------------------------------------

    def _run(
        self,
        url: Optional[str] = None,
        file_path: Optional[str] = None,
        file_content: Optional[str] = None,
        sheet_name: Union[str, int] = 0,
        sql_query: Optional[str] = None,
    ) -> str:
        local_path, source_name, cleanup = self._resolve_to_local(url, file_path, file_content)
        if local_path is None:
            return source_name  # error message

        conn = None
        try:
            conn = self._make_connection(local_path, sheet_name)
            if sql_query:
                return self._execute_sql(conn, sql_query, source_name)
            else:
                sheet_names = self._get_sheet_names(local_path)
                return self._inspect_schema(conn, source_name, sheet_names)
        finally:
            if conn is not None:
                conn.close()
            if cleanup:
                try:
                    os.remove(local_path)
                except OSError:
                    pass

    # ------------------------------------------------------------------
    # File resolution — always produces a real local path
    # ------------------------------------------------------------------

    def _resolve_to_local(
        self,
        url: Optional[str],
        file_path: Optional[str],
        file_content: Optional[str],
    ):
        """Returns (local_path, source_name, should_cleanup). On error returns (None, error_msg, False)."""
        if url:
            return self._download_url(url)

        if file_content:
            return self._decode_base64(file_content)

        if file_path:
            return self._validate_local_path(file_path)

        return None, (
            "Error: Provide one of url (remote file), file_path (local path), or "
            "file_content (base64-encoded .xlsx data)."
        ), False

    def _download_url(self, url: str):
        import requests

        parsed = urlparse(url)
        if parsed.scheme not in ("http", "https"):
            return None, (
                f"Error: Invalid URL scheme '{parsed.scheme}'. "
                "Only http and https URLs are supported."
            ), False

        source_name = os.path.basename(parsed.path) or url

        try:
            response = requests.get(url, timeout=60, stream=True)
            response.raise_for_status()
        except requests.exceptions.Timeout:
            return None, "Error: Download timed out after 60 seconds. Try again or check the URL.", False
        except requests.exceptions.HTTPError as e:
            return None, (
                f"Error: HTTP {e.response.status_code} {e.response.reason} downloading '{url}'. "
                "Verify the URL is correct and publicly accessible."
            ), False
        except requests.exceptions.RequestException as e:
            return None, f"Error: Failed to download '{url}': {e}.", False

        content_length = response.headers.get("Content-Length")
        if content_length and int(content_length) > _MAX_DOWNLOAD_BYTES:
            return None, (
                f"Error: File is too large ({int(content_length) / 1024 / 1024:.1f} MB). "
                f"Maximum is {_MAX_DOWNLOAD_BYTES // 1024 // 1024} MB."
            ), False

        chunks = []
        bytes_written = 0
        for chunk in response.iter_content(chunk_size=8192):
            bytes_written += len(chunk)
            if bytes_written > _MAX_DOWNLOAD_BYTES:
                return None, (
                    f"Error: Download aborted — file exceeded "
                    f"{_MAX_DOWNLOAD_BYTES // 1024 // 1024} MB limit mid-stream."
                ), False
            chunks.append(chunk)

        raw_bytes = b"".join(chunks)

        # Content-hash filename — same URL/file reuses the cached copy within a run
        digest = hashlib.md5(raw_bytes).hexdigest()[:10]
        tmp_path = os.path.join(tempfile.gettempdir(), f"excel_data_{digest}.xlsx")
        with open(tmp_path, "wb") as f:
            f.write(raw_bytes)

        return tmp_path, source_name, False  # keep in /tmp; no cleanup

    def _decode_base64(self, file_content: str):
        # Strip metadata prefixes:
        #   Studio read_file → "[Binary file: ...]\nBase64: <data>"
        #   Data URIs        → "data:...;base64,<data>"
        if "Base64: " in file_content:
            file_content = file_content.split("Base64: ", 1)[1].strip()
        elif ";base64," in file_content:
            file_content = file_content.split(";base64,", 1)[1]

        try:
            raw_bytes = base64.b64decode(file_content)
        except Exception as e:
            return None, f"Error: Could not decode base64 file_content: {e}.", False

        digest = hashlib.md5(raw_bytes).hexdigest()[:10]
        tmp_path = os.path.join(tempfile.gettempdir(), f"excel_data_{digest}.xlsx")
        with open(tmp_path, "wb") as f:
            f.write(raw_bytes)

        return tmp_path, "uploaded file", True

    def _validate_local_path(self, file_path: str):
        if not os.path.exists(file_path):
            return None, (
                f"Error: File not found at '{file_path}'. "
                "Verify the path is correct. "
                "If running in Studio, use url or file_content instead."
            ), False
        ext = os.path.splitext(file_path)[1].lower()
        if ext not in (".xlsx", ".xls"):
            return None, (
                f"Error: '{file_path}' is not an Excel file. "
                f"Expected .xlsx or .xls, got '{ext}'."
            ), False
        return file_path, os.path.basename(file_path), False

    # ------------------------------------------------------------------
    # DuckDB connection — loads data into memory, then locks down
    # ------------------------------------------------------------------

    def _make_connection(self, local_path: str, sheet_name: Union[str, int]):
        import duckdb

        # In sandboxed environments (e.g. Studio) HOME is unset or invalid,
        # which prevents DuckDB from auto-installing the 'excel' extension.
        # Set HOME before connecting so DuckDB resolves its extension directory.
        os.environ.setdefault("HOME", "/tmp")
        conn = duckdb.connect(config={"home_directory": "/tmp"})

        xlsx_expr = self._xlsx_expr(local_path, sheet_name)

        try:
            conn.execute(f"CREATE TABLE data AS SELECT * FROM {xlsx_expr}")
        except Exception as e:
            raise RuntimeError(f"Could not read Excel file: {e}") from e

        # Lock down — agent SQL can only query 'data', not read other files or network
        conn.execute("SET enable_external_access = false")
        conn.execute("SET lock_configuration = true")

        return conn

    def _xlsx_expr(self, local_path: str, sheet_name: Union[str, int]) -> str:
        """Build the read_xlsx(...) table expression for the given sheet."""
        safe_path = local_path.replace("'", "''")
        if isinstance(sheet_name, str):
            safe_sheet = sheet_name.replace("'", "''")
            return f"read_xlsx('{safe_path}', sheet='{safe_sheet}')"
        elif sheet_name == 0:
            return f"read_xlsx('{safe_path}')"
        else:
            return f"read_xlsx('{safe_path}', sheet={sheet_name})"

    # ------------------------------------------------------------------
    # Shared helper
    # ------------------------------------------------------------------

    def _to_csv(self, cols: list, rows: list) -> str:
        buf = io.StringIO()
        writer = csv.writer(buf)
        writer.writerow(cols)
        writer.writerows(rows)
        return buf.getvalue()

    # ------------------------------------------------------------------
    # Step 1 — schema inspection
    # ------------------------------------------------------------------

    def _get_sheet_names(self, local_path: str) -> list:
        try:
            import openpyxl
            wb = openpyxl.load_workbook(local_path, read_only=True, data_only=True)
            names = wb.sheetnames
            wb.close()
            return names
        except Exception:
            return []

    def _inspect_schema(self, conn, source_name: str, sheet_names: list) -> str:
        count = conn.execute("SELECT COUNT(*) FROM data").fetchone()[0]
        result = conn.execute(f"SELECT * FROM data LIMIT {_SCHEMA_SAMPLE_ROWS}")
        cols = [d[0] for d in result.description]
        rows = result.fetchall()

        if len(sheet_names) == 1:
            sheets_line = f"Sheets: {sheet_names[0]}\n"
        elif sheet_names:
            sheets_line = f"Sheets ({len(sheet_names)}): {', '.join(sheet_names)}\n"
        else:
            sheets_line = ""

        return (
            f"File: {source_name} | Rows: {count:,} | Columns: {len(cols)}\n"
            + sheets_line
            + f"Use these column names in your sql_query call. The table is named 'data'.\n"
            f"Columns: {', '.join(cols)}\n\n"
            f"First {len(rows)} rows:\n"
            + self._to_csv(cols, rows)
        )

    # ------------------------------------------------------------------
    # Step 2 — SQL execution
    # ------------------------------------------------------------------

    def _execute_sql(self, conn, sql_query: str, source_name: str) -> str:
        normalized = sql_query.strip().upper()
        if not normalized.startswith(_ALLOWED_SQL_PREFIXES):
            return (
                f"Error: Only SELECT queries are permitted. "
                f"Allowed prefixes: {', '.join(_ALLOWED_SQL_PREFIXES)}. "
                f"The table is named 'data'. Example: SELECT * FROM data LIMIT 10"
            )

        try:
            result = conn.execute(sql_query)
            cols = [d[0] for d in result.description]
            rows = result.fetchmany(_MAX_RESULT_ROWS)
        except Exception as e:
            return (
                f"Error executing SQL: {e}\n"
                f"Tip: call excel_data without sql_query first to inspect column names."
            )

        if not rows:
            return f"Query returned no rows.\nQuery: {sql_query}"

        truncation_note = ""
        if len(rows) == _MAX_RESULT_ROWS:
            truncation_note = (
                f"\nNote: results capped at {_MAX_RESULT_ROWS:,} rows. "
                f"Add a LIMIT clause or narrow your WHERE filter to see fewer rows."
            )

        return (
            f"Source: {source_name} | Rows returned: {len(rows):,}\n"
            f"Query: {sql_query}\n"
            + truncation_note + "\n\n"
            + self._to_csv(cols, rows)
        )
