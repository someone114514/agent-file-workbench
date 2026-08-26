# Data operations

Supported inputs are CSV, JSON, JSONL, and XLSX. Parquet is not parsed in this build.

1. Call `inspect_file` for row, column, sheet, and sample facts.
2. Call `extract_content` with `{"limit":20}` or another value from 1–100. It returns bounded rows and columns without creating a file version.
3. Call `convert_file` with `{"format":"csv"}` or `{"format":"json"}` to create and select a derived workspace file.
4. Call `validate_file`, then use `workspace_file` with `{"action":"history"}`.

There are no external database connections and `extract_content` is not arbitrary SQL. CSV parsing supports quoted cells and escaped quotes. JSON primitives are represented under a `value` column.
