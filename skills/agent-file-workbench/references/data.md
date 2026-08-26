# Data operations

Supported inputs are CSV, JSON, JSONL, XLSX, and Parquet. DataFrame work runs locally through DuckDB-Wasm; XLSX decoding and writing use ExcelJS. The Agent does not provide arbitrary SQL.

## Discover, profile, and query

1. Call `inspect_file` for row, column, and worksheet facts.
2. Call `workspace_file` with `{"action":"capabilities","category":"dataframe_profile"}` or `dataframe_query`.
3. Use `extract_content` with `mode: "sample"`, `profile`, or `query`. Put the declarative pipeline under `data`.

The pipeline supports projection, filters, group-by, count/sum/mean/min/max/median/nunique, sorting, offset, and limit. For XLSX, set `data.sheet` to choose a worksheet by name.

## Combine local datasets

Read [workspace.md](workspace.md) for file IDs, then request the `dataframe_combine` capability. The selected dataset is the `base` source.

- `data.unions` appends other file IDs with `UNION ALL BY NAME`.
- `data.joins` supports inner, left, right, and full joins. Each join needs `fileId`, `leftColumn`, and `rightColumn`; add `alias` and `sheet` when needed.
- Qualify joined columns in projections and filters, for example `base.customer_id` and `customers.name`.

## Materialize or update

- `convert_file` creates and selects a derived CSV, JSON, JSONL, XLSX, or Parquet artifact. It accepts the same optional `data` pipeline, including joins and unions.
- For XLSX cell or formula write-back, request the `spreadsheet_patch` capability, then call `patch_document` with `action: "set_cells"`, an optional `sheet`, and A1-addressed `cells`.
- Mutating an XLSX increments its version. Conversion creates a new file at version 1.

After a mutation, use the compact operation receipt to identify the artifact, then call `render_preview` and `validate_file` when the task needs output verification.
