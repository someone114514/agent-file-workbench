# Agent File Workbench

Agent File Workbench is a local-first professional file runtime for browser agents. It exposes DataFrame, spreadsheet, DOCX, PDF, image, text, presentation, and media libraries through eight stable WebMCP tools instead of making an agent install task-specific dependencies, write glue code, or scrape controls for every one-off job.

## Why it exists

Most online utilities are isolated upload forms. This workbench keeps a small workspace in the browser, exposes the same operations to humans and agents, and records mutations as versions or derived files. Its WebMCP surface stays small and stable across file types.

## Supported capability sets

| File kind | Local capabilities | Generic WebMCP path |
| --- | --- | --- |
| DOCX | Structured model extraction, cross-run replacement, redaction, append/prepend, metadata, three formatting presets, semantic merge, PDF/HTML/Markdown/TXT output | inspect → extract/patch/format/convert → validate |
| PDF | Page/security/form inspection, rotate/delete/reorder/watermark/metadata, page extraction and PDF merge | inspect → extract/patch/convert → validate |
| CSV / JSON / JSONL / XLSX / Parquet | DuckDB-Wasm sample/profile/query, XLSX worksheet selection, cross-file join/union, cell/formula write-back, CSV/JSON/JSONL/XLSX/Parquet output | inspect → discover capability → extract/patch/convert → validate |
| PNG / JPEG / WebP | Browser decode, dimensions, resize, WebP derived output | inspect → convert → validate |
| Markdown / HTML / JSON / LaTeX / text | Structure inspection, JSON formatting, Markdown/HTML derived outputs | inspect → extract/convert → validate |
| PPTX | Read-only slide, notes, text, and media inventory | inspect → extract → validate |
| Audio / video | Read-only native duration, resolution, and MIME probe | inspect → validate |

The eight registered tools are `workspace_file`, `inspect_file`, `extract_content`, `patch_document`, `format_document`, `convert_file`, `validate_file`, and `render_preview`.

## Privacy and persistence

- Uploaded binaries and versions are stored in IndexedDB.
- No file is sent to a server by the application.
- Human button clicks and WebMCP calls share the same operation functions and history model.
- `Clear workspace` removes task files, versions, and history from IndexedDB without removing files already downloaded by the user.
- Validation occurs at the file boundary; internal application state uses the browser and library guarantees directly.

## Run locally

Requirements: Node.js 22.13 or newer.

```powershell
npm install
npm run samples
npm run dev
```

The dev server prints the exact local URL. The included sample generator writes small test files to `public/samples/`.

## Verify

```powershell
npm run typecheck
npm run lint
npm test
npm run build
```

Automated tests cover file routing, IndexedDB persistence, the stable WebMCP registry, and real bounded CSV extraction/conversion.

## Demo flow

1. Open the empty quick workspace and drop a DOCX, PDF, spreadsheet, image, text file, presentation, or media file.
2. Call `workspace_file` with `{"action":"list"}` and let the agent discover the file-specific capability.
3. Inspect, patch, format, convert, preview, and validate through the same typed surface; derived artifacts remain addressable in the workspace.
4. Download the deliverable, then call `workspace_file` with `{"action":"clear"}` or click **Clear workspace**.
5. Use **Load sample workspace** only when a bundled example is useful for exploration.

## Intentional limits

DOCX formatting and merging target a common semantic subset rather than pixel-identical round-tripping. DOCX-to-PDF output is text-oriented, approximately paginated, and currently limited to Latin scripts. PDF text extraction does not perform OCR; image-only pages are reported explicitly, and watermark text is Latin-script only. PPTX and media are read-only. DataFrame inputs have no external database access, and the tool does not expose arbitrary SQL. DuckDB-Wasm is fetched on demand from its official CDN bundle, while workspace file bytes remain local.

## License

MIT. See [LICENSE](./LICENSE).
