# WebMCP Challenge submission notes

## One-line pitch

Agent File Workbench is a local-first professional file runtime whose eight stable WebMCP tools let agents discover and invoke DataFrame, spreadsheet, DOCX, PDF, and media capabilities without installing task dependencies or writing glue code.

## Three-minute demo

**0:00–0:30 — Problem and privacy**

Open the Research Report workspace. Point out that files stay in the browser and that the workbench presents one workspace instead of unrelated upload forms.

**0:30–1:20 — Progressive WebMCP**

Ask the browser agent to list files, select `quarterly-sales.xlsx`, discover only the DataFrame capability it needs, and query it. Show that the stable eight-tool surface can profile, combine, and materialize data without installing Python or accepting arbitrary SQL.

**1:20–2:10 — Real local engines**

Use the result to fill a DOCX template and update a table cell, generate a PDF, inspect or fill its form fields, then merge an appendix. Reload and show that files and versions persist locally.

**2:10–2:40 — Safety and reversibility**

Show real previews, compatibility warnings, pages without a PDF text layer, version history, and Undo. Explain that human actions and agent calls invoke the same functions.

**2:40–3:00 — Breadth without tool sprawl**

Call `workspace_file(capabilities)` for two different formats to show progressive operation guidance without registering dozens of narrow tools.

## Technical highlights

- Declarative WebMCP registration through `document.modelContext`, with strict JSON Schemas and read-only annotations.
- Stable eight-tool registry with progressive capability discovery.
- IndexedDB binary versions plus auditable human/agent/local history.
- Browser-native and proven libraries: DuckDB-Wasm, JSZip, ExcelJS, docx, Mammoth, pdf-lib, PDF.js, Marked, Turndown, and Canvas.
- Production Sites build with no server-side file handling.

## Judge-ready checks

- `npm run typecheck`, `npm run lint`, `npm test`, and `npm run build` pass.
- WebMCP was verified with an injected standards-compatible `document.modelContext`, including direct execution of `workspace_file`, `extract_content`, `patch_document`, and `convert_file`.
- Real DOCX, XLSX, PDF, PNG, Markdown, and WAV files were uploaded, inspected, transformed, versioned, and restored after reload.
- Axe WCAG 2 A/AA automated audit reports zero violations.
