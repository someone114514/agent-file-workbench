# WebMCP Challenge submission notes

## One-line pitch

Agent File Workbench is a local-first document utility workspace whose typed browser tools change with the selected file, so agents can inspect, transform, validate, version, undo, and export without scraping UI.

## Three-minute demo

**0:00–0:30 — Problem and privacy**

Open the Research Report workspace. Point out that files stay in the browser and that the workbench presents one workspace instead of unrelated upload forms.

**0:30–1:20 — Dynamic WebMCP**

Ask the browser agent to list files, select `quarterly-sales.xlsx`, and query it. Show that the visible panel switches from Document tools to Data tools and that the history records an Agent-created version.

**1:20–2:10 — Real local engines**

Upload the generated DOCX, PDF, XLSX, PNG, Markdown, and WAV samples. Inspect the DOCX OOXML structure, resize the image to WebP, rotate the first PDF page, and convert Markdown to HTML. Reload and show that files and versions persist locally.

**2:10–2:40 — Safety and reversibility**

Show compatibility warnings, read-only PPTX/media probes, the version history, and Undo. Explain that human actions and agent calls invoke the same functions.

**2:40–3:00 — Breadth without tool sprawl**

Switch to Operations Pack, then select files of different kinds to show that the registered capability surface follows context instead of exposing every tool all the time.

## Technical highlights

- Declarative WebMCP registration through `document.modelContext`, with strict JSON Schemas and read-only annotations.
- Dynamic registration lifecycle tied to the selected file.
- IndexedDB binary versions plus auditable human/agent/local history.
- Browser-native and proven libraries: JSZip, ExcelJS, pdf-lib, Marked, Turndown, and Canvas.
- Production Sites build with no server-side file handling.

## Judge-ready checks

- `npm run typecheck`, `npm run lint`, `npm test`, and `npm run build` pass.
- WebMCP was verified with an injected standards-compatible `document.modelContext`, including direct execution of `workspace_list_files`, `workspace_select_file`, and `data_query`.
- Real DOCX, XLSX, PDF, PNG, Markdown, and WAV files were uploaded, inspected, transformed, versioned, and restored after reload.
- Axe WCAG 2 A/AA automated audit reports zero violations.
