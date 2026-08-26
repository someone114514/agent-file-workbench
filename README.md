# Agent File Workbench

Agent File Workbench is a local-first, document-first utility surface for people and browser agents. It turns common file operations into explicit, typed WebMCP tools instead of forcing an agent to scrape controls from the page.

## Why it exists

Most online utilities are isolated upload forms. This workbench keeps a small workspace in the browser, exposes the same operations to humans and agents, records every mutation as a version, and changes its tool surface when the selected file changes.

## Supported capability sets

| File kind | Local capabilities | WebMCP tools |
| --- | --- | --- |
| DOCX | OOXML structure/compatibility scan, versioned format operation, validation, export | `document_extract`, `document_format`, `document_validate`, `document_export` |
| PDF | Page/security inspection, first-page rotation, validation, export | `pdf_extract`, `pdf_organize`, `pdf_validate` |
| CSV / JSON / JSONL / XLSX / Parquet | Schema/sample inspection and bounded local preview | `data_inspect`, `data_query`, `data_convert` |
| PNG / JPEG / WebP | Browser decode, dimensions, resize, WebP compression | `image_inspect`, `image_transform`, `image_export` |
| Markdown / HTML / JSON / LaTeX / text | Structure inspection, JSON formatting, Markdown/HTML conversion | `text_inspect`, `text_transform`, `text_export` |
| PPTX | Read-only slide, notes, text, and media inventory | `presentation_extract`, `presentation_validate` |
| Audio / video | Read-only native duration, resolution, and MIME probe | `media_probe`, `media_export` |

Every selection also registers `workspace_list_files`, `workspace_select_file`, `workspace_get_history`, `workspace_undo`, `file_inspect`, and `preview_show`.

## Privacy and persistence

- Uploaded binaries and immutable versions are stored in IndexedDB.
- No file is sent to a server by the application.
- Human button clicks and WebMCP calls share the same operation functions and history model.
- Validation occurs at the file boundary; internal application state uses the browser and library guarantees directly.

## Run locally

Requirements: Node.js 22.13 or newer.

```bash
npm install
npm run samples
npm run dev
```

The dev server prints the exact local URL. The included sample generator writes small test files to `public/samples/`.

## Verify

```bash
npm run typecheck
npm run lint
npm test
npm run build
```

The browser test plan covers both demo workspaces, all seven capability sets, real local uploads, IndexedDB restoration after reload, version creation/undo, dynamic WebMCP registration and direct tool invocation, 390px and 1440px layouts, and WCAG A/AA automated checks.

## Demo flow

1. Start in **Research Report** and call `workspace_list_files`.
2. Call `workspace_select_file` with `sales`; observe document tools being replaced by data tools.
3. Call `data_query`; the UI and history show an Agent-created v2.
4. Select the DOCX, inspect it, apply the research preset, then undo.
5. Add files from `public/samples/`, inspect their real bytes, transform the PNG or Markdown, and reload to show local persistence.
6. Switch to **Operations Pack** for the alternate compact workflow.

## Intentional limits

DOCX support targets a common semantic subset rather than pixel-identical round-tripping. PPTX and media are read-only. Tabular query output is bounded and has no external access. These limits are shown in the UI and tool descriptions so agents do not overclaim capability.

## License

MIT. See [LICENSE](./LICENSE).
