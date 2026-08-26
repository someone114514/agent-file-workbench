# Agent File Workbench

Agent File Workbench is a local-first, document-first utility surface for people and browser agents. It turns common file operations into explicit, typed WebMCP tools instead of forcing an agent to scrape controls from the page.

## Why it exists

Most online utilities are isolated upload forms. This workbench keeps a small workspace in the browser, exposes the same operations to humans and agents, and records mutations as versions or derived files. Its WebMCP surface stays small and stable across file types.

## Supported capability sets

| File kind | Local capabilities | Generic WebMCP path |
| --- | --- | --- |
| DOCX | Structured model extraction, cross-run replacement, redaction, append/prepend, metadata, three formatting presets, semantic merge, PDF/HTML/Markdown/TXT output | inspect → extract/patch/format/convert → validate |
| PDF | Page/security/form inspection, rotate/delete/reorder/watermark/metadata, page extraction and PDF merge | inspect → extract/patch/convert → validate |
| CSV / JSON / JSONL / XLSX | Schema/sample inspection, bounded extraction, real CSV/JSON derived outputs | inspect → extract/convert → validate |
| PNG / JPEG / WebP | Browser decode, dimensions, resize, WebP derived output | inspect → convert → validate |
| Markdown / HTML / JSON / LaTeX / text | Structure inspection, JSON formatting, Markdown/HTML derived outputs | inspect → extract/convert → validate |
| PPTX | Read-only slide, notes, text, and media inventory | inspect → extract → validate |
| Audio / video | Read-only native duration, resolution, and MIME probe | inspect → validate |

The eight registered tools are `workspace_file`, `inspect_file`, `extract_content`, `patch_document`, `format_document`, `convert_file`, `validate_file`, and `render_preview`.

## Privacy and persistence

- Uploaded binaries and versions are stored in IndexedDB.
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

Automated tests cover file routing, IndexedDB persistence, the stable WebMCP registry, and real bounded CSV extraction/conversion.

## Demo flow

1. Start in **Research Report** and call `workspace_file` with `{"action":"list"}`.
2. Select `sales` through the same tool and call `extract_content`; observe bounded rows without a fake file version.
3. Call `convert_file` with `{"format":"json"}` on a real imported table; the workbench creates and selects a derived JSON file.
4. Select a real DOCX, inspect it, apply a formatting preset, validate it, then undo.
5. Add files from `public/samples/`, inspect their real bytes, transform the PNG or Markdown, and reload to show local persistence.
6. Switch to **Operations Pack** for the alternate compact workflow.

## Intentional limits

DOCX formatting and merging target a common semantic subset rather than pixel-identical round-tripping. DOCX-to-PDF output is text-oriented, approximately paginated, and currently limited to Latin scripts. PDF extraction is structural and does not perform OCR; watermark text is Latin-script only. PPTX and media are read-only. Table extraction is bounded and has no external access. Parquet is not accepted in this build. These limits are shown in the tool descriptions so agents do not overclaim capability.

## License

MIT. See [LICENSE](./LICENSE).
