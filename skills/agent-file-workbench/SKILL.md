---
name: agent-file-workbench
description: Operate Agent File Workbench through its stable WebMCP surface to inspect, extract, patch, format, convert, validate, preview, version, and undo local DOCX, PDF, table, image, text, PPTX, and media work. Use for files already in the workbench or when the user asks to process files locally through its browser tool surface; do not use for unrelated filesystem edits or unsupported cloud collaboration.
---

# Agent File Workbench

Use the URL supplied by the user. If none is supplied, use the deployed workbench at `https://agent-file-workbench.luo3407056424.chatgpt.site`; it may require the owner's Sites session. For repository testing, use the local URL printed by `npm run dev`.

The application keeps imported bytes and versions in the browser's IndexedDB. Its own file operations do not upload those bytes to an application server.

## Core loop

1. Open the workbench in a browser that exposes page WebMCP tools.
2. Call `workspace_file` with `{"action":"list"}`; never guess a file ID.
3. Select with `workspace_file` and `{"action":"select","fileId":"..."}`.
4. Call `inspect_file` before any byte-changing operation.
5. Read exactly one task reference from the routing table below. Read another only when the task genuinely crosses domains.
6. Apply the requested operation, then call `validate_file` and read history with `workspace_file` and `{"action":"history"}`.

If page WebMCP tools are unavailable, state that the current browser does not expose WebMCP. Do not silently substitute DOM scraping for tool calls. A UI fallback is acceptable only when the user asks for it.

## Progressive routing

| Task | Read |
| --- | --- |
| Select, history, undo, preview, multi-file sequencing | [references/workspace.md](references/workspace.md) |
| DOCX or PDF extraction, patching, formatting, conversion, validation | [references/documents.md](references/documents.md) |
| CSV, JSON, JSONL, or XLSX extraction and conversion | [references/data.md](references/data.md) |
| Image, text, PPTX, or audio/video work | [references/media.md](references/media.md) |
| Compare browser-local work with downloaded or cloud tools | [references/local-vs-cloud.md](references/local-vs-cloud.md) |

Do not preload every reference. The page already publishes live WebMCP schemas; references explain domain semantics and capability boundaries rather than duplicating the whole registry.

## Boundaries

- Keep work local unless the user separately authorizes a cloud service or upload.
- Do not claim full-fidelity Office editing. DOCX formatting rebuilds a semantic subset; PPTX and media are read-only.
- A validator warning is a result to report, not an automatic failure to hide.
- `convert_file` creates a new derived workspace file. `format_document` and `patch_document` create a new version of the selected DOCX.
