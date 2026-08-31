# WebMCP Challenge submission draft

This file is the English copy prepared for the Devpost submission form. Values in angle brackets are the only items that still require the entrant's confirmation or an external URL.

## Project overview

**Project name**

Agent File Workbench

**Elevator pitch**

A local-first WebMCP workspace that lets agents inspect, transform, and validate documents, data, and media alongside humans—without installing task-specific tools for each one-off job.

## About the project

## Inspiration

Agents are good at reasoning about a file, but the last mile is often blocked by the environment. A small request such as “change one client name in this brief, remove reviewer comments, append an approval page, and return one PDF” can require a document library, a PDF converter, a PDF merger, temporary code, and cleanup. The request is tiny; the environment work is not.

We built Agent File Workbench as a browser-local workspace for that missing layer: a person keeps control of the files, while an agent gets stable, semantic operations instead of having to rediscover buttons or write temporary glue code.

## What we built

Agent File Workbench keeps uploaded files and versioned artifacts in the browser's IndexedDB. The application does not send file bytes to a server. Humans and agents operate on the same workspace and the same history, so a person can inspect an agent's change, preview it, undo it, and continue editing.

The page exposes eight stable WebMCP tools:

- `workspace_file` — list, select, rename, inspect history, undo, and discover capabilities.
- `inspect_file` — return a structured inspection for the selected or addressed file.
- `extract_content` — extract document content or run bounded table sample/profile/query operations.
- `patch_document` — apply scoped document, PDF, spreadsheet, and workbook changes.
- `format_document` — apply common report and document formatting presets.
- `convert_file` — create derived DOCX, PDF, HTML, Markdown, text, CSV, JSON, JSONL, XLSX, or Parquet artifacts.
- `validate_file` — check structure and output invariants at the file boundary.
- `render_preview` — show a human-readable preview of the current version.

`workspace_file` also supports `action=clear`, which removes the temporary task workspace, all local versions, and operation history in one call. The human **Clear workspace** button uses the same operation; downloaded deliverables remain in the user's download folder.

The surface is intentionally small and capability-aware. An agent first sees the stable tool contract, then asks for the capability index for the file it is handling. The same tools cover DOCX, PDF, XLSX/CSV/JSONL/Parquet, images, text, PPTX, and media without registering a separate tool for every format.

## Why WebMCP is a strong fit

The value is not just “an agent can click a button.” WebMCP gives the agent a semantic operation layer over the live page and the live local workspace. The agent can address a file, make a format-aware change, render the result, and validate it while the person watches the same state. For a small one-off task, the user does not have to install a task-specific toolchain or leave temporary project files behind.

For example, a person can ask:

> In this client brief, replace the client name only under Executive summary, remove reviewer comments, append the approval page, validate the final PDF, and name it northstar-client-packet.pdf.

The agent composes a visible typed call chain: `workspace_file(list) → inspect_file → patch_document → convert_file → validate_file → render_preview`. Each call advances the same local workspace state, so the person sees the same files, versions, preview, and validation result. Without WebMCP, this small workflow normally requires a mixture of ad-hoc scripts, temporary dependencies, a converter, and manual visual checking.

## What people and agents can do together

1. Start in an empty quick workspace, or explicitly load a sample workspace when examples are useful.
2. Ask the agent to select a workbook and run a bounded sample, profile, aggregation, join, or union. Results can be materialized as JSON, JSONL, XLSX, CSV, or Parquet.
3. Ask the agent to fill a scoped DOCX template, update a table cell, apply a formatting preset, or produce a PDF/HTML/Markdown/text derivative.
4. Render the version in the browser. A person can see table overflow, page breaks, missing text layers, and compatibility warnings before accepting the result.
5. Use validation, version history, and undo to keep the workflow auditable and reversible.

## How we built it

The app is a React and TypeScript site built with Vite/vinext. WebMCP registration uses `document.modelContext.registerTool` through `use-webmcp-tool`, with strict JSON Schemas, read-only annotations where appropriate, and untrusted-content hints.

The local runtime combines IndexedDB, Web Workers, DuckDB-Wasm, ExcelJS, Mammoth, `docx`, JSZip, PDF.js, pdf-lib, pdfmake, Marked, Turndown, and browser Canvas APIs. DOCX operations use a structured document representation for common paragraphs, runs, headings, lists, tables, images, headers/footers, page settings, and styles. PDF operations cover inspection, rendering, page extraction, merging, rotation, metadata, watermarking, and form workflows. Spreadsheet operations support worksheet selection, cell/formula updates, workbook creation, and declarative DataFrame analysis without arbitrary SQL. PPTX and audio/video support focus on reliable inspection and metadata rather than pretending to be full editors.

## Challenges and learning

The hardest part was keeping one semantic contract across very different file formats while preserving a useful human preview. We learned to separate inspect, mutate, render, and validate so each agent step has a clear boundary and a useful next action. We also learned that browser-only document handling needs explicit compatibility reporting: ordinary reports work well, while Word-specific floating layout, equations, and exact pagination need to be surfaced instead of silently approximated.

The project taught us how WebMCP changes product design. The important primitive is a shared live state that a person can see and an agent can address directly. Stable tools, capability-aware discovery, local persistence, reversible artifacts, and one-click clearing make that collaboration feel like a temporary workbench rather than a collection of upload forms.

## Hackathon-period work

The first repository commit is dated August 26, 2026, after the submission period opened. During the period we added the WebMCP registry, capability-aware discovery, local DOCX/PDF/spreadsheet workflows, real previews and validation, versioned artifacts and undo, cross-file DataFrame operations, and the shared human/agent history model.

## Known boundaries

The app targets a common semantic document subset rather than pixel-identical Microsoft Word round-tripping. DOCX-to-PDF is approximately paginated, PDF image-only pages are reported instead of OCRed, and PPTX/media are read-only in this version. These limits are visible in inspection and validation results.

## Form values

| Devpost field | Prepared value |
| --- | --- |
| Submitter Type | Individual (confirm) |
| Country of residence | `<CONFIRM_COUNTRY_OF_RESIDENCE>` |
| App Status | New |
| Existing-project explanation | Not applicable — first commit is during the submission period |
| Live URL | `https://agent-file-workbench.luo3407056424.chatgpt.site/?release=2` |
| Public code repository | `https://github.com/someone114514/agent-file-workbench/tree/webmcp-submission` |
| Demo video | `<PUBLIC_YOUTUBE_URL>` — upload `artifacts/competition-video-motion-v5/agent-file-workbench-motion-v7.mp4`; publish with the matching `agent-file-workbench-motion-v7.srt` subtitles |
| Learning level | Significant |
| AI value for career | Yes |

**Built with tags:** WebMCP, TypeScript, React, Vite, DuckDB-Wasm, IndexedDB, Web Workers, ExcelJS, PDF.js, pdf-lib, Mammoth, docx, JSZip, Canvas API.

**Agents/clients tested:** ChatGPT in-app browser with WebMCP, Google Chrome 149+ with WebMCP testing enabled, and a standards-compatible `document.modelContext` validation harness.

**AI tools leveraged:** OpenAI Codex and ChatGPT for implementation, testing, debugging, and documentation review.

**Testing instructions:**

Open the live URL in ChatGPT's in-app browser or in Google Chrome 149+ with WebMCP enabled (`chrome://flags/#enable-webmcp-testing`). Add a DOCX and PDF, then ask the agent to run this exact chain:

1. `workspace_file({"action":"list"})`
2. `inspect_file` for the brief and its `Executive summary`
3. `patch_document` for the scoped replacement and reviewer-comment removal
4. `convert_file` to create the PDF and append the approval page
5. `validate_file` to confirm the final packet has two pages
6. `render_preview` to show the human-visible result
7. `workspace_file({"action":"clear"})` after downloading the deliverable

The workspace should return `[]` after clear, while the downloaded deliverable remains in the browser's download location.

**Final video package:**

- Master: `artifacts/competition-video-motion-v5/agent-file-workbench-motion-v7.mp4`
- Subtitles: `artifacts/competition-video-motion-v5/agent-file-workbench-motion-v7.srt`
- Duration: 1:46 (under the three-minute limit)
- Audio: English narration; no background music
- YouTube title: `Agent File Workbench — WebMCP browser runtime for agent file work`
- YouTube description: `Agent File Workbench gives agents a typed WebMCP file surface inside a disposable local browser workspace. This demo shows workspace_file, inspect_file, patch_document, convert_file, validate_file, and render_preview collaborating on one client packet. Live app: https://agent-file-workbench.luo3407056424.chatgpt.site/?release=2  Source: https://github.com/someone114514/agent-file-workbench`

## Submission blockers before filling

- Final tested source is published on the public `webmcp-submission` branch: `https://github.com/someone114514/agent-file-workbench/tree/webmcp-submission` (MIT license).
- A public YouTube demo URL is required by the rules; paste it only after the V7 upload is public.
- Country of residence is required and must be entered truthfully because the rules have eligibility restrictions.
- The terms-and-conditions checkbox should remain unchecked until the entrant personally reviews and accepts the rules.
