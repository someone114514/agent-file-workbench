# Workspace and sequencing

Use `workspace_file` as the single workspace control tool.

| Action | Input | Result |
| --- | --- | --- |
| List | `{"action":"list"}` | File IDs, names, kinds, sizes, and versions. |
| Select | `{"action":"select","fileId":"<id>"}` | Changes the active file without changing bytes. |
| History | `{"action":"history"}` | Operations for the selected file. |
| Undo | `{"action":"undo"}` | Restores the previous version; only use when requested or required by the workflow. |

`render_preview` scrolls the current preview into view and returns its model. It does not modify file bytes.

Mutation and conversion tools return compact receipts with `artifact`, `operation`, warnings when applicable, and suggested `next` tools. Use the artifact ID/version from the receipt rather than asking for a full workspace dump after every step.

Re-list after `convert_file`: conversion creates and selects a derived file with a new ID at version 1. Formatting and patching stay on the selected DOCX and increment its version.

For multi-file work, finish inspect → operate → validate → history for one file before selecting another. This keeps the page state and operation report easy to audit.

For deterministic compatibility testing outside a native WebMCP browser, inject [../scripts/webmcp-capture.js](../scripts/webmcp-capture.js) before page scripts run. This is a test adapter only; production use should call the native WebMCP surface.
