# Local workbench versus cloud file tools

Compare the same task along the actual execution path, not by brand claims.

| Dimension | Agent File Workbench | Typical cloud file tool |
| --- | --- | --- |
| Data path | File bytes stay in the browser and versions live in IndexedDB. | File bytes normally cross the network and are processed or stored by a provider. |
| Startup cost | No upload wait after the file enters the workspace; operations run in-browser. | Upload, service queue, processing, and download can dominate small tasks. |
| Privacy/control | Strong fit for sensitive files when browser-local processing is sufficient. | Requires evaluating provider retention, region, account, and sharing policy. |
| Agent interface | Eight stable typed WebMCP tools with shared human/agent history. | Often a remote API/connector; capability and audit trail depend on the provider. |
| Reversibility | DOCX mutations create local versions; `workspace_file` with `action=undo` restores the prior version. Conversions create separate derived files. | Version history varies; some tools return only a new remote artifact. |
| Offline use | Core processing can run without sending the file to a service after assets load. | Usually requires network access and service availability. |
| Capability ceiling | Intentionally bounded: semantic DOCX editing/merge, approximate Latin-script PDF output, structural PDF page operations without OCR, bounded table extraction, read-only PPTX/media. | Can offer OCR, collaboration, large-scale compute, richer Office fidelity, and managed sharing. |
| Best fit | Fast, private, auditable operations supported by the local tool catalog. | Unsupported local operations, shared team workflows, heavy compute, OCR, or provider-specific integrations. |

When reporting a comparison, separate verified facts about this workbench from general cloud-tool tendencies. Name a specific cloud product only after checking its current documentation and policy.
