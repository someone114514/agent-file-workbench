# Document operations

Inspect first with `inspect_file`. Use `extract_content` with an optional bounded `limit` for semantic text; extraction is read-only and does not create a version.

## DOCX

- `patch_document` takes `{"find":"exact text","replacement":"new text"}`. Matching is literal and case-sensitive within one XML text run; it is not regex or cross-run search.
- `format_document` takes `{"preset":"research"}`, `academic`, or `business`. It rebuilds a common semantic subset and creates a new DOCX version. Complex floating layout, fields, equations, and legacy objects can be lost or reported as warnings.
- `convert_file` with `{"format":"pdf"}` creates a separate PDF. The local exporter is text-oriented, uses approximate pagination, and currently supports Latin-script documents; keep DOCX as the fidelity-preserving output.

## PDF

PDF inspection reports page count, byte size, and encryption status. PDF extraction is structural rather than OCR or full text extraction. The current generic conversion surface does not reorganize PDF pages; use the visible local UI for the available first-page rotation when explicitly requested.

After a DOCX mutation, call `validate_file` and then read workspace history. Report compatibility warnings plainly.
