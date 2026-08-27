# Document operations

Inspect first with `inspect_file`. Use `extract_content` with an optional bounded `limit`; extraction is read-only and does not create a version. DOCX extraction returns paragraphs, heading levels, numbering flags, tables, headers, footers, sections, images, comments, footnotes, tracked-change counts, core properties, and compatibility warnings. PDF extraction returns page dimensions, rotation, properties, and form presence; it does not perform OCR.

## DOCX

- `patch_document` supports these DOCX actions:
  - `replace`: `{"action":"replace","find":"exact text","replacement":"new text"}`. Literal and case-sensitive; matches may span adjacent text runs. Add `scope.heading` or 1-based `scope.paragraph` to limit the operation.
  - `redact`: `{"action":"redact","find":"sensitive text"}`. Replaces the matched text with block characters; it is visual redaction, not cryptographic sanitization of historical versions.
  - `fill_template`: maps names to `{{placeholder}}` values and accepts the same optional scope.
  - `set_table_cell`: sets `text` at 1-based `table`, `row`, and `column` coordinates.
  - `append` / `prepend`: add newline-separated paragraphs through `text`.
  - `set_properties`: set any of `title`, `subject`, and comma-separated `keywords`.
- `format_document` takes `{"preset":"research"}`, `academic`, or `business`. It rebuilds a common semantic subset and creates a new DOCX version. Complex floating layout, fields, equations, and legacy objects can be lost or reported as warnings.
- `convert_file` creates separate PDF, HTML, Markdown, or TXT files from DOCX. PDF output is text-oriented, approximately paginated, and currently Latin-script only.
- To merge DOCX files semantically, call `convert_file` with `{"format":"docx","fileIds":["..."]}`. It creates a multi-section derived DOCX from extracted text and does not preserve complex source layout.
- Text, HTML, and Markdown inputs can become DOCX with `{"format":"docx"}`.

## PDF

`patch_document` supports PDF `rotate_pages`, `delete_pages`, `reorder_pages`, `watermark`, `fill_form`, and `set_properties`. Page numbers are 1-based; omitting `pages` applies rotation or watermarking to every page. `reorder_pages.order` must contain every page exactly once, and deletion must retain at least one page.

Call `inspect_file` before `fill_form`; it returns exact form field names and types. Supply `formValues` with strings, booleans, or string arrays and set `flatten: true` only when the task requires non-editable fields.

Use `convert_file` with `{"format":"pdf","pages":[1,3]}` to create a page-extraction PDF. Use `{"format":"pdf","fileIds":["..."]}` to append other workspace PDFs into a derived merged PDF.

PDF extraction includes the PDF.js text layer and explicitly lists pages without detectable text. Those pages may be scanned or image-only; OCR is not available. Watermark text currently supports Latin script.

Mutation calls return a compact artifact receipt with the new version and suggested next tools. Use `render_preview`, `validate_file`, and history when the task requires output verification. Report compatibility warnings plainly.
