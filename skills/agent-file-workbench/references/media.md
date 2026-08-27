# Image, text, presentation, and media operations

## Images

`inspect_file` reads browser-decoded dimensions. `convert_file` with `{"format":"webp"}` resizes to at most 1280 pixels wide and creates a derived WebP file.

## Text

- Markdown → HTML: `convert_file` with `{"format":"html"}`.
- HTML → Markdown: `convert_file` with `{"format":"markdown"}`.
- JSON pretty-printing: `convert_file` with `{"format":"json"}`.

Each conversion creates a derived file. Use `extract_content` for a bounded text preview without changing bytes.

## PPTX and audio/video

PPTX extraction returns bounded slide text and structural facts. Audio/video inspection uses browser-native container metadata. Both are read-only in this build; do not claim slide editing, transcoding, OCR, or speech transcription.
