import type { Inspection, WorkspaceFile } from './types';
import { extractDocxModel, extractPdfModel, extractPdfText, patchDocx, patchPdf, type DocxModel, type PdfModel, type PdfTextModel } from './document-engines';

const decodeText = async (blob: Blob) => blob.text();

export type DocumentPreset = 'research' | 'academic' | 'business';

export type DocumentFormatOptions = {
  preset?: DocumentPreset;
  pageSize?: 'A4' | 'letter';
  orientation?: 'portrait' | 'landscape';
  margins?: { top?: number; right?: number; bottom?: number; left?: number };
  bodyFont?: string;
  bodySize?: number;
  lineSpacing?: number;
  paragraphAfter?: number;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  headerText?: string;
  footerText?: string;
  pageNumbers?: boolean;
};

export type ContentExtraction = {
  kind: WorkspaceFile['kind'];
  summary: string;
  text?: string;
  columns?: string[];
  rows?: Array<Record<string, unknown>>;
  document?: DocxModel;
  pdf?: PdfModel;
  pdfText?: PdfTextModel;
  warnings: string[];
};

export async function inspectBlob(file: WorkspaceFile, blob?: Blob): Promise<Inspection> {
  if (!blob) return { title: 'Local demo file', facts: [{ label: 'Type', value: file.kind.toUpperCase() }, { label: 'Version', value: `v${file.version}` }], warnings: [], preview: 'Load the bundled demo or add your own file to run a byte-level inspection.' };

  if (file.kind === 'image') {
    const dimensions = await imageDimensions(blob);
    return { title: 'Image profile', facts: [{ label: 'Dimensions', value: `${dimensions.width} × ${dimensions.height}` }, { label: 'Format', value: blob.type || 'Detected image' }, { label: 'Bytes', value: String(blob.size) }], warnings: [], preview: 'Browser-native decode succeeded. Resize, compress, and export are available.' };
  }

  if (file.kind === 'text') {
    const text = await decodeText(blob);
    return { title: 'Text profile', facts: [{ label: 'Characters', value: text.length.toLocaleString() }, { label: 'Lines', value: text.split(/\r?\n/).length.toLocaleString() }, { label: 'Words', value: text.trim().split(/\s+/).filter(Boolean).length.toLocaleString() }], warnings: [], preview: text.slice(0, 700) };
  }

  if (file.kind === 'docx' || file.kind === 'pptx') {
    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const paths = Object.keys(zip.files);
    if (file.kind === 'pptx') {
      const slidePaths = paths.filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path));
      const text = (await Promise.all(slidePaths.slice(0, 6).map((path) => zip.file(path)?.async('text')))).join(' ').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
      return { title: 'Presentation profile', facts: [{ label: 'Slides', value: String(slidePaths.length) }, { label: 'Media assets', value: String(paths.filter((path) => path.startsWith('ppt/media/')).length) }, { label: 'Notes', value: String(paths.filter((path) => path.startsWith('ppt/notesSlides/notesSlide')).length) }], warnings: ['Presentation support is read-only.'], preview: text.slice(0, 700) };
    }
    const model = await extractDocxModel(blob, 500);
    return {
      title: 'Document structure',
      facts: [
        { label: 'Paragraphs', value: String(model.paragraphs.length) },
        { label: 'Headings', value: String(model.headings.length) },
        { label: 'Tables', value: String(model.tables.length) },
        { label: 'Images', value: String(model.images) },
        { label: 'Notes', value: `${model.comments} comments · ${model.footnotes} footnotes` },
        { label: 'Compatibility', value: model.warnings.length ? 'Review' : 'High' },
      ],
      warnings: model.warnings,
      preview: model.paragraphs.map((paragraph) => paragraph.text).join('\n').slice(0, 700),
    };
  }

  if (file.kind === 'table') {
    if (/\.csv$|\.jsonl?$/.test(file.name.toLowerCase())) {
      const text = await decodeText(blob);
      const lines = text.split(/\r?\n/).filter(Boolean);
      const columns = file.name.endsWith('.csv') ? (lines[0]?.split(',').length ?? 0) : Object.keys(JSON.parse(lines[0] ?? '{}')).length;
      return { title: 'Dataset profile', facts: [{ label: 'Rows', value: String(Math.max(0, lines.length - (file.name.endsWith('.csv') ? 1 : 0))) }, { label: 'Columns', value: String(columns) }, { label: 'Format', value: file.name.split('.').pop()?.toUpperCase() ?? 'DATA' }], warnings: [], preview: lines.slice(0, 12).join('\n') };
    }
    const workbook = await import('exceljs').then(({ default: ExcelJS }) => new ExcelJS.Workbook());
    await workbook.xlsx.load(await blob.arrayBuffer());
    const first = workbook.worksheets[0];
    const rowCount = first?.actualRowCount ?? 0;
    const preview = first?.getRows(1, Math.min(8, rowCount))?.map((row) => {
      const values = Array.isArray(row.values) ? row.values.slice(1) : Object.values(row.values);
      return values.join(', ');
    }).join('\n') ?? '';
    return { title: 'Workbook profile', facts: [{ label: 'Sheets', value: String(workbook.worksheets.length) }, { label: 'Rows', value: String(rowCount) }, { label: 'Columns', value: String(first?.columnCount ?? 0) }], warnings: [], preview };
  }

  if (file.kind === 'pdf') {
    const bytes = await blob.arrayBuffer();
    const raw = new TextDecoder('latin1').decode(bytes);
    const model = await extractPdfModel(blob);
    const sizes = [...new Set(model.pages.map((page) => `${page.width}×${page.height}`))];
    const annotations = model.pages.reduce((sum, page) => sum + page.annotations, 0);
    return { title: 'PDF structure', facts: [{ label: 'Pages', value: String(model.pages.length) }, { label: 'Page sizes', value: sizes.slice(0, 3).join(', ') }, { label: 'Form fields', value: model.fields.length ? String(model.fields.length) : 'None' }, { label: 'Annotations', value: String(annotations) }, { label: 'Bytes', value: blob.size.toLocaleString() }, { label: 'Encrypted', value: raw.includes('/Encrypt') ? 'Yes' : 'No' }], warnings: raw.includes('/Encrypt') ? ['Encrypted PDFs cannot be reorganized.'] : [], preview: [model.pages.slice(0, 20).map((page) => `Page ${page.page}: ${page.width} × ${page.height}, ${page.rotation}°, ${page.annotations} annotations`).join('\n'), model.fields.length ? `Fields: ${model.fields.map((field) => `${field.name} (${field.type})`).join(', ')}` : ''].filter(Boolean).join('\n') };
  }

  if (file.kind === 'media') {
    const metadata = await mediaMetadata(blob);
    return { title: 'Media profile', facts: [{ label: 'Duration', value: Number.isFinite(metadata.duration) ? `${metadata.duration.toFixed(1)} sec` : 'Unknown' }, { label: 'Resolution', value: metadata.width ? `${metadata.width} × ${metadata.height}` : 'Audio only' }, { label: 'MIME', value: blob.type || 'Unknown' }], warnings: [], preview: 'Read-only browser metadata probe completed.' };
  }

  return { title: 'File profile', facts: [{ label: 'Bytes', value: blob.size.toLocaleString() }], warnings: [], preview: 'Inspection completed locally.' };
}

function imageDimensions(blob: Blob) {
  return new Promise<{ width: number; height: number }>((resolve, reject) => {
    const image = new Image();
    const url = URL.createObjectURL(blob);
    image.onload = () => { resolve({ width: image.naturalWidth, height: image.naturalHeight }); URL.revokeObjectURL(url); };
    image.onerror = () => { reject(new Error('The browser could not decode this image.')); URL.revokeObjectURL(url); };
    image.src = url;
  });
}

function mediaMetadata(blob: Blob) {
  return new Promise<{ duration: number; width: number; height: number }>((resolve, reject) => {
    const element = document.createElement(blob.type.startsWith('audio/') ? 'audio' : 'video');
    const url = URL.createObjectURL(blob);
    element.onloadedmetadata = () => { resolve({ duration: element.duration, width: 'videoWidth' in element ? element.videoWidth : 0, height: 'videoHeight' in element ? element.videoHeight : 0 }); URL.revokeObjectURL(url); };
    element.onerror = () => { reject(new Error('The browser could not read this media container.')); URL.revokeObjectURL(url); };
    element.src = url;
  });
}

export async function transformText(blob: Blob, mode: 'format-json' | 'markdown-to-html' | 'html-to-markdown') {
  const source = await blob.text();
  if (mode === 'format-json') return new Blob([JSON.stringify(JSON.parse(source), null, 2)], { type: 'application/json' });
  if (mode === 'markdown-to-html') {
    const { marked } = await import('marked');
    return new Blob([await marked.parse(source)], { type: 'text/html' });
  }
  const TurndownService = (await import('turndown')).default;
  return new Blob([new TurndownService().turndown(source)], { type: 'text/markdown' });
}

export async function extractContent(file: WorkspaceFile, blob: Blob, limit = 20): Promise<ContentExtraction> {
  const boundedLimit = Math.max(1, Math.min(100, Math.floor(limit)));

  if (file.kind === 'docx') {
    const document = await extractDocxModel(blob, boundedLimit);
    return {
      kind: file.kind,
      summary: `Extracted ${document.paragraphs.length} paragraphs, ${document.headings.length} headings, and ${document.tables.length} tables.`,
      text: document.paragraphs.map((paragraph) => paragraph.text).join('\n').slice(0, 20_000),
      document,
      warnings: document.warnings,
    };
  }

  if (file.kind === 'pdf') {
    const [pdf, pdfText] = await Promise.all([extractPdfModel(blob), extractPdfText(blob, boundedLimit)]);
    const warnings = pdfText.pagesWithoutText.length
      ? [`Pages without a detectable text layer: ${pdfText.pagesWithoutText.join(', ')}. They may be scanned or image-only pages.`]
      : [];
    return {
      kind: file.kind,
      summary: `Extracted structure for ${pdf.pages.length} pages and ${pdfText.characters.toLocaleString()} text characters with PDF.js.`,
      text: pdfText.pages.map((page) => `Page ${page.page}\n${page.text || '[No text layer]'}`).join('\n\n'),
      pdf,
      pdfText,
      warnings,
    };
  }

  if (file.kind === 'pptx') {
    const JSZip = (await import('jszip')).default;
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const slidePaths = Object.keys(zip.files)
      .filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path))
      .sort((left, right) => left.localeCompare(right, undefined, { numeric: true }));
    const slides = await Promise.all(slidePaths.slice(0, boundedLimit).map(async (path) => {
      const xml = await zip.file(path)?.async('text') ?? '';
      return xml.replace(/<a:br\s*\/>/g, '\n').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    }));
    return { kind: file.kind, summary: `Extracted text from ${slides.length} slides.`, text: slides.join('\n\n'), warnings: ['Presentation extraction is read-only.'] };
  }

  if (file.kind === 'table') {
    const table = await extractTable(blob, file.name, boundedLimit);
    return { kind: file.kind, summary: `Extracted ${table.rows.length} bounded rows across ${table.columns.length} columns.`, ...table, warnings: [] };
  }

  if (file.kind === 'text') {
    const text = await blob.text();
    return { kind: file.kind, summary: `Extracted ${Math.min(text.length, 20_000).toLocaleString()} characters.`, text: text.slice(0, 20_000), warnings: [] };
  }

  const inspection = await inspectBlob(file, blob);
  return { kind: file.kind, summary: inspection.title, text: inspection.preview, warnings: inspection.warnings };
}

export async function formatDocx(blob: Blob, request: DocumentPreset | DocumentFormatOptions = 'research') {
  const options = typeof request === 'string' ? { preset: request } : request;
  const preset = options.preset ?? 'research';
  const mammoth = (await import('mammoth')).default;
  const { value } = await mammoth.convertToHtml(await mammothInput(blob));
  const {
    AlignmentType,
    convertMillimetersToTwip,
    Document,
    Footer,
    Header,
    HeadingLevel,
    PageNumber,
    PageOrientation,
    Packer,
    Paragraph,
    Table,
    TableCell,
    TableRow,
    TextRun,
    WidthType,
  } = await import('docx');
  const styles = {
    research: { label: 'RESEARCH REPORT', accent: '526FB8', font: 'Aptos', margin: 22 },
    academic: { label: 'ACADEMIC MANUSCRIPT', accent: '333333', font: 'Times New Roman', margin: 25.4 },
    business: { label: 'BUSINESS BRIEF', accent: '147D64', font: 'Arial', margin: 20 },
  }[preset];
  const documentHtml = new DOMParser().parseFromString(value, 'text/html');
  const bodyFont = options.bodyFont ?? styles.font;
  const bodySize = options.bodySize ?? 11;
  const alignment = {
    left: AlignmentType.LEFT,
    center: AlignmentType.CENTER,
    right: AlignmentType.RIGHT,
    justify: AlignmentType.JUSTIFIED,
  }[options.alignment ?? 'left'];
  const headingLevels = [undefined, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6] as const;
  const children: Array<InstanceType<typeof Paragraph> | InstanceType<typeof Table>> = [];
  for (const element of Array.from(documentHtml.body.children)) {
    if (element.tagName === 'TABLE') {
      const rows = Array.from(element.querySelectorAll(':scope > tbody > tr, :scope > thead > tr, :scope > tr'));
      children.push(new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: rows.map((row, rowIndex) => new TableRow({
          tableHeader: rowIndex === 0,
          cantSplit: true,
          children: Array.from(row.querySelectorAll(':scope > th, :scope > td')).map((cell) => new TableCell({
            children: [new Paragraph({
              children: [new TextRun({ text: cell.textContent?.trim() ?? '', bold: rowIndex === 0, font: bodyFont, size: bodySize * 2 })],
              spacing: { before: 60, after: 60 },
            })],
          })),
        })),
      }));
      continue;
    }
    const elements = element.matches('ul,ol') ? Array.from(element.querySelectorAll(':scope > li')) : [element];
    for (const block of elements) {
      const text = block.textContent?.trim();
      if (!text) continue;
      const headingLevel = /^H[1-6]$/.test(block.tagName) ? Number(block.tagName.slice(1)) : 0;
      children.push(new Paragraph({
        children: [new TextRun({ text, font: bodyFont, size: headingLevel ? Math.max(bodySize * 2, 34 - headingLevel * 2) : bodySize * 2, bold: headingLevel > 0 })],
        heading: headingLevels[headingLevel],
        bullet: element.matches('ul') ? { level: 0 } : undefined,
        alignment,
        spacing: {
          line: Math.round((options.lineSpacing ?? 1.15) * 240),
          after: Math.round((options.paragraphAfter ?? 6) * 20),
        },
      }));
    }
  }
  const defaultMargin = styles.margin;
  const pageDimensions = options.pageSize === 'letter' ? [215.9, 279.4] : [210, 297];
  const landscape = options.orientation === 'landscape';
  const headerText = options.headerText ?? `AGENT FILE WORKBENCH · ${styles.label}`;
  const footerChildren = [new TextRun({ text: options.footerText ? `${options.footerText} · ` : '', color: '687387', size: 16 })];
  if (options.pageNumbers !== false) footerChildren.push(new TextRun({ children: ['Page ', PageNumber.CURRENT], color: '687387', size: 16 }));
  const document = new Document({
    styles: {
      default: {
        document: { run: { font: bodyFont, size: bodySize * 2 }, paragraph: { spacing: { line: Math.round((options.lineSpacing ?? 1.15) * 240), after: Math.round((options.paragraphAfter ?? 6) * 20) } } },
      },
    },
    sections: [{
      properties: {
        page: {
          size: {
            width: convertMillimetersToTwip(landscape ? pageDimensions[1] : pageDimensions[0]),
            height: convertMillimetersToTwip(landscape ? pageDimensions[0] : pageDimensions[1]),
            orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
          },
          margin: {
            top: convertMillimetersToTwip(options.margins?.top ?? defaultMargin),
            right: convertMillimetersToTwip(options.margins?.right ?? defaultMargin),
            bottom: convertMillimetersToTwip(options.margins?.bottom ?? defaultMargin),
            left: convertMillimetersToTwip(options.margins?.left ?? defaultMargin),
          },
        },
      },
      headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: headerText, color: styles.accent, size: 16, bold: true, font: bodyFont })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: footerChildren })] }) },
      children,
    }],
  });
  return Packer.toBlob(document);
}

export async function convertDocxToPdf(blob: Blob) {
  const mammoth = (await import('mammoth')).default;
  const { value } = await mammoth.extractRawText(await mammothInput(blob));
  if (/[^\u0000-\u024f\u2000-\u206f]/.test(value)) {
    throw new Error('The local PDF exporter currently supports Latin-script documents. Export DOCX for documents that require CJK font embedding.');
  }
  const { PDFDocument, StandardFonts, rgb } = await import('pdf-lib');
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const pageSize: [number, number] = [595.28, 841.89];
  const margin = 56;
  const fontSize = 10.5;
  const lineHeight = 15;
  const maxWidth = pageSize[0] - margin * 2;
  const paragraphs = value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  let page = pdf.addPage(pageSize);
  let y = pageSize[1] - margin;
  for (const paragraph of paragraphs) {
    const words = paragraph.replace(/[\u2018\u2019]/g, "'").replace(/[\u201c\u201d]/g, '"').replace(/\u2014/g, '-').split(/\s+/);
    let line = '';
    const lines: string[] = [];
    for (const word of words) {
      const candidate = line ? `${line} ${word}` : word;
      if (font.widthOfTextAtSize(candidate, fontSize) <= maxWidth) line = candidate;
      else { if (line) lines.push(line); line = word; }
    }
    if (line) lines.push(line);
    for (const outputLine of lines) {
      if (y < margin) { page = pdf.addPage(pageSize); y = pageSize[1] - margin; }
      page.drawText(outputLine, { x: margin, y, size: fontSize, font, color: rgb(0.12, 0.15, 0.2) });
      y -= lineHeight;
    }
    y -= 6;
  }
  const bytes = await pdf.save();
  return new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
}

export async function convertTable(blob: Blob, name: string, format: 'csv' | 'json') {
  const table = await extractTable(blob, name, 10_000);
  if (format === 'json') return new Blob([JSON.stringify(table.rows, null, 2)], { type: 'application/json' });
  const lines = [
    table.columns.map(csvCell).join(','),
    ...table.rows.map((row) => table.columns.map((column) => csvCell(row[column])).join(',')),
  ];
  return new Blob([lines.join('\n')], { type: 'text/csv' });
}

async function extractTable(blob: Blob, name: string, limit: number) {
  const extension = name.split('.').pop()?.toLowerCase();
  if (extension === 'parquet') throw new Error('Parquet parsing is not available in this build. Convert it to CSV or XLSX before adding it.');
  if (extension === 'xlsx') {
    const workbook = await import('exceljs').then(({ default: ExcelJS }) => new ExcelJS.Workbook());
    await workbook.xlsx.load(await blob.arrayBuffer());
    const sheet = workbook.worksheets[0];
    if (!sheet) return { columns: [], rows: [] };
    const values = sheet.getRows(1, Math.min(sheet.actualRowCount, limit + 1))?.map((row) => normalizeExcelValues(row.values)) ?? [];
    const columns = values[0]?.map((value, index) => String(value ?? `column_${index + 1}`)) ?? [];
    const rows = values.slice(1).map((row) => Object.fromEntries(columns.map((column, index) => [column, row[index] ?? null])));
    return { columns, rows };
  }
  const text = await blob.text();
  if (extension === 'json') {
    const parsed: unknown = JSON.parse(text);
    const values = Array.isArray(parsed) ? parsed : [parsed];
    return recordsFromValues(values.slice(0, limit));
  }
  if (extension === 'jsonl') {
    const values = text.split(/\r?\n/).filter(Boolean).slice(0, limit).map((line) => JSON.parse(line));
    return recordsFromValues(values);
  }
  const rows = parseCsv(text).slice(0, limit + 1);
  const columns = rows[0] ?? [];
  return { columns, rows: rows.slice(1).map((row) => Object.fromEntries(columns.map((column, index) => [column, row[index] ?? '']))) };
}

function recordsFromValues(values: unknown[]) {
  const records = values.map((value) => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : { value });
  const columns = [...new Set(records.flatMap((record) => Object.keys(record)))];
  return { columns, rows: records };
}

function normalizeExcelValues(values: unknown) {
  const array = Array.isArray(values) ? values.slice(1) : Object.values(values as Record<string, unknown>);
  return array.map((value) => value && typeof value === 'object' && 'result' in value ? (value as { result: unknown }).result : value);
}

function parseCsv(source: string) {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let index = 0; index < source.length; index += 1) {
    const character = source[index];
    if (character === '"' && quoted && source[index + 1] === '"') { cell += '"'; index += 1; }
    else if (character === '"') quoted = !quoted;
    else if (character === ',' && !quoted) { row.push(cell); cell = ''; }
    else if ((character === '\n' || character === '\r') && !quoted) {
      if (character === '\r' && source[index + 1] === '\n') index += 1;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += character;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((values) => values.some((value) => value.length));
}

function csvCell(value: unknown) {
  const text = value == null ? '' : typeof value === 'object' ? JSON.stringify(value) : String(value);
  return /[",\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

export async function replaceDocxText(blob: Blob, find: string, replacement: string) {
  return (await patchDocx(blob, { action: 'replace', find, replacement })).blob;
}

export async function transformImage(blob: Blob, maxWidth = 1280, quality = 0.82) {
  const bitmap = await createImageBitmap(blob);
  const scale = Math.min(1, maxWidth / bitmap.width);
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(bitmap.width * scale);
  canvas.height = Math.round(bitmap.height * scale);
  canvas.getContext('2d')!.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  const output = await new Promise<Blob>((resolve, reject) => canvas.toBlob((value) => value ? resolve(value) : reject(new Error('Image export failed.')), 'image/webp', quality));
  bitmap.close();
  return output;
}

export async function organizePdf(blob: Blob, degrees = 90) {
  return (await patchPdf(blob, { action: 'rotate_pages', pages: [1], degrees })).blob;
}

export function downloadBlob(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = name;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function mammothInput(blob: Blob) {
  const arrayBuffer = await blob.arrayBuffer();
  return typeof Buffer === 'undefined' ? { arrayBuffer } : { arrayBuffer, buffer: Buffer.from(arrayBuffer) };
}
