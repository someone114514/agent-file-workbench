import type { Inspection, WorkspaceFile } from './types';

const decodeText = async (blob: Blob) => blob.text();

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
    const documentXml = await zip.file('word/document.xml')?.async('text') ?? '';
    const risks = [
      ['w:altChunk', 'Alternative content block detected.'],
      ['w:pict', 'Legacy positioned drawing detected.'],
      ['v:textbox', 'Text box detected.'],
      ['m:oMath', 'Equation detected.'],
    ].filter(([needle]) => documentXml.includes(needle)).map(([, warning]) => warning);
    return { title: 'Document structure', facts: [{ label: 'Paragraphs', value: String((documentXml.match(/<w:p[ >]/g) ?? []).length) }, { label: 'Tables', value: String((documentXml.match(/<w:tbl[ >]/g) ?? []).length) }, { label: 'Images', value: String(paths.filter((path) => path.startsWith('word/media/')).length) }, { label: 'Compatibility', value: risks.length ? 'Review' : 'High' }], warnings: risks, preview: documentXml.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 700) };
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
    const { PDFDocument } = await import('pdf-lib');
    const document = await PDFDocument.load(bytes, { ignoreEncryption: true });
    const pages = document.getPageCount();
    return { title: 'PDF structure', facts: [{ label: 'Pages', value: String(pages) }, { label: 'Bytes', value: blob.size.toLocaleString() }, { label: 'Encrypted', value: raw.includes('/Encrypt') ? 'Yes' : 'No' }], warnings: raw.includes('/Encrypt') ? ['Encrypted PDFs cannot be reorganized.'] : [], preview: 'PDF bytes parsed locally. Page organization and export are available.' };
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

export async function formatDocx(blob: Blob) {
  const mammoth = (await import('mammoth')).default;
  const { value } = await mammoth.extractRawText({ arrayBuffer: await blob.arrayBuffer() });
  const { AlignmentType, Document, Footer, Header, HeadingLevel, Packer, PageNumber, Paragraph, TextRun } = await import('docx');
  const lines = value.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  const document = new Document({
    sections: [{
      headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: 'AGENT FILE WORKBENCH · RESEARCH REPORT', color: '526FB8', size: 16, bold: true })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ children: ['Page ', PageNumber.CURRENT], color: '687387', size: 16 })] })] }) },
      children: lines.map((line, index) => new Paragraph({
        text: line,
        heading: index === 0 ? HeadingLevel.TITLE : /^(executive summary|methodology|recommendations)$/i.test(line) ? HeadingLevel.HEADING_1 : undefined,
        spacing: { after: index === 0 ? 280 : 140 },
      })),
    }],
  });
  return Packer.toBlob(document);
}

export async function replaceDocxText(blob: Blob, find: string, replacement: string) {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const entry = zip.file('word/document.xml');
  if (!entry) throw new Error('This DOCX has no word/document.xml part.');
  const xml = await entry.async('text');
  const escapedFind = escapeXml(find);
  if (!xml.includes(escapedFind)) throw new Error(`The text “${find}” was not found in a single DOCX text run.`);
  zip.file('word/document.xml', xml.split(escapedFind).join(escapeXml(replacement)));
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

function escapeXml(value: string) {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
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
  const { PDFDocument, degrees: pdfDegrees } = await import('pdf-lib');
  const document = await PDFDocument.load(await blob.arrayBuffer());
  document.getPage(0)?.setRotation(pdfDegrees(degrees));
  const bytes = await document.save();
  return new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
}

export function downloadBlob(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = name;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
