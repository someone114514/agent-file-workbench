const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export type DocxModel = {
  paragraphs: Array<{ index: number; text: string; style?: string; headingLevel?: number; numbered: boolean }>;
  headings: Array<{ level: number; text: string }>;
  tables: Array<{ index: number; rows: string[][] }>;
  headers: string[];
  footers: string[];
  sections: number;
  images: number;
  comments: number;
  footnotes: number;
  trackedChanges: number;
  properties: { title?: string; subject?: string; keywords?: string; creator?: string; lastModifiedBy?: string };
  warnings: string[];
};

export type PdfModel = {
  pages: Array<{ page: number; width: number; height: number; rotation: number }>;
  properties: { title?: string; subject?: string; author?: string; keywords?: string };
  hasForm: boolean;
};

export type PdfTextModel = {
  pages: Array<{ page: number; text: string }>;
  characters: number;
};

export type DocumentPatch = {
  action: 'replace' | 'redact' | 'fill_template' | 'append' | 'prepend' | 'set_properties' | 'rotate_pages' | 'delete_pages' | 'reorder_pages' | 'watermark';
  find?: string;
  replacement?: string;
  text?: string;
  pages?: number[];
  order?: number[];
  degrees?: number;
  opacity?: number;
  title?: string;
  subject?: string;
  keywords?: string;
  values?: Record<string, string>;
};

export async function extractDocxModel(blob: Blob, limit = 100): Promise<DocxModel> {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const documentXml = await requiredZipText(zip, 'word/document.xml');
  const document = parseXml(documentXml, 'word/document.xml');
  const paragraphs = Array.from(document.getElementsByTagName('w:p')).slice(0, limit).map((paragraph, index) => {
    const style = paragraph.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val') ?? undefined;
    const headingMatch = style?.match(/^Heading(\d+)$/i);
    return {
      index: index + 1,
      text: elementText(paragraph),
      style,
      headingLevel: headingMatch ? Number(headingMatch[1]) : undefined,
      numbered: paragraph.getElementsByTagName('w:numPr').length > 0,
    };
  }).filter((paragraph) => paragraph.text);
  const tables = Array.from(document.getElementsByTagName('w:tbl')).slice(0, limit).map((table, index) => ({
    index: index + 1,
    rows: Array.from(table.getElementsByTagName('w:tr')).map((row) =>
      Array.from(row.getElementsByTagName('w:tc')).map((cell) => elementText(cell)),
    ),
  }));
  const paths = Object.keys(zip.files);
  const headers = await zipTexts(zip, paths.filter((path) => /^word\/header\d+\.xml$/.test(path)));
  const footers = await zipTexts(zip, paths.filter((path) => /^word\/footer\d+\.xml$/.test(path)));
  const properties = await readCoreProperties(zip);
  const comments = countXmlTag(await optionalZipText(zip, 'word/comments.xml'), 'w:comment');
  const warnings = compatibilityWarnings(documentXml, paths, comments);
  return {
    paragraphs,
    headings: paragraphs.filter((paragraph) => paragraph.headingLevel).map((paragraph) => ({ level: paragraph.headingLevel!, text: paragraph.text })),
    tables,
    headers: headers.map((xml) => elementText(parseXml(xml, 'header').documentElement)).filter(Boolean),
    footers: footers.map((xml) => elementText(parseXml(xml, 'footer').documentElement)).filter(Boolean),
    sections: document.getElementsByTagName('w:sectPr').length,
    images: paths.filter((path) => path.startsWith('word/media/')).length,
    comments,
    footnotes: Math.max(0, countXmlTag(await optionalZipText(zip, 'word/footnotes.xml'), 'w:footnote') - 2),
    trackedChanges: (documentXml.match(/<w:(?:ins|del)\b/g) ?? []).length,
    properties,
    warnings,
  };
}

export async function extractPdfModel(blob: Blob): Promise<PdfModel> {
  const { PDFDocument } = await import('pdf-lib');
  const document = await PDFDocument.load(await blob.arrayBuffer(), { ignoreEncryption: true });
  return {
    pages: document.getPages().map((page, index) => ({
      page: index + 1,
      width: Math.round(page.getWidth()),
      height: Math.round(page.getHeight()),
      rotation: page.getRotation().angle,
    })),
    properties: {
      title: document.getTitle(),
      subject: document.getSubject(),
      author: document.getAuthor(),
      keywords: document.getKeywords(),
    },
    hasForm: document.getForm().getFields().length > 0,
  };
}

export async function extractPdfText(blob: Blob, limit = 20): Promise<PdfTextModel> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = typeof Worker === 'undefined' && typeof process !== 'undefined'
    ? `file:///${process.cwd().replaceAll('\\', '/')}/node_modules/pdfjs-dist/build/pdf.worker.min.mjs`
    : new URL('../node_modules/pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString();
  const loadingTask = pdfjs.getDocument({
    data: new Uint8Array(await blob.arrayBuffer()),
    useWorkerFetch: false,
    isOffscreenCanvasSupported: false,
    isImageDecoderSupported: false,
    verbosity: 0,
  });
  const document = await loadingTask.promise;
  const pages: PdfTextModel['pages'] = [];
  try {
    for (let pageNumber = 1; pageNumber <= Math.min(document.numPages, Math.max(1, limit)); pageNumber += 1) {
      const page = await document.getPage(pageNumber);
      const content = await page.getTextContent();
      const text = content.items
        .filter((item): item is import('pdfjs-dist/types/src/display/api').TextItem => 'str' in item)
        .map((item) => item.str)
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      pages.push({ page: pageNumber, text });
      page.cleanup();
    }
  } finally {
    await loadingTask.destroy();
  }
  return { pages, characters: pages.reduce((sum, page) => sum + page.text.length, 0) };
}

export async function patchDocx(blob: Blob, patch: DocumentPatch) {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  let changes = 0;
  const warnings: string[] = [];

  if (patch.action === 'set_properties') {
    changes = await updateCoreProperties(zip, patch);
  } else {
    const xml = await requiredZipText(zip, 'word/document.xml');
    const document = parseXml(xml, 'word/document.xml');
    if (patch.action === 'replace' || patch.action === 'redact') {
      if (!patch.find) throw new Error('find is required for replace or redact.');
      const replacement = patch.action === 'redact' ? '█'.repeat([...patch.find].length) : (patch.replacement ?? '');
      for (const paragraph of Array.from(document.getElementsByTagName('w:p'))) {
        changes += replaceAcrossRuns(paragraph, patch.find, replacement);
      }
      if (!changes) throw new Error(`The text “${patch.find}” was not found.`);
    } else if (patch.action === 'fill_template') {
      const values = Object.entries(patch.values ?? {});
      if (!values.length) throw new Error('values is required for fill_template.');
      for (const [key, value] of values) {
        let keyChanges = 0;
        for (const paragraph of Array.from(document.getElementsByTagName('w:p'))) {
          keyChanges += replaceAcrossRuns(paragraph, `{{${key}}}`, value);
        }
        changes += keyChanges;
        if (!keyChanges) warnings.push(`Template field {{${key}}} was not found.`);
      }
      if (!changes) throw new Error('None of the supplied template fields were found.');
    } else if (patch.action === 'append' || patch.action === 'prepend') {
      if (!patch.text?.trim()) throw new Error('text is required for append or prepend.');
      const body = document.getElementsByTagName('w:body')[0];
      if (!body) throw new Error('This DOCX has no document body.');
      const paragraphs = patch.text.split(/\r?\n/).filter(Boolean).map((line) => createWordParagraph(document, line));
      const sectionProperties = Array.from(body.children).find((child) => child.tagName === 'w:sectPr') ?? null;
      if (patch.action === 'append') paragraphs.forEach((paragraph) => body.insertBefore(paragraph, sectionProperties));
      else {
        const first = body.firstChild;
        paragraphs.forEach((paragraph) => body.insertBefore(paragraph, first));
      }
      changes = paragraphs.length;
    } else {
      throw new Error(`DOCX does not support patch action ${patch.action}.`);
    }
    zip.file('word/document.xml', new XMLSerializer().serializeToString(document));
  }

  const output = await zip.generateAsync({ type: 'blob', mimeType: DOCX_MIME });
  return { blob: output, changes, warnings };
}

export async function patchPdf(blob: Blob, patch: DocumentPatch) {
  const { degrees, PDFDocument, rgb, StandardFonts } = await import('pdf-lib');
  let document = await PDFDocument.load(await blob.arrayBuffer());
  let changes = 0;

  if (patch.action === 'rotate_pages') {
    const pages = resolvePages(patch.pages, document.getPageCount());
    const rotation = patch.degrees ?? 90;
    if (![90, 180, 270, -90].includes(rotation)) throw new Error('degrees must be 90, 180, 270, or -90.');
    pages.forEach((pageNumber) => {
      const page = document.getPage(pageNumber - 1);
      page.setRotation(degrees((page.getRotation().angle + rotation + 360) % 360));
    });
    changes = pages.length;
  } else if (patch.action === 'delete_pages') {
    const pages = resolvePages(patch.pages, document.getPageCount());
    if (pages.length === document.getPageCount()) throw new Error('A PDF must keep at least one page.');
    [...pages].sort((left, right) => right - left).forEach((pageNumber) => document.removePage(pageNumber - 1));
    changes = pages.length;
  } else if (patch.action === 'reorder_pages') {
    const order = patch.order ?? [];
    const pageCount = document.getPageCount();
    if (order.length !== pageCount || new Set(order).size !== pageCount || order.some((page) => page < 1 || page > pageCount)) {
      throw new Error(`order must contain every page number from 1 to ${pageCount} exactly once.`);
    }
    const reordered = await PDFDocument.create();
    const copiedPages = await reordered.copyPages(document, order.map((page) => page - 1));
    copiedPages.forEach((page) => reordered.addPage(page));
    copyPdfProperties(document, reordered);
    document = reordered;
    changes = pageCount;
  } else if (patch.action === 'watermark') {
    if (!patch.text?.trim()) throw new Error('text is required for watermark.');
    if (/[^\u0000-\u024f\u2000-\u206f]/.test(patch.text)) throw new Error('PDF watermark text currently supports Latin script.');
    const font = await document.embedFont(StandardFonts.HelveticaBold);
    const pages = resolvePages(patch.pages, document.getPageCount());
    for (const pageNumber of pages) {
      const page = document.getPage(pageNumber - 1);
      const size = Math.max(24, Math.min(72, page.getWidth() / Math.max(8, patch.text.length * 0.6)));
      const width = font.widthOfTextAtSize(patch.text, size);
      page.drawText(patch.text, {
        x: (page.getWidth() - width) / 2,
        y: page.getHeight() / 2,
        size,
        font,
        rotate: degrees(35),
        opacity: patch.opacity ?? 0.18,
        color: rgb(0.35, 0.4, 0.5),
      });
    }
    changes = pages.length;
  } else if (patch.action === 'set_properties') {
    if (patch.title != null) { document.setTitle(patch.title); changes += 1; }
    if (patch.subject != null) { document.setSubject(patch.subject); changes += 1; }
    if (patch.keywords != null) { document.setKeywords(patch.keywords.split(',').map((value) => value.trim()).filter(Boolean)); changes += 1; }
  } else {
    throw new Error(`PDF does not support patch action ${patch.action}.`);
  }

  const bytes = await document.save();
  return { blob: new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' }), changes, warnings: [] as string[] };
}

export async function extractPdfPages(blob: Blob, pages?: number[]) {
  const { PDFDocument } = await import('pdf-lib');
  const source = await PDFDocument.load(await blob.arrayBuffer());
  const selected = resolvePages(pages, source.getPageCount());
  const output = await PDFDocument.create();
  const copied = await output.copyPages(source, selected.map((page) => page - 1));
  copied.forEach((page) => output.addPage(page));
  copyPdfProperties(source, output);
  const bytes = await output.save();
  return new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
}

export async function mergePdfs(blobs: Blob[]) {
  const { PDFDocument } = await import('pdf-lib');
  const output = await PDFDocument.create();
  for (const blob of blobs) {
    const source = await PDFDocument.load(await blob.arrayBuffer());
    const pages = await output.copyPages(source, source.getPageIndices());
    pages.forEach((page) => output.addPage(page));
  }
  const bytes = await output.save();
  return new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
}

export async function mergeDocx(blobs: Blob[]) {
  const mammoth = (await import('mammoth')).default;
  const texts = await Promise.all(blobs.map(async (blob) => (await mammoth.extractRawText(await mammothInput(blob))).value));
  const { Document, Packer, Paragraph, TextRun } = await import('docx');
  const document = new Document({
    sections: texts.map((text) => ({
      children: text.split(/\r?\n/).filter(Boolean).map((line) => new Paragraph({ children: [new TextRun(line)], spacing: { after: 120 } })),
    })),
  });
  return Packer.toBlob(document);
}

export async function convertDocx(blob: Blob, target: 'html' | 'markdown' | 'text') {
  const mammoth = (await import('mammoth')).default;
  const input = await mammothInput(blob);
  if (target === 'text') {
    const { value } = await mammoth.extractRawText(input);
    return new Blob([value], { type: 'text/plain' });
  }
  const { value } = await mammoth.convertToHtml(input);
  if (target === 'html') return new Blob([value], { type: 'text/html' });
  const TurndownService = (await import('turndown')).default;
  return new Blob([new TurndownService().turndown(value)], { type: 'text/markdown' });
}

export async function convertTextToDocx(blob: Blob, name: string) {
  const extension = name.split('.').pop()?.toLowerCase();
  let source = await blob.text();
  if (extension === 'md' || extension === 'markdown') {
    const { marked } = await import('marked');
    source = await marked.parse(source);
  }
  const blocks = extension === 'html' || extension === 'htm' || extension === 'md' || extension === 'markdown'
    ? htmlBlocks(source)
    : source.split(/\r?\n/).filter(Boolean).map((text) => ({ text, level: 0 }));
  const { Document, HeadingLevel, Packer, Paragraph, TextRun } = await import('docx');
  const headingLevels = [undefined, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6] as const;
  const document = new Document({
    sections: [{
      children: blocks.map((block) => new Paragraph({
        heading: headingLevels[Math.min(6, block.level)],
        children: [new TextRun({ text: block.text })],
        spacing: { after: 120 },
      })),
    }],
  });
  return Packer.toBlob(document);
}

function parseXml(xml: string, label: string) {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  if (document.getElementsByTagName('parsererror').length) throw new Error(`${label} is not valid XML.`);
  return document;
}

function elementText(element: Element) {
  return Array.from(element.getElementsByTagName('w:t')).map((node) => node.textContent ?? '').join('').replace(/\s+/g, ' ').trim();
}

async function requiredZipText(zip: import('jszip'), path: string) {
  const entry = zip.file(path);
  if (!entry) throw new Error(`This DOCX has no ${path} part.`);
  return entry.async('text');
}

async function optionalZipText(zip: import('jszip'), path: string) {
  return zip.file(path)?.async('text') ?? '';
}

async function zipTexts(zip: import('jszip'), paths: string[]) {
  return Promise.all(paths.map((path) => requiredZipText(zip, path)));
}

function countXmlTag(xml: string, tag: string) {
  return (xml.match(new RegExp(`<${tag}\\b`, 'g')) ?? []).length;
}

function compatibilityWarnings(xml: string, paths: string[], comments: number) {
  const checks: Array<[boolean, string]> = [
    [xml.includes('<w:altChunk'), 'Alternative content blocks may not survive semantic formatting.'],
    [xml.includes('<w:pict') || xml.includes('<v:textbox'), 'Legacy drawings or text boxes need visual review.'],
    [xml.includes('<m:oMath'), 'Equations need visual review after conversion.'],
    [xml.includes('<w:instrText'), 'Fields may become static after semantic formatting.'],
    [/<w:(?:ins|del)\b/.test(xml), 'Tracked changes are present.'],
    [paths.some((path) => path.startsWith('word/embeddings/')), 'Embedded Office objects are present.'],
    [comments > 0, 'Comments are present.'],
  ];
  return checks.filter(([present]) => present).map(([, warning]) => warning);
}

async function readCoreProperties(zip: import('jszip')) {
  const xml = await optionalZipText(zip, 'docProps/core.xml');
  if (!xml) return {};
  const document = parseXml(xml, 'docProps/core.xml');
  const value = (tag: string) => document.getElementsByTagName(tag)[0]?.textContent ?? undefined;
  return { title: value('dc:title'), subject: value('dc:subject'), keywords: value('cp:keywords'), creator: value('dc:creator'), lastModifiedBy: value('cp:lastModifiedBy') };
}

async function updateCoreProperties(zip: import('jszip'), patch: DocumentPatch) {
  const xml = await requiredZipText(zip, 'docProps/core.xml');
  const document = parseXml(xml, 'docProps/core.xml');
  const root = document.documentElement;
  const fields: Array<[string, string, string | undefined]> = [
    ['dc:title', 'http://purl.org/dc/elements/1.1/', patch.title],
    ['dc:subject', 'http://purl.org/dc/elements/1.1/', patch.subject],
    ['cp:keywords', 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties', patch.keywords],
  ];
  let changes = 0;
  for (const [tag, namespace, value] of fields) {
    if (value == null) continue;
    const node = document.getElementsByTagName(tag)[0] ?? root.appendChild(document.createElementNS(namespace, tag));
    node.textContent = value;
    changes += 1;
  }
  if (!changes) throw new Error('Provide at least one of title, subject, or keywords.');
  zip.file('docProps/core.xml', new XMLSerializer().serializeToString(document));
  return changes;
}

function replaceAcrossRuns(paragraph: Element, find: string, replacement: string) {
  const nodes = Array.from(paragraph.getElementsByTagName('w:t'));
  const text = nodes.map((node) => node.textContent ?? '').join('');
  const matches: number[] = [];
  let cursor = 0;
  while ((cursor = text.indexOf(find, cursor)) !== -1) { matches.push(cursor); cursor += find.length; }
  for (const start of matches.reverse()) {
    const end = start + find.length;
    let offset = 0;
    const affected = nodes.map((node) => {
      const nodeStart = offset;
      offset += node.textContent?.length ?? 0;
      return { node, start: nodeStart, end: offset };
    }).filter((entry) => entry.end > start && entry.start < end);
    const first = affected[0];
    const last = affected.at(-1)!;
    const firstText = first.node.textContent ?? '';
    const lastText = last.node.textContent ?? '';
    const prefix = firstText.slice(0, Math.max(0, start - first.start));
    const suffix = lastText.slice(Math.max(0, end - last.start));
    first.node.textContent = prefix + replacement + (first === last ? suffix : '');
    if (first !== last) {
      affected.slice(1, -1).forEach(({ node }) => { node.textContent = ''; });
      last.node.textContent = suffix;
    }
    if (/^\s|\s$/.test(first.node.textContent ?? '')) first.node.setAttribute('xml:space', 'preserve');
  }
  return matches.length;
}

function createWordParagraph(document: XMLDocument, text: string) {
  const paragraph = document.createElementNS(WORD_NS, 'w:p');
  const run = document.createElementNS(WORD_NS, 'w:r');
  const textNode = document.createElementNS(WORD_NS, 'w:t');
  textNode.setAttribute('xml:space', 'preserve');
  textNode.textContent = text;
  run.appendChild(textNode);
  paragraph.appendChild(run);
  return paragraph;
}

function resolvePages(pages: number[] | undefined, pageCount: number) {
  const resolved = pages?.length ? [...new Set(pages)] : Array.from({ length: pageCount }, (_, index) => index + 1);
  if (resolved.some((page) => !Number.isInteger(page) || page < 1 || page > pageCount)) throw new Error(`pages must contain integers from 1 to ${pageCount}.`);
  return resolved;
}

function copyPdfProperties(source: import('pdf-lib').PDFDocument, target: import('pdf-lib').PDFDocument) {
  if (source.getTitle()) target.setTitle(source.getTitle()!);
  if (source.getSubject()) target.setSubject(source.getSubject()!);
  if (source.getAuthor()) target.setAuthor(source.getAuthor()!);
  if (source.getKeywords()) target.setKeywords(source.getKeywords()!.split(',').map((value) => value.trim()).filter(Boolean));
}

function htmlBlocks(source: string) {
  const document = new DOMParser().parseFromString(source, 'text/html');
  return Array.from(document.body.querySelectorAll('h1,h2,h3,h4,h5,h6,p,li')).map((element) => ({
    text: element.textContent?.trim() ?? '',
    level: /^H[1-6]$/.test(element.tagName) ? Number(element.tagName.slice(1)) : 0,
  })).filter((block) => block.text);
}

async function mammothInput(blob: Blob) {
  const arrayBuffer = await blob.arrayBuffer();
  return typeof Buffer === 'undefined' ? { arrayBuffer } : { arrayBuffer, buffer: Buffer.from(arrayBuffer) };
}
