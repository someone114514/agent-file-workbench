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
  pages: Array<{ page: number; width: number; height: number; rotation: number; annotations: number }>;
  properties: { title?: string; subject?: string; author?: string; keywords?: string };
  hasForm: boolean;
  fields: Array<{ name: string; type: string; readOnly: boolean }>;
};

export type PdfTextModel = {
  pages: Array<{ page: number; text: string; hasText: boolean }>;
  characters: number;
  pagesWithoutText: number[];
};

export type DocumentPatch = {
  action: 'replace' | 'redact' | 'fill_template' | 'set_table_cell' | 'set_table_cells' | 'append' | 'prepend' | 'insert_paragraphs' | 'delete_paragraphs' | 'set_paragraph_style' | 'remove_comments' | 'set_properties' | 'rotate_pages' | 'delete_pages' | 'reorder_pages' | 'watermark' | 'fill_form' | 'set_cells' | 'create_workbook';
  find?: string;
  replacement?: string;
  text?: string;
  scope?: { heading?: string; paragraph?: number };
  paragraph?: number;
  anchor?: string;
  position?: 'before' | 'after';
  style?: string;
  paragraphs?: Array<{ text: string; style?: string; paragraph?: number; anchor?: string; position?: 'before' | 'after' }>;
  paragraphTargets?: Array<{ paragraph?: number; anchor?: string }>;
  table?: number;
  row?: number;
  column?: number;
  tableCells?: Array<{ table: number; row: number; column: number; text: string }>;
  pages?: number[];
  order?: number[];
  degrees?: number;
  opacity?: number;
  title?: string;
  subject?: string;
  author?: string;
  keywords?: string;
  values?: Record<string, string>;
  formValues?: Record<string, string | boolean | string[]>;
  flatten?: boolean;
  sheet?: string;
  cells?: import('./dataframe-engine').SpreadsheetCell[];
  sheetAction?: 'create' | 'rename' | 'delete' | 'configure';
  newSheetName?: string;
  freezeRows?: number;
  freezeColumns?: number;
  columnWidths?: Record<string, number>;
  workbook?: import('./dataframe-engine').SpreadsheetWorkbookSpec;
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
  const { PDFDocument, PDFName } = await import('pdf-lib');
  const document = await PDFDocument.load(await blob.arrayBuffer(), { ignoreEncryption: true });
  const fields = document.getForm().getFields().map((field) => ({
    name: field.getName(),
    type: field.constructor.name.replace(/^PDF/, ''),
    readOnly: field.isReadOnly(),
  }));
  return {
    pages: document.getPages().map((page, index) => {
      const annotations = page.node.get(PDFName.of('Annots'));
      return {
        page: index + 1,
        width: Math.round(page.getWidth()),
        height: Math.round(page.getHeight()),
        rotation: page.getRotation().angle,
        annotations: annotations && typeof annotations === 'object' && 'size' in annotations ? Number((annotations as { size: () => number }).size()) : 0,
      };
    }),
    properties: {
      title: document.getTitle(),
      subject: document.getSubject(),
      author: document.getAuthor(),
      keywords: document.getKeywords(),
    },
    hasForm: fields.length > 0,
    fields,
  };
}

export async function extractPdfText(blob: Blob, limit = 20): Promise<PdfTextModel> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = typeof Worker === 'undefined' && typeof process !== 'undefined'
    ? `file:///${process.cwd().replaceAll('\\', '/')}/node_modules/pdfjs-dist/build/pdf.worker.min.mjs`
    : (await import('pdfjs-dist/build/pdf.worker.min.mjs?url')).default;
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
      pages.push({ page: pageNumber, text, hasText: text.length > 0 });
      page.cleanup();
    }
  } finally {
    await loadingTask.destroy();
  }
  return {
    pages,
    characters: pages.reduce((sum, page) => sum + page.text.length, 0),
    pagesWithoutText: pages.filter((page) => !page.hasText).map((page) => page.page),
  };
}

export async function patchDocx(blob: Blob, patch: DocumentPatch) {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  let changes = 0;
  const warnings: string[] = [];

  if (patch.action === 'set_properties') {
    changes = await updateCoreProperties(zip, patch);
  } else if (patch.action === 'remove_comments') {
    changes = await removeDocxComments(zip);
  } else {
    const xml = await requiredZipText(zip, 'word/document.xml');
    const document = parseXml(xml, 'word/document.xml');
    if (patch.action === 'replace' || patch.action === 'redact') {
      if (!patch.find) throw new Error('find is required for replace or redact.');
      const replacement = patch.action === 'redact' ? '█'.repeat([...patch.find].length) : (patch.replacement ?? '');
      for (const paragraph of scopedParagraphs(document, patch.scope)) {
        changes += replaceAcrossRuns(paragraph, patch.find, replacement);
      }
      if (!changes) throw new Error(`The text “${patch.find}” was not found.`);
    } else if (patch.action === 'fill_template') {
      const values = Object.entries(patch.values ?? {});
      if (!values.length && !patch.tableCells?.length) throw new Error('values or tableCells is required for fill_template.');
      for (const [key, value] of values) {
        let keyChanges = 0;
        for (const paragraph of scopedParagraphs(document, patch.scope)) {
          keyChanges += replaceAcrossRuns(paragraph, `{{${key}}}`, value);
        }
        changes += keyChanges;
        if (!keyChanges) warnings.push(`Template field {{${key}}} was not found.`);
      }
      changes += setDocxTableCells(document, patch.tableCells ?? []);
      if (!changes) throw new Error('None of the supplied template fields or table cells were updated.');
    } else if (patch.action === 'set_table_cell') {
      const tableNumber = requiredPositiveInteger(patch.table, 'table');
      const rowNumber = requiredPositiveInteger(patch.row, 'row');
      const columnNumber = requiredPositiveInteger(patch.column, 'column');
      if (patch.text == null) throw new Error('text is required for set_table_cell.');
      const table = document.getElementsByTagName('w:tbl')[tableNumber - 1];
      if (!table) throw new Error(`Table ${tableNumber} does not exist.`);
      const row = table.getElementsByTagName('w:tr')[rowNumber - 1];
      if (!row) throw new Error(`Row ${rowNumber} does not exist in table ${tableNumber}.`);
      const cell = row.getElementsByTagName('w:tc')[columnNumber - 1];
      if (!cell) throw new Error(`Column ${columnNumber} does not exist in table ${tableNumber}, row ${rowNumber}.`);
      setWordContainerText(document, cell, patch.text);
      changes = 1;
    } else if (patch.action === 'set_table_cells') {
      if (!patch.tableCells?.length) throw new Error('tableCells is required for set_table_cells.');
      changes = setDocxTableCells(document, patch.tableCells);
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
    } else if (patch.action === 'insert_paragraphs') {
      if (!patch.paragraphs?.length) throw new Error('paragraphs is required for insert_paragraphs.');
      const indexedAnchors = patch.paragraphs.map((item) => item.paragraph == null ? undefined : resolveParagraphTarget(document, item.paragraph));
      for (const [itemIndex, item] of patch.paragraphs.entries()) {
        if (!item.text.trim()) throw new Error('Inserted paragraph text cannot be empty.');
        const anchor = indexedAnchors[itemIndex] ?? resolveParagraphTarget(document, undefined, item.anchor);
        const parent = anchor.parentNode;
        if (!parent) throw new Error('The paragraph anchor has no parent node.');
        const paragraph = createWordParagraph(document, item.text, item.style);
        if ((item.position ?? 'after') === 'before') parent.insertBefore(paragraph, anchor);
        else parent.insertBefore(paragraph, anchor.nextSibling);
        changes += 1;
      }
    } else if (patch.action === 'delete_paragraphs') {
      const targets = patch.paragraphTargets?.length ? patch.paragraphTargets : [{ paragraph: patch.paragraph, anchor: patch.anchor }];
      if (!targets.length || (targets.length === 1 && targets[0].paragraph == null && targets[0].anchor == null)) throw new Error('paragraphTargets or paragraph/anchor is required for delete_paragraphs.');
      const paragraphs = targets.map((target) => resolveParagraphTarget(document, target.paragraph, target.anchor));
      for (const paragraph of paragraphs) {
        paragraph.parentNode?.removeChild(paragraph);
        changes += 1;
      }
    } else if (patch.action === 'set_paragraph_style') {
      if (!patch.style?.trim()) throw new Error('style is required for set_paragraph_style.');
      const targets = patch.paragraphTargets?.length ? patch.paragraphTargets : [{ paragraph: patch.paragraph, anchor: patch.anchor }];
      if (!targets.length || (targets.length === 1 && targets[0].paragraph == null && targets[0].anchor == null)) throw new Error('paragraphTargets or paragraph/anchor is required for set_paragraph_style.');
      for (const target of targets) {
        setParagraphStyle(document, resolveParagraphTarget(document, target.paragraph, target.anchor), patch.style);
        changes += 1;
      }
    } else {
      throw new Error(`DOCX does not support patch action ${patch.action}.`);
    }
    zip.file('word/document.xml', new XMLSerializer().serializeToString(document));
  }

  const output = await zip.generateAsync({ type: 'blob', mimeType: DOCX_MIME });
  return { blob: output, changes, warnings };
}

function setDocxTableCells(document: XMLDocument, cells: NonNullable<DocumentPatch['tableCells']>) {
  for (const update of cells) {
    const tableNumber = requiredPositiveInteger(update.table, 'table');
    const rowNumber = requiredPositiveInteger(update.row, 'row');
    const columnNumber = requiredPositiveInteger(update.column, 'column');
    const table = document.getElementsByTagName('w:tbl')[tableNumber - 1];
    if (!table) throw new Error(`Table ${tableNumber} does not exist.`);
    const row = table.getElementsByTagName('w:tr')[rowNumber - 1];
    if (!row) throw new Error(`Row ${rowNumber} does not exist in table ${tableNumber}.`);
    const cell = row.getElementsByTagName('w:tc')[columnNumber - 1];
    if (!cell) throw new Error(`Column ${columnNumber} does not exist in table ${tableNumber}, row ${rowNumber}.`);
    setWordContainerText(document, cell, update.text);
  }
  return cells.length;
}

async function removeDocxComments(zip: import('jszip')) {
  const paths = Object.keys(zip.files);
  let changes = 0;
  for (const path of paths.filter((item) => /^word\/[^/]+\.xml$/.test(item) && !/comments|people/i.test(item))) {
    const entry = zip.file(path);
    if (!entry) continue;
    const source = await entry.async('text');
    const cleaned = source.replace(/<w:(?:commentRangeStart|commentRangeEnd|commentReference)\b[^>]*\/?>/g, '');
    if (cleaned !== source) {
      zip.file(path, cleaned);
      changes += 1;
    }
  }
  for (const path of paths.filter((item) => /^word\/(?:comments|commentsExtended|people)\d*\.xml$/i.test(item))) {
    zip.remove(path);
    changes += 1;
  }
  for (const path of paths.filter((item) => item === '[Content_Types].xml' || /^word\/_rels\/.*\.rels$/.test(item))) {
    const entry = zip.file(path);
    if (!entry) continue;
    const source = await entry.async('text');
    const cleaned = source
      .replace(/<Override\b[^>]*(?:PartName="[^"]*(?:comments|people)[^"]*"|ContentType="[^"]*comments[^"]*")[^>]*\/?>/gi, '')
      .replace(/<Relationship\b[^>]*(?:Target="[^"]*(?:comments|people)[^"]*"|Type="[^"]*comments[^"]*")[^>]*\/?>/gi, '');
    if (cleaned !== source) {
      zip.file(path, cleaned);
      changes += 1;
    }
  }
  return changes;
}

export async function patchPdf(blob: Blob, patch: DocumentPatch) {
  const { degrees, PDFArray, PDFCheckBox, PDFDict, PDFDocument, PDFDropdown, PDFName, PDFOptionList, PDFRadioGroup, PDFTextField, rgb, StandardFonts } = await import('pdf-lib');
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
    if (patch.author != null) { document.setAuthor(patch.author); changes += 1; }
    if (patch.keywords != null) { document.setKeywords(patch.keywords.split(',').map((value) => value.trim()).filter(Boolean)); changes += 1; }
  } else if (patch.action === 'fill_form') {
    const entries = Object.entries(patch.formValues ?? {});
    if (!entries.length) throw new Error('formValues is required for fill_form.');
    const form = document.getForm();
    for (const [name, value] of entries) {
      const field = form.getField(name);
      if (field instanceof PDFTextField) field.setText(String(value));
      else if (field instanceof PDFCheckBox) {
        if (value) field.check();
        else field.uncheck();
      }
      else if (field instanceof PDFDropdown) field.select(String(value));
      else if (field instanceof PDFOptionList) field.select(Array.isArray(value) ? value.map(String) : String(value));
      else if (field instanceof PDFRadioGroup) field.select(String(value));
      else throw new Error(`PDF form field ${name} has unsupported type ${field.constructor.name}.`);
      changes += 1;
    }
    form.updateFieldAppearances(await document.embedFont(StandardFonts.Helvetica));
    if (patch.flatten) {
      form.flatten();
      // pdf-lib removes the field dictionary but older source PDFs may retain
      // page annotation references. Remove only Widget entries (and dangling
      // references), preserving unrelated link or markup annotations.
      for (const page of document.getPages()) {
        const annotations = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray);
        if (!annotations) continue;
        for (let index = annotations.size() - 1; index >= 0; index -= 1) {
          const annotation = annotations.lookupMaybe(index, PDFDict);
          const subtype = annotation?.lookupMaybe(PDFName.of('Subtype'), PDFName);
          if (!annotation || subtype?.toString() === '/Widget') annotations.remove(index);
        }
        if (!annotations.size()) page.node.delete(PDFName.of('Annots'));
      }
    }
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

function createWordParagraph(document: XMLDocument, text: string, style?: string) {
  const paragraph = document.createElementNS(WORD_NS, 'w:p');
  if (style) {
    const properties = document.createElementNS(WORD_NS, 'w:pPr');
    const paragraphStyle = document.createElementNS(WORD_NS, 'w:pStyle');
    paragraphStyle.setAttribute('w:val', style);
    properties.appendChild(paragraphStyle);
    paragraph.appendChild(properties);
  }
  const run = document.createElementNS(WORD_NS, 'w:r');
  const textNode = document.createElementNS(WORD_NS, 'w:t');
  textNode.setAttribute('xml:space', 'preserve');
  textNode.textContent = text;
  run.appendChild(textNode);
  paragraph.appendChild(run);
  return paragraph;
}

function resolveParagraphTarget(document: XMLDocument, paragraphNumber?: number, anchor?: string) {
  const paragraphs = Array.from(document.getElementsByTagName('w:p'));
  if (paragraphNumber != null) {
    const index = requiredPositiveInteger(paragraphNumber, 'paragraph');
    const paragraph = paragraphs[index - 1];
    if (!paragraph) throw new Error(`Paragraph ${index} does not exist.`);
    return paragraph;
  }
  if (anchor != null) {
    const paragraph = paragraphs.find((item) => elementText(item) === anchor);
    if (!paragraph) throw new Error(`Paragraph anchor “${anchor}” was not found.`);
    return paragraph;
  }
  throw new Error('Provide paragraph or anchor to identify the target paragraph.');
}

function setParagraphStyle(document: XMLDocument, paragraph: Element, style: string) {
  const properties = paragraph.getElementsByTagName('w:pPr')[0] ?? paragraph.insertBefore(document.createElementNS(WORD_NS, 'w:pPr'), paragraph.firstChild);
  const paragraphStyle = properties.getElementsByTagName('w:pStyle')[0] ?? properties.appendChild(document.createElementNS(WORD_NS, 'w:pStyle'));
  paragraphStyle.setAttribute('w:val', style);
}

function scopedParagraphs(document: XMLDocument, scope?: DocumentPatch['scope']) {
  const paragraphs = Array.from(document.getElementsByTagName('w:p'));
  if (!scope) return paragraphs;
  if (scope.paragraph != null) {
    const number = requiredPositiveInteger(scope.paragraph, 'scope.paragraph');
    const paragraph = paragraphs[number - 1];
    if (!paragraph) throw new Error(`Paragraph ${number} does not exist.`);
    return [paragraph];
  }
  if (!scope.heading) return paragraphs;
  const body = document.getElementsByTagName('w:body')[0];
  if (!body) throw new Error('This DOCX has no document body.');
  const children = Array.from(body.children);
  const headingIndex = children.findIndex((child) => child.tagName === 'w:p' && elementText(child) === scope.heading);
  if (headingIndex < 0) throw new Error(`Heading “${scope.heading}” was not found.`);
  const heading = children[headingIndex];
  const level = headingLevel(heading);
  const selected: Element[] = [];
  for (const child of children.slice(headingIndex + 1)) {
    if (child.tagName === 'w:p' && headingLevel(child) != null && (level == null || headingLevel(child)! <= level)) break;
    if (child.tagName === 'w:p') selected.push(child);
    else selected.push(...Array.from(child.getElementsByTagName('w:p')));
  }
  return selected;
}

function headingLevel(paragraph: Element) {
  const style = paragraph.getElementsByTagName('w:pStyle')[0]?.getAttribute('w:val');
  const match = style?.match(/^Heading(\d+)$/i);
  return match ? Number(match[1]) : undefined;
}

function setWordContainerText(document: XMLDocument, container: Element, text: string) {
  const textNodes = Array.from(container.getElementsByTagName('w:t'));
  if (textNodes.length) {
    textNodes[0].textContent = text;
    textNodes.slice(1).forEach((node) => { node.textContent = ''; });
    if (/^\s|\s$/.test(text)) textNodes[0].setAttribute('xml:space', 'preserve');
    return;
  }
  const paragraph = container.getElementsByTagName('w:p')[0] ?? container.appendChild(document.createElementNS(WORD_NS, 'w:p'));
  const run = paragraph.appendChild(document.createElementNS(WORD_NS, 'w:r'));
  const textNode = run.appendChild(document.createElementNS(WORD_NS, 'w:t'));
  textNode.setAttribute('xml:space', 'preserve');
  textNode.textContent = text;
}

function requiredPositiveInteger(value: number | undefined, label: string) {
  if (!Number.isInteger(value) || value! < 1) throw new Error(`${label} must be a positive integer.`);
  return value!;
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
