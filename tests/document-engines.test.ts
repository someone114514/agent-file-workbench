import { describe, expect, it } from 'vitest';
import {
  convertDocx,
  convertTextToDocx,
  extractDocxModel,
  extractPdfModel,
  extractPdfText,
  extractPdfPages,
  mergeDocx,
  mergePdfs,
  patchDocx,
  patchPdf,
} from '../lib/document-engines';
import { formatDocx } from '../lib/engines';

async function sampleDocx() {
  const { Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun } = await import('docx');
  return Packer.toBlob(new Document({
    sections: [{
      children: [
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Quarterly report')] }),
        new Paragraph({ children: [new TextRun('Hello '), new TextRun({ text: 'World', bold: true })] }),
        new Paragraph({ children: [new TextRun('Prepared for {{client}}')] }),
        new Table({ rows: [new TableRow({ children: [new TableCell({ children: [new Paragraph('Region')] }), new TableCell({ children: [new Paragraph('Revenue')] })] })] }),
      ],
    }],
  }));
}

async function samplePdf(pageCount = 3) {
  const { PDFDocument } = await import('pdf-lib');
  const document = await PDFDocument.create();
  for (let index = 0; index < pageCount; index += 1) document.addPage([500 + index, 700 + index]);
  const bytes = await document.save();
  return new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });
}

describe('DOCX document engine', () => {
  it('extracts headings, paragraphs, tables, and document facts', async () => {
    const model = await extractDocxModel(await sampleDocx());

    expect(model.headings).toEqual([{ level: 1, text: 'Quarterly report' }]);
    expect(model.tables[0].rows).toEqual([['Region', 'Revenue']]);
    expect(model.paragraphs.some((paragraph) => paragraph.text === 'Hello World')).toBe(true);
    expect(model.comments).toBe(0);
    expect(model.warnings).not.toContain('Comments are present.');
  });

  it('replaces text across DOCX runs and appends paragraphs', async () => {
    const replaced = await patchDocx(await sampleDocx(), { action: 'replace', find: 'lo Wo', replacement: 'lo Agent Wo', scope: { paragraph: 2 } });
    expect(replaced.changes).toBe(1);
    const appended = await patchDocx(replaced.blob, { action: 'append', text: 'Recommendation one\nRecommendation two' });
    const model = await extractDocxModel(appended.blob);

    expect(model.paragraphs.some((paragraph) => paragraph.text === 'Hello Agent World')).toBe(true);
    expect(model.paragraphs.slice(-2).map((paragraph) => paragraph.text)).toEqual(['Recommendation one', 'Recommendation two']);
  });

  it('inserts semantic paragraphs, deletes targets, and removes comment package parts', async () => {
    const JSZip = (await import('jszip')).default;
    const sourceZip = await JSZip.loadAsync(await sampleDocx().then((blob) => blob.arrayBuffer()));
    const documentXml = await sourceZip.file('word/document.xml')!.async('text');
    sourceZip.file('word/document.xml', documentXml.replace('</w:body>', '<w:p><w:r><w:t>Drafting note: remove</w:t></w:r></w:p></w:body>').replace('</w:p>', '<w:commentRangeStart w:id="0"/></w:p>'));
    sourceZip.file('word/comments.xml', '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0"><w:p/></w:comment></w:comments>');
    const sourceBytes = await sourceZip.generateAsync({ type: 'uint8array' });
    const source = new Blob([sourceBytes.buffer as ArrayBuffer], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    const inserted = await patchDocx(source, {
      action: 'insert_paragraphs',
      paragraphs: [
        { anchor: 'Quarterly report', position: 'after', text: '7. Subprocessors', style: 'Heading1' },
        { anchor: '7. Subprocessors', position: 'after', text: 'Vendor will provide notice.', style: 'Normal' },
      ],
    });
    const cleaned = await patchDocx(inserted.blob, { action: 'remove_comments' });
    const deleted = await patchDocx(cleaned.blob, { action: 'delete_paragraphs', paragraphTargets: [{ anchor: 'Drafting note: remove' }] });
    const model = await extractDocxModel(deleted.blob);
    expect(model.headings).toContainEqual({ level: 1, text: '7. Subprocessors' });
    expect(model.paragraphs.map((paragraph) => paragraph.text)).not.toContain('Drafting note: remove');
    expect(model.comments).toBe(0);
    const cleanedZip = await JSZip.loadAsync(await deleted.blob.arrayBuffer());
    expect(cleanedZip.file('word/comments.xml')).toBeNull();
    expect(cleanedZip.file('word/document.xml')!.async('text')).resolves.not.toContain('commentRangeStart');
  });

  it('updates a DOCX table cell by semantic coordinates', async () => {
    const updated = await patchDocx(await sampleDocx(), { action: 'set_table_cell', table: 1, row: 1, column: 2, text: 'Net sales' });
    expect(updated.changes).toBe(1);
    expect((await extractDocxModel(updated.blob)).tables[0].rows).toEqual([['Region', 'Net sales']]);
  });

  it('fills template fields and updates multiple DOCX table cells atomically', async () => {
    const updated = await patchDocx(await sampleDocx(), {
      action: 'fill_template',
      values: { client: 'Northstar' },
      tableCells: [
        { table: 1, row: 1, column: 1, text: 'Region name' },
        { table: 1, row: 1, column: 2, text: 'Q2 Revenue' },
      ],
    });
    const model = await extractDocxModel(updated.blob);

    expect(updated.changes).toBe(3);
    expect(model.paragraphs.some((paragraph) => paragraph.text === 'Prepared for Northstar')).toBe(true);
    expect(model.tables[0].rows).toEqual([['Region name', 'Q2 Revenue']]);
  });

  it('fills template fields and applies configurable semantic formatting', async () => {
    const filled = await patchDocx(await sampleDocx(), { action: 'fill_template', values: { client: 'Northstar' } });
    expect(filled.changes).toBe(1);
    expect((await extractDocxModel(filled.blob)).paragraphs.some((paragraph) => paragraph.text === 'Prepared for Northstar')).toBe(true);

    const formatted = await formatDocx(filled.blob, {
      preset: 'academic',
      pageSize: 'A4',
      orientation: 'landscape',
      margins: { top: 18, right: 20, bottom: 18, left: 20 },
      bodyFont: 'Times New Roman',
      bodySize: 11,
      lineSpacing: 1.5,
      headerText: 'Study report',
    });
    const model = await extractDocxModel(formatted);
    expect(model.headings[0]).toEqual({ level: 1, text: 'Quarterly report' });
    expect(model.tables[0].rows).toEqual([['Region', 'Revenue']]);
    expect(model.headers).toContain('Study report');
  });

  it('converts DOCX to HTML, Markdown, text, and text back to DOCX', async () => {
    const source = await sampleDocx();
    expect(await (await convertDocx(source, 'html')).text()).toContain('<h1>Quarterly report</h1>');
    expect(await (await convertDocx(source, 'markdown')).text()).toContain('Quarterly report\n================');
    expect(await (await convertDocx(source, 'text')).text()).toContain('Hello World');

    const rebuilt = await convertTextToDocx(new Blob(['# New title\n\nBody copy'], { type: 'text/markdown' }), 'notes.md');
    const model = await extractDocxModel(rebuilt);
    expect(model.headings[0]).toEqual({ level: 1, text: 'New title' });
  });

  it('merges DOCX sources into a semantic multi-section document', async () => {
    const merged = await mergeDocx([await sampleDocx(), await sampleDocx()]);
    const model = await extractDocxModel(merged);
    expect(model.sections).toBe(2);
    expect(model.paragraphs.filter((paragraph) => paragraph.text === 'Quarterly report')).toHaveLength(2);
  });
});

describe('PDF document engine', () => {
  it('rotates, deletes, and reorders pages as versionable patches', async () => {
    const rotated = await patchPdf(await samplePdf(), { action: 'rotate_pages', pages: [2], degrees: 90 });
    expect((await extractPdfModel(rotated.blob)).pages[1].rotation).toBe(90);

    const deleted = await patchPdf(rotated.blob, { action: 'delete_pages', pages: [1] });
    expect((await extractPdfModel(deleted.blob)).pages).toHaveLength(2);

    const reordered = await patchPdf(await samplePdf(), { action: 'reorder_pages', order: [3, 1, 2] });
    expect((await extractPdfModel(reordered.blob)).pages.map((page) => page.width)).toEqual([502, 500, 501]);
  });

  it('extracts and merges real PDF page artifacts', async () => {
    const extracted = await extractPdfPages(await samplePdf(), [1, 3]);
    expect((await extractPdfModel(extracted)).pages).toHaveLength(2);

    const merged = await mergePdfs([await samplePdf(2), await samplePdf(1)]);
    expect((await extractPdfModel(merged)).pages).toHaveLength(3);
  });

  it('extracts the real PDF text layer with PDF.js', async () => {
    const { PDFDocument, StandardFonts } = await import('pdf-lib');
    const document = await PDFDocument.create();
    const page = document.addPage([500, 700]);
    const font = await document.embedFont(StandardFonts.Helvetica);
    page.drawText('Agent-ready PDF text', { x: 50, y: 650, font, size: 14 });
    const bytes = await document.save();
    const result = await extractPdfText(new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' }));
    expect(result.pages[0].text).toContain('Agent-ready PDF text');
    expect(result.pagesWithoutText).toEqual([]);
  });

  it('lists, fills, and flattens PDF form fields', async () => {
    const { PDFDocument } = await import('pdf-lib');
    const document = await PDFDocument.create();
    const page = document.addPage([500, 700]);
    const form = document.getForm();
    const client = form.createTextField('client');
    client.addToPage(page, { x: 50, y: 600, width: 200, height: 24 });
    const approved = form.createCheckBox('approved');
    approved.addToPage(page, { x: 50, y: 550, width: 20, height: 20 });
    const bytes = await document.save();
    const source = new Blob([bytes.slice().buffer as ArrayBuffer], { type: 'application/pdf' });

    expect((await extractPdfModel(source)).fields.map((field) => field.name)).toEqual(['client', 'approved']);
    const filled = await patchPdf(source, { action: 'fill_form', formValues: { client: 'Northstar', approved: true } });
    expect(filled.changes).toBe(2);
    expect((await extractPdfModel(filled.blob)).fields).toHaveLength(2);
    const flattened = await patchPdf(filled.blob, { action: 'fill_form', formValues: { client: 'Approved' }, flatten: true });
    const flattenedModel = await extractPdfModel(flattened.blob);
    expect(flattenedModel.fields).toHaveLength(0);
    expect(flattenedModel.pages.every((page) => page.annotations === 0)).toBe(true);
  });

  it('writes PDF author metadata', async () => {
    const updated = await patchPdf(await samplePdf(1), { action: 'set_properties', title: 'Packet', author: 'Northstar' });
    expect((await extractPdfModel(updated.blob)).properties).toMatchObject({ title: 'Packet', author: 'Northstar' });
  });
});
