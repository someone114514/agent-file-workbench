import { Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow } from 'docx';
import ExcelJS from 'exceljs';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const output = join(process.cwd(), 'public', 'samples');
await mkdir(output, { recursive: true });

const doc = new Document({ sections: [{ children: [
  new Paragraph({ text: 'Regional growth performance', heading: HeadingLevel.TITLE }),
  new Paragraph({ text: 'A concise review of sales momentum, channel efficiency, and operating signals.' }),
  new Paragraph({ text: 'Executive summary', heading: HeadingLevel.HEADING_1 }),
  new Paragraph('Revenue accelerated across three of four regions, led by Northwest enterprise renewals.'),
  new Table({ rows: [
    new TableRow({ children: ['Region', 'Revenue', 'Growth'].map((value) => new TableCell({ children: [new Paragraph(value)] })) }),
    new TableRow({ children: ['Northwest', '$1.48M', '18.6%'].map((value) => new TableCell({ children: [new Paragraph(value)] })) }),
  ] }),
] }] });
await writeFile(join(output, 'research-brief.docx'), await Packer.toBuffer(doc));

const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('Sales');
sheet.columns = [
  { header: 'region', key: 'region', width: 18 }, { header: 'quarter', key: 'quarter', width: 12 },
  { header: 'revenue', key: 'revenue', width: 14 }, { header: 'growth', key: 'growth', width: 12 },
];
sheet.addRows([
  { region: 'Northwest', quarter: 'Q2', revenue: 1482000, growth: 0.186 },
  { region: 'Northeast', quarter: 'Q2', revenue: 1039000, growth: 0.124 },
  { region: 'Central', quarter: 'Q2', revenue: 910000, growth: 0.087 },
]);
await workbook.xlsx.writeFile(join(output, 'quarterly-sales.xlsx'));
await writeFile(join(output, 'quarterly-sales.csv'), 'region,quarter,revenue,growth\nNorthwest,Q2,1482000,0.186\nNortheast,Q2,1039000,0.124\nCentral,Q2,910000,0.087\n');

const pdf = await PDFDocument.create();
const font = await pdf.embedFont(StandardFonts.Helvetica);
for (let index = 0; index < 3; index += 1) {
  const page = pdf.addPage([595, 842]);
  page.drawText(index === 0 ? 'Appendix A - Methodology' : `Supporting evidence ${index + 1}`, { x: 58, y: 760, size: 24, font, color: rgb(0.09, 0.13, 0.2) });
  page.drawText('Generated locally for the Agent File Workbench demo.', { x: 58, y: 725, size: 11, font });
}
await writeFile(join(output, 'appendix.pdf'), await pdf.save());

await writeFile(join(output, 'field-notes.md'), '# Field notes\n\n## Northwest interviews\n\nRetention intent remains strongest among enterprise accounts.\n');
await writeFile(join(output, 'payload.json'), JSON.stringify({ workspace: 'research', regions: ['Northwest', 'Northeast'], reviewed: true }));

const sampleRate = 8000;
const seconds = 1;
const dataSize = sampleRate * seconds * 2;
const wav = Buffer.alloc(44 + dataSize);
wav.write('RIFF', 0); wav.writeUInt32LE(36 + dataSize, 4); wav.write('WAVEfmt ', 8);
wav.writeUInt32LE(16, 16); wav.writeUInt16LE(1, 20); wav.writeUInt16LE(1, 22);
wav.writeUInt32LE(sampleRate, 24); wav.writeUInt32LE(sampleRate * 2, 28); wav.writeUInt16LE(2, 32); wav.writeUInt16LE(16, 34);
wav.write('data', 36); wav.writeUInt32LE(dataSize, 40);
for (let index = 0; index < sampleRate * seconds; index += 1) wav.writeInt16LE(Math.sin(index / sampleRate * Math.PI * 2 * 440) * 2200, 44 + index * 2);
await writeFile(join(output, 'tone.wav'), wav);

console.log(`Generated samples in ${output}`);
