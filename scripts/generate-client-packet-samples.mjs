import { Document, HeadingLevel, Packer, Paragraph, Table, TableCell, TableRow, TextRun } from "docx";
import JSZip from "jszip";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";
import { mkdir, writeFile } from "node:fs/promises";

const outDir = new URL("../artifacts/competition-video-20260828-quicktask/", import.meta.url);
await mkdir(outDir, { recursive: true });

const source = await Packer.toBuffer(new Document({
  sections: [{
    properties: {},
    children: [
      new Paragraph({ text: "CLIENT HANDOFF", style: "Subtitle" }),
      new Paragraph({ text: "Service proposal", heading: HeadingLevel.TITLE }),
      new Paragraph({ text: "Executive summary", heading: HeadingLevel.HEADING_1 }),
      new Paragraph({ children: [new TextRun("Prepared for Acme Labs. This brief summarizes the proposed support package and the approval path for the next quarter.")] }),
      new Table({ rows: [new TableRow({ children: [
        new TableCell({ children: [new Paragraph("Deliverable")] }),
        new TableCell({ children: [new Paragraph("Owner")] }),
        new TableCell({ children: [new Paragraph("Status")] }),
      ] }), new TableRow({ children: [
        new TableCell({ children: [new Paragraph("Implementation brief")] }),
        new TableCell({ children: [new Paragraph("Research team")] }),
        new TableCell({ children: [new Paragraph("Ready for approval")] }),
      ] })] }),
      new Paragraph({ text: "Next step", heading: HeadingLevel.HEADING_2 }),
      new Paragraph("Confirm the approval page and send the final packet to the client.")
    ],
  }],
}));

const zip = await JSZip.loadAsync(source);
const documentXmlFile = zip.file("word/document.xml");
if (!documentXmlFile) throw new Error("Generated DOCX has no document.xml");
const documentXml = await documentXmlFile.async("text");
const withComment = documentXml
  .replace(
    "<w:r><w:t xml:space=\"preserve\">Prepared for Acme Labs. This brief summarizes the proposed support package and the approval path for the next quarter.</w:t></w:r>",
    "<w:commentRangeStart w:id=\"0\"/><w:r><w:t xml:space=\"preserve\">Prepared for Acme Labs. This brief summarizes the proposed support package and the approval path for the next quarter.</w:t></w:r><w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>",
  );
zip.file("word/document.xml", withComment);
zip.file("word/comments.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:comments xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:comment w:id=\"0\" w:author=\"Reviewer\" w:date=\"2026-08-28T00:00:00Z\"><w:p><w:r><w:t>Update the client name before delivery.</w:t></w:r></w:p></w:comment></w:comments>");
const relationships = await zip.file("word/_rels/document.xml.rels").async("text");
zip.file("word/_rels/document.xml.rels", relationships.replace(
  "</Relationships>",
  "<Relationship Id=\"rIdComments\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"comments.xml\"/></Relationships>",
));
const contentTypes = await zip.file("[Content_Types].xml").async("text");
zip.file("[Content_Types].xml", contentTypes.replace(
  "</Types>",
  "<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/></Types>",
));
await writeFile(new URL("client-brief.docx", outDir), await zip.generateAsync({ type: "nodebuffer" }));

const approval = await PDFDocument.create();
const page = approval.addPage([612, 792]);
const font = await approval.embedFont(StandardFonts.Helvetica);
const bold = await approval.embedFont(StandardFonts.HelveticaBold);
page.drawText("APPROVAL PAGE", { x: 64, y: 700, size: 12, font: bold, color: rgb(0.16, 0.35, 0.75) });
page.drawText("Northstar Research · Client packet", { x: 64, y: 660, size: 24, font: bold, color: rgb(0.1, 0.13, 0.2) });
page.drawText("Approved for delivery", { x: 64, y: 610, size: 16, font, color: rgb(0.12, 0.52, 0.4) });
page.drawLine({ start: { x: 64, y: 520 }, end: { x: 548, y: 520 }, thickness: 1, color: rgb(0.82, 0.85, 0.9) });
page.drawText("Approval reference", { x: 64, y: 480, size: 11, font: bold });
page.drawText("NSR-2026-0828", { x: 220, y: 480, size: 11, font });
page.drawText("This page is attached to the final client handoff.", { x: 64, y: 150, size: 11, font, color: rgb(0.35, 0.4, 0.5) });
await writeFile(new URL("approval-page.pdf", outDir), await approval.save());

console.log(`Generated ${new URL("client-brief.docx", outDir).pathname}`);
console.log(`Generated ${new URL("approval-page.pdf", outDir).pathname}`);
