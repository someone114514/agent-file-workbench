import type { OperationRecord, WorkspaceFile } from './types';

const now = Date.now();

export const demoFiles: WorkspaceFile[] = [
  { id: 'brief', name: 'research-brief.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', size: 86016, kind: 'docx', version: 3, createdAt: now - 240000, updatedAt: now, demo: true },
  { id: 'sales', name: 'quarterly-sales.xlsx', mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', size: 129024, kind: 'table', version: 1, createdAt: now - 220000, updatedAt: now - 120000, demo: true },
  { id: 'trend', name: 'regional-trend.png', mime: 'image/png', size: 428032, kind: 'image', version: 2, createdAt: now - 180000, updatedAt: now - 60000, demo: true },
  { id: 'appendix', name: 'appendix.pdf', mime: 'application/pdf', size: 1887436, kind: 'pdf', version: 1, createdAt: now - 160000, updatedAt: now - 90000, demo: true },
  { id: 'notes', name: 'field-notes.md', mime: 'text/markdown', size: 12864, kind: 'text', version: 1, createdAt: now - 120000, updatedAt: now - 80000, demo: true },
  { id: 'deck', name: 'board-readout.pptx', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', size: 2401280, kind: 'pptx', version: 1, createdAt: now - 100000, updatedAt: now - 70000, demo: true },
  { id: 'interview', name: 'customer-interview.mp4', mime: 'video/mp4', size: 10590617, kind: 'media', version: 1, createdAt: now - 90000, updatedAt: now - 50000, demo: true },
];

export const operationsFiles: WorkspaceFile[] = [
  { id: 'ops-pack', name: 'weekly-operations-pack.docx', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', size: 96256, kind: 'docx', version: 2, createdAt: now - 300000, updatedAt: now - 30000, demo: true },
  { id: 'ops-metrics', name: 'incident-metrics.csv', mime: 'text/csv', size: 56320, kind: 'table', version: 1, createdAt: now - 260000, updatedAt: now - 40000, demo: true },
  { id: 'ops-checklist', name: 'site-checklist.pdf', mime: 'application/pdf', size: 942080, kind: 'pdf', version: 2, createdAt: now - 220000, updatedAt: now - 60000, demo: true },
  { id: 'ops-photo', name: 'warehouse-audit.webp', mime: 'image/webp', size: 335872, kind: 'image', version: 1, createdAt: now - 190000, updatedAt: now - 80000, demo: true },
  { id: 'ops-guide', name: 'escalation-guide.md', mime: 'text/markdown', size: 18432, kind: 'text', version: 1, createdAt: now - 170000, updatedAt: now - 90000, demo: true },
];

export const demoHistory: OperationRecord[] = [
  { id: 'history-style', fileId: 'brief', actor: 'agent', operation: 'document_format', summary: 'Applied research report style', fromVersion: 2, toVersion: 3, timestamp: now },
  { id: 'history-replace', fileId: 'brief', actor: 'human', operation: 'document_replace', summary: 'Replaced summary values', fromVersion: 1, toVersion: 2, timestamp: now - 120000 },
  { id: 'history-import', fileId: 'brief', actor: 'local', operation: 'file_import', summary: 'Imported document', fromVersion: 0, toVersion: 1, timestamp: now - 240000 },
];

export const operationsHistory: OperationRecord[] = [
  { id: 'ops-history-format', fileId: 'ops-pack', actor: 'agent', operation: 'document_format', summary: 'Applied operations pack style', fromVersion: 1, toVersion: 2, timestamp: now - 30000 },
  { id: 'ops-history-import', fileId: 'ops-pack', actor: 'local', operation: 'file_import', summary: 'Imported weekly pack', fromVersion: 0, toVersion: 1, timestamp: now - 300000 },
];

export const demoInspection = {
  docx: { title: 'Document structure', facts: [{ label: 'Pages', value: '2 estimated' }, { label: 'Headings', value: '6' }, { label: 'Tables', value: '1' }, { label: 'Compatibility', value: 'High' }], warnings: [], preview: 'Regional growth performance\n\nExecutive summary\nRevenue accelerated across three of four regions…' },
  table: { title: 'Workbook profile', facts: [{ label: 'Sheets', value: '3' }, { label: 'Rows', value: '1,248' }, { label: 'Columns', value: '9' }, { label: 'Null rate', value: '0.4%' }], warnings: ['Two region labels differ only by case.'], preview: 'region,quarter,revenue,growth\nNorthwest,Q2,1482000,0.186\nNortheast,Q2,1039000,0.124' },
  image: { title: 'Image profile', facts: [{ label: 'Dimensions', value: '1600 × 900' }, { label: 'Format', value: 'PNG' }, { label: 'Alpha', value: 'No' }, { label: 'Color', value: 'sRGB' }], warnings: [], preview: 'Regional trend chart with six quarterly bars.' },
  pdf: { title: 'PDF structure', facts: [{ label: 'Pages', value: '8' }, { label: 'Text pages', value: '8' }, { label: 'Rotated', value: '0' }, { label: 'Blank', value: '0' }], warnings: [], preview: 'Appendix A — methodology and regional definitions.' },
  text: { title: 'Text profile', facts: [{ label: 'Format', value: 'Markdown' }, { label: 'Words', value: '1,984' }, { label: 'Headings', value: '14' }, { label: 'Links', value: '7' }], warnings: [], preview: '# Field notes\n\n## Northwest interviews\nRetention intent remains strongest among enterprise accounts.' },
  pptx: { title: 'Presentation profile', facts: [{ label: 'Slides', value: '12' }, { label: 'Notes', value: '8' }, { label: 'Images', value: '21' }, { label: 'Charts', value: '4' }], warnings: ['Embedded fonts are not available locally.'], preview: 'Board readout\nRegional performance\nRecommendations' },
  media: { title: 'Media profile', facts: [{ label: 'Duration', value: '18:42' }, { label: 'Resolution', value: '1920 × 1080' }, { label: 'Video', value: 'H.264' }, { label: 'Audio', value: 'AAC' }], warnings: [], preview: 'Customer interview recording. Read-only metadata and frame capture are available.' },
};
