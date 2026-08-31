import { cleanup, render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { OperationRecord, WorkspaceFile } from '../lib/types';

const memory = vi.hoisted(() => ({
  files: new Map<string, WorkspaceFile>(),
  blobs: new Map<string, Blob>(),
  history: [] as OperationRecord[],
}));

vi.mock('../lib/workspace-store', () => ({
    async loadFiles() {
      return [...memory.files.values()];
    },
    async loadHistory(fileId?: string) {
      return memory.history
        .filter((record) => !fileId || record.fileId === fileId)
        .sort((left, right) => right.timestamp - left.timestamp);
    },
    async saveFile(meta: WorkspaceFile, blob?: Blob) {
      memory.files.set(meta.id, meta);
      if (blob) memory.blobs.set(`${meta.id}:${meta.version}`, blob);
    },
    async getFileBlob(id: string, version: number) {
      return memory.blobs.get(`${id}:${version}`);
    },
    async saveHistory(record: OperationRecord) {
      memory.history.push(record);
    },
    async resetWorkspace() {
      memory.files.clear();
      memory.blobs.clear();
      memory.history.length = 0;
    },
  }));

import { Workbench } from '../app/workbench';
import { resetWorkspace, saveFile } from '../lib/workspace-store';

const registerTool = vi.fn();

beforeEach(async () => {
  await resetWorkspace();
  registerTool.mockClear();
  Object.defineProperty(document, 'modelContext', {
    configurable: true,
    value: { registerTool },
  });
});

afterEach(cleanup);

describe('WebMCP tool surface', () => {
  it('registers one stable generic tool surface across file selections', async () => {
    render(<Workbench />);
    await waitFor(() => expect(registerTool).toHaveBeenCalled());
    expect(screen.getByRole('button', { name: 'Quick workspace' })).toBeTruthy();
    expect(screen.getByText('0 items')).toBeTruthy();
    expect(screen.getByRole('article', { name: 'Empty workspace' })).toBeTruthy();

    const expected = [
      'workspace_file', 'inspect_file', 'extract_content', 'patch_document',
      'format_document', 'convert_file', 'validate_file', 'render_preview',
    ];
    const initialNames = [...new Set(registerTool.mock.calls.map(([tool]) => tool.name))];
    expect(initialNames).toEqual(expected);
    const patchTool = registerTool.mock.calls.find(([tool]) => tool.name === 'patch_document')?.[0];
    expect(patchTool.inputSchema.properties.action.enum).toEqual(expect.arrayContaining([
      'replace', 'redact', 'set_table_cell', 'append', 'rotate_pages', 'delete_pages', 'reorder_pages', 'watermark', 'fill_form', 'set_cells',
    ]));
    expect(patchTool.inputSchema.properties.action.enum).toContain('fill_template');
    expect(patchTool.inputSchema.properties.action.enum).toContain('set_table_cells');
    expect(patchTool.inputSchema.properties.action.enum).toEqual(expect.arrayContaining(['insert_paragraphs', 'delete_paragraphs', 'set_paragraph_style', 'remove_comments', 'create_workbook']));
    expect(patchTool.inputSchema.properties.tableCells.type).toBe('array');
    expect(patchTool.inputSchema.properties.fileId.type).toBe('string');
    expect(patchTool.inputSchema.properties.validate.type).toBe('boolean');
    expect(patchTool.inputSchema.properties.workbook.properties.sheets.items.properties.rows.type).toBe('array');
    expect(patchTool.inputSchema.properties.sheetAction.enum).toEqual(['create', 'rename', 'delete', 'configure']);
    const convertTool = registerTool.mock.calls.find(([tool]) => tool.name === 'convert_file')?.[0];
    expect(convertTool.inputSchema.properties.format.enum).toEqual(expect.arrayContaining([
      'pdf', 'docx', 'html', 'markdown', 'text',
    ]));
    expect(convertTool.inputSchema.properties.format.enum).toEqual(expect.arrayContaining(['jsonl', 'xlsx', 'parquet']));
    const extractTool = registerTool.mock.calls.find(([tool]) => tool.name === 'extract_content')?.[0];
    const inspectTool = registerTool.mock.calls.find(([tool]) => tool.name === 'inspect_file')?.[0];
    const validateTool = registerTool.mock.calls.find(([tool]) => tool.name === 'validate_file')?.[0];
    expect(extractTool.inputSchema.properties.mode.enum).toEqual(['semantic', 'sample', 'profile', 'query']);
    expect(inspectTool.inputSchema.properties.fileId.type).toBe('string');
    expect(validateTool.inputSchema.properties.fileId.type).toBe('string');
    expect(extractTool.inputSchema.properties.data.properties.joins.type).toBe('array');
    const renderTool = registerTool.mock.calls.find(([tool]) => tool.name === 'render_preview')?.[0];
    const workspaceTool = registerTool.mock.calls.find(([tool]) => tool.name === 'workspace_file')?.[0];
    expect(renderTool.annotations.readOnlyHint).toBe(true);
    expect(workspaceTool.inputSchema.properties.action.enum).toContain('rename');
    expect(workspaceTool.inputSchema.properties.action.enum).toContain('clear');
    await userEvent.click(screen.getByRole('button', { name: /Load sample workspace/i }));
    await waitFor(() => expect(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i })).toBeTruthy());
    await userEvent.click(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i }));
    await waitFor(() => expect(screen.getByLabelText('Selected').parentElement?.textContent).toContain('quarterly-sales.xlsx'));
    const latestTool = (name: string) => [...registerTool.mock.calls].reverse().find(([tool]) => tool.name === name)?.[0];
    const directInspection = JSON.parse((await latestTool('inspect_file').execute({ fileId: 'sales' })).content[0].text);
    expect(directInspection.title).toBe('Workbook profile');
    const historyBefore = JSON.parse((await latestTool('workspace_file').execute({ action: 'history', fileId: 'brief' })).content[0].text);
    const capabilityIndex = JSON.parse((await latestTool('workspace_file').execute({ action: 'capabilities', fileId: 'brief' })).content[0].text);
    expect(capabilityIndex.categories).toContain('document_format');
    await latestTool('render_preview').execute({});
    const historyAfter = JSON.parse((await latestTool('workspace_file').execute({ action: 'history', fileId: 'brief' })).content[0].text);
    expect(historyAfter).toHaveLength(historyBefore.length);

    await userEvent.click(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i }));
    await waitFor(() => {
      const names = [...new Set(registerTool.mock.calls.map(([tool]) => tool.name))];
      expect(names).toEqual(expected);
    });

    const cleared = JSON.parse((await latestTool('workspace_file').execute({ action: 'clear' })).content[0].text);
    expect(cleared).toEqual({ clearedFiles: 7, clearedHistory: 4, selectedFileId: null });
    await waitFor(() => expect(screen.getByText('0 items')).toBeTruthy());
    const listedAfterClear = JSON.parse((await latestTool('workspace_file').execute({ action: 'list' })).content[0].text);
    expect(listedAfterClear).toEqual([]);
  });

  it('clears the persisted workspace from the human control', async () => {
    const now = Date.now();
    await saveFile({
      id: 'clear-me', name: 'clear-me.md', kind: 'text', mime: 'text/markdown', size: 4,
      version: 1, createdAt: now, updatedAt: now,
    }, new Blob(['test'], { type: 'text/markdown' }));
    render(<Workbench />);
    await waitFor(() => expect(screen.getByLabelText('Selected').parentElement?.textContent).toContain('clear-me.md'));
    await userEvent.click(screen.getByRole('button', { name: /Clear workspace/i }));
    await waitFor(() => expect(screen.getByText('0 items')).toBeTruthy());
    expect(screen.getByRole('article', { name: 'Empty workspace' })).toBeTruthy();
    expect(memory.files.size).toBe(0);
    expect(memory.blobs.size).toBe(0);
    expect(memory.history).toHaveLength(0);
  });

  it('targets a file directly, batches DOCX edits, and validates inline', async () => {
    const { Document, Packer, Paragraph, Table, TableCell, TableRow } = await import('docx');
    const blob = await Packer.toBlob(new Document({
      sections: [{
        children: [
          new Paragraph('Prepared for {{client}}'),
          new Table({ rows: [new TableRow({ children: [
            new TableCell({ children: [new Paragraph('Region')] }),
            new TableCell({ children: [new Paragraph('Revenue')] }),
          ] })] }),
        ],
      }],
    }));
    const now = Date.now();
    await saveFile({
      id: 'local-docx', name: 'report.docx', kind: 'docx', mime: blob.type,
      size: blob.size, version: 1, createdAt: now, updatedAt: now,
    }, blob);

    render(<Workbench />);
    await waitFor(() => expect(registerTool).toHaveBeenCalled());
    await waitFor(() => expect(screen.getByLabelText('Selected').parentElement?.textContent).toContain('report.docx'));
    const latestTool = (name: string) => [...registerTool.mock.calls].reverse().find(([tool]) => tool.name === name)?.[0];
    const parse = async (name: string, args: Record<string, unknown>) => {
      const response = await latestTool(name).execute(args);
      if (response.isError) throw new Error(response.content[0].text);
      return JSON.parse(response.content[0].text);
    };

    await parse('inspect_file', { fileId: 'local-docx' });
    const result = await parse('patch_document', {
      fileId: 'local-docx',
      action: 'fill_template',
      values: { client: 'Northstar' },
      tableCells: [
        { table: 1, row: 1, column: 1, text: 'Region name' },
        { table: 1, row: 1, column: 2, text: 'Q2 Revenue' },
      ],
      validate: true,
    });

    expect(result.artifact).toMatchObject({ id: 'local-docx', version: 2 });
    expect(result.changes).toBe(3);
    expect(result.validation).toMatchObject({ passed: true, status: 'valid' });
    expect(result.next).toEqual(['render_preview']);
    await waitFor(() => expect(screen.getByLabelText('Selected').parentElement?.textContent).toContain('v2'));
    const converted = await parse('convert_file', { fileId: 'local-docx', format: 'text', validate: true });
    expect(converted.artifact).toMatchObject({ kind: 'text', version: 1 });
    expect(converted.validation).toMatchObject({ passed: true, status: 'valid' });
    expect(converted.next).toEqual(['render_preview']);
    await waitFor(async () => {
      const history = await parse('workspace_file', { action: 'history', fileId: 'local-docx' });
      expect(history.map((item: { operation: string }) => item.operation)).toEqual(['validate', 'document_patch', 'inspect']);
    });

    const renamed = await parse('workspace_file', { action: 'rename', fileId: 'local-docx', name: 'revised-report.docx' });
    expect(renamed).toMatchObject({ id: 'local-docx', name: 'revised-report.docx' });
    const workbook = await parse('patch_document', {
      action: 'create_workbook',
      workbook: {
        name: 'regional-performance.xlsx',
        sheets: [{ name: 'Summary', title: 'Summary', headers: ['Region', 'Status'], rows: [['North', 'Below']], headerRow: 2, freezeRows: 2 }],
      },
      validate: true,
    });
    expect(workbook.artifact).toMatchObject({ name: 'regional-performance.xlsx', kind: 'table', version: 1 });
    expect(workbook.validation).toMatchObject({ passed: true, status: 'valid' });
  });
});
