import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../app/workbench';
import { resetWorkspace } from '../lib/workspace-store';

const registerTool = vi.fn();

beforeEach(async () => {
  await resetWorkspace();
  registerTool.mockClear();
  Object.defineProperty(document, 'modelContext', {
    configurable: true,
    value: { registerTool },
  });
});

describe('WebMCP tool surface', () => {
  it('registers one stable generic tool surface across file selections', async () => {
    render(<Workbench />);
    await waitFor(() => expect(registerTool).toHaveBeenCalled());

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
    const convertTool = registerTool.mock.calls.find(([tool]) => tool.name === 'convert_file')?.[0];
    expect(convertTool.inputSchema.properties.format.enum).toEqual(expect.arrayContaining([
      'pdf', 'docx', 'html', 'markdown', 'text',
    ]));
    expect(convertTool.inputSchema.properties.format.enum).toEqual(expect.arrayContaining(['jsonl', 'xlsx', 'parquet']));
    const extractTool = registerTool.mock.calls.find(([tool]) => tool.name === 'extract_content')?.[0];
    expect(extractTool.inputSchema.properties.mode.enum).toEqual(['semantic', 'sample', 'profile', 'query']);
    expect(extractTool.inputSchema.properties.data.properties.joins.type).toBe('array');
    const renderTool = registerTool.mock.calls.find(([tool]) => tool.name === 'render_preview')?.[0];
    const workspaceTool = registerTool.mock.calls.find(([tool]) => tool.name === 'workspace_file')?.[0];
    expect(renderTool.annotations.readOnlyHint).toBe(true);
    const historyBefore = JSON.parse((await workspaceTool.execute({ action: 'history' })).content[0].text);
    const capabilityIndex = JSON.parse((await workspaceTool.execute({ action: 'capabilities' })).content[0].text);
    expect(capabilityIndex.categories).toContain('document_format');
    await renderTool.execute({});
    const historyAfter = JSON.parse((await workspaceTool.execute({ action: 'history' })).content[0].text);
    expect(historyAfter).toHaveLength(historyBefore.length);

    await userEvent.click(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i }));
    await waitFor(() => {
      const names = [...new Set(registerTool.mock.calls.map(([tool]) => tool.name))];
      expect(names).toEqual(expected);
    });
  });
});
