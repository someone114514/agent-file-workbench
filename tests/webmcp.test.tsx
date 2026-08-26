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
  it('registers shared tools plus the selected file capability set', async () => {
    render(<Workbench />);
    await waitFor(() => expect(registerTool).toHaveBeenCalled());

    const initialNames = registerTool.mock.calls.map(([tool]) => tool.name);
    expect(initialNames).toEqual(expect.arrayContaining([
      'workspace_list_files', 'workspace_select_file', 'file_inspect', 'document_format',
    ]));

    await userEvent.click(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i }));
    await waitFor(() => {
      const names = registerTool.mock.calls.map(([tool]) => tool.name);
      expect(names).toContain('data_query');
      expect(names).toContain('data_convert');
    });
  });
});
