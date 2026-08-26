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

    await userEvent.click(screen.getByRole('button', { name: /quarterly-sales\.xlsx/i }));
    await waitFor(() => {
      const names = [...new Set(registerTool.mock.calls.map(([tool]) => tool.name))];
      expect(names).toEqual(expected);
    });
  });
});
