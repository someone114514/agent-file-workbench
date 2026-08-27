import { beforeEach, describe, expect, it } from 'vitest';
import { getFileBlob, loadFiles, loadHistory, resetWorkspace, saveFile, saveHistory } from '../lib/workspace-store';
import type { OperationRecord, WorkspaceFile } from '../lib/types';

const file: WorkspaceFile = {
  id: 'file-1', name: 'notes.md', mime: 'text/markdown', size: 5, kind: 'text',
  version: 1, createdAt: 1, updatedAt: 1,
};

beforeEach(async () => resetWorkspace());

describe('local workspace persistence', () => {
  it('stores metadata and immutable version blobs together', async () => {
    await saveFile(file, new Blob(['hello'], { type: file.mime }));
    await saveFile({ ...file, version: 2, size: 11, updatedAt: 2 }, new Blob(['hello world'], { type: file.mime }));

    expect(await loadFiles()).toEqual([{ ...file, version: 2, size: 11, updatedAt: 2 }]);
    const firstVersion = await getFileBlob(file.id, 1);
    const secondVersion = await getFileBlob(file.id, 2);
    expect(firstVersion).toBeDefined();
    expect(secondVersion).toBeDefined();
    expect(firstVersion).not.toBe(secondVersion);
  });

  it('returns newest history first and filters by file', async () => {
    const first: OperationRecord = { id: 'h1', fileId: file.id, actor: 'local', operation: 'import', summary: 'Imported', fromVersion: 0, toVersion: 1, timestamp: 1 };
    const second: OperationRecord = { ...first, id: 'h2', actor: 'agent', operation: 'format', summary: 'Formatted', fromVersion: 1, toVersion: 2, timestamp: 2 };
    await saveHistory(first);
    await saveHistory(second);

    expect((await loadHistory(file.id)).map((item) => item.id)).toEqual(['h2', 'h1']);
    expect(await loadHistory('missing')).toEqual([]);
  });
});
