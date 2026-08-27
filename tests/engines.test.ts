import { describe, expect, it } from 'vitest';
import { convertTable, extractContent } from '../lib/engines';
import type { WorkspaceFile } from '../lib/types';

const csvFile: WorkspaceFile = {
  id: 'csv',
  name: 'sales.csv',
  mime: 'text/csv',
  size: 0,
  kind: 'table',
  version: 1,
  createdAt: 0,
  updatedAt: 0,
};

describe('local content engines', () => {
  it('extracts bounded CSV rows without changing the source', async () => {
    const source = new Blob(['region,revenue\nNorth,"1,200"\nSouth,900\nWest,700'], { type: 'text/csv' });
    const result = await extractContent(csvFile, source, 2);

    expect(result.columns).toEqual(['region', 'revenue']);
    expect(result.rows).toEqual([
      { region: 'North', revenue: '1,200' },
      { region: 'South', revenue: '900' },
    ]);
  });

  it('converts table rows to a real JSON artifact', async () => {
    const source = new Blob(['region,revenue\nNorth,1200\nSouth,900'], { type: 'text/csv' });
    const output = await convertTable(source, csvFile.name, 'json');

    expect(output.type).toBe('application/json');
    expect(JSON.parse(await output.text())).toEqual([
      { region: 'North', revenue: '1200' },
      { region: 'South', revenue: '900' },
    ]);
  });
});
