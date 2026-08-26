import { describe, expect, it } from 'vitest';
import { buildDataQuery, patchSpreadsheet } from '../lib/dataframe-engine';

describe('declarative DataFrame query builder', () => {
  it('builds a pandas-style filter, projection, sort, and slice without raw SQL input', () => {
    expect(buildDataQuery('sales', {
      select: ['region', 'revenue'],
      filters: [
        { column: 'revenue', operator: 'gte', value: 1000 },
        { column: 'region', operator: 'contains', value: "North'" },
      ],
      sort: [{ column: 'revenue', direction: 'desc' }],
      offset: 2,
      limit: 5,
    })).toBe(`SELECT "region", "revenue" FROM "sales" WHERE "revenue" >= 1000 AND contains(CAST("region" AS VARCHAR), 'North''') ORDER BY "revenue" DESC LIMIT 5 OFFSET 2`);
  });

  it('builds grouped aggregations with explicit aliases', () => {
    expect(buildDataQuery('sales', {
      groupBy: ['region'],
      aggregations: [
        { operation: 'sum', column: 'revenue', as: 'total_revenue' },
        { operation: 'mean', column: 'growth', as: 'avg_growth' },
        { operation: 'count', as: 'rows' },
      ],
      sort: [{ column: 'total_revenue', direction: 'desc' }],
    })).toBe('SELECT "region", sum("revenue") AS "total_revenue", avg("growth") AS "avg_growth", count(*) AS "rows" FROM "sales" GROUP BY "region" ORDER BY "total_revenue" DESC');
  });

  it('quotes qualified join columns without treating dots as literal column names', () => {
    expect(buildDataQuery('combined', {
      select: ['base.customer_id', 'customers.name'],
      filters: [{ column: 'customers.status', operator: 'eq', value: 'active' }],
    })).toBe('SELECT "base"."customer_id", "customers"."name" FROM "combined" WHERE "customers"."status" = \'active\'');
  });

  it('writes scalar values and formulas to a selected XLSX sheet', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Summary');
    workbook.addWorksheet('Data');
    const source = new Blob([new Uint8Array(await workbook.xlsx.writeBuffer()).slice().buffer]);
    const result = await patchSpreadsheet(source, 'report.xlsx', {
      sheet: 'Data',
      cells: [{ address: 'A1', value: 'Revenue' }, { address: 'B1', formula: '=SUM(B2:B4)' }],
    });
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.blob.arrayBuffer());
    expect(output.getWorksheet('Data')?.getCell('A1').value).toBe('Revenue');
    expect(output.getWorksheet('Data')?.getCell('B1').value).toEqual({ formula: 'SUM(B2:B4)' });
  });
});
