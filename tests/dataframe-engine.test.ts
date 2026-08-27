import { describe, expect, it } from 'vitest';
import { buildDataQuery, createSpreadsheetWorkbook, patchSpreadsheet } from '../lib/dataframe-engine';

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
      cells: [{ address: 'A1', value: 'Revenue' }, { address: 'B1', formula: '=SUM(B2:B4)', result: 4200 }],
    });
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.blob.arrayBuffer());
    expect(output.getWorksheet('Data')?.getCell('A1').value).toBe('Revenue');
    expect(output.getWorksheet('Data')?.getCell('B1').value).toEqual({ formula: 'SUM(B2:B4)', result: 4200 });
  });

  it('creates a multi-sheet presentation-ready workbook', async () => {
    const result = await createSpreadsheetWorkbook({
      name: 'regional-performance.xlsx',
      sheets: [
        {
          name: 'Regional Summary',
          title: 'Q3 Regional Performance',
          headers: ['Region', 'Net Revenue', 'Attainment', 'Status'],
          rows: [['North', 2740, 0.9785, 'Below'], ['South', 2600, 1.04, 'Met']],
          headerRow: 2,
          freezeRows: 2,
          currencyColumns: ['Net Revenue'],
          percentageColumns: ['Attainment'],
          statusColumn: 'Status',
          statusStyles: { Met: { fillColor: '#D9EAD3' }, Below: { fillColor: '#F4CCCC' } },
          columnWidths: { A: 18, B: 16, C: 14, D: 12 },
        },
        {
          name: 'Below Target',
          title: 'Below Target Regions',
          headers: ['Region', 'Shortfall'],
          rows: [['North', 60]],
          headerRow: 2,
          freezeRows: 2,
          currencyColumns: ['Shortfall'],
        },
      ],
    });
    const ExcelJS = (await import('exceljs')).default;
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await result.blob.arrayBuffer());
    expect(workbook.worksheets.map((sheet) => sheet.name)).toEqual(['Regional Summary', 'Below Target']);
    expect(workbook.getWorksheet('Regional Summary')?.views[0]).toMatchObject({ state: 'frozen', ySplit: 2 });
    expect(workbook.getWorksheet('Regional Summary')?.getCell('B3').numFmt).toContain('$');
    expect(workbook.getWorksheet('Regional Summary')?.getCell('C3').numFmt).toContain('%');
    expect(workbook.getWorksheet('Regional Summary')?.getCell('D3').fill).toMatchObject({ fgColor: { argb: 'FFF4CCCC' } });
  });

  it('manages worksheet names, ranges, widths, and frozen panes', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Data');
    const source = new Blob([new Uint8Array(await workbook.xlsx.writeBuffer()).slice().buffer]);
    const created = await patchSpreadsheet(source, 'report.xlsx', { sheet: 'Data', sheetAction: 'create', newSheetName: 'Summary' });
    const renamed = await patchSpreadsheet(created.blob, 'report.xlsx', { sheet: 'Summary', sheetAction: 'rename', newSheetName: 'Regional Summary' });
    const configured = await patchSpreadsheet(renamed.blob, 'report.xlsx', { sheet: 'Regional Summary', sheetAction: 'configure', freezeRows: 2, freezeColumns: 1, columnWidths: { A: 20 }, cells: [{ address: 'A1', value: 'Region' }] });
    const withArchive = await patchSpreadsheet(configured.blob, 'report.xlsx', { sheet: 'Regional Summary', sheetAction: 'create', newSheetName: 'Archive' });
    const deleted = await patchSpreadsheet(withArchive.blob, 'report.xlsx', { sheet: 'Archive', sheetAction: 'delete' });
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await deleted.blob.arrayBuffer());
    expect(output.worksheets.map((sheet) => sheet.name)).toEqual(['Data', 'Regional Summary']);
    expect(output.getWorksheet('Regional Summary')?.getCell('A1').value).toBe('Region');
    expect(output.getWorksheet('Regional Summary')?.views[0]).toMatchObject({ state: 'frozen', ySplit: 2, xSplit: 1 });
    expect(output.getWorksheet('Regional Summary')?.getColumn(1).width).toBe(20);
  });
});
