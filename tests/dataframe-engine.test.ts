import { describe, expect, it } from 'vitest';
import { buildDataQuery } from '../lib/dataframe-engine';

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
});
