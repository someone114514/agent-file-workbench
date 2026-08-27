import type { WorkspaceFile } from './types';

export type DataFilter = {
  column: string;
  operator: 'eq' | 'neq' | 'gt' | 'gte' | 'lt' | 'lte' | 'contains' | 'starts_with' | 'ends_with' | 'in' | 'is_null' | 'not_null';
  value?: unknown;
};

export type DataAggregation = {
  operation: 'count' | 'sum' | 'mean' | 'min' | 'max' | 'median' | 'nunique';
  column?: string;
  as?: string;
};

export type DataQuery = {
  sheet?: string;
  joins?: Array<{
    fileId: string;
    alias?: string;
    sheet?: string;
    type?: 'inner' | 'left' | 'right' | 'full';
    leftColumn: string;
    rightColumn: string;
  }>;
  unions?: Array<{ fileId: string; sheet?: string }>;
  select?: string[];
  filters?: DataFilter[];
  groupBy?: string[];
  aggregations?: DataAggregation[];
  sort?: Array<{ column: string; direction?: 'asc' | 'desc' }>;
  offset?: number;
  limit?: number;
};

export type DataFrameSource = {
  file: WorkspaceFile;
  blob: Blob;
};

export type SpreadsheetCell = {
  address: string;
  value?: string | number | boolean | null;
  formula?: string;
  result?: string | number | boolean | null;
  style?: {
    bold?: boolean;
    italic?: boolean;
    fontColor?: string;
    fillColor?: string;
    numberFormat?: string;
    horizontal?: 'left' | 'center' | 'right';
    vertical?: 'top' | 'middle' | 'bottom';
    wrapText?: boolean;
  };
};

export type SpreadsheetSheetSpec = {
  name: string;
  title?: string;
  headers?: string[];
  rows?: Array<Array<string | number | boolean | null>>;
  cells?: SpreadsheetCell[];
  titleRow?: number;
  headerRow?: number;
  freezeRows?: number;
  freezeColumns?: number;
  columnWidths?: Record<string, number>;
  currencyColumns?: string[];
  percentageColumns?: string[];
  statusColumn?: string;
  statusStyles?: Record<string, { fillColor?: string; fontColor?: string; bold?: boolean }>;
};

export type SpreadsheetWorkbookSpec = {
  name: string;
  sheets: SpreadsheetSheetSpec[];
};

export type DataFrameResult = {
  engine: 'DuckDB-Wasm';
  summary: string;
  columns: string[];
  rows: Array<Record<string, unknown>>;
  rowCount: number;
  profile?: {
    columns: Array<{
      name: string;
      type: string;
      missing: number;
      unique: number;
      min?: unknown;
      max?: unknown;
      mean?: number;
    }>;
  };
};

type DuckDatabase = import('@duckdb/duckdb-wasm').AsyncDuckDB;
type DuckConnection = import('@duckdb/duckdb-wasm').AsyncDuckDBConnection;

let databasePromise: Promise<DuckDatabase> | undefined;

export async function analyzeDataFrame(
  file: WorkspaceFile,
  blob: Blob,
  mode: 'sample' | 'profile' | 'query',
  query: DataQuery = {},
  sources: DataFrameSource[] = [],
): Promise<DataFrameResult> {
  const database = await getDatabase();
  const connection = await database.connect();
  const token = crypto.randomUUID().replaceAll('-', '');
  const view = `data_${token}`;
  const registeredFiles: string[] = [];
  try {
    await registerTable(database, connection, file, blob, view, registeredFiles, query.sheet);
    const relation = await buildRelation(database, connection, view, query, sources, registeredFiles, token);
    const total = await scalarNumber(connection, `SELECT count(*) AS value FROM ${relation}`);

    if (mode === 'profile') {
      const profile = await profileTable(connection, relation);
      const sampleQuery = buildDataQueryFromSource(relation, { ...query, limit: query.limit ?? 20 });
      const sample = await queryRows(connection, sampleQuery);
      return {
        engine: 'DuckDB-Wasm',
        summary: `Profiled ${total.toLocaleString()} rows across ${profile.columns.length} columns locally.`,
        columns: sample.columns,
        rows: sample.rows,
        rowCount: total,
        profile,
      };
    }

    const sql = buildDataQueryFromSource(relation, mode === 'sample' ? { ...query, limit: query.limit ?? 20 } : query);
    const result = await queryRows(connection, sql);
    return {
      engine: 'DuckDB-Wasm',
      summary: `${mode === 'query' ? 'Computed' : 'Sampled'} ${result.rows.length.toLocaleString()} rows from ${total.toLocaleString()} source rows locally.`,
      columns: result.columns,
      rows: result.rows,
      rowCount: total,
    };
  } finally {
    await connection.query(`DROP VIEW IF EXISTS ${quoteIdentifier(view)}`);
    await connection.close();
    await Promise.all(registeredFiles.map((name) => database.dropFile(name)));
  }
}

export async function convertDataFrame(
  file: WorkspaceFile,
  blob: Blob,
  format: 'csv' | 'json' | 'jsonl' | 'xlsx' | 'parquet',
  query: DataQuery = {},
  sources: DataFrameSource[] = [],
) {
  const database = await getDatabase();
  const connection = await database.connect();
  const token = crypto.randomUUID().replaceAll('-', '');
  const view = `data_${token}`;
  const registeredFiles: string[] = [];
  let outputFile: string | undefined;
  try {
    await registerTable(database, connection, file, blob, view, registeredFiles, query.sheet);
    const relation = await buildRelation(database, connection, view, query, sources, registeredFiles, token);
    const sql = buildDataQueryFromSource(relation, query);
    if (format === 'parquet') {
      outputFile = `output_${token}.parquet`;
      await connection.query(`COPY (${sql}) TO ${quoteLiteral(outputFile)} (FORMAT PARQUET, COMPRESSION ZSTD)`);
      const bytes = await database.copyFileToBuffer(outputFile);
      return new Blob([copyArrayBuffer(bytes)], { type: 'application/vnd.apache.parquet' });
    }

    const result = await queryRows(connection, sql);
    if (format === 'json') {
      return new Blob([JSON.stringify(result.rows, null, 2)], { type: 'application/json' });
    }
    if (format === 'jsonl') {
      return new Blob([result.rows.map((row) => JSON.stringify(row)).join('\n')], { type: 'application/x-ndjson' });
    }
    if (format === 'xlsx') {
      const workbook = await import('exceljs').then(({ default: ExcelJS }) => new ExcelJS.Workbook());
      const sheet = workbook.addWorksheet('Data');
      sheet.addRow(result.columns);
      result.rows.forEach((row) => sheet.addRow(result.columns.map((column) => row[column] ?? null)));
      sheet.getRow(1).font = { bold: true };
      sheet.views = [{ state: 'frozen', ySplit: 1 }];
      const bytes = await workbook.xlsx.writeBuffer();
      return new Blob([copyArrayBuffer(new Uint8Array(bytes))], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
    }
    return new Blob([
      [result.columns.map(csvCell).join(','), ...result.rows.map((row) => result.columns.map((column) => csvCell(row[column])).join(','))].join('\n'),
    ], { type: 'text/csv' });
  } finally {
    await connection.query(`DROP VIEW IF EXISTS ${quoteIdentifier(view)}`);
    await connection.close();
    if (outputFile) registeredFiles.push(outputFile);
    await Promise.all(registeredFiles.map((name) => database.dropFile(name)));
  }
}

export async function patchSpreadsheet(
  blob: Blob,
  name: string,
  patch: {
    sheet?: string;
    cells?: SpreadsheetCell[];
    sheetAction?: 'create' | 'rename' | 'delete' | 'configure';
    newSheetName?: string;
    sheetIndex?: number;
    title?: string;
    freezeRows?: number;
    freezeColumns?: number;
    columnWidths?: Record<string, number>;
  },
) {
  if (!/\.xlsx$/i.test(name)) throw new Error('Cell updates currently require an XLSX workbook.');
  const workbook = await import('exceljs').then(({ default: ExcelJS }) => new ExcelJS.Workbook());
  await workbook.xlsx.load(await blob.arrayBuffer());
  const sheet = patch.sheet ? workbook.getWorksheet(patch.sheet) : workbook.worksheets[0];
  if (!sheet) {
    const available = workbook.worksheets.map((item) => item.name).join(', ');
    throw new Error(patch.sheet ? `Worksheet ${patch.sheet} was not found. Available sheets: ${available}.` : 'The workbook has no worksheets.');
  }
  let changes = 0;
  if (patch.sheetAction === 'create') {
    if (!patch.newSheetName?.trim()) throw new Error('newSheetName is required when creating a worksheet.');
    if (workbook.getWorksheet(patch.newSheetName)) throw new Error(`Worksheet ${patch.newSheetName} already exists.`);
    workbook.addWorksheet(patch.newSheetName);
    changes += 1;
  } else if (patch.sheetAction === 'rename') {
    if (!patch.newSheetName?.trim()) throw new Error('newSheetName is required when renaming a worksheet.');
    if (workbook.getWorksheet(patch.newSheetName)) throw new Error(`Worksheet ${patch.newSheetName} already exists.`);
    sheet.name = patch.newSheetName;
    changes += 1;
  } else if (patch.sheetAction === 'delete') {
    if (workbook.worksheets.length <= 1) throw new Error('An XLSX workbook must keep at least one worksheet.');
    workbook.removeWorksheet(sheet.id);
    changes += 1;
  } else {
    if (!patch.cells?.length && patch.sheetAction !== 'configure') throw new Error('cells is required for set_cells.');
    for (const update of patch.cells ?? []) {
      applySpreadsheetCell(sheet.getCell(update.address), update);
      changes += 1;
    }
    if (patch.sheetAction === 'configure' || patch.freezeRows != null || patch.freezeColumns != null || patch.columnWidths) {
      configureSpreadsheetSheet(sheet, patch);
      changes += 1;
    }
  }
  const bytes = await workbook.xlsx.writeBuffer();
  return {
    blob: new Blob([new Uint8Array(bytes).slice().buffer as ArrayBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
    changes,
    warnings: [] as string[],
  };
}

export async function createSpreadsheetWorkbook(spec: SpreadsheetWorkbookSpec) {
  if (!spec.name.trim()) throw new Error('Workbook name is required.');
  if (!spec.sheets.length) throw new Error('At least one worksheet is required.');
  const ExcelJS = (await import('exceljs')).default;
  const workbook = new ExcelJS.Workbook();
  for (const sheetSpec of spec.sheets) {
    if (!sheetSpec.name.trim()) throw new Error('Worksheet names cannot be empty.');
    if (workbook.getWorksheet(sheetSpec.name)) throw new Error(`Worksheet ${sheetSpec.name} already exists.`);
    const sheet = workbook.addWorksheet(sheetSpec.name);
    const titleRow = sheetSpec.titleRow ?? (sheetSpec.title ? 1 : undefined);
    const headerRow = sheetSpec.headerRow ?? (sheetSpec.headers || sheetSpec.rows ? (titleRow ? titleRow + 1 : 1) : undefined);
    if (sheetSpec.title && titleRow) {
      const cell = sheet.getCell(titleRow, 1);
      cell.value = sheetSpec.title;
      cell.font = { bold: true, size: 16, color: { argb: 'FF17365D' } };
    }
    if (sheetSpec.headers && headerRow) {
      sheet.getRow(headerRow).values = sheetSpec.headers;
      styleSpreadsheetHeader(sheet.getRow(headerRow));
    }
    if (sheetSpec.rows && headerRow) {
      const firstDataRow = sheetSpec.headers ? headerRow + 1 : headerRow;
      sheetSpec.rows.forEach((row, index) => { sheet.getRow(firstDataRow + index).values = row; });
    }
    for (const cellSpec of sheetSpec.cells ?? []) applySpreadsheetCell(sheet.getCell(cellSpec.address), cellSpec);
    const firstDataRow = headerRow ? (sheetSpec.headers ? headerRow + 1 : headerRow) : undefined;
    const lastDataRow = firstDataRow == null ? undefined : firstDataRow + (sheetSpec.rows?.length ?? 0) - 1;
    applyColumnFormats(sheet, sheetSpec, headerRow, lastDataRow);
    if (sheetSpec.statusColumn && sheetSpec.statusStyles) applyStatusStyles(sheet, sheetSpec.statusColumn, sheetSpec.statusStyles, headerRow, lastDataRow);
    configureSpreadsheetSheet(sheet, sheetSpec);
  }
  const bytes = await workbook.xlsx.writeBuffer();
  return {
    blob: new Blob([new Uint8Array(bytes).slice().buffer as ArrayBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    changes: spec.sheets.length,
    warnings: [] as string[],
    name: spec.name,
  };
}

function applySpreadsheetCell(cell: import('exceljs').Cell, update: SpreadsheetCell) {
  if (update.formula != null) cell.value = { formula: update.formula.replace(/^=/, ''), ...(update.result == null ? {} : { result: update.result }) };
  else cell.value = update.value ?? null;
  if (!update.style) return;
  const style = update.style;
  if (style.bold != null || style.italic != null || style.fontColor) cell.font = { ...cell.font, ...(style.bold == null ? {} : { bold: style.bold }), ...(style.italic == null ? {} : { italic: style.italic }), ...(style.fontColor ? { color: { argb: normalizeColor(style.fontColor) } } : {}) };
  if (style.fillColor) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: normalizeColor(style.fillColor) } };
  if (style.numberFormat) cell.numFmt = style.numberFormat;
  if (style.horizontal || style.vertical || style.wrapText != null) cell.alignment = { ...cell.alignment, ...(style.horizontal ? { horizontal: style.horizontal } : {}), ...(style.vertical ? { vertical: style.vertical } : {}), ...(style.wrapText == null ? {} : { wrapText: style.wrapText }) };
}

function styleSpreadsheetHeader(row: import('exceljs').Row) {
  row.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17365D' } };
  row.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
}

function configureSpreadsheetSheet(sheet: import('exceljs').Worksheet, spec: { freezeRows?: number; freezeColumns?: number; columnWidths?: Record<string, number> }) {
  const freezeRows = spec.freezeRows ?? 0;
  const freezeColumns = spec.freezeColumns ?? 0;
  if (freezeRows || freezeColumns) sheet.views = [{ state: 'frozen', ySplit: freezeRows, xSplit: freezeColumns }];
  for (const [column, width] of Object.entries(spec.columnWidths ?? {})) {
    const index = /^[A-Z]+$/i.test(column) ? columnLettersToNumber(column) : Number(column);
    if (Number.isInteger(index) && index > 0 && Number.isFinite(width) && width > 0) sheet.getColumn(index).width = width;
  }
}

function applyColumnFormats(sheet: import('exceljs').Worksheet, spec: SpreadsheetSheetSpec, headerRow?: number, lastRow?: number) {
  if (!headerRow || !lastRow) return;
  const headers = sheet.getRow(headerRow).values as unknown[];
  for (const column of spec.currencyColumns ?? []) {
    const index = headers.findIndex((value) => value === column);
    if (index > 0) for (let row = headerRow + 1; row <= lastRow; row += 1) sheet.getCell(row, index).numFmt = '$#,##0.00;[Red]-$#,##0.00';
  }
  for (const column of spec.percentageColumns ?? []) {
    const index = headers.findIndex((value) => value === column);
    if (index > 0) for (let row = headerRow + 1; row <= lastRow; row += 1) sheet.getCell(row, index).numFmt = '0.0%';
  }
}

function applyStatusStyles(sheet: import('exceljs').Worksheet, column: string, styles: NonNullable<SpreadsheetSheetSpec['statusStyles']>, headerRow?: number, lastRow?: number) {
  if (!headerRow || !lastRow) return;
  const headers = sheet.getRow(headerRow).values as unknown[];
  const index = headers.findIndex((value) => value === column);
  if (index <= 0) return;
  for (let row = headerRow + 1; row <= lastRow; row += 1) {
    const value = String(sheet.getCell(row, index).value ?? '');
    const style = styles[value];
    if (style) applySpreadsheetCell(sheet.getCell(row, index), { address: sheet.getCell(row, index).address, value: sheet.getCell(row, index).value as string, style });
  }
}

function columnLettersToNumber(value: string) {
  return value.toUpperCase().split('').reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0);
}

function normalizeColor(value: string) {
  const hex = value.replace(/^#/, '').toUpperCase();
  return (hex.length === 6 ? `FF${hex}` : hex).slice(0, 8);
}

export function buildDataQuery(view: string, query: DataQuery) {
  return buildDataQueryFromSource(quoteIdentifier(view), query);
}

function buildDataQueryFromSource(source: string, query: DataQuery) {
  const groupBy = query.groupBy?.map(quoteColumnReference) ?? [];
  const aggregations = query.aggregations?.map((aggregation) => {
    const source = aggregation.operation === 'count' && !aggregation.column
      ? '*'
      : quoteColumnReference(requiredColumn(aggregation.column, aggregation.operation));
    const expression = {
      count: `count(${source})`,
      sum: `sum(${source})`,
      mean: `avg(${source})`,
      min: `min(${source})`,
      max: `max(${source})`,
      median: `median(${source})`,
      nunique: `count(DISTINCT ${source})`,
    }[aggregation.operation];
    const alias = aggregation.as ?? `${aggregation.operation}_${aggregation.column ?? 'rows'}`;
    return `${expression} AS ${quoteIdentifier(alias)}`;
  }) ?? [];
  const projection = aggregations.length
    ? [...groupBy, ...aggregations].join(', ')
    : query.select?.length
      ? query.select.map(quoteColumnReference).join(', ')
      : '*';
  const filters = query.filters?.map(filterSql) ?? [];
  const order = query.sort?.map((item) => `${quoteColumnReference(item.column)} ${(item.direction ?? 'asc').toUpperCase()}`) ?? [];
  const parts = [`SELECT ${projection} FROM ${source}`];
  if (filters.length) parts.push(`WHERE ${filters.join(' AND ')}`);
  if (aggregations.length && groupBy.length) parts.push(`GROUP BY ${groupBy.join(', ')}`);
  if (order.length) parts.push(`ORDER BY ${order.join(', ')}`);
  if (query.limit != null) parts.push(`LIMIT ${nonNegativeInteger(query.limit, 'limit')}`);
  if (query.offset != null) parts.push(`OFFSET ${nonNegativeInteger(query.offset, 'offset')}`);
  return parts.join(' ');
}

async function getDatabase() {
  databasePromise ??= createDatabase();
  return databasePromise;
}

async function createDatabase() {
  const duckdb = await import('@duckdb/duckdb-wasm');
  const bundle = await duckdb.selectBundle(duckdb.getJsDelivrBundles());
  if (!bundle.mainWorker) throw new Error('DuckDB could not select a browser worker bundle.');
  const workerUrl = URL.createObjectURL(new Blob([`importScripts(${JSON.stringify(bundle.mainWorker)});`], { type: 'text/javascript' }));
  const worker = new Worker(workerUrl);
  const database = new duckdb.AsyncDuckDB(new duckdb.ConsoleLogger(), worker);
  try {
    await database.instantiate(bundle.mainModule, bundle.pthreadWorker);
  } finally {
    URL.revokeObjectURL(workerUrl);
  }
  return database;
}

async function registerTable(
  database: DuckDatabase,
  connection: DuckConnection,
  file: WorkspaceFile,
  blob: Blob,
  view: string,
  registeredFiles: string[],
  sheetName?: string,
) {
  const extension = file.name.split('.').pop()?.toLowerCase();
  let inputFile = `input_${view}.${extension ?? 'data'}`;
  let source: string;
  if (extension === 'xlsx') {
    const workbook = await import('exceljs').then(({ default: ExcelJS }) => new ExcelJS.Workbook());
    await workbook.xlsx.load(await blob.arrayBuffer());
    const sheet = sheetName ? workbook.getWorksheet(sheetName) : workbook.worksheets[0];
    if (!sheet) {
      const available = workbook.worksheets.map((item) => item.name).join(', ');
      throw new Error(sheetName ? `Worksheet ${sheetName} was not found. Available sheets: ${available}.` : 'The workbook has no worksheets.');
    }
    const values = sheet.getRows(1, sheet.actualRowCount)?.map((row) => normalizeExcelValues(row.values)) ?? [];
    const columns = values[0]?.map((value, index) => String(value ?? `column_${index + 1}`)) ?? [];
    const rows = values.slice(1).map((row) => Object.fromEntries(columns.map((column, index) => [column, row[index] ?? null])));
    inputFile = `input_${view}.json`;
    await database.registerFileText(inputFile, JSON.stringify(rows));
    source = `read_json_auto(${quoteLiteral(inputFile)}, format='array')`;
  } else {
    await database.registerFileBuffer(inputFile, new Uint8Array(await blob.arrayBuffer()));
    if (extension === 'parquet') source = `read_parquet(${quoteLiteral(inputFile)})`;
    else if (extension === 'json' || extension === 'jsonl') source = `read_json_auto(${quoteLiteral(inputFile)})`;
    else source = `read_csv_auto(${quoteLiteral(inputFile)}, header=true, sample_size=-1)`;
  }
  registeredFiles.push(inputFile);
  await connection.query(`CREATE VIEW ${quoteIdentifier(view)} AS SELECT * FROM ${source}`);
}

async function buildRelation(
  database: DuckDatabase,
  connection: DuckConnection,
  baseView: string,
  query: DataQuery,
  sources: DataFrameSource[],
  registeredFiles: string[],
  token: string,
) {
  const sourceById = new Map(sources.map((source) => [source.file.id, source]));
  const unions: string[] = [quoteIdentifier(baseView)];
  for (const [index, union] of (query.unions ?? []).entries()) {
    const source = requiredSource(sourceById, union.fileId);
    const view = `union_${token}_${index}`;
    await registerTable(database, connection, source.file, source.blob, view, registeredFiles, union.sheet);
    unions.push(quoteIdentifier(view));
  }
  const unionRelation = unions.length === 1
    ? unions[0]
    : `(${unions.map((item) => `SELECT * FROM ${item}`).join(' UNION ALL BY NAME ')})`;
  let relation = `${unionRelation} AS ${quoteIdentifier('base')}`;
  const aliases = new Set(['base']);
  for (const [index, join] of (query.joins ?? []).entries()) {
    const source = requiredSource(sourceById, join.fileId);
    const view = `join_${token}_${index}`;
    await registerTable(database, connection, source.file, source.blob, view, registeredFiles, join.sheet);
    const alias = join.alias?.trim() || `joined_${index + 1}`;
    if (aliases.has(alias)) throw new Error(`Data source alias ${alias} is duplicated.`);
    aliases.add(alias);
    const joinType = { inner: 'INNER', left: 'LEFT', right: 'RIGHT', full: 'FULL OUTER' }[join.type ?? 'left'];
    relation += ` ${joinType} JOIN ${quoteIdentifier(view)} AS ${quoteIdentifier(alias)} ON ${quoteColumnReference(`base.${join.leftColumn}`)} = ${quoteColumnReference(`${alias}.${join.rightColumn}`)}`;
  }
  return relation;
}

function requiredSource(sources: Map<string, DataFrameSource>, fileId: string) {
  const source = sources.get(fileId);
  if (!source) throw new Error(`Dataset ${fileId} is not available in the local workspace.`);
  return source;
}

async function profileTable(connection: DuckConnection, relation: string) {
  const description = await queryRows(connection, `DESCRIBE SELECT * FROM ${relation}`);
  const columns = await Promise.all(description.rows.map(async (item) => {
    const name = String(item.column_name);
    const type = String(item.column_type);
    const identifier = quoteIdentifier(name);
    const numeric = /^(?:TINY|SMALL|BIG|HUGE|U)?INT|DECIMAL|DOUBLE|FLOAT|REAL/.test(type);
    const stats = await queryRows(connection, `SELECT count(*) - count(${identifier}) AS missing, count(DISTINCT ${identifier}) AS unique_count${numeric ? `, min(${identifier}) AS min_value, max(${identifier}) AS max_value, avg(${identifier}) AS mean_value` : ''} FROM ${relation}`);
    const row = stats.rows[0] ?? {};
    return {
      name,
      type,
      missing: Number(row.missing ?? 0),
      unique: Number(row.unique_count ?? 0),
      ...(numeric ? { min: row.min_value, max: row.max_value, mean: Number(row.mean_value) } : {}),
    };
  }));
  return { columns };
}

async function scalarNumber(connection: DuckConnection, sql: string) {
  const result = await queryRows(connection, sql);
  return Number(result.rows[0]?.value ?? 0);
}

async function queryRows(connection: DuckConnection, sql: string) {
  const table = await connection.query(sql);
  const columns = table.schema.fields.map((field) => field.name);
  const rows = table.toArray().map((source) => Object.fromEntries(columns.map((column) => [column, normalizeDuckValue(source[column])])));
  return { columns, rows };
}

function filterSql(filter: DataFilter) {
  const column = quoteColumnReference(filter.column);
  if (filter.operator === 'is_null') return `${column} IS NULL`;
  if (filter.operator === 'not_null') return `${column} IS NOT NULL`;
  if (filter.operator === 'in') {
    if (!Array.isArray(filter.value) || !filter.value.length) throw new Error('The in filter requires a non-empty value array.');
    return `${column} IN (${filter.value.map(quoteLiteral).join(', ')})`;
  }
  if (filter.operator === 'contains') return `contains(CAST(${column} AS VARCHAR), ${quoteLiteral(filter.value)})`;
  if (filter.operator === 'starts_with') return `starts_with(CAST(${column} AS VARCHAR), ${quoteLiteral(filter.value)})`;
  if (filter.operator === 'ends_with') return `ends_with(CAST(${column} AS VARCHAR), ${quoteLiteral(filter.value)})`;
  const operator = { eq: '=', neq: '<>', gt: '>', gte: '>=', lt: '<', lte: '<=' }[filter.operator];
  return `${column} ${operator} ${quoteLiteral(filter.value)}`;
}

function quoteIdentifier(value: string) {
  if (!value) throw new Error('Column names cannot be empty.');
  return `"${value.replaceAll('"', '""')}"`;
}

function quoteColumnReference(value: string) {
  const parts = value.split('.');
  if (parts.some((part) => !part)) throw new Error('Column references cannot contain empty segments.');
  return parts.map(quoteIdentifier).join('.');
}

function quoteLiteral(value: unknown): string {
  if (value == null) return 'NULL';
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new Error('Filter numbers must be finite.');
    return String(value);
  }
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return `'${String(value).replaceAll("'", "''")}'`;
}

function requiredColumn(column: string | undefined, operation: string) {
  if (!column) throw new Error(`${operation} requires a column.`);
  return column;
}

function nonNegativeInteger(value: number, label: string) {
  if (!Number.isInteger(value) || value < 0) throw new Error(`${label} must be a non-negative integer.`);
  return value;
}

function normalizeDuckValue(value: unknown): unknown {
  if (typeof value === 'bigint') return Number.isSafeInteger(Number(value)) ? Number(value) : String(value);
  if (value instanceof Date) return value.toISOString();
  if (Array.isArray(value)) return value.map(normalizeDuckValue);
  if (value && typeof value === 'object') {
    return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, normalizeDuckValue(item)]));
  }
  return value;
}

function normalizeExcelValues(values: unknown) {
  const array = Array.isArray(values) ? values.slice(1) : Object.values(values as Record<string, unknown>);
  return array.map((value) => value && typeof value === 'object' && 'result' in value ? (value as { result: unknown }).result : value);
}

function csvCell(value: unknown) {
  const text = value == null ? '' : typeof value === 'object' ? JSON.stringify(value) : String(value);
  return /[",\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

function copyArrayBuffer(bytes: Uint8Array) {
  return bytes.slice().buffer as ArrayBuffer;
}
