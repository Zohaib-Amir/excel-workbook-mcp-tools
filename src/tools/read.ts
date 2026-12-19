import type { McpServer } from '@modelcontextprotocol/server';
import * as z from 'zod/v4';
import { isFormula, type Cell, type WorkbookPort } from '../workbook/port.js';
import { cellSchema, columnIndex, fail, ok, tableArg } from './shared.js';

export const MAX_PAGE = 200;
const readOnly = { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false };

const columnSummary = z.object({
  name: z.string(),
  type: z.enum(['number', 'string', 'boolean', 'empty', 'mixed']),
  empty: z.number(),
  distinct: z.number(),
  min: z.union([z.number(), z.string()]).nullable(),
  max: z.union([z.number(), z.string()]).nullable(),
  formulaCells: z.number(),
  formula: z.string().nullable().describe('First formula found in the column, if any'),
  examples: z.array(cellSchema),
});

function summarise(name: string, cells: Cell[], formulas: Cell[]): z.infer<typeof columnSummary> {
  const filled = cells.filter((cell) => cell !== '' && cell !== null);
  const types = [...new Set(filled.map((cell) => typeof cell))];
  const type = types.length === 0 ? 'empty' : types.length > 1 ? 'mixed' : (types[0] as 'number' | 'string' | 'boolean');
  let min: number | string | null = null;
  let max: number | string | null = null;
  if (type === 'number' || type === 'string') {
    for (const cell of filled as (number | string)[]) {
      if (min === null || cell < min) min = cell;
      if (max === null || cell > max) max = cell;
    }
  }
  const distinct = new Set(filled);
  const formulaCells = formulas.filter(isFormula);
  return {
    name, type, min, max,
    empty: cells.length - filled.length,
    distinct: distinct.size,
    formulaCells: formulaCells.length,
    formula: formulaCells[0] ?? null,
    examples: [...distinct].slice(0, 3),
  };
}

/** "YYYY-MM" from ISO date text or an Excel date serial (days since 1899-12-30); null otherwise. */
function toMonth(cell: Cell): string | null {
  if (typeof cell === 'number') return new Date(Date.UTC(1899, 11, 30) + cell * 86_400_000).toISOString().slice(0, 7);
  return typeof cell === 'string' && /^\d{4}-\d{2}/.test(cell) ? cell.slice(0, 7) : null;
}

const reducers = {
  sum: (xs: number[]) => xs.reduce((a, b) => a + b, 0),
  avg: (xs: number[]) => xs.reduce((a, b) => a + b, 0) / xs.length,
  min: (xs: number[]) => Math.min(...xs),
  max: (xs: number[]) => Math.max(...xs),
  count: (xs: number[]) => xs.length,
};

export function registerReadTools(server: McpServer, port: WorkbookPort) {
  server.registerTool(
    'describe_table',
    {
      description: 'Row count, column types, min/max, distinct counts and formula columns of an Excel table. Start here instead of reading rows.',
      inputSchema: z.object({ table: tableArg }),
      outputSchema: z.object({ table: z.string(), rowCount: z.number(), columns: z.array(columnSummary) }),
      annotations: readOnly,
    },
    async ({ table }) => {
      const { headers, rowCount } = await port.describe(table);
      const { values, formulas } = await port.readRows(table, 0, rowCount);
      const columns = headers.map((name, c) => summarise(name, values.map((row) => row[c]), formulas.map((row) => row[c])));
      return ok({ table, rowCount, columns });
    },
  );

  server.registerTool(
    'read_rows',
    {
      description: `One page of rows (at most ${MAX_PAGE}). Pass nextCursor back for the next page; null means there are no more rows.`,
      inputSchema: z.object({
        table: tableArg,
        cursor: z.string().optional().describe('nextCursor from the previous page; omit for the first page'),
        limit: z.number().int().min(1).max(MAX_PAGE).default(50),
        columns: z.array(z.string()).optional().describe('Columns to return; all when omitted'),
      }),
      outputSchema: z.object({
        table: z.string(),
        columns: z.array(z.string()),
        startRow: z.number().describe('Data row index of rows[0]; 0 is the first row under the header'),
        rows: z.array(z.array(cellSchema)),
        totalRows: z.number(),
        nextCursor: z.string().nullable(),
      }),
      annotations: readOnly,
    },
    async ({ table, cursor, limit, columns }) => {
      const { headers, rowCount } = await port.describe(table);
      const start = cursor === undefined ? 0 : Number(cursor);
      if (cursor !== undefined && !(Number.isInteger(start) && start > 0 && start < rowCount)) return fail(`Invalid cursor "${cursor}"`);
      const picked = (columns ?? headers).map((name) => columnIndex(headers, name));
      const { values } = await port.readRows(table, start, limit);
      const end = start + values.length;
      return ok({
        table,
        columns: picked.map((c) => headers[c]),
        startRow: start,
        rows: values.map((row) => picked.map((c) => row[c])),
        totalRows: rowCount,
        nextCursor: end < rowCount ? String(end) : null,
      });
    },
  );

  server.registerTool(
    'aggregate',
    {
      description: 'Group rows by a column and reduce a numeric measure column. bucket "month" groups dates (ISO text or Excel serials) by calendar month.',
      inputSchema: z.object({
        table: tableArg,
        groupBy: z.string(),
        bucket: z.enum(['month']).optional(),
        measure: z.string().optional().describe('Numeric column to reduce; not needed for count'),
        op: z.enum(['sum', 'avg', 'min', 'max', 'count']).default('sum'),
      }),
      outputSchema: z.object({
        table: z.string(),
        groupBy: z.string(),
        measure: z.string().nullable(),
        op: z.string(),
        groups: z.array(z.object({ key: z.string(), rows: z.number(), value: z.number() })),
        skippedRows: z.number().describe('Rows with no usable group key or a non-numeric measure'),
      }),
      annotations: readOnly,
    },
    async ({ table, groupBy, bucket, measure, op }) => {
      if (op !== 'count' && !measure) return fail(`op "${op}" needs a measure column`);
      const { headers, rowCount } = await port.describe(table);
      const g = columnIndex(headers, groupBy);
      const m = measure ? columnIndex(headers, measure) : -1;
      const { values } = await port.readRows(table, 0, rowCount);
      const buckets = new Map<string, number[]>();
      let skippedRows = 0;
      for (const row of values) {
        const key = bucket === 'month' ? toMonth(row[g]) : String(row[g]);
        const x = op === 'count' ? 0 : row[m];
        if (key === null || typeof x !== 'number') skippedRows++;
        else if (buckets.has(key)) buckets.get(key)!.push(x);
        else buckets.set(key, [x]);
      }
      const groups = [...buckets]
        .sort(([a], [b]) => (a < b ? -1 : 1))
        .map(([key, xs]) => ({ key, rows: xs.length, value: Math.round(reducers[op](xs) * 100) / 100 }));
      return ok({ table, groupBy: bucket ? `${groupBy} (${bucket})` : groupBy, measure: measure ?? null, op, groups, skippedRows });
    },
  );
}
