import type { McpServer } from '@modelcontextprotocol/server';
import * as z from 'zod/v4';
import { isFormula, type Cell, type CellEdit, type WorkbookPort } from '../workbook/port.js';
import { cellSchema, columnIndex, fail, ok, tableArg } from './shared.js';

/** What a token stands for: the exact edits, and each target cell as it was when the diff was made. */
interface Proposal {
  table: string;
  edits: CellEdit[];
  before: { value: Cell; formula: Cell }[];
}
export type ProposalStore = Map<string, Proposal>;

// Office.js reads a written string that starts with "=", "+" or "-" as a formula, so those are refused.
const constant = z.union([
  z.string().refine((s) => !/^[=+-]/.test(s), 'Excel would read a string starting with "=", "+" or "-" as a formula; send numbers as numbers'),
  z.number(),
  z.boolean(),
]);
const change = z.object({ row: z.number(), column: z.string(), before: cellSchema, after: cellSchema, formula: z.string().nullable() });

/** Current value and formula of each edited cell, read in one span of rows. */
async function snapshot(port: WorkbookPort, table: string, edits: CellEdit[]) {
  const first = Math.min(...edits.map((e) => e.row));
  const last = Math.max(...edits.map((e) => e.row));
  const { values, formulas } = await port.readRows(table, first, last - first + 1);
  return edits.map(({ row, col }) => ({ value: values[row - first][col], formula: formulas[row - first][col] }));
}

export function registerWriteTools(server: McpServer, port: WorkbookPort, proposals: ProposalStore) {
  server.registerTool(
    'propose_write',
    {
      description:
        'Dry run of a cell write: returns the before/after diff and a token, and changes nothing. ' +
        'Show the diff to the user, then call apply_write with the token. Formula cells are refused unless overwriteFormulas is true.',
      inputSchema: z.object({
        table: tableArg,
        edits: z.array(z.object({ row: z.number().int().min(0).describe('0 = first data row'), column: z.string(), value: constant })).min(1).max(500),
        overwriteFormulas: z.boolean().default(false),
      }),
      outputSchema: z.object({ token: z.string(), table: z.string(), changes: z.array(change), overwritesFormulas: z.boolean() }),
      annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    },
    async ({ table, edits, overwriteFormulas }) => {
      const { headers, rowCount } = await port.describe(table);
      const cells: CellEdit[] = edits.map((e) => {
        if (e.row >= rowCount) throw new Error(`Row ${e.row} is past the last data row (${rowCount - 1})`);
        return { row: e.row, col: columnIndex(headers, e.column), value: e.value };
      });
      if (new Set(cells.map((c) => `${c.row}:${c.col}`)).size < cells.length) return fail('Two edits target the same cell');

      const before = await snapshot(port, table, cells);
      const changes = cells.map((c, i) => ({
        row: c.row,
        column: headers[c.col],
        before: before[i].value,
        after: c.value,
        formula: isFormula(before[i].formula) ? before[i].formula : null,
      }));
      const formulaCells = changes.filter((c) => c.formula !== null);
      if (formulaCells.length > 0 && !overwriteFormulas) {
        const list = formulaCells.map((c) => `row ${c.row} ${c.column} (${c.formula})`).join(', ');
        return fail(`Refusing to overwrite formula cells: ${list}. Nothing was proposed. Pass overwriteFormulas: true to include them.`);
      }
      const token = crypto.randomUUID();
      proposals.set(token, { table, edits: cells, before });
      return ok({ token, table, changes, overwritesFormulas: formulaCells.length > 0 });
    },
  );

  server.registerTool(
    'apply_write',
    {
      description: 'Writes a proposal made by propose_write. The token works once and is rejected if any target cell changed after the proposal.',
      inputSchema: z.object({ token: z.string() }),
      outputSchema: z.object({ table: z.string(), applied: z.number() }),
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    },
    async ({ token }) => {
      const proposal = proposals.get(token);
      if (!proposal) return fail('Unknown or already used token. Nothing was written. Call propose_write again.');
      proposals.delete(token);
      const { table, edits, before } = proposal;
      // Formulas are compared as well as values, so a cell that became a formula after the
      // proposal counts as changed: only formulas shown (and allowed) in the diff get overwritten.
      const now = await snapshot(port, table, edits);
      const changed = edits.filter((_, i) => now[i].value !== before[i].value || now[i].formula !== before[i].formula);
      if (changed.length > 0) {
        return fail(`Stale token: ${changed.length} target cell(s) changed after propose_write (first: row ${changed[0].row}). Nothing was written.`);
      }
      await port.writeCells(table, edits);
      return ok({ table, applied: edits.length });
    },
  );
}
