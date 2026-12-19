// The Office.js adapter against office-addin-mock. This is not real Excel: the mock only checks
// that properties are loaded and context.sync() is called before they are read.
import assert from 'node:assert/strict';
import { test, type TestContext } from 'node:test';
import { OfficeMockObject } from 'office-addin-mock';
import { connectInProcess } from '../src/server.js';
import { OfficeJsWorkbook, type ExcelRun } from '../src/workbook/officejs.js';
import type { Cell, CellEdit } from '../src/workbook/port.js';

const FORMULA = '=[@volume_mmbtu]*[@price_usd_mmbtu]';

/** A mocked Excel context with one table, "Cargoes", holding three simulated rows. */
function mockExcel() {
  const headers = ['cargo_id', 'volume_mmbtu', 'price_usd_mmbtu', 'value_usd', 'status'];
  const values: Cell[][] = [
    ['SIM-1', 3_400_000, 10, 34_000_000, 'Scheduled'],
    ['SIM-2', 3_600_000, 12.5, 45_000_000, 'Scheduled'],
    ['SIM-3', 3_200_000, 9, 28_800_000, 'Delivered'],
  ];
  const formulas = values.map((row) => row.map((cell, c) => (c === 3 ? FORMULA : cell)));
  const queued: CellEdit[] = [];
  const written: CellEdit[] = [];

  const context = new OfficeMockObject({
    workbook: {
      tables: {
        // office-addin-mock does not mock collections, so getItem is hand-written. It returns a
        // child of this mock object, so context.sync() still reaches the table's ranges.
        getItem(name: string) {
          if (name !== 'Cargoes') throw new Error(`ItemNotFound: no table named ${name}`);
          return this.Cargoes;
        },
        Cargoes: {
          getHeaderRowRange() {
            return this.headerRowRange;
          },
          getDataBodyRange() {
            return this.dataBodyRange;
          },
          headerRowRange: { values: [headers] },
          dataBodyRange: {
            values,
            formulas,
            rowCount: values.length,
            getCell: (row: number, col: number) => ({
              set values(v: Cell[][]) {
                queued.push({ row, col, value: v[0][0] as CellEdit['value'] });
              },
            }),
          },
        },
      },
    },
  });
  // As in Office.js, a queued write only reaches the workbook on context.sync().
  const sync = context.sync.bind(context);
  context.sync = async () => {
    for (const edit of queued.splice(0)) {
      values[edit.row][edit.col] = edit.value;
      formulas[edit.row][edit.col] = edit.value;
      written.push(edit);
    }
    await sync();
  };
  const run: ExcelRun = (batch) => batch(context as unknown as Excel.RequestContext);
  return { workbook: new OfficeJsWorkbook(run), values, formulas, written };
}

async function connect(t: TestContext) {
  const excel = mockExcel();
  const { client, close } = await connectInProcess(excel.workbook);
  t.after(close);
  return { ...excel, call: (name: string, args: Record<string, unknown>) => client.callTool({ name, arguments: args }) };
}

test('describe reads headers and row count via tables.getItem, getHeaderRowRange and getDataBodyRange', async () => {
  const { workbook } = mockExcel();
  assert.deepEqual(await workbook.describe('Cargoes'), {
    headers: ['cargo_id', 'volume_mmbtu', 'price_usd_mmbtu', 'value_usd', 'status'],
    rowCount: 3,
  });
});

test('readRows loads range.values and range.formulas and returns the requested rows', async () => {
  const { workbook } = mockExcel();
  const { values, formulas } = await workbook.readRows('Cargoes', 1, 1);
  assert.deepEqual(values, [['SIM-2', 3_600_000, 12.5, 45_000_000, 'Scheduled']]);
  assert.deepEqual(formulas, [['SIM-2', 3_600_000, 12.5, FORMULA, 'Scheduled']]);
});

test('writeCells sets getCell(row, col).values and calls context.sync()', async () => {
  const { workbook, values, written } = mockExcel();
  await workbook.writeCells('Cargoes', [{ row: 2, col: 4, value: 'Loaded' }]);
  assert.deepEqual(written, [{ row: 2, col: 4, value: 'Loaded' }]);
  assert.equal(values[2][4], 'Loaded');
});

test('over MCP: propose_write refuses a formula cell found via range.formulas', async (t) => {
  const { call, written } = await connect(t);
  const result = await call('propose_write', { table: 'Cargoes', edits: [{ row: 0, column: 'value_usd', value: 1 }] });
  assert.equal(result.isError, true);
  assert.match((result.content[0] as { text: string }).text, /row 0 value_usd \(=\[@volume_mmbtu\]\*\[@price_usd_mmbtu\]\)/);
  assert.deepEqual(written, []);
});

test('over MCP: apply_write writes only the confirmed cells and leaves the formula column alone', async (t) => {
  const { call, formulas, written } = await connect(t);
  const proposal = await call('propose_write', { table: 'Cargoes', edits: [{ row: 0, column: 'status', value: 'Loaded' }] });
  assert.deepEqual(written, []); // the dry run wrote nothing
  const { token } = proposal.structuredContent as { token: string };
  assert.deepEqual((await call('apply_write', { token })).structuredContent, { table: 'Cargoes', applied: 1 });
  assert.deepEqual(written, [{ row: 0, col: 4, value: 'Loaded' }]);
  assert.equal(formulas[0][3], FORMULA);
});

test('over MCP: apply_write rejects a stale token when the cell changed in Excel', async (t) => {
  const { call, values, written } = await connect(t);
  const proposal = await call('propose_write', { table: 'Cargoes', edits: [{ row: 1, column: 'status', value: 'Loaded' }] });
  values[1][4] = 'Cancelled'; // edited in Excel after the diff was shown
  const result = await call('apply_write', { token: (proposal.structuredContent as { token: string }).token });
  assert.equal(result.isError, true);
  assert.deepEqual(written, []);
  assert.equal(values[1][4], 'Cancelled');
});

test('over MCP: an unknown table name comes back as a tool error', async (t) => {
  const { call } = await connect(t);
  const result = await call('describe_table', { table: 'Missing' });
  assert.equal(result.isError, true);
  assert.match((result.content[0] as { text: string }).text, /ItemNotFound/);
});
