// Every call goes through a real MCP client and createMcpHandler, as in the demo; nothing calls a handler directly.
import assert from 'node:assert/strict';
import { test, type TestContext } from 'node:test';
import { TABLE, loadSimulatedCargoes } from '../src/fixture.js';
import { connectInProcess } from '../src/server.js';

const STATUS = 7;
const VALUE_USD = 6;
const FORMULA = '=[@volume_mmbtu]*[@price_usd_mmbtu]';

async function connect(t: TestContext) {
  const port = loadSimulatedCargoes();
  const { client, close } = await connectInProcess(port);
  t.after(close);
  const call = (name: string, args: Record<string, unknown>) => client.callTool({ name, arguments: args });
  return { port, client, call };
}
type Result = { structuredContent?: unknown; content: unknown[]; isError?: boolean };
const data = <T>(result: Result) => result.structuredContent as T;
const errorText = (result: Result) => (result.content[0] as { text: string }).text;
const setStatus = (row: number) => ({ row, column: 'status', value: 'Loaded' });

test('tools/list: every tool declares an outputSchema, and only apply_write is destructive', async (t) => {
  const { client } = await connect(t);
  const { tools } = await client.listTools();
  assert.deepEqual(tools.map((tool) => tool.name).sort(), ['aggregate', 'apply_write', 'describe_table', 'propose_write', 'read_rows']);
  for (const tool of tools) {
    assert.equal(tool.outputSchema?.type, 'object', tool.name);
    assert.equal(tool.annotations?.destructiveHint, tool.name === 'apply_write', tool.name);
  }
});

test('describe_table summarises the simulated table and finds the formula column', async (t) => {
  const { call } = await connect(t);
  const { rowCount, columns } = data<{ rowCount: number; columns: { name: string; type: string; formula: string | null }[] }>(
    await call('describe_table', { table: TABLE }),
  );
  assert.equal(rowCount, 10_000);
  assert.equal(columns.length, 8);
  assert.equal(columns.find((c) => c.name === 'volume_mmbtu')?.type, 'number');
  assert.deepEqual(columns.filter((c) => c.formula).map((c) => [c.name, c.formula]), [['value_usd', FORMULA]]);
});

test('read_rows pages through all 10,000 rows, at most 200 per page', async (t) => {
  const { call } = await connect(t);
  const ids = new Set<unknown>();
  let cursor: string | null = null;
  let pages = 0;
  do {
    const args: Record<string, unknown> = { table: TABLE, limit: 200, columns: ['cargo_id'] };
    if (cursor) args.cursor = cursor;
    const page = data<{ rows: unknown[][]; nextCursor: string | null }>(await call('read_rows', args));
    assert.ok(page.rows.length <= 200);
    for (const [id] of page.rows) ids.add(id);
    cursor = page.nextCursor;
    pages++;
  } while (cursor);
  assert.equal(pages, 50);
  assert.equal(ids.size, 10_000); // every row once: none skipped, none repeated
});

test('read_rows rejects a limit above 200', async (t) => {
  const { call } = await connect(t);
  const result = await call('read_rows', { table: TABLE, limit: 201 });
  assert.equal(result.isError, true);
  assert.match(errorText(result), /<=200/);
});

test('aggregate: monthly volume sums add up to the table total', async (t) => {
  const { call, port } = await connect(t);
  const args = { table: TABLE, groupBy: 'load_date', bucket: 'month', measure: 'volume_mmbtu', op: 'sum' };
  const { groups, skippedRows } = data<{ groups: { key: string; rows: number; value: number }[]; skippedRows: number }>(
    await call('aggregate', args),
  );
  const { values } = await port.readRows(TABLE, 0, 10_000);
  assert.equal(groups.length, 24);
  assert.equal(groups[0].key, '2024-01');
  assert.equal(skippedRows, 0);
  assert.equal(groups.reduce((sum, g) => sum + g.rows, 0), 10_000);
  assert.equal(groups.reduce((sum, g) => sum + g.value, 0), values.reduce((sum, row) => sum + (row[4] as number), 0));
});

test('propose_write returns a diff and a token and does not change the workbook', async (t) => {
  const { call, port } = await connect(t);
  const before = await port.readRows(TABLE, 0, 10_000);
  const { token, changes } = data<{ token: string; changes: unknown[] }>(
    await call('propose_write', { table: TABLE, edits: [setStatus(9999)] }),
  );
  assert.match(token, /^[0-9a-f-]{36}$/);
  assert.deepEqual(changes, [{ row: 9999, column: 'status', before: 'Scheduled', after: 'Loaded', formula: null }]);
  assert.deepEqual(await port.readRows(TABLE, 0, 10_000), before);
});

test('apply_write writes the proposal, and its token works only once', async (t) => {
  const { call, port } = await connect(t);
  const { token } = data<{ token: string }>(await call('propose_write', { table: TABLE, edits: [setStatus(9999)] }));
  assert.deepEqual(data(await call('apply_write', { token })), { table: TABLE, applied: 1 });
  assert.equal((await port.readRows(TABLE, 9999, 1)).values[0][STATUS], 'Loaded');
  const again = await call('apply_write', { token });
  assert.equal(again.isError, true);
});

test('apply_write rejects a wrong token', async (t) => {
  const { call, port } = await connect(t);
  await call('propose_write', { table: TABLE, edits: [setStatus(9999)] });
  const result = await call('apply_write', { token: 'not-a-real-token' });
  assert.equal(result.isError, true);
  assert.equal((await port.readRows(TABLE, 9999, 1)).values[0][STATUS], 'Scheduled');
});

test('apply_write rejects a stale token', async (t) => {
  const { call, port } = await connect(t);
  const { token } = data<{ token: string }>(await call('propose_write', { table: TABLE, edits: [setStatus(9998), setStatus(9999)] }));
  // Someone edits one target cell after the diff was shown.
  await port.writeCells(TABLE, [{ row: 9999, col: STATUS, value: 'Cancelled' }]);
  const result = await call('apply_write', { token });
  assert.equal(result.isError, true);
  assert.match(errorText(result), /Stale token/);
  const { values } = await port.readRows(TABLE, 9998, 2);
  assert.deepEqual(values.map((row) => row[STATUS]), ['Scheduled', 'Cancelled']); // neither edit was written
});

test('propose_write refuses to overwrite formula cells', async (t) => {
  const { call, port } = await connect(t);
  const edits = [setStatus(0), { row: 0, column: 'value_usd', value: 0 }];
  const result = await call('propose_write', { table: TABLE, edits });
  assert.equal(result.isError, true);
  assert.match(errorText(result), /Refusing to overwrite formula cells: row 0 value_usd/);
  const { values, formulas } = await port.readRows(TABLE, 0, 1);
  assert.equal(formulas[0][VALUE_USD], FORMULA);
  assert.equal(values[0][STATUS], 'Delivered');
});

test('with overwriteFormulas: true, a formula cell can be replaced through propose and apply', async (t) => {
  const { call, port } = await connect(t);
  const edits = [{ row: 0, column: 'value_usd', value: 0 }];
  const proposal = data<{ token: string; overwritesFormulas: boolean; changes: { formula: string | null }[] }>(
    await call('propose_write', { table: TABLE, edits, overwriteFormulas: true }),
  );
  assert.equal(proposal.overwritesFormulas, true);
  assert.equal(proposal.changes[0].formula, FORMULA);
  await call('apply_write', { token: proposal.token });
  assert.equal((await port.readRows(TABLE, 0, 1)).formulas[0][VALUE_USD], 0);
});

test('apply_write will not overwrite a cell that became a formula after the proposal', async (t) => {
  const { call, port } = await connect(t);
  const { token } = data<{ token: string }>(await call('propose_write', { table: TABLE, edits: [setStatus(5)] }));
  await port.writeCells(TABLE, [{ row: 5, col: STATUS, value: '=UPPER("delivered")' }]);
  assert.equal((await call('apply_write', { token })).isError, true);
  assert.equal((await port.readRows(TABLE, 5, 1)).formulas[0][STATUS], '=UPPER("delivered")');
});

test('propose_write rejects values that Excel would turn into formulas', async (t) => {
  const { call } = await connect(t);
  for (const value of ['=1+1', '+44', '-5']) {
    const result = await call('propose_write', { table: TABLE, edits: [{ row: 0, column: 'status', value }] });
    assert.equal(result.isError, true, value);
  }
});
