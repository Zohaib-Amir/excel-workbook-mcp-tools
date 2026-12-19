// Scripted MCP client: no model is involved. It makes the calls an agent would make and prints what comes back.
import { FIXTURE_PATH, TABLE, loadSimulatedCargoes } from './fixture.js';
import { connectInProcess } from './server.js';

const { client, close } = await connectInProcess(loadSimulatedCargoes());

function print(value: unknown) {
  for (const [key, field] of Object.entries(value as Record<string, unknown>)) {
    if (Array.isArray(field) && field.length > 0 && typeof field[0] === 'object') {
      console.log(`  ${key}:`);
      for (const item of field) console.log(`    ${JSON.stringify(item)}`);
    } else console.log(`  ${key}: ${JSON.stringify(field)}`);
  }
}

async function call(name: string, args: Record<string, unknown>) {
  console.log(`\n> ${name} ${JSON.stringify(args)}`);
  const result = await client.callTool({ name, arguments: args });
  if (result.isError) console.log(`  isError: ${(result.content[0] as { text: string }).text}`);
  else print(result.structuredContent);
  return result.structuredContent as Record<string, unknown>;
}

console.log(`Data: ${FIXTURE_PATH} (simulated, 10,000 made-up LNG cargoes)`);
console.log('\n> tools/list');
for (const tool of (await client.listTools()).tools) {
  const { readOnlyHint, destructiveHint } = tool.annotations ?? {};
  const output = Object.keys(tool.outputSchema?.properties ?? {}).join(', ');
  console.log(`  ${tool.name.padEnd(14)} readOnlyHint=${readOnlyHint} destructiveHint=${destructiveHint} outputSchema={${output}}`);
}

await call('describe_table', { table: TABLE });
await call('aggregate', { table: TABLE, groupBy: 'load_date', bucket: 'month', measure: 'volume_mmbtu', op: 'sum' });

// value_usd is a calculated column, so this is refused and no token is issued.
await call('propose_write', { table: TABLE, edits: [{ row: 9999, column: 'value_usd', value: 0 }] });

const edits = [9997, 9998, 9999].map((row) => ({ row, column: 'status', value: 'Loaded' }));
const { token } = await call('propose_write', { table: TABLE, edits });
const lastRows = { table: TABLE, cursor: '9997', limit: 3, columns: ['cargo_id', 'load_date', 'status'] };
await call('read_rows', lastRows); // still unchanged after the dry run
await call('apply_write', { token });
await call('read_rows', lastRows);
await call('apply_write', { token }); // tokens work once

await close();
