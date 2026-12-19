// Response sizes on the simulated 10,000-row table. Sizes are UTF-8 bytes of the JSON text a
// model would read: the tool result's text content, or for the baseline, JSON of every cell.
import { FIXTURE_PATH, TABLE, loadSimulatedCargoes } from './fixture.js';
import { connectInProcess } from './server.js';

const port = loadSimulatedCargoes();
const { client, close } = await connectInProcess(port);

async function toolText(name: string, args: Record<string, unknown>) {
  const result = await client.callTool({ name, arguments: args });
  if (result.isError) throw new Error(`${name} failed`);
  return (result.content[0] as { text: string }).text;
}

// Baseline: what a tool returning the used range's values (header row + every data row) would send.
const { headers, rowCount } = await port.describe(TABLE);
const { values } = await port.readRows(TABLE, 0, rowCount);
const usedRange = JSON.stringify([headers, ...values]);

const rows: [string, string][] = [
  [`full used-range dump (${rowCount + 1} rows x ${headers.length} cols)`, usedRange],
  ['describe_table', await toolText('describe_table', { table: TABLE })],
  ['read_rows, one page of 200 rows (the maximum)', await toolText('read_rows', { table: TABLE, limit: 200 })],
];
await close();

console.log(`Table ${TABLE} from ${FIXTURE_PATH} (simulated data)\n`);
for (const [label, text] of rows) {
  console.log(`${label.padEnd(46)} ${Buffer.byteLength(text).toLocaleString('en-US').padStart(8)} bytes`);
}
