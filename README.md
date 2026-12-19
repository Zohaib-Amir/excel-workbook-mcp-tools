# excel-workbook-mcp-tools

Five MCP tools for an agent working on an Excel table: `describe_table`, `read_rows` (at most 200 rows per page, plus a cursor), `aggregate` (group by), `propose_write` (dry run returning a cell diff and a token) and `apply_write` (needs that token). Built with MCP TypeScript SDK v2 and zod/v4; every tool declares an outputSchema.

Tools go through a `WorkbookPort` with two adapters: Office.js, tested with office-addin-mock, and in-memory, loaded from `data/lng-cargoes.simulated.csv` (10,000 **simulated** LNG cargoes from `npm run generate-data`).

```
npm install && npm test   # Node 22+, no API keys
npm run demo
npm run bench
```

The demo runs a scripted MCP client (no model) in-process through `createMcpHandler`: tools/list, describe_table, monthly volume via aggregate, a refused formula-cell write, a propose_write diff, apply_write, then a rejected token reuse.

Bench output (JSON bytes, simulated table):

```
full used-range dump (10001 rows x 8 cols)      820,619 bytes
describe_table                                    1,454 bytes
read_rows, one page of 200 rows (the maximum)    16,711 bytes
```

## Writes

`src/tools/write.ts`: a token works once and is rejected if any target cell's value or formula changed since the proposal. Formula cells (detected via `range.formulas`) are refused unless propose_write gets `overwriteFormulas: true`; the flag is bound to the token, so apply_write writes only the diff that was shown.

## Rough edges

- No model is called; this tests the tool contract, not answer quality.
- The Office.js adapter has never run inside Excel, and loads the whole table body per call.
- Formulas are not recalculated in memory; pending proposals are not persisted.
- Unchecked: whether the server SDK bundles for an add-in task pane, where it would run beside Office.js, with the agent's client connecting via `fetch: handler.fetch` as in `src/server.ts`.
