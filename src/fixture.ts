import { readFileSync } from 'node:fs';
import { MemoryWorkbook, parseCsv } from './workbook/memory.js';

export const TABLE = 'SimulatedCargoes';
export const FIXTURE_PATH = 'data/lng-cargoes.simulated.csv';

/** The simulated cargo CSV as an in-memory table. value_usd is a calculated column, as it would be in an Excel table. */
export function loadSimulatedCargoes() {
  const { headers, rows } = parseCsv(readFileSync(new URL(`../${FIXTURE_PATH}`, import.meta.url), 'utf8'));
  const workbook = new MemoryWorkbook();
  workbook.addTable(TABLE, headers, rows, { value_usd: '=[@volume_mmbtu]*[@price_usd_mmbtu]' });
  return workbook;
}
