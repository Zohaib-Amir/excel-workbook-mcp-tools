import type { Cell, CellEdit, WorkbookPort } from './port.js';

interface Table {
  headers: string[];
  values: Cell[][];
  formulas: Cell[][];
}

/**
 * WorkbookPort over plain arrays. It does not evaluate formulas: a calculated column keeps
 * the values it was loaded with, the way Excel shows them until it recalculates.
 */
export class MemoryWorkbook implements WorkbookPort {
  private readonly tables = new Map<string, Table>();

  /** `calculated` maps a column name to the formula every cell in that column holds. */
  addTable(name: string, headers: string[], values: Cell[][], calculated: Record<string, string> = {}) {
    const formulas = values.map((row) => row.map((cell, c) => calculated[headers[c]] ?? cell));
    this.tables.set(name, { headers, values, formulas });
  }

  private table(name: string): Table {
    const table = this.tables.get(name);
    if (!table) throw new Error(`No table named "${name}". Tables: ${[...this.tables.keys()].join(', ')}`);
    return table;
  }

  async describe(name: string) {
    const { headers, values } = this.table(name);
    return { headers: [...headers], rowCount: values.length };
  }

  async readRows(name: string, start: number, count: number) {
    const { values, formulas } = this.table(name);
    const copy = (rows: Cell[][]) => rows.slice(start, start + count).map((row) => [...row]);
    return { values: copy(values), formulas: copy(formulas) };
  }

  async writeCells(name: string, edits: CellEdit[]) {
    const { values, formulas } = this.table(name);
    for (const { row, col, value } of edits) {
      values[row][col] = value;
      formulas[row][col] = value;
    }
  }
}

/** Minimal CSV reader for the bundled fixture: no quoted fields, numbers become numbers. */
export function parseCsv(text: string): { headers: string[]; rows: Cell[][] } {
  const [headerLine, ...lines] = text.trim().split(/\r?\n/);
  const parse = (field: string): Cell => (field !== '' && !Number.isNaN(Number(field)) ? Number(field) : field);
  return { headers: headerLine.split(','), rows: lines.map((line) => line.split(',').map(parse)) };
}
