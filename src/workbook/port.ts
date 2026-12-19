export type Cell = string | number | boolean | null;

/** A constant to write into one cell, addressed by data row (0 = first row under the header) and column index. */
export interface CellEdit {
  row: number;
  col: number;
  value: string | number | boolean;
}

/** The only workbook surface the tools use. One adapter wraps Office.js, the other holds tables in memory. */
export interface WorkbookPort {
  /** Header names and number of data rows (header row excluded). */
  describe(table: string): Promise<{ headers: string[]; rowCount: number }>;
  /**
   * Values and formulas of data rows [start, start + count). As in Office.js, `formulas`
   * holds the formula text for formula cells and the constant for every other cell.
   */
  readRows(table: string, start: number, count: number): Promise<{ values: Cell[][]; formulas: Cell[][] }>;
  writeCells(table: string, edits: CellEdit[]): Promise<void>;
}

export const isFormula = (cell: Cell): cell is string => typeof cell === 'string' && cell.startsWith('=');
