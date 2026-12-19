import type { Cell, CellEdit, WorkbookPort } from './port.js';

/** Same shape as `Excel.run`. Tests pass a runner that hands the batch an office-addin-mock context. */
export type ExcelRun = <T>(batch: (context: Excel.RequestContext) => Promise<T>) => Promise<T>;

/** WorkbookPort over the Office.js Excel API. Inside an add-in: `new OfficeJsWorkbook(Excel.run)`. */
export class OfficeJsWorkbook implements WorkbookPort {
  constructor(private readonly run: ExcelRun) {}

  describe(table: string) {
    return this.run(async (context) => {
      const t = context.workbook.tables.getItem(table);
      const header = t.getHeaderRowRange().load('values');
      const body = t.getDataBodyRange().load('rowCount');
      await context.sync();
      return { headers: (header.values[0] as Cell[]).map(String), rowCount: body.rowCount };
    });
  }

  readRows(table: string, start: number, count: number) {
    return this.run(async (context) => {
      // Loads the whole data body and slices it. Fine for tens of thousands of rows;
      // a larger table should load only the requested rows (getCell + getResizedRange).
      const body = context.workbook.tables.getItem(table).getDataBodyRange().load('values, formulas');
      await context.sync();
      return {
        values: (body.values as Cell[][]).slice(start, start + count),
        formulas: (body.formulas as Cell[][]).slice(start, start + count),
      };
    });
  }

  writeCells(table: string, edits: CellEdit[]) {
    return this.run(async (context) => {
      const body = context.workbook.tables.getItem(table).getDataBodyRange();
      // One cell at a time, so neighbouring formula cells in the same row are never rewritten.
      for (const edit of edits) body.getCell(edit.row, edit.col).values = [[edit.value]];
      await context.sync();
    });
  }
}
