import { Injectable } from '@angular/core';
import {
  DISCOUNT_RATE_COLUMN_INDEX,
  FINAL_PRICE_COLUMN_INDEX,
  QTY_COLUMN_INDEX,
  SRNO_COLUMN_INDEX,
  TABLE_HEADER_ROW_INDEX,
  toColumnLetter,
} from '../excel-header';

const DISCOUNT_RATE_COLUMN_LETTER = toColumnLetter(DISCOUNT_RATE_COLUMN_INDEX);
const QTY_COLUMN_LETTER = toColumnLetter(QTY_COLUMN_INDEX);

// Keeps the 'Final Price' column (=PRODUCT(discount rate, qty)) in sync as a
// row's discount rate or quantity is edited. PRODUCT() itself already skips
// blank/non-numeric cells, so a partially filled row never shows an error.
@Injectable({ providedIn: 'root' })
export class FinalPriceCalculatorService {
  private eventHandler: any = null;

  async start(): Promise<void> {
    if (this.eventHandler) return;

    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      this.eventHandler = sheet.onChanged.add(this.handleWorksheetChanged);
      await context.sync();
    });
  }

  async stop(): Promise<void> {
    if (!this.eventHandler) return;
    const handler = this.eventHandler;
    this.eventHandler = null;
    await Excel.run(async (context: any) => {
      handler.remove();
      await context.sync();
    });
  }

  private handleWorksheetChanged = async (event: any): Promise<void> => {
    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const changedRange = sheet.getRange(event.address);
      changedRange.load(['rowIndex', 'rowCount', 'columnIndex', 'columnCount']);
      await context.sync();

      const changedColumnStart = changedRange.columnIndex;
      const changedColumnEnd = changedRange.columnIndex + changedRange.columnCount - 1;
      const touchesDiscountOrQty =
        changedColumnEnd >= DISCOUNT_RATE_COLUMN_INDEX && changedColumnStart <= QTY_COLUMN_INDEX;

      if (!touchesDiscountOrQty || changedRange.rowIndex <= TABLE_HEADER_ROW_INDEX) {
        return;
      }

      const firstRow = changedRange.rowIndex;
      const rowCount = changedRange.rowCount;

      // One range covering every affected row's Srno cell, read in the same
      // sync as the columnIndex/rowCount load above instead of one round
      // trip per row.
      const srnoRange = sheet.getRangeByIndexes(firstRow, SRNO_COLUMN_INDEX, rowCount, 1);
      srnoRange.load('values');
      await context.sync();

      for (let offset = 0; offset < rowCount; offset++) {
        const srnoValue = srnoRange.values?.[offset]?.[0];
        const hasSrno = srnoValue !== null && srnoValue !== undefined && String(srnoValue).trim() !== '';
        if (!hasSrno) continue;

        const rowIndex = firstRow + offset;
        const rowNumber = rowIndex + 1; // 1-based, for the A1-style formula
        const finalPriceCell = sheet.getCell(rowIndex, FINAL_PRICE_COLUMN_INDEX);
        finalPriceCell.formulas = [[`=PRODUCT(${DISCOUNT_RATE_COLUMN_LETTER}${rowNumber}:${QTY_COLUMN_LETTER}${rowNumber})`]];
      }

      await context.sync();
    });
  };
}
