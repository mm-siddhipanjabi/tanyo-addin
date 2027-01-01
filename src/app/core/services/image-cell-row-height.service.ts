import { Injectable } from '@angular/core';
import {
  IMAGE_COLUMN_INDEX,
  SHEET_PROTECTION_OPTIONS,
  SRNO_COLUMN_INDEX,
  TABLE_HEADER_ROW_INDEX,
} from '../excel-header';
import { PRODUCT_ROW_HEIGHT } from './category-cell-watcher.service';

// Mirrors FinalPriceCalculatorService's onChanged watcher. A picture inserted
// with "Place in Cell" lands as the Image cell's own value (unlike "Place
// over Cells", a floating shape that never touches the cell's value), so it
// shows up here as an ordinary worksheet change. Whenever that happens on a
// data row, the row is grown to the same height used for a catalog-matched
// pick, so the picture is actually visible instead of squeezed into the
// default row height.
@Injectable({ providedIn: 'root' })
export class ImageCellRowHeightService {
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
      const touchesImageColumn = changedColumnStart <= IMAGE_COLUMN_INDEX && changedColumnEnd >= IMAGE_COLUMN_INDEX;

      if (!touchesImageColumn || changedRange.rowIndex <= TABLE_HEADER_ROW_INDEX) {
        return;
      }

      const firstRow = changedRange.rowIndex;
      const rowCount = changedRange.rowCount;

      // One range per check, read together so deciding which rows qualify
      // costs one round trip regardless of how many rows changed at once.
      const srnoRange = sheet.getRangeByIndexes(firstRow, SRNO_COLUMN_INDEX, rowCount, 1);
      srnoRange.load('values');
      const imageRange = sheet.getRangeByIndexes(firstRow, IMAGE_COLUMN_INDEX, rowCount, 1);
      imageRange.load('valueTypes');
      sheet.protection.load('protected');
      await context.sync();

      const wasProtected = !!sheet.protection.protected;
      if (wasProtected) {
        sheet.protection.unprotect();
      }

      for (let offset = 0; offset < rowCount; offset++) {
        const srnoValue = srnoRange.values?.[offset]?.[0];
        const hasSrno = srnoValue !== null && srnoValue !== undefined && String(srnoValue).trim() !== '';
        if (!hasSrno) continue;

        // A cleared Image cell (back to 'Empty') leaves the row at whatever
        // height it already has, rather than shrinking it back down.
        const isEmpty = imageRange.valueTypes?.[offset]?.[0] === 'Empty';
        if (isEmpty) continue;

        const rowIndex = firstRow + offset;
        const fullRowRange = sheet.getRangeByIndexes(rowIndex, 0, 1, 1).getEntireRow();
        fullRowRange.format.rowHeight = PRODUCT_ROW_HEIGHT;
        fullRowRange.format.verticalAlignment = 'Center';
      }

      if (wasProtected) {
        sheet.protection.protect(SHEET_PROTECTION_OPTIONS);
      }
      await context.sync();
    });
  };
}
