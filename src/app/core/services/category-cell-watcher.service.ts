import { Injectable } from '@angular/core';
import { BehaviorSubject, Observable } from 'rxjs';
import {
  CATEGORY_COLUMN_INDEX,
  DESCRIPTION_COLUMN_INDEX,
  IMAGE_COLUMN_INDEX,
  MODEL_NUMBER_COLUMN_INDEX,
  PRODUCT_NAME_COLUMN_INDEX,
  RATE_COLUMN_INDEX,
  SHEET_PROTECTION_OPTIONS,
  SIZE_COLUMN_INDEX,
  SRNO_COLUMN_INDEX,
  TABLE_HEADER_ROW_INDEX,
} from '../excel-header';

// Reads a base64 image's natural pixel size client-side, so the shape can be
// sized/positioned in the same batch it's added in — avoids the flicker of
// syncing it at full natural size before resizing it down.
function loadImageNaturalSize(base64: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight });
    img.onerror = () => reject(new Error('Failed to read image dimensions'));
    img.src = `data:image/png;base64,${base64}`;
  });
}

// Sheet protection (applied with only allowSelectLockedCells/
// allowSelectUnlockedCells historically, now with SHEET_PROTECTION_OPTIONS)
// still blocks some programmatic writes — format changes, shapes, row
// height — even on cells left unlocked. Every write below must unprotect
// first and reprotect once it's done, mirroring how a protected sheet is
// handled elsewhere for the same reason.
async function unprotectSheetIfNeeded(sheet: any, context: any): Promise<boolean> {
  sheet.protection.load('protected');
  await context.sync();
  const wasProtected = !!sheet.protection.protected;
  if (wasProtected) {
    sheet.protection.unprotect();
    await context.sync();
  }
  return wasProtected;
}

function reprotectSheetIfNeeded(sheet: any, wasProtected: boolean): void {
  if (wasProtected) {
    sheet.protection.protect(SHEET_PROTECTION_OPTIONS);
  }
}

export interface ProductRowDetails {
  readonly productName: string;
  readonly size: string;
  readonly description: string;
  readonly rate: number | '';
}

// Points; tall enough for a thumbnail to read clearly without the row
// dominating the sheet. Exported so other row-height writers (e.g.
// ImageCellRowHeightService, for a manually-inserted "Place in Cell"
// picture) size rows the same way as a catalog-matched pick here.
export const PRODUCT_ROW_HEIGHT = 70;

// Points shaved off each side of the Image cell before scaling a picture to
// fit it, so the picture sits with a small gap inside the cell's borders
// instead of touching (or, once scaled, sometimes slightly overlapping) them.
const IMAGE_CELL_PADDING = 4;

export type ActiveCellColumn = 'category' | 'modelNumber';

export interface ActiveCell {
  readonly rowIndex: number; // zero-based worksheet row
  readonly column: ActiveCellColumn;
  // The cell's own current text (a prior pick, if any), read straight from
  // the cell rather than kept in a separate map: nothing to keep in sync,
  // and no per-row state that otherwise grows for as long as the session
  // runs.
  readonly existingValue?: string;
  // Model Number column only: the row's Category cell text, read straight
  // from the sheet.
  readonly categoryText?: string;
}

@Injectable({ providedIn: 'root' })
export class CategoryCellWatcherService {
  private readonly activeCellSubject = new BehaviorSubject<ActiveCell | null>(null);
  readonly activeCell$: Observable<ActiveCell | null> = this.activeCellSubject.asObservable();

  private eventHandler: any = null;

  // Registers one onSelectionChanged listener for the sheet, shared by both
  // the Category and Model Number columns. Must be called once (not per
  // column), otherwise re-registering would stack duplicate handlers that
  // each fire on every future selection change.
  async start(): Promise<void> {
    if (this.eventHandler) return;

    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      this.eventHandler = sheet.onSelectionChanged.add(this.handleSelectionChanged);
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

  private handleSelectionChanged = async (): Promise<void> => {
    await Excel.run(async (context: any) => {
      const range = context.workbook.getSelectedRange();
      range.load(['rowIndex', 'columnIndex', 'columnCount', 'rowCount']);
      await context.sync();

      const isSingleDataCell = range.rowCount === 1 && range.columnCount === 1 && range.rowIndex > TABLE_HEADER_ROW_INDEX;
      const column: ActiveCellColumn | null = !isSingleDataCell
        ? null
        : range.columnIndex === CATEGORY_COLUMN_INDEX
          ? 'category'
          : range.columnIndex === MODEL_NUMBER_COLUMN_INDEX
            ? 'modelNumber'
            : null;

      if (!column) {
        this.activeCellSubject.next(null);
        return;
      }

      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const srnoCell = sheet.getCell(range.rowIndex, SRNO_COLUMN_INDEX);
      srnoCell.load('values');
      // Same sync as the srno check, so reading the cell's own prior value
      // costs no extra round trip.
      range.load('values');
      const categoryCell =
        column === 'modelNumber' ? sheet.getCell(range.rowIndex, CATEGORY_COLUMN_INDEX) : null;
      categoryCell?.load('values');
      await context.sync();

      const srnoValue = srnoCell.values?.[0]?.[0];
      const hasSrno = srnoValue !== null && srnoValue !== undefined && String(srnoValue).trim() !== '';

      if (!hasSrno) {
        this.activeCellSubject.next(null);
        return;
      }

      const cellValue = range.values?.[0]?.[0];
      const existingValue =
        cellValue !== null && cellValue !== undefined && String(cellValue).trim() !== ''
          ? String(cellValue).trim()
          : undefined;

      const categoryCellValue = categoryCell?.values?.[0]?.[0];
      const categoryText =
        categoryCellValue !== null && categoryCellValue !== undefined && String(categoryCellValue).trim() !== ''
          ? String(categoryCellValue).trim()
          : undefined;

      this.activeCellSubject.next({ rowIndex: range.rowIndex, column, existingValue, categoryText });
    });
  };

  // Writes the chosen category's display text into the cell; the value field
  // stays with the caller for use in whatever payload needs it.
  async applyCategoryToCell(rowIndex: number, displayText: string): Promise<void> {
    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const wasProtected = await unprotectSheetIfNeeded(sheet, context);
      const cell = sheet.getCell(rowIndex, CATEGORY_COLUMN_INDEX);
      cell.values = [[displayText]];
      cell.format.wrapText = true;
      cell.format.verticalAlignment = 'Center';
      cell.format.horizontalAlignment = 'Center';
      reprotectSheetIfNeeded(sheet, wasProtected);
      await context.sync();
    });
  }

  async applyModelNumberToCell(rowIndex: number, modelNumber: string): Promise<void> {
    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const wasProtected = await unprotectSheetIfNeeded(sheet, context);
      const cell = sheet.getCell(rowIndex, MODEL_NUMBER_COLUMN_INDEX);
      // Forces text format first so Excel keeps leading zeros (e.g. "0507")
      // instead of auto-converting the value to a number.
      cell.numberFormat = [['@']];
      cell.values = [[modelNumber]];
      // Wraps instead of overflowing into the (often non-empty) Image cell
      // beside it.
      cell.format.wrapText = true;
      cell.format.verticalAlignment = 'Center';
      cell.format.horizontalAlignment = 'Center';

      // Set here, not only in applyProductDetailsToRow, so a row with no
      // catalog match (never reaching that method) still gets the same row
      // height as a matched one — otherwise a manually-inserted picture for
      // that row has to fit into whatever the row's small default height is.
      const fullRowRange = sheet.getRangeByIndexes(rowIndex, 0, 1, 1).getEntireRow();
      fullRowRange.format.rowHeight = PRODUCT_ROW_HEIGHT;
      fullRowRange.format.verticalAlignment = 'Center';

      reprotectSheetIfNeeded(sheet, wasProtected);
      await context.sync();
    });
  }

  // Writes Size/Description/Rate (one range, one values array) and, when a
  // picture was downloaded, drops it over the Image cell as a shape — a
  // cell can't hold a picture as its value the way it holds text.
  async applyProductDetailsToRow(rowIndex: number, details: ProductRowDetails, imageBase64: string | null): Promise<void> {
    const naturalSize = imageBase64 ? await loadImageNaturalSize(imageBase64).catch(() => null) : null;

    await Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const wasProtected = await unprotectSheetIfNeeded(sheet, context);

      const productNameCell = sheet.getCell(rowIndex, PRODUCT_NAME_COLUMN_INDEX);
      productNameCell.values = [[details.productName]];
      productNameCell.format.wrapText = true;
      productNameCell.format.verticalAlignment = 'Center';
      productNameCell.format.horizontalAlignment = 'Center';

      const imageCellFormat = sheet.getCell(rowIndex, IMAGE_COLUMN_INDEX);
      imageCellFormat.values = [['']];
      imageCellFormat.format.horizontalAlignment = 'Center';

      const columnCount = RATE_COLUMN_INDEX - SIZE_COLUMN_INDEX + 1;
      const textRange = sheet.getRangeByIndexes(rowIndex, SIZE_COLUMN_INDEX, 1, columnCount);
      textRange.values = [[details.size, details.description, details.rate]];
      // Wraps instead of overflowing into a neighboring cell — Description
      // in particular can run long.
      textRange.format.wrapText = true;
      textRange.format.verticalAlignment = 'Center';

      // Horizontally centered only up through Description — Rate stays
      // with its own (default) alignment as a numeric value.
      const sizeDescColumnCount = DESCRIPTION_COLUMN_INDEX - SIZE_COLUMN_INDEX + 1;
      const sizeDescRange = sheet.getRangeByIndexes(rowIndex, SIZE_COLUMN_INDEX, 1, sizeDescColumnCount);
      sizeDescRange.format.horizontalAlignment = 'Center';

      // Fixed regardless of whether this row ends up with a picture, so
      // every patched row stays the same height instead of some rows
      // staying at the default (text-only) height and others growing.
      const fullRowRange = sheet.getRangeByIndexes(rowIndex, 0, 1, 1).getEntireRow();
      fullRowRange.format.rowHeight = PRODUCT_ROW_HEIGHT;
      // Covers every column in the row (Sr.no, Image, etc.), not just the
      // Size/Description/Rate block above, so the whole row is centered.
      fullRowRange.format.verticalAlignment = 'Center';

      // A row revisited with a new model number must drop its old picture
      // rather than keep it — whether or not the new product has one of its
      // own — so each row's shape is named and looked up before anything
      // else happens to it.
      const shapeName = `product-image-row-${rowIndex}`;
      const existingShape = sheet.shapes.getItemOrNullObject(shapeName);
      const imageCell = sheet.getCell(rowIndex, IMAGE_COLUMN_INDEX);
      existingShape.load('isNullObject');
      imageCell.load(['left', 'top', 'width', 'height']);
      await context.sync();

      if (!existingShape.isNullObject) {
        existingShape.delete();
      }

      if (!imageBase64) {
        reprotectSheetIfNeeded(sheet, wasProtected);
        await context.sync();
        return;
      }

      const image = sheet.shapes.addImage(imageBase64);
      image.name = shapeName;
      // Anchors the image to its cell like a normally-inserted picture, so
      // deleting the row deletes the image with it instead of leaving it
      // floating at its old absolute position.
      image.placement = Excel.Placement.twoCell;

      const targetWidth = imageCell.width - IMAGE_CELL_PADDING * 2;
      const targetHeight = imageCell.height - IMAGE_CELL_PADDING * 2;

      if (naturalSize) {
        // Natural size already known client-side, so the shape is scaled to
        // fit the cell and placed before this batch is ever synced — it
        // never renders at its (large) natural size first.
        const scale = Math.min(targetWidth / naturalSize.width, targetHeight / naturalSize.height);
        const scaledWidth = naturalSize.width * scale;
        const scaledHeight = naturalSize.height * scale;

        image.width = scaledWidth;
        image.height = scaledHeight;
        image.left = imageCell.left + (imageCell.width - scaledWidth) / 2;
        image.top = imageCell.top + (imageCell.height - scaledHeight) / 2;
      } else {
        // Fallback if the client-side decode failed: read the natural size
        // back from Excel instead, scaling to fit the cell the same way.
        image.load(['width', 'height']);
        await context.sync();

        const scale = Math.min(targetWidth / image.width, targetHeight / image.height);
        const scaledWidth = image.width * scale;
        const scaledHeight = image.height * scale;

        image.width = scaledWidth;
        image.height = scaledHeight;
        image.left = imageCell.left + (imageCell.width - scaledWidth) / 2;
        image.top = imageCell.top + (imageCell.height - scaledHeight) / 2;
      }

      reprotectSheetIfNeeded(sheet, wasProtected);
      await context.sync();
    });
  }
}
