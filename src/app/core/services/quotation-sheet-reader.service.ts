import { Injectable } from '@angular/core';
import {
  CATEGORY_COLUMN_INDEX,
  DESCRIPTION_COLUMN_INDEX,
  DISCOUNT_RATE_COLUMN_INDEX,
  FINAL_PRICE_COLUMN_INDEX,
  IMAGE_COLUMN_INDEX,
  MODEL_NUMBER_COLUMN_INDEX,
  PRODUCT_NAME_COLUMN_INDEX,
  QTY_COLUMN_INDEX,
  RATE_COLUMN_INDEX,
  SIZE_COLUMN_INDEX,
  SRNO_COLUMN_INDEX,
  TABLE_HEADER_ROW_INDEX,
  findGrandTotalRowIndex,
} from '../excel-header';
import { CatalogService } from './catalog.service';
import { TenantImageService } from './tenant-image.service';
import { OrderTotals, QuotationRow } from '../models/order-payload.model';
import { ProductCatalog } from '../models/product-catalog.model';

export interface QuotationReadResult {
  readonly rows: QuotationRow[];
  readonly totals: OrderTotals;
}

@Injectable({ providedIn: 'root' })
export class QuotationSheetReaderService {
  constructor(
    private readonly catalogService: CatalogService,
    private readonly tenantImageService: TenantImageService,
  ) {}

  // One Excel.run, one data read and one footer read, regardless of how many
  // rows the sheet holds.
  async readRows(): Promise<QuotationReadResult> {
    return Excel.run(async (context: any) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const grandTotalRowIndex = await findGrandTotalRowIndex(sheet, context);
      const totalRowIndex = grandTotalRowIndex - 2;
      const dataStartRow = TABLE_HEADER_ROW_INDEX + 1;
      const dataRowCount = totalRowIndex - dataStartRow;

      if (dataRowCount <= 0) {
        return { rows: [], totals: { total: 0, gst: 0, grandTotal: 0 } };
      }

      const columnCount = FINAL_PRICE_COLUMN_INDEX - SRNO_COLUMN_INDEX + 1;
      const dataRange = sheet.getRangeByIndexes(dataStartRow, SRNO_COLUMN_INDEX, dataRowCount, columnCount);
      dataRange.load('values');
      // TOTAL, GST 18%, Grand Total - three consecutive rows (see writeQuotationFooter).
      const footerRange = sheet.getRangeByIndexes(totalRowIndex, FINAL_PRICE_COLUMN_INDEX, 3, 1);
      footerRange.load('values');
      await context.sync();

      interface PendingRow {
        readonly offset: number;
        readonly modelNo: string;
        readonly productTitle: string;
        readonly quantity: number;
        readonly width: number;
        readonly height: number;
        readonly depth: number;
        readonly description: string;
        readonly line: any[];
        readonly product: ProductCatalog | undefined;
        readonly categoryId: number;
      }

      const pendingRows: PendingRow[] = [];

      for (let offset = 0; offset < dataRowCount; offset++) {
        const line = dataRange.values[offset];
        const srno = line[SRNO_COLUMN_INDEX];
        if (srno === null || srno === undefined || String(srno).trim() === '') continue;

        const categoryName = String(line[CATEGORY_COLUMN_INDEX] ?? '').trim();
        const modelNo = String(line[MODEL_NUMBER_COLUMN_INDEX] ?? '').trim();
        const quantity = Number(line[QTY_COLUMN_INDEX]) || 0;
        if (!categoryName || !modelNo || quantity <= 0) continue;

        const [width, height, depth] = String(line[SIZE_COLUMN_INDEX] ?? '')
          .split('*')
          .map((part) => Number(part.trim()) || 0);
        const description = String(line[DESCRIPTION_COLUMN_INDEX] ?? '').trim();
        const productTitle = String(line[PRODUCT_NAME_COLUMN_INDEX] ?? '').trim();

        // A model number with no catalog match still goes to the backend,
        // which creates the product itself; only subjectId/productImage come
        // from a real match, while categoryId is read off any other product
        // already in that category (the category itself always exists).
        const [product] = this.catalogService.findByCategoryNameAndModel(categoryName, modelNo);

        pendingRows.push({
          offset,
          modelNo,
          productTitle,
          quantity,
          width: width || 0,
          height: height || 0,
          depth: depth || 0,
          description,
          line,
          product,
          categoryId: product?.categoryId ?? this.catalogService.getCategoryIdByName(categoryName) ?? 0,
        });
      }

      // A row is a "new product" when its model number isn't in the catalog;
      // for those only, a picture the user dropped into the row's Image cell
      // (if any) is pulled as base64 for the backend to store.
      const newProductOffsets = pendingRows.filter((row) => !row.product).map((row) => row.offset);
      const newProductImages = await this.resolveNewProductImages(sheet, context, dataStartRow, newProductOffsets);

      const rows: QuotationRow[] = pendingRows.map((row) => ({
        subjectId: row.product?.productId ?? 0,
        categoryId: row.categoryId,
        modelNo: row.modelNo,
        productTitle: row.productTitle,
        quantity: row.quantity,
        unitPrice: Number(row.line[RATE_COLUMN_INDEX]) || 0,
        unitSalePrice: Number(row.line[DISCOUNT_RATE_COLUMN_INDEX]) || 0,
        totalAmount: Number(row.line[FINAL_PRICE_COLUMN_INDEX]) || 0,
        productImage: row.product ? this.tenantImageService.resolveImageUrl(row.product.productImage) : null,
        width: row.width,
        height: row.height,
        depth: row.depth,
        comment: row.description || null,
        imageBase64: row.product ? null : (newProductImages.get(row.offset) ?? null),
      }));

      const total = Number(footerRange.values[0][0]) || 0;
      const gst = Number(footerRange.values[1][0]) || 0;
      const grandTotal = Number(footerRange.values[2][0]) || 0;
      return { rows, totals: { total, gst, grandTotal } };
    });
  }

  // For each given row offset (already known to have no catalog match), finds
  // a picture for that row's Image cell and reads it as base64. A row with no
  // picture there resolves to null rather than being left out, so the caller
  // can map 1:1 by offset.
  //
  // A picture inserted as "Place over Cells" is a floating shape, matched
  // here by its bounding box. One inserted as "Place in Cell" is instead the
  // cell's own value (a rich/linked data type with no API to read its raw
  // bytes) — for that case the cell itself is rendered with Range.getImage(),
  // gated on valueTypes so a plain empty cell isn't captured as a blank image.
  private async resolveNewProductImages(
    sheet: any,
    context: any,
    dataStartRow: number,
    offsets: number[],
  ): Promise<Map<number, string | null>> {
    const results = new Map<number, string | null>();
    if (offsets.length === 0) return results;

    const shapes = sheet.shapes;
    shapes.load('items/id, items/left, items/top, items/width, items/height');

    const imageCells = offsets.map((offset) => {
      const cell = sheet.getCell(dataStartRow + offset, IMAGE_COLUMN_INDEX);
      cell.load(['left', 'top', 'width', 'height', 'valueTypes']);
      return cell;
    });

    await context.sync();

    // Matches a shape to a row by checking whether the shape's center falls
    // within that row's Image cell bounds — how a picture dropped into the
    // cell actually sits, whether pasted or inserted.
    const shapeIdByOffset = new Map<number, string>();
    for (let i = 0; i < offsets.length; i++) {
      const cell = imageCells[i];
      const shape = shapes.items.find((candidate: any) => {
        const centerX = candidate.left + candidate.width / 2;
        const centerY = candidate.top + candidate.height / 2;
        return (
          centerX >= cell.left &&
          centerX <= cell.left + cell.width &&
          centerY >= cell.top &&
          centerY <= cell.top + cell.height
        );
      });
      if (shape) {
        shapeIdByOffset.set(offsets[i], shape.id);
      }
    }

    const imageResults = new Map<string, any>();
    shapeIdByOffset.forEach((shapeId) => {
      if (!imageResults.has(shapeId)) {
        imageResults.set(shapeId, shapes.getItem(shapeId).getAsImage(Excel.PictureFormat.Png));
      }
    });

    // Offsets with no matching shape but a non-empty cell value: likely a
    // "Place in Cell" picture, captured by rendering the cell itself.
    const cellRenderResults = new Map<number, any>();
    for (let i = 0; i < offsets.length; i++) {
      const offset = offsets[i];
      if (shapeIdByOffset.has(offset)) continue;
      const cell = imageCells[i];
      const isEmpty = cell.valueTypes?.[0]?.[0] === 'Empty';
      if (isEmpty) continue;
      cellRenderResults.set(offset, cell.getImage());
    }

    if (imageResults.size === 0 && cellRenderResults.size === 0) {
      offsets.forEach((offset) => results.set(offset, null));
      return results;
    }

    await context.sync();

    offsets.forEach((offset) => {
      const shapeId = shapeIdByOffset.get(offset);
      if (shapeId) {
        results.set(offset, imageResults.get(shapeId)?.value ?? null);
        return;
      }
      results.set(offset, cellRenderResults.get(offset)?.value ?? null);
    });

    return results;
  }
}
