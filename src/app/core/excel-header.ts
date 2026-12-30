// Static quotation header, written once to the active worksheet right after
// a successful login. Every label and cell position below is fixed — there
// is no backend call involved, and none is needed, since this content never
// changes per user, tenant, or session.

const LABEL_CELLS: ReadonlyArray<{ cell: string; label: string }> = [
  { cell: 'A1', label: 'To' },
  { cell: 'A2', label: 'FROM' },
  { cell: 'A3', label: 'ARC' },
  { cell: 'A4', label: 'MOB' },
  { cell: 'A5', label: 'Date' },
];

// Spans the same rows as the To/FROM/ARC/MOB/Date labels, per the reference layout.
const TITLE_RANGE = 'C1:J5';
const TITLE_TEXT = 'Quotation';
const SHEET_NAME = 'Inquiry_Data';

export const TABLE_HEADER_ROW_INDEX = 5; // zero-based -> row 6
export const SRNO_COLUMN_INDEX = 0; // 'Sr.no' column below
export const CATEGORY_COLUMN_INDEX = 1; // 'Category' column below
export const MODEL_NUMBER_COLUMN_INDEX = 2; // 'Model Number' column below
export const IMAGE_COLUMN_INDEX = 3; // 'Image' column below
export const SIZE_COLUMN_INDEX = 4; // 'Size (W*H*D)' column below
export const DESCRIPTION_COLUMN_INDEX = 5; // 'Description' column below
export const RATE_COLUMN_INDEX = 6; // 'Rate (Per Piece)' column below
const TABLE_HEADERS: ReadonlyArray<string> = [
  'Sr.no',
  'Category',
  'Model Number',
  'Image',
  'Size (W*H*D)',
  'Description',
  'Rate (Per Piece)',
  'After Dis. Rate ( Per pic)',
  'Qty.',
  'Final Price',
];

// Highlighted in red in the reference layout.
const RED_TABLE_HEADERS: ReadonlySet<string> = new Set(['After Dis. Rate ( Per pic)', 'Qty.', 'Final Price']);

// Fixed widths (points), one per TABLE_HEADERS column: sized for the data
// each column holds, not just its header label, so row content (e.g. a
// chosen category's full name, or a product image) doesn't get truncated.
const COLUMN_WIDTHS: ReadonlyArray<number> = [50, 150, 120, 180, 110, 220, 100, 120, 60, 100];

const BORDER_SIDES: ReadonlyArray<string> = [
  'EdgeTop',
  'EdgeBottom',
  'EdgeLeft',
  'EdgeRight',
  'InsideVertical',
  'InsideHorizontal',
];

function applyGridBorders(range: any): void {
  for (const side of BORDER_SIDES) {
    const border = range.format.borders.getItem(side);
    border.style = 'Continuous';
    border.color = '#000000';
  }
}

export async function writeQuotationHeader(): Promise<void> {
  await Excel.run(async (context: any) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.name = SHEET_NAME;

    for (const { cell, label } of LABEL_CELLS) {
      const range = sheet.getRange(cell);
      range.values = [[label]];
      range.format.font.bold = true;
      range.format.verticalAlignment = 'Center';
      applyGridBorders(range);
    }

    const titleRange = sheet.getRange(TITLE_RANGE);
    // Pass `false` explicitly: merge(true) merges each row separately instead
    // of the whole block into one cell, and leaving the argument out was not
    // reliably merging at all.
    titleRange.merge(false);
    sheet.getRange(TITLE_RANGE.split(':')[0]).values = [[TITLE_TEXT]];
    titleRange.format.font.bold = true;
    titleRange.format.font.underline = 'Single';
    titleRange.format.font.size = 16;
    titleRange.format.fill.color = '#FFFF00';
    titleRange.format.horizontalAlignment = 'Center';
    titleRange.format.verticalAlignment = 'Center';
    applyGridBorders(titleRange);

    const headerRowRange = sheet.getRangeByIndexes(TABLE_HEADER_ROW_INDEX, 0, 1, TABLE_HEADERS.length);
    headerRowRange.values = [[...TABLE_HEADERS]];
    headerRowRange.format.font.bold = true;
    headerRowRange.format.horizontalAlignment = 'Center';
    headerRowRange.format.verticalAlignment = 'Center';
    applyGridBorders(headerRowRange);

    TABLE_HEADERS.forEach((label, index) => {
      if (RED_TABLE_HEADERS.has(label)) {
        const cell = sheet.getCell(TABLE_HEADER_ROW_INDEX, index);
        cell.format.font.color = '#FF0000';
        cell.format.fill.color = '#FFFF00';
      }
    });

    COLUMN_WIDTHS.forEach((width, index) => {
      sheet.getRangeByIndexes(0, index, 1, 1).format.columnWidth = width;
    });

    await context.sync();
  });
}
