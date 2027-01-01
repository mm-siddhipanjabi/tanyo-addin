// Static quotation header, written once to the active worksheet right after
// a successful login. Every label and cell position below is fixed — there
// is no backend call involved, and none is needed, since this content never
// changes per user, tenant, or session.

const LABEL_CELLS: ReadonlyArray<{ cell: string; label: string }> = [
  { cell: 'A1', label: 'To' },
  { cell: 'A2', label: 'FROM' },
  { cell: 'A3', label: 'OrderNo' },
  { cell: 'A4', label: 'MOB' },
  { cell: 'A5', label: 'Date' },
];

// Each label cell's own value cell (where the user types the To/FROM/ARC/
// MOB/Date text), one column over — bordered like the label, but left
// editable since the user fills it in by hand.
const VALUE_CELLS: ReadonlyArray<string> = ['B1', 'B2', 'B3', 'B4', 'B5'];

// B3 shows the order's orderNumber once Create Inquiry has run once for this
// sheet; it is never typed in by hand, so it's locked from initialization
// like the label cells, unlike the other (user-editable) value cells. The
// numeric orderId a later Update call needs isn't shown here — it's kept in
// the workbook's hidden settings store (see writeOrderId/readOrderId) since
// it's an internal id, not something the user should see or edit.
export const ORDER_NUMBER_VALUE_CELL = 'B3';

// Workbook settings key for the hidden orderId (see ORDER_NUMBER_VALUE_CELL).
const ORDER_ID_SETTING_KEY = 'tanyo_order_id';

// B4 holds the phone number the user types next to the 'MOB' label.
export const MOB_VALUE_CELL = 'B4';

const TITLE_TEXT = 'Quotation';
const SHEET_NAME = 'Inquiry_Data';

// Shared with every service that writes to the sheet after protection is
// applied (category/model-number cells, product rows, images): protect()
// with only allowSelectLockedCells/allowSelectUnlockedCells blocks format
// changes, shapes and row-height writes even on unlocked cells, so callers
// must unprotect, write, then reprotect with these same options.
export const SHEET_PROTECTION_OPTIONS = {
  allowFormatCells: true,
  allowFormatRows: true,
  allowFormatColumns: true,
  allowInsertHyperlinks: true,
  allowEditObjects: true,
  allowSelectLockedCells: true,
  allowSelectUnlockedCells: true,
  allowInsertRows: true,
  allowDeleteRows: true,
};

export const TABLE_HEADER_ROW_INDEX = 5; // zero-based -> row 6
export const SRNO_COLUMN_INDEX = 0; // 'Sr.no' column below
export const CATEGORY_COLUMN_INDEX = 1; // 'Category' column below
export const MODEL_NUMBER_COLUMN_INDEX = 2; // 'Model Number' column below
export const PRODUCT_NAME_COLUMN_INDEX = 3; // 'Product Name' column below
export const IMAGE_COLUMN_INDEX = 4; // 'Image' column below
export const SIZE_COLUMN_INDEX = 5; // 'Size (W*H*D)' column below
export const DESCRIPTION_COLUMN_INDEX = 6; // 'Description' column below
export const RATE_COLUMN_INDEX = 7; // 'Rate (Per Piece)' column below
export const DISCOUNT_RATE_COLUMN_INDEX = 8; // 'After Dis. Rate ( Per pic)' column below
export const QTY_COLUMN_INDEX = 9; // 'Qty.' column below
export const FINAL_PRICE_COLUMN_INDEX = 10; // 'Final Price' column below
const TABLE_HEADERS: ReadonlyArray<string> = [
  'Sr.no',
  'Category',
  'Model Number',
  'Product Name',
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
const COLUMN_WIDTHS: ReadonlyArray<number> = [50, 150, 120, 150, 180, 110, 220, 100, 120, 60, 100];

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

export function toColumnLetter(index: number): string {
  let letter = '';
  let n = index + 1;
  while (n > 0) {
    const remainder = (n - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

// Spans the same rows as the To/FROM/ARC/MOB/Date labels, per the reference
// layout; its end column follows the table's last column (Final Price) so it
// keeps covering the whole table width if a column is ever added/removed.
const TITLE_RANGE = `C1:${toColumnLetter(FINAL_PRICE_COLUMN_INDEX)}5`;

// Rows reserved for data below the header before the Total/GST/Grand Total
// block, matching the reference layout (Total starts at header row + 6).
const FOOTER_GAP_ROWS = 5;
const FOOTER_LABEL_COLUMN_INDEX = QTY_COLUMN_INDEX; // same column as the 'Qty.' header
const FOOTER_VALUE_COLUMN_INDEX = FINAL_PRICE_COLUMN_INDEX; // same column as the 'Final Price' header
const TOTAL_LABEL = 'TOTAL';
const GST_LABEL = 'GST 18%';
const GRAND_TOTAL_LABEL = 'Grand Total';

// Writes the Total/GST/Grand Total footer below the table. The sheet allows
// manual row insert/delete (see SHEET_PROTECTION_OPTIONS), which physically
// shifts an existing footer away from the fixed TABLE_HEADER_ROW_INDEX
// offset; re-running this on the old fixed offset would then write a second,
// stray footer next to the shifted one. So the existing "Grand Total" label
// is looked up first and reused if present; only a sheet with no footer yet
// falls back to the fixed offset.
// Shared with readers that need to know where data rows end: row insert/
// delete shifts the footer away from its fixed offset (see below).
export async function findGrandTotalRowIndex(sheet: any, context: any): Promise<number> {
  const labelCol = toColumnLetter(FOOTER_LABEL_COLUMN_INDEX);

  const labelColumnRange = sheet.getRange(`${labelCol}:${labelCol}`);
  const existingGrandTotalCell = labelColumnRange.findOrNullObject(GRAND_TOTAL_LABEL, {
    completeMatch: true,
    matchCase: true,
  });
  existingGrandTotalCell.load(['rowIndex', 'isNullObject']);
  await context.sync();

  return existingGrandTotalCell.isNullObject
    ? TABLE_HEADER_ROW_INDEX + 1 + FOOTER_GAP_ROWS + 2
    : existingGrandTotalCell.rowIndex;
}

// Rejects negative (and non-whole) entries in the Qty column up front, with
// Excel's own Stop dialog, rather than relying on the Final Price formula or
// a later read to catch them.
function applyQuantityValidation(sheet: any, firstDataRowIndex: number, lastDataRowIndex: number): void {
  if (lastDataRowIndex < firstDataRowIndex) return;

  const qtyRange = sheet.getRangeByIndexes(
    firstDataRowIndex,
    QTY_COLUMN_INDEX,
    lastDataRowIndex - firstDataRowIndex + 1,
    1,
  );
  qtyRange.dataValidation.rule = {
    wholeNumber: {
      formula1: 0,
      operator: 'GreaterThanOrEqualTo',
    },
  };
  qtyRange.dataValidation.errorAlert = {
    message: 'Quantity cannot be negative or alphabetic.',
    title: 'Invalid quantity',
    style: 'Stop',
    showAlert: true,
  };
}

async function writeQuotationFooter(sheet: any, context: any): Promise<void> {
  const grandTotalRowIndex = await findGrandTotalRowIndex(sheet, context);
  const totalRowIndex = grandTotalRowIndex - 2;
  const gstRowIndex = grandTotalRowIndex - 1;

  applyQuantityValidation(sheet, TABLE_HEADER_ROW_INDEX + 1, totalRowIndex - 1);

  const totalLabelCell = sheet.getCell(totalRowIndex, FOOTER_LABEL_COLUMN_INDEX);
  totalLabelCell.values = [[TOTAL_LABEL]];
  totalLabelCell.format.font.bold = true;
  totalLabelCell.format.protection.locked = true;

  const footerValueColumn = toColumnLetter(FOOTER_VALUE_COLUMN_INDEX);

  const totalValueCell = sheet.getCell(totalRowIndex, FOOTER_VALUE_COLUMN_INDEX);
  totalValueCell.formulas = [[`=SUM(${footerValueColumn}7:${footerValueColumn}11)`]];
  totalValueCell.format.protection.locked = true;

  const gstLabelCell = sheet.getCell(gstRowIndex, FOOTER_LABEL_COLUMN_INDEX);
  gstLabelCell.values = [[GST_LABEL]];
  gstLabelCell.format.font.bold = true;
  gstLabelCell.format.protection.locked = true;

  const gstValueCell = sheet.getCell(gstRowIndex, FOOTER_VALUE_COLUMN_INDEX);
  gstValueCell.formulas = [
    [
      `=PRODUCT(${footerValueColumn}12,0.18)`,
    ],
  ];
  gstValueCell.format.protection.locked = true;

  const grandTotalLabelCell = sheet.getCell(grandTotalRowIndex, FOOTER_LABEL_COLUMN_INDEX);
  grandTotalLabelCell.values = [[GRAND_TOTAL_LABEL]];
  grandTotalLabelCell.format.font.bold = true;
  grandTotalLabelCell.format.protection.locked = true;

  const grandTotalValueCell = sheet.getCell(grandTotalRowIndex, FOOTER_VALUE_COLUMN_INDEX);
  grandTotalValueCell.formulas = [
    [
      `=SUM(${footerValueColumn}12,${footerValueColumn}13)`,
    ],
  ];
  grandTotalValueCell.format.font.bold = true;
  grandTotalValueCell.format.protection.locked = true;

  // Borders the whole table body (first data row through Grand Total) as one
  // continuous range, not just the written cells, so empty data rows show
  // gridlines too, and a row later inserted inside this range (Excel copies
  // the format of the row above on insert) picks up the same borders.
  const bodyRowCount = grandTotalRowIndex - (TABLE_HEADER_ROW_INDEX + 1) + 1;
  const bodyRange = sheet.getRangeByIndexes(TABLE_HEADER_ROW_INDEX + 1, 0, bodyRowCount, TABLE_HEADERS.length);
  applyGridBorders(bodyRange);
}

export async function writeQuotationHeader(): Promise<void> {
  await Excel.run(async (context: any) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.name = SHEET_NAME;

    // Re-running this (session restore, repeat login) must not fail against
    // an already-protected sheet from a prior run.
    sheet.protection.load('protected');
    await context.sync();
    if (sheet.protection.protected) {
      sheet.protection.unprotect();
    }

    // Start every session fully unlocked; the header ranges below are locked
    // again once they're written, leaving only the data-entry rows editable.
    const fullRange = sheet.getRange('A1:XFD1048576');
    fullRange.format.protection.locked = false;

    for (const { cell, label } of LABEL_CELLS) {
      const range = sheet.getRange(cell);
      range.values = [[label]];
      range.format.font.bold = true;
      range.format.verticalAlignment = 'Center';
      range.format.protection.locked = true;
      applyGridBorders(range);
    }

    for (const cell of VALUE_CELLS) {
      const range = sheet.getRange(cell);
      range.format.verticalAlignment = 'Center';
      if (cell === ORDER_NUMBER_VALUE_CELL) {
        range.format.protection.locked = true;
      }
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
    titleRange.format.protection.locked = true;
    applyGridBorders(titleRange);

    const headerRowRange = sheet.getRangeByIndexes(TABLE_HEADER_ROW_INDEX, 0, 1, TABLE_HEADERS.length);
    headerRowRange.values = [[...TABLE_HEADERS]];
    headerRowRange.format.font.bold = true;
    headerRowRange.format.horizontalAlignment = 'Center';
    headerRowRange.format.verticalAlignment = 'Center';
    headerRowRange.format.protection.locked = true;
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

    await writeQuotationFooter(sheet, context);

    sheet.protection.protect(SHEET_PROTECTION_OPTIONS);

    await context.sync();
  });
}

// Null when the sheet has never had a successful Create Inquiry: the caller
// uses that to decide between Create and Update. Read from the workbook's
// hidden settings store, not a cell, since the orderId itself is never shown
// to the user (see ORDER_NUMBER_VALUE_CELL).
export async function readOrderId(): Promise<number | null> {
  return Excel.run(async (context: any) => {
    const setting = context.workbook.settings.getItemOrNullObject(ORDER_ID_SETTING_KEY);
    setting.load(['value', 'isNullObject']);
    await context.sync();

    if (setting.isNullObject) return null;
    const orderId = Number(setting.value);
    return Number.isNaN(orderId) ? null : orderId;
  });
}

// Empty string when the user hasn't typed a MOB value yet.
export async function readMobileNumber(): Promise<string> {
  return Excel.run(async (context: any) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const cell = sheet.getRange(MOB_VALUE_CELL);
    cell.load('values');
    await context.sync();

    const value = cell.values?.[0]?.[0];
    return value === null || value === undefined ? '' : String(value).trim();
  });
}

// Stored in the workbook's hidden settings, not written to any cell — an
// internal id the user never sees or edits (see ORDER_NUMBER_VALUE_CELL).
export async function writeOrderId(orderId: number): Promise<void> {
  await Excel.run(async (context: any) => {
    context.workbook.settings.add(ORDER_ID_SETTING_KEY, orderId);
    await context.sync();
  });
}

// Shown to the user in place of the (hidden) orderId.
export async function writeOrderNumber(orderNumber: string): Promise<void> {
  await Excel.run(async (context: any) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.protection.load('protected');
    await context.sync();

    const wasProtected = !!sheet.protection.protected;
    if (wasProtected) {
      sheet.protection.unprotect();
    }

    sheet.getRange(ORDER_NUMBER_VALUE_CELL).values = [[orderNumber]];

    if (wasProtected) {
      sheet.protection.protect(SHEET_PROTECTION_OPTIONS);
    }
    await context.sync();
  });
}
