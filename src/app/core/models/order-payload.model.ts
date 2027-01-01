export interface OrderSetItemRequestDto {
  subjectId: number;
  categoryId: number;
  modelNo: string;
  productTitle: string;
  quantity: number;
  unitPrice: number;
  unitSalePrice: number;
  totalAmount: number;
  productImage: string | null;
  width: number;
  height: number;
  depth: number;
  comment: string | null;
  setName: string;
  AddOns: [];
  imageBase64: string | null;
}

export interface OrderRequestPayload {
  items: OrderSetItemRequestDto[];
  grossTotal: number;
  totalAmount: number;
  gstTaxAmount: number;
  phoneNumber: string;
}

// One row of the Inquiry_Data sheet, already resolved against the catalog
// (subjectId/subjectTypeId filled in) and carrying only the fields the order
// payload needs.
export interface QuotationRow {
  subjectId: number;
  categoryId: number;
  modelNo: string;
  productTitle: string;
  quantity: number;
  unitPrice: number;
  unitSalePrice: number;
  totalAmount: number;
  productImage: string | null;
  width: number;
  height: number;
  depth: number;
  comment: string | null;
  // Set only for a row whose model number has no catalog match (a new
  // product); base64 of the picture the user dropped into the row's Image
  // cell, or null when that row has none.
  imageBase64: string | null;
}

function toOrderSetItem(row: QuotationRow, setName: string): OrderSetItemRequestDto {
  return {
    subjectId: row.subjectId,
    categoryId: row.categoryId,
    modelNo: row.modelNo,
    productTitle: row.productTitle,
    quantity: row.quantity,
    unitPrice: row.unitPrice,
    unitSalePrice: row.unitSalePrice,
    totalAmount: row.totalAmount,
    productImage: row.productImage,
    width: row.width,
    height: row.height,
    depth: row.depth,
    comment: row.comment,
    setName,
    AddOns: [],
    imageBase64: row.imageBase64,
  };
}

export interface OrderTotals {
  total: number; // 'TOTAL' footer cell
  gst: number; // 'GST 18%' footer cell
  grandTotal: number; // 'Grand Total' footer cell
}

const SET_NAME = 'Sets';

export function buildOrderPayload(
  rows: readonly QuotationRow[],
  phoneNumber: string,
  totals: OrderTotals,
): OrderRequestPayload {
  const items = rows.map((row) => toOrderSetItem(row, SET_NAME));

  return {
    items,
    grossTotal: totals.total,
    totalAmount: totals.grandTotal,
    gstTaxAmount: totals.gst,
    phoneNumber,
  };
}
