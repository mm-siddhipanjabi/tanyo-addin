// Matches the shape of one item returned by GetProductCatalog_V7 (confirmed
// against a real response). Only the fields this app actually uses are
// declared; the API returns more.
export interface ProductCatalog {
  readonly productId: number;
  readonly productTitle?: string;
  readonly modelNo: string;
  readonly categoryId: number;
  readonly categoryName?: string;
  readonly productImage?: string | null;
  readonly originalPrice?: number;
  readonly salesPrice?: number;
  readonly width?: number;
  readonly height?: number;
  readonly depth?: number;
  readonly description?: string | null;
  readonly subjectTypeId?: number;
}
