import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { catchError, map, Observable, of, tap } from 'rxjs';
import { TANYO_API_BASE_URL } from '../api-config';
import { ProductCatalog } from '../models/product-catalog.model';

const CATALOG_STORAGE_KEY = 'tanyo_addin_catalog';

interface CatalogApiResponse {
  isError: boolean;
  result: string | null; // stringified JSON array of ProductCatalog
}

@Injectable({ providedIn: 'root' })
export class CatalogService {
  // Loaded once from localStorage at construction, then kept up to date in
  // memory, so category/model lookups never re-parse the stored JSON.
  private products: ProductCatalog[] | null = this.readFromStorage();

  constructor(private readonly http: HttpClient) {}

  // Fetches the full catalog once and caches it. Never throws: a failed
  // request or an unparseable response resolves to [] and leaves any
  // existing cache in place, so the caller never has to guard this call.
  fetchAndCache(loginUserToken: string): Observable<ProductCatalog[]> {
    const headers = new HttpHeaders({ Authorization: `Bearer ${loginUserToken}` });
    return this.http.get<CatalogApiResponse>(`${TANYO_API_BASE_URL}/Catalog/GetProductCatalog_V7`, { headers }).pipe(
      map((response) => this.parseResponse(response)),
      tap((products) => {
        if (products) {
          this.products = products;
          this.writeToStorage(products);
        }
      }),
      map((products) => products ?? []),
      catchError(() => of([])),
    );
  }

  // Call on logout: drops both the in-memory and persisted catalog.
  clear(): void {
    this.products = null;
    localStorage.removeItem(CATALOG_STORAGE_KEY);
  }

  getByCategory(categoryId: string): ProductCatalog[] {
    return (this.products ?? []).filter((product) => String(product.categoryId) === categoryId);
  }

  // The Category cell only ever holds the category's display text (see
  // CategoryCellWatcherService.applyCategoryToCell), so listing a row's model
  // numbers purely off the sheet must match on name instead of id.
  getByCategoryName(categoryName: string): ProductCatalog[] {
    return (this.products ?? []).filter((product) => product.categoryName === categoryName);
  }

  // The category itself always exists (it's picked from the category
  // dropdown); only the model number can be new. Used to fill in categoryId
  // for a row whose model number has no catalog match, by reading it off any
  // other product already in that same category.
  getCategoryIdByName(categoryName: string): number | undefined {
    return this.products?.find((product) => product.categoryName === categoryName)?.categoryId;
  }

  findByCategoryAndModel(categoryId: string, modelNo: string): ProductCatalog[] {
    return (this.products ?? []).filter(
      (product) => String(product.categoryId) === categoryId && product.modelNo === modelNo,
    );
  }

  // The Category cell only ever holds the category's display text (see
  // CategoryCellWatcherService.applyCategoryToCell), not its id, so a reader
  // working purely off sheet cells must match on name instead.
  findByCategoryNameAndModel(categoryName: string, modelNo: string): ProductCatalog[] {
    return (this.products ?? []).filter(
      (product) => product.categoryName === categoryName && product.modelNo === modelNo,
    );
  }

  private parseResponse(response: CatalogApiResponse): ProductCatalog[] | null {
    if (!response || response.isError || typeof response.result !== 'string') return null;
    try {
      const parsed = JSON.parse(response.result);
      return Array.isArray(parsed) ? (parsed as ProductCatalog[]) : null;
    } catch {
      return null;
    }
  }

  private readFromStorage(): ProductCatalog[] | null {
    const raw = localStorage.getItem(CATALOG_STORAGE_KEY);
    if (!raw) return null;
    try {
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? (parsed as ProductCatalog[]) : null;
    } catch {
      localStorage.removeItem(CATALOG_STORAGE_KEY);
      return null;
    }
  }

  private writeToStorage(products: ProductCatalog[]): void {
    try {
      localStorage.setItem(CATALOG_STORAGE_KEY, JSON.stringify(products));
    } catch {
      // Storage full/unavailable: keep the in-memory cache, skip persistence.
    }
  }
}
