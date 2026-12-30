import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { TestBed } from '@angular/core/testing';
import { TANYO_API_BASE_URL } from '../api-config';
import { ProductCatalog } from '../models/product-catalog.model';
import { CatalogService } from './catalog.service';

const CATALOG_URL = `${TANYO_API_BASE_URL}/Catalog/GetProductCatalog_V7`;
const CATALOG_STORAGE_KEY = 'tanyo_addin_catalog';

describe('CatalogService', () => {
  let service: CatalogService;
  let httpMock: HttpTestingController;

  beforeEach(() => {
    localStorage.removeItem(CATALOG_STORAGE_KEY);
    TestBed.configureTestingModule({ imports: [HttpClientTestingModule] });
    service = TestBed.inject(CatalogService);
    httpMock = TestBed.inject(HttpTestingController);
  });

  afterEach(() => {
    httpMock.verify();
    localStorage.removeItem(CATALOG_STORAGE_KEY);
  });

  it('parses a valid stringified result and caches it', (done) => {
    const products: ProductCatalog[] = [{ productId: 1, categoryId: 10, modelNo: 'A' }];

    service.fetchAndCache('token').subscribe((result) => {
      expect(result).toEqual(products);
      expect(localStorage.getItem(CATALOG_STORAGE_KEY)).toBe(JSON.stringify(products));
      done();
    });

    httpMock.expectOne(CATALOG_URL).flush({ isError: false, result: JSON.stringify(products) });
  });

  it('falls back to an empty list, without throwing, when result is not valid JSON', (done) => {
    service.fetchAndCache('token').subscribe((result) => {
      expect(result).toEqual([]);
      expect(localStorage.getItem(CATALOG_STORAGE_KEY)).toBeNull();
      done();
    });

    httpMock.expectOne(CATALOG_URL).flush({ isError: false, result: '{not valid json' });
  });

  it('falls back to an empty list when the API reports isError', (done) => {
    service.fetchAndCache('token').subscribe((result) => {
      expect(result).toEqual([]);
      done();
    });

    httpMock.expectOne(CATALOG_URL).flush({ isError: true, result: null });
  });

  it('falls back to an empty list, without throwing, when the request fails', (done) => {
    service.fetchAndCache('token').subscribe((result) => {
      expect(result).toEqual([]);
      done();
    });

    httpMock.expectOne(CATALOG_URL).error(new ProgressEvent('network error'));
  });

  it('filters by category and looks up by category + model number from the in-memory cache', (done) => {
    const products: ProductCatalog[] = [
      { productId: 1, categoryId: 10, modelNo: 'A' },
      { productId: 2, categoryId: 10, modelNo: 'B' },
      { productId: 3, categoryId: 20, modelNo: 'C' },
    ];

    service.fetchAndCache('token').subscribe(() => {
      expect(service.getByCategory('10').map((p) => p.modelNo)).toEqual(['A', 'B']);
      expect(service.getByCategory('20').map((p) => p.modelNo)).toEqual(['C']);
      expect(service.getByCategory('999')).toEqual([]);

      expect(service.findByCategoryAndModel('10', 'B')).toEqual([products[1]]);
      expect(service.findByCategoryAndModel('10', 'does-not-exist')).toEqual([]);
      done();
    });

    httpMock.expectOne(CATALOG_URL).flush({ isError: false, result: JSON.stringify(products) });
  });

  it('clears the in-memory and persisted catalog', (done) => {
    const products: ProductCatalog[] = [{ productId: 1, categoryId: 10, modelNo: 'A' }];

    service.fetchAndCache('token').subscribe(() => {
      service.clear();
      expect(service.getByCategory('10')).toEqual([]);
      expect(localStorage.getItem(CATALOG_STORAGE_KEY)).toBeNull();
      done();
    });

    httpMock.expectOne(CATALOG_URL).flush({ isError: false, result: JSON.stringify(products) });
  });
});
