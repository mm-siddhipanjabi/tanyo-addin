import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { catchError, map, Observable, of } from 'rxjs';
import { TANYO_API_BASE_URL } from '../api-config';
import { CategoryOption } from '../models/category-option.model';

interface CategoryApiItem {
  text: string;
  value: number;
}

interface CategoryApiResponse {
  isError: boolean;
  result: CategoryApiItem[] | null;
}

@Injectable({ providedIn: 'root' })
export class CategoryService {
  constructor(private readonly http: HttpClient) {}

  // No caching: every call re-fetches, as required for each category-cell focus.
  getAllCategories(loginUserToken: string): Observable<CategoryOption[]> {
    const headers = new HttpHeaders({ Authorization: `Bearer ${loginUserToken}` });
    return this.http.get<CategoryApiResponse>(`${TANYO_API_BASE_URL}/Category/GetCategory`, { headers }).pipe(
      map((response) =>
        response.isError || !response.result
          ? []
          : response.result.map((item) => ({ text: item.text, value: String(item.value) })),
      ),
      catchError(() => of([])),
    );
  }
}
