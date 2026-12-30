import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { catchError, map, Observable, of, tap } from 'rxjs';
import { TANYO_API_BASE_URL } from '../api-config';

// Same convention the Tanyo mobile app uses (src/app/shared/services/imageStore.service.ts):
// a bare product image filename only resolves to a real picture once joined
// as `${imageBaseURL}${filename}${imageAccessToken}`, both fetched once from
// /Auth/GetTenantConfiguration and cached for the session.
interface TenantConfigApiResponse {
  result?: {
    imageBaseURL?: string;
    imageAccessToken?: string;
  } | null;
}

@Injectable({ providedIn: 'root' })
export class TenantImageService {
  private imageBaseUrl: string | null = null;
  private imageAccessToken: string | null = null;

  constructor(private readonly http: HttpClient) {}

  fetchAndCacheConfig(loginUserToken: string): Observable<void> {
    const headers = new HttpHeaders({ Authorization: `Bearer ${loginUserToken}` });
    return this.http.get<TenantConfigApiResponse>(`${TANYO_API_BASE_URL}/Auth/GetTenantConfiguration`, { headers }).pipe(
      tap((response) => {
        this.imageBaseUrl = response?.result?.imageBaseURL ?? null;
        this.imageAccessToken = response?.result?.imageAccessToken ?? null;
      }),
      map(() => undefined),
      catchError(() => of(undefined)),
    );
  }

  clear(): void {
    this.imageBaseUrl = null;
    this.imageAccessToken = null;
  }

  private resolveImageUrl(filename: string | null | undefined): string | null {
    if (!filename || !this.imageBaseUrl) return null;
    return `${this.imageBaseUrl}${filename}${this.imageAccessToken ?? ''}`;
  }

  // Downloads the resolved image and returns it as a bare base64 string
  // (no "data:...;base64," prefix), the form Office.js shapes.addImage wants.
  // Returns null — never throws — on a missing config or a failed request;
  // the caller falls back to writing the row's text fields with no picture.
  async fetchImageAsBase64(filename: string | null | undefined): Promise<string | null> {
    const url = this.resolveImageUrl(filename);
    if (!url) return null;

    try {
      // Routed through this app's own server (server/server.js), not
      // fetched directly: the image host doesn't send CORS headers, so a
      // same-origin request is the only way the browser can read the bytes.
      const response = await fetch(`/api/images/proxy?url=${encodeURIComponent(url)}`);
      if (!response.ok) return null;

      const blob = await response.blob();
      const dataUrl = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onloadend = () => resolve(reader.result as string);
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(blob);
      });

      return dataUrl.split(',')[1] ?? null;
    } catch {
      return null;
    }
  }
}
