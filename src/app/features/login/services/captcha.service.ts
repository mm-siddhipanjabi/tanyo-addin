import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { map, Observable } from 'rxjs';
import { CaptchaSession } from '../models/login.model';

interface CaptchaApiResponse {
  success: boolean;
  sessionId: string;
  captchaImage: string;
  message?: string;
}

@Injectable({ providedIn: 'root' })
export class CaptchaService {
  private sessionId: string | null = null;

  constructor(private readonly http: HttpClient) {}

  load(): Observable<CaptchaSession> {
    const headers = this.sessionId ? new HttpHeaders({ 'X-Addin-Session': this.sessionId }) : undefined;

    return this.http.get<CaptchaApiResponse>('/api/auth/captcha', { headers }).pipe(
      map((response) => {
        this.sessionId = response.sessionId;
        return { sessionId: response.sessionId, captchaImage: response.captchaImage };
      }),
    );
  }

  getSessionId(): string | null {
    return this.sessionId;
  }

  clearSession(): void {
    this.sessionId = null;
  }
}
