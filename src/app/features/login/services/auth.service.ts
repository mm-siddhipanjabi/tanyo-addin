import { HttpClient, HttpHeaders } from '@angular/common/http';
import { Injectable } from '@angular/core';
import { catchError, map, Observable, of } from 'rxjs';
import { LoginCredentials, LoginResult } from '../models/login.model';
import { CaptchaService } from './captcha.service';

interface LoginApiResponse {
  success: boolean;
  username?: string;
  expiresAt?: number;
  loginUserToken?: string;
  tenantId?: string;
  tenantName?: string;
  tenantLogo?: string;
  fullName?: string;
  role?: string;
  message?: string;
}

@Injectable({ providedIn: 'root' })
export class AuthService {
  constructor(
    private readonly http: HttpClient,
    private readonly captchaService: CaptchaService,
  ) {}

  login(credentials: LoginCredentials): Observable<LoginResult> {
    const sessionId = this.captchaService.getSessionId();
    if (!sessionId) {
      return of({ success: false, errorMessage: 'Captcha has not loaded yet. Please wait and try again.' });
    }

    const headers = new HttpHeaders({ 'X-Addin-Session': sessionId });
    const body = {
      username: credentials.identifier,
      password: credentials.password,
      captchaCode: credentials.captcha,
    };

    return this.http.post<LoginApiResponse>('/api/auth/login', body, { headers }).pipe(
      map((response) => {
        return {
          success: response.success,
          sessionId,
          username: response.username,
          expiresAt: response.expiresAt,
          loginUserToken: response.loginUserToken,
          tenantId: response.tenantId,
          tenantName: response.tenantName,
          tenantLogo: response.tenantLogo,
          fullName: response.fullName,
          role: response.role,
          errorMessage: response.success ? undefined : response.message ?? 'Login failed. Please try again.',
        };
      }),
      catchError((error) => {
        const errorMessage = error?.error?.message ?? error?.message ?? 'Unable to reach the server. Please try again.';
        return of({ success: false, errorMessage });
      }),
    );
  }

  logout(sessionId: string): Observable<void> {
    const headers = new HttpHeaders({ 'X-Addin-Session': sessionId });
    return this.http.post<void>('/api/auth/logout', {}, { headers }).pipe(
      map(() => undefined),
      catchError(() => of(undefined)),
    );
  }
}
