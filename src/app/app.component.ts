import { Component, OnInit } from '@angular/core';
import { LoginComponent } from './features/login/components/login.component';
import { StoredSession } from './features/login/models/login.model';
import { DashboardComponent } from './features/dashboard/components/dashboard.component';
import { AuthService } from './features/login/services/auth.service';
import { CatalogService } from './core/services/catalog.service';
import { TenantImageService } from './core/services/tenant-image.service';
import { writeQuotationHeader } from './core/excel-header';

const SESSION_STORAGE_KEY = 'tanyo_addin_session';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [LoginComponent, DashboardComponent],
  templateUrl: './app.component.html',
  styleUrl: './app.component.css',
})
export class AppComponent implements OnInit {
  isAuthenticated = false;
  session: StoredSession | null = null;

  constructor(
    private readonly authService: AuthService,
    private readonly catalogService: CatalogService,
    private readonly tenantImageService: TenantImageService,
  ) {}

  ngOnInit(): void {
    const stored = this.readStoredSession();
    if (stored && stored.expiresAt > Date.now()) {
      this.isAuthenticated = true;
      this.session = stored;

      // The catalog is cached in localStorage and survives a reload; the
      // tenant's image config is in-memory only (see TenantImageService),
      // so a restored session needs its own fetch to resolve images again.
      this.tenantImageService.fetchAndCacheConfig(stored.loginUserToken).subscribe();

      writeQuotationHeader().catch((err) => console.error('Failed to write quotation header:', err));
    } else if (stored) {
      localStorage.removeItem(SESSION_STORAGE_KEY);
    }
  }

  onLoginSuccess(session: StoredSession): void {
    this.isAuthenticated = true;
    this.session = session;
    localStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(session));

    // Fire-and-forget: a failed/slow catalog or image-config fetch must
    // never block login.
    this.catalogService.fetchAndCache(session.loginUserToken).subscribe();
    this.tenantImageService.fetchAndCacheConfig(session.loginUserToken).subscribe();

    writeQuotationHeader().catch((err) => console.error('Failed to write quotation header:', err));
  }

  onCreateInquiry(): void {}

  onLogout(): void {
    const sessionId = this.session?.sessionId;
    this.isAuthenticated = false;
    this.session = null;
    localStorage.removeItem(SESSION_STORAGE_KEY);
    this.catalogService.clear();
    this.tenantImageService.clear();

    if (sessionId) {
      this.authService.logout(sessionId).subscribe();
    }
  }

  private readStoredSession(): StoredSession | null {
    const raw = localStorage.getItem(SESSION_STORAGE_KEY);
    if (!raw) return null;
    try {
      return JSON.parse(raw) as StoredSession;
    } catch (e) {
      localStorage.removeItem(SESSION_STORAGE_KEY);
      return null;
    }
  }
}
