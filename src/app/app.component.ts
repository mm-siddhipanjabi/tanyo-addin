import { Component, OnInit } from '@angular/core';
import { MessageService } from 'primeng/api';
import { ToastModule } from 'primeng/toast';
import { LoginComponent } from './features/login/components/login.component';
import { StoredSession } from './features/login/models/login.model';
import { DashboardComponent } from './features/dashboard/components/dashboard.component';
import { AuthService } from './features/login/services/auth.service';
import { CatalogService } from './core/services/catalog.service';
import { TenantImageService } from './core/services/tenant-image.service';
import { OrderService } from './core/services/order.service';
import { QuotationSheetReaderService } from './core/services/quotation-sheet-reader.service';
import { buildOrderPayload } from './core/models/order-payload.model';
import { readMobileNumber, readOrderId, writeOrderId, writeOrderNumber, writeQuotationHeader } from './core/excel-header';

const SESSION_STORAGE_KEY = 'tanyo_addin_session';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [LoginComponent, DashboardComponent, ToastModule],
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
    private readonly orderService: OrderService,
    private readonly quotationSheetReader: QuotationSheetReaderService,
    private readonly messageService: MessageService,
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

  async onCreateInquiry(): Promise<void> {
    if (!this.session) return;

    const { rows, totals } = await this.quotationSheetReader.readRows();
    if (rows.length === 0) return;

    // An orderId already in the sheet's OrderID cell means this sheet's
    // order was already created once, so this click edits that order
    // instead of creating a second one.
    const existingOrderId = await readOrderId();
    const phoneNumber = await readMobileNumber();

    const payload = buildOrderPayload(rows, phoneNumber, totals);

    const request$ = existingOrderId
      ? this.orderService.updateInquiry(this.session.loginUserToken, existingOrderId, payload)
      : this.orderService.createInquiry(this.session.loginUserToken, payload);

    request$.subscribe((response) => {
      if (response.isError) {
        this.messageService.add({
          severity: 'error',
          detail: response.message ?? `Failed to ${existingOrderId ? 'update' : 'create'} inquiry. Please try again.`,
        });
        return;
      }

      if (!existingOrderId && response.orderId !== undefined) {
        writeOrderId(response.orderId).catch((err) => console.error('Failed to write order id:', err));
      }
      if (!existingOrderId && response.orderNumber !== undefined) {
        writeOrderNumber(response.orderNumber).catch((err) => console.error('Failed to write order number:', err));
      }

      this.messageService.add({
        severity: 'success',
        detail: existingOrderId
          ? 'Inquiry updated successfully.'
          : 'Inquiry created successfully. Open a new sheet to create another order.',
      });
    });
  }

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
