import { Component, OnInit } from '@angular/core';
import { LoginComponent } from './features/login/components/login.component';
import { StoredSession } from './features/login/models/login.model';
import { DashboardComponent } from './features/dashboard/components/dashboard.component';
import { AuthService } from './features/login/services/auth.service';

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

  constructor(private readonly authService: AuthService) {}

  ngOnInit(): void {
    const stored = this.readStoredSession();
    if (stored && stored.expiresAt > Date.now()) {
      console.log('Restoring session from localStorage, expires at:', new Date(stored.expiresAt).toISOString());
      this.isAuthenticated = true;
      this.session = stored;
    } else if (stored) {
      console.log('Stored session has expired, clearing it.');
      localStorage.removeItem(SESSION_STORAGE_KEY);
    }
  }

  onLoginSuccess(session: StoredSession): void {
    this.isAuthenticated = true;
    this.session = session;
    localStorage.setItem(SESSION_STORAGE_KEY, JSON.stringify(session));
  }

  onCreateInquiry(): void {
    console.log('Create Inquiries clicked.');
  }

  onLogout(): void {
    const sessionId = this.session?.sessionId;
    this.isAuthenticated = false;
    this.session = null;
    localStorage.removeItem(SESSION_STORAGE_KEY);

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
