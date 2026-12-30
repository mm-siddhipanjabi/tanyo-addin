import { ChangeDetectionStrategy, Component, EventEmitter, OnInit, Output, signal } from '@angular/core';
import { FormControl, FormGroup, NonNullableFormBuilder, ReactiveFormsModule, Validators } from '@angular/forms';
import { finalize } from 'rxjs';
import { AuthService } from '../services/auth.service';
import { CaptchaService } from '../services/captcha.service';
import { StoredSession } from '../models/login.model';

interface LoginFormControls {
  identifier: FormControl<string>;
  password: FormControl<string>;
  captcha: FormControl<string>;
}

@Component({
  selector: 'app-login',
  standalone: true,
  imports: [ReactiveFormsModule],
  templateUrl: './login.component.html',
  styleUrl: './login.component.css',
  changeDetection: ChangeDetectionStrategy.OnPush,
})
export class LoginComponent implements OnInit {
  @Output() loginSuccess = new EventEmitter<StoredSession>();

  readonly isPasswordVisible = signal(false);
  readonly isSubmitting = signal(false);
  readonly isCaptchaLoading = signal(false);
  readonly captchaImageUrl = signal<string | null>(null);
  readonly errorMessage = signal<string | null>(null);

  readonly form: FormGroup<LoginFormControls>;

  constructor(
    private readonly formBuilder: NonNullableFormBuilder,
    private readonly authService: AuthService,
    private readonly captchaService: CaptchaService,
  ) {
    this.form = this.formBuilder.group({
      identifier: ['', [Validators.required]],
      password: ['', [Validators.required, Validators.minLength(4)]],
      captcha: ['', [Validators.required]],
    });
  }

  ngOnInit(): void {
    this.loadCaptcha();
  }

  togglePasswordVisibility(): void {
    this.isPasswordVisible.update((visible) => !visible);
  }

  refreshCaptcha(): void {
    this.form.controls.captcha.reset('');
    this.loadCaptcha();
  }

  onSubmit(): void {
    if (this.form.invalid || this.isSubmitting() || this.isCaptchaLoading()) {
      this.form.markAllAsTouched();
      return;
    }

    this.errorMessage.set(null);
    this.isSubmitting.set(true);

    const { identifier, password, captcha } = this.form.getRawValue();

    this.authService
      .login({ identifier, password, captcha })
      .pipe(finalize(() => this.isSubmitting.set(false)))
      .subscribe((result) => {
        if (result.success && result.sessionId && result.expiresAt && result.loginUserToken) {
          this.loginSuccess.emit({
            sessionId: result.sessionId,
            expiresAt: result.expiresAt,
            loginUserToken: result.loginUserToken,
            username: result.username,
            tenantId: result.tenantId,
            tenantName: result.tenantName,
            tenantLogo: result.tenantLogo,
            fullName: result.fullName,
            role: result.role,
          });
        } else {
          this.errorMessage.set(result.errorMessage ?? 'Login failed. Please try again.');
          this.refreshCaptcha();
        }
      });
  }

  private loadCaptcha(): void {
    this.isCaptchaLoading.set(true);
    this.captchaImageUrl.set(null);

    this.captchaService
      .load()
      .pipe(finalize(() => this.isCaptchaLoading.set(false)))
      .subscribe({
        next: (session) => this.captchaImageUrl.set(session.captchaImage),
        error: () => this.errorMessage.set('Could not load the captcha. Please refresh and try again.'),
      });
  }
}
