export interface LoginCredentials {
  identifier: string; // email or mobile number
  password: string;
  captcha: string;
}

export interface TanyoUserInfo {
  username?: string;
  tenantId?: string;
  tenantName?: string;
  tenantLogo?: string;
  fullName?: string;
  role?: string;
}

export interface LoginResult extends TanyoUserInfo {
  success: boolean;
  sessionId?: string;
  expiresAt?: number;
  loginUserToken?: string;
  errorMessage?: string;
}

export interface StoredSession extends TanyoUserInfo {
  sessionId: string;
  expiresAt: number;
  loginUserToken: string;
}

export interface CaptchaSession {
  sessionId: string;
  captchaImage: string;
}
