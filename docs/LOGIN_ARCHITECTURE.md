# Login & Auth Proxy — How It Works

This document explains the login feature and the backend-for-frontend (BFF)
proxy built to support it, file by file.

## Why there's a proxy server at all

The real Tanyo backend (`https://devapp.tanyo.in`) is a classic cookie +
anti-forgery-token ASP.NET MVC site — not a JSON API. It won't answer
cross-origin requests from the browser, it expects an
`__RequestVerificationToken` on every login POST, and it signals
success/failure via an HTTP redirect, not a JSON body.

Because of that, the Angular app can never call Tanyo directly. Instead, a
small Node server (`server/server.js`) sits in between: it talks to Tanyo on
the app's behalf, keeps the real cookies and CSRF token server-side, and
exposes a small same-origin JSON API (`/api/auth/*`) that Angular calls
instead. This pattern is usually called a BFF (backend-for-frontend).

## Request flow, end to end

1. The login screen loads → calls `GET /api/auth/captcha`.
2. The proxy fetches Tanyo's real login page, scrapes the anti-forgery
   token, fetches a CAPTCHA image, and returns the image (as a base64 data
   URI) plus an opaque `X-Addin-Session` id that identifies this
   in-progress login on the proxy.
3. The user submits the form → Angular calls `POST /api/auth/login` with
   the credentials and that same session id.
4. The proxy POSTs the credentials + CSRF token to Tanyo's real
   `/Account/Login`. A redirect away from the login page means success; Tanyo
   also sets real auth cookies at this point, which the proxy keeps —
   the browser never sees them.
5. On success, the proxy decodes Tanyo's `LoginUserToken` JWT (one of the
   cookies Tanyo set) just to read the claims it already contains — token
   expiry, tenant id/name/logo, the user's full name and role. It does **not**
   verify the JWT's signature, because it never uses the token to authorize
   anything; real authorization still happens via the actual cookies Tanyo
   issued, which Tanyo checks on its own side.
6. The proxy replies to Angular with `{ success, username, expiresAt,
   tenantId, tenantName, tenantLogo, fullName, role }`. Angular stores this
   in `localStorage` so a page reload doesn't bounce back to the login
   screen — the stored `expiresAt` is compared against `Date.now()` on
   startup, with no server round-trip needed.
7. Logging out calls `POST /api/auth/logout`, which deletes the session
   from the proxy's in-memory store; the Angular app clears its own
   `localStorage` entry immediately, regardless of whether that call
   succeeds.

## File-by-file

### Proxy server

- **`server/server.js`** — the whole BFF. Key pieces inside it:
  - `sessions` (a `Map`) — in-memory store of every in-progress or
    completed login, keyed by a random `X-Addin-Session` id. Each entry
    holds the cookie jar, CSRF token, auth state, and expiry.
  - `getOrCreateSession` / `getSessionFromRequest` — look up a session by
    its id. Both only slide the "pre-login" 30-minute TTL forward; once a
    session is authenticated, its expiry is governed solely by the real
    Tanyo token (set once, right after login) and is never reset by these
    functions.
  - `tanyoRequest` — a small raw HTTPS client for talking to
    `devapp.tanyo.in`.
  - `fetchLoginCaptchaServer` — GETs the login page (for the CSRF token)
    and the CAPTCHA image.
  - `loginToTanyoServer` — POSTs the credentials, decides success/failure
    from the redirect, and on success decodes the JWT claims described
    above.
  - `decodeJwtPayload` — base64-decodes a JWT's payload segment. No
    signature check, by design (see step 5 above).
  - `extractTanyoLoginError` — pulls a human-readable error out of Tanyo's
    HTML/toast header when login fails.
  - `handleRequest` — routes `/api/auth/captcha`, `/api/auth/login`,
    `/api/auth/logout`, and (in production, when a build exists) serves the
    built Angular app as static files with SPA fallback.

- **`proxy.conf.json`** — tells `ng serve` to forward any `/api/*` request to
  the proxy on `http://localhost:3001`, so in development the browser only
  ever talks to one origin (`localhost:4200`) and never needs CORS at all.

- **`scripts/serve.js`** — the `npm run dev-server` entry point. Makes sure
  the Office Add-in dev certificate exists (skipping the check if it's
  already on disk, to avoid re-triggering a Windows trust prompt every
  run), then starts the proxy (port 3001) and `ng serve --ssl` (port 4200)
  side by side, shutting both down together.

- **`Dockerfile`** — production build. Stage 1 builds the Angular app;
  stage 2 is just the proxy (`node server/server.js`), which also serves
  the Angular build's static files — one process, one container, no nginx.

### Angular app — login feature (`src/app/features/login/`)

- **`models/login.model.ts`** — shared types:
  - `LoginCredentials` — what the form submits.
  - `TanyoUserInfo` — the tenant/user fields that come back from a
    successful login (`username`, `tenantId`, `tenantName`, `tenantLogo`,
    `fullName`, `role`).
  - `LoginResult` — `TanyoUserInfo` plus `success`, `sessionId`,
    `expiresAt`, `errorMessage`.
  - `StoredSession` — `TanyoUserInfo` plus the required `sessionId` and
    `expiresAt` — this is exactly what gets JSON-stringified into
    `localStorage`.
  - `CaptchaSession` — what the captcha endpoint returns.

- **`services/captcha.service.ts`** — calls `GET /api/auth/captcha`, remembers
  the `X-Addin-Session` id it gets back so later calls (login, a captcha
  refresh) can reuse it.

- **`services/auth.service.ts`** — calls `POST /api/auth/login` (using the
  session id from `CaptchaService`) and `POST /api/auth/logout`. Maps the
  raw HTTP response onto `LoginResult`.

- **`components/login.component.ts/.html/.css`** — the login form itself:
  identifier/password/CAPTCHA fields, show/hide password, CAPTCHA image +
  refresh. State (`isSubmitting`, `isCaptchaLoading`, `captchaImageUrl`,
  `errorMessage`, `isPasswordVisible`) is held in Angular **signals**, which
  matters because the component uses `ChangeDetectionStrategy.OnPush` —
  without signals, a value set inside an `HttpClient` subscribe callback
  wouldn't re-render the view until some unrelated template event fired.
  On success it emits a `StoredSession` via the `loginSuccess` output.

### Angular app — dashboard feature (`src/app/features/dashboard/`)

- **`components/dashboard.component.ts/.html/.css`** — the screen shown
  right after login. Takes the current `StoredSession` as an `@Input`,
  shows the tenant logo/name and the user's name, and has two outputs:
  `createInquiry` (the "Create Inquiries" button — a stub for now, since
  "Inquiry" = "Order" in Tanyo's domain and that flow isn't built yet) and
  `logout`.

### App shell

- **`src/app/app.component.ts/.html`** — the root component. Decides
  whether to show `<app-login>` or `<app-dashboard>` based on
  `isAuthenticated`. On startup, reads any `StoredSession` back out of
  `localStorage` and restores the logged-in view if `expiresAt` hasn't
  passed yet; otherwise clears it and shows the login screen. Handles
  `onLoginSuccess` (store the session, flip `isAuthenticated`) and
  `onLogout` (clear local state immediately, fire `AuthService.logout` in
  the background).

- **`src/app/app.config.ts`** — registers `provideHttpClient()` so
  `HttpClient` is available for injection throughout the app.

## Things worth knowing if you extend this

- **A client-side `expiresAt` check is not a security boundary.** Anyone
  could edit `localStorage` to fake a later expiry and skip the login
  screen in the UI — but that can't grant real access, because every actual
  call to Tanyo still goes through the proxy's own server-side cookie jar,
  which Tanyo validates independently.
- **Don't let a future authenticated endpoint call `getSessionFromRequest`
  or `getOrCreateSession` expecting it to "refresh" the session's expiry.**
  By design, those functions never touch `expiresAt` once a session is
  authenticated — that value should only ever come from the real Tanyo
  token.
- **Avoid reintroducing debug logging of the raw Tanyo response** (headers,
  body) in `loginToTanyoServer` — it was removed because it printed real
  auth cookies and tokens in plaintext to the server's stdout.
