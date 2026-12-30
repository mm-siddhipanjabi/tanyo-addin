// Backend-for-frontend for the login screen: the real Tanyo site is a
// cookie + anti-forgery-token based MVC app, not a JSON API, and will not
// answer cross-origin calls from the add-in. This server logs in to Tanyo
// on the browser's behalf, keeping the cookie jar and CSRF token server
// side, and exposes a small same-origin JSON API instead. In production it
// also serves the built Angular app, so one process is all that is needed.
const httpsLib = require('https');
const httpLib = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const PORT = process.env.PORT || 3000;
const TANYO_ORIGIN = (process.env.TANYO_ORIGIN || 'https://devapp.tanyo.in').replace(/\/+$/, '');
const TANYO_HOSTNAME = new URL(TANYO_ORIGIN).hostname;
const TANYO_USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36';
const UPSTREAM_TIMEOUT_MS = 15000;
const MAX_BODY_BYTES = 64 * 1024;
const SESSION_TTL_MS = 30 * 60 * 1000; // 30 minutes

const STATIC_ROOT = path.join(__dirname, '..', 'dist', 'tanyo-app', 'browser');
const SERVE_STATIC = fs.existsSync(STATIC_ROOT);

const MIME_TYPES = {
  '.html': 'text/html; charset=UTF-8',
  '.css': 'text/css; charset=UTF-8',
  '.js': 'application/javascript; charset=UTF-8',
  '.json': 'application/json; charset=UTF-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
};

// In-memory store mapping add-in session ID -> Tanyo cookie jar & login state
const sessions = new Map();

function pruneExpiredSessions() {
  const now = Date.now();
  for (const [id, session] of sessions.entries()) {
    if (session.expiresAt <= now) {
      sessions.delete(id);
    }
  }
}

setInterval(pruneExpiredSessions, 5 * 60 * 1000).unref();

function getOrCreateSession(sessionId) {
  pruneExpiredSessions();
  if (sessionId && sessions.has(sessionId)) {
    const existing = sessions.get(sessionId);
    // Only slide the pre-login TTL forward; an authenticated session's expiry
    // is governed by the real Tanyo token, not this timer.
    if (!existing.authenticated) {
      existing.expiresAt = Date.now() + SESSION_TTL_MS;
    }
    return existing;
  }
  const id = crypto.randomBytes(32).toString('hex');
  const session = {
    id,
    loginCookies: new Map(),
    authCookies: new Map(),
    verificationToken: null,
    authenticated: false,
    username: null,
    expiresAt: Date.now() + SESSION_TTL_MS,
  };
  sessions.set(id, session);
  return session;
}

function getSessionFromRequest(req) {
  const sessionId = req.headers['x-addin-session'];
  if (!sessionId || typeof sessionId !== 'string') return null;
  const session = sessions.get(sessionId);
  if (!session || session.expiresAt <= Date.now()) {
    if (session) sessions.delete(sessionId);
    return null;
  }
  // Only slide the pre-login TTL forward; an authenticated session's expiry
  // is governed by the real Tanyo token, not this timer.
  if (!session.authenticated) {
    session.expiresAt = Date.now() + SESSION_TTL_MS;
  }
  return session;
}

// Cookie helpers
function mergeSetCookies(setCookieHeaders, cookieMap) {
  if (!setCookieHeaders) return;
  const list = Array.isArray(setCookieHeaders) ? setCookieHeaders : [setCookieHeaders];
  for (const header of list) {
    const parts = header.split(';');
    const nameValue = parts[0];
    const eqIdx = nameValue.indexOf('=');
    if (eqIdx <= 0) continue;
    const name = nameValue.slice(0, eqIdx).trim();
    const value = nameValue.slice(eqIdx + 1).trim();
    const expired = parts.some((p) => /expires=Thu, 01 Jan 1970/i.test(p) || /max-age=0/i.test(p));
    if (!value || expired) {
      cookieMap.delete(name);
    } else {
      cookieMap.set(name, value);
    }
  }
}

function formatCookieHeader(cookieMap) {
  return Array.from(cookieMap.entries())
    .map(([k, v]) => `${k}=${v}`)
    .join('; ');
}

// Generic HTTPS request helper returning { statusCode, headers, bodyBuffer }
function tanyoRequest({ path: reqPath, method = 'GET', headers = {}, body = null }) {
  return new Promise((resolve, reject) => {
    const reqHeaders = {
      'User-Agent': TANYO_USER_AGENT,
      ...headers,
    };
    if (body !== null) {
      reqHeaders['Content-Length'] = Buffer.byteLength(body);
    }

    const req = httpsLib.request(
      {
        hostname: TANYO_HOSTNAME,
        port: 443,
        path: reqPath,
        method,
        headers: reqHeaders,
      },
      (res) => {
        const chunks = [];
        res.on('data', (chunk) => chunks.push(chunk));
        res.on('end', () => {
          resolve({
            statusCode: res.statusCode || 0,
            headers: res.headers,
            bodyBuffer: Buffer.concat(chunks),
          });
        });
      },
    );

    req.setTimeout(UPSTREAM_TIMEOUT_MS, () => {
      req.destroy(new Error('Request to Tanyo timed out.'));
    });
    req.on('error', reject);
    if (body !== null) req.write(body);
    req.end();
  });
}

// Fetches an arbitrary image URL server-side and returns its raw bytes.
// Restricted to Tanyo's own domains over https — this must not become an
// open proxy for any URL a caller supplies. Product images are served from
// Azure Blob Storage (e.g. tanyocrm.blob.core.windows.net), not tanyo.in.
const ALLOWED_IMAGE_HOST_SUFFIXES = ['.tanyo.in', '.blob.core.windows.net'];

function isAllowedImageHost(url) {
  if (url.protocol !== 'https:') return false;
  const hostname = url.hostname.toLowerCase();
  return ALLOWED_IMAGE_HOST_SUFFIXES.some((suffix) => hostname === suffix.slice(1) || hostname.endsWith(suffix));
}

function fetchImageBytes(url) {
  return new Promise((resolve, reject) => {
    const req = httpsLib.get(url, { headers: { 'User-Agent': TANYO_USER_AGENT } }, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => {
        resolve({
          statusCode: res.statusCode || 0,
          contentType: res.headers['content-type'] || 'application/octet-stream',
          bodyBuffer: Buffer.concat(chunks),
        });
      });
    });

    req.setTimeout(UPSTREAM_TIMEOUT_MS, () => {
      req.destroy(new Error('Image request timed out.'));
    });
    req.on('error', reject);
  });
}

// Reads the claims out of a JWT's payload without verifying its signature.
// We only use this to read info Tanyo already put there (expiry, tenant,
// user name); actual authorization against Tanyo always goes through the
// real HttpOnly cookies.
function decodeJwtPayload(token) {
  try {
    const payloadSegment = token.split('.')[1];
    const normalized = payloadSegment.replace(/-/g, '+').replace(/_/g, '/');
    const padded = normalized.padEnd(normalized.length + ((4 - (normalized.length % 4)) % 4), '=');
    return JSON.parse(Buffer.from(padded, 'base64').toString('utf8'));
  } catch (e) {
    return null;
  }
}

function sendJson(res, statusCode, data) {
  res.writeHead(statusCode, { 'Content-Type': 'application/json; charset=UTF-8' });
  res.end(JSON.stringify(data));
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > MAX_BODY_BYTES) {
        reject(Object.assign(new Error('Request body too large.'), { statusCode: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf8')));
      } catch (e) {
        reject(Object.assign(new Error('Invalid JSON body.'), { statusCode: 400 }));
      }
    });
    req.on('error', reject);
  });
}

function extractTanyoLoginError(headers, html) {
  const toastHeader = headers['x-ntoastnotify-messages'];
  if (toastHeader) {
    try {
      const parsed = JSON.parse(toastHeader);
      if (Array.isArray(parsed) && parsed.length > 0 && parsed[0].message) {
        return String(parsed[0].message);
      }
    } catch (e) {
      // Ignore malformed header
    }
  }

  const summaryMatch = html.match(/<div[^>]*class=["'][^"']*validation-summary-errors[^"']*["'][^>]*>([\s\S]*?)<\/div>/i);
  if (summaryMatch) {
    const text = summaryMatch[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (text) return text;
  }

  const fieldErrorMatch = html.match(/<span[^>]*class=["'][^"']*field-validation-error[^"']*["'][^>]*>([\s\S]*?)<\/span>/i);
  if (fieldErrorMatch) {
    const text = fieldErrorMatch[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (text) return text;
  }

  return 'Login failed. Please verify your credentials and CAPTCHA code.';
}

// Fetch Tanyo login page + CAPTCHA image for user authentication
async function fetchLoginCaptchaServer(sessionId) {
  const session = getOrCreateSession(sessionId);
  session.loginCookies = new Map();
  session.verificationToken = null;

  const loginRes = await tanyoRequest({ path: '/Account/Login', method: 'GET' });
  if (loginRes.statusCode !== 200) {
    throw new Error(`Tanyo login page returned status ${loginRes.statusCode}.`);
  }

  mergeSetCookies(loginRes.headers['set-cookie'], session.loginCookies);
  const loginHtml = loginRes.bodyBuffer.toString('utf8');

  const tokenMatch =
    loginHtml.match(/<input[^>]*name=["']__RequestVerificationToken["'][^>]*value=["']([^"']+)["']/i) ||
    loginHtml.match(/<input[^>]*value=["']([^"']+)["'][^>]*name=["']__RequestVerificationToken["']/i);

  if (!tokenMatch) {
    throw new Error('Could not obtain anti-forgery token from Tanyo login page.');
  }
  session.verificationToken = tokenMatch[1];

  const captchaRes = await tanyoRequest({
    path: `/Captcha/Generate?${Date.now()}`,
    method: 'GET',
    headers: {
      Cookie: formatCookieHeader(session.loginCookies),
      Referer: `${TANYO_ORIGIN}/Account/Login`,
    },
  });

  if (captchaRes.statusCode !== 200) {
    throw new Error(`Tanyo CAPTCHA endpoint returned status ${captchaRes.statusCode}.`);
  }

  mergeSetCookies(captchaRes.headers['set-cookie'], session.loginCookies);
  const contentType = captchaRes.headers['content-type'] || 'image/png';
  const base64 = captchaRes.bodyBuffer.toString('base64');

  return {
    sessionId: session.id,
    captchaImage: `data:${contentType};base64,${base64}`,
  };
}

// Submit user credentials + CAPTCHA to Tanyo and store resulting auth cookies
async function loginToTanyoServer(session, { username, password, captchaCode }) {
  if (!session || !session.verificationToken) {
    return {
      statusCode: 400,
      body: { success: false, message: 'Login session expired. Please refresh the CAPTCHA and try again.' },
    };
  }

  const formBody = new URLSearchParams({
    Username: username,
    Password: password,
    CaptchaCode: captchaCode,
    __RequestVerificationToken: session.verificationToken,
  }).toString();

  const res = await tanyoRequest({
    path: '/Account/Login',
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      Cookie: formatCookieHeader(session.loginCookies),
      Origin: TANYO_ORIGIN,
      Referer: `${TANYO_ORIGIN}/Account/Login`,
    },
    body: formBody,
  });

  const nextCookies = new Map(session.loginCookies);
  mergeSetCookies(res.headers['set-cookie'], nextCookies);

  const location = res.headers.location || '';
  const isRedirectSuccess = (res.statusCode === 302 || res.statusCode === 301) && !/\/Account\/Login/i.test(location);

  if (isRedirectSuccess) {
    session.authCookies = nextCookies;
    session.authenticated = true;
    session.username = username;
    session.loginCookies = new Map();
    session.verificationToken = null;

    const loginUserToken = nextCookies.get('LoginUserToken');
    const claims = loginUserToken ? decodeJwtPayload(loginUserToken) : null;
    const tokenExpiresAt = claims && typeof claims.exp === 'number' ? claims.exp * 1000 : null;

    if (tokenExpiresAt) {
      session.expiresAt = tokenExpiresAt;
    }

    const tenant = claims
      ? {
          tenantId: claims.TenantID,
          tenantName: claims.TenantName,
          tenantLogo: claims.TenantLogo,
          fullName: claims.FullName,
          role: claims.Role,
        }
      : {};

    return { statusCode: 200, body: { success: true, username, expiresAt: session.expiresAt, loginUserToken, ...tenant }};
  }

  const html = res.bodyBuffer.toString('utf8');
  const message = extractTanyoLoginError(res.headers, html);
  return { statusCode: 401, body: { success: false, message } };
}

function serveStaticFile(res, pathname) {
  let reqPath = pathname === '/' ? '/index.html' : pathname;
  let filePath = path.resolve(STATIC_ROOT, reqPath.replace(/^\/+/, ''));

  if (!filePath.startsWith(STATIC_ROOT)) {
    res.writeHead(403);
    res.end('Forbidden');
    return;
  }

  fs.stat(filePath, (err, stats) => {
    if (err || !stats.isFile()) {
      // SPA fallback so a deep link still loads the app shell.
      filePath = path.join(STATIC_ROOT, 'index.html');
    }

    const ext = path.extname(filePath).toLowerCase();
    const contentType = MIME_TYPES[ext] || 'application/octet-stream';
    res.writeHead(200, { 'Content-Type': contentType });
    fs.createReadStream(filePath).pipe(res);
  });
}

function handleRequest(req, res) {
  let fullUrl;
  try {
    fullUrl = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
  } catch (err) {
    sendJson(res, 400, { success: false, message: 'Malformed request URL.' });
    return;
  }

  const pathname = fullUrl.pathname;

  if (req.method === 'GET' && pathname === '/api/auth/captcha') {
    const existingId = typeof req.headers['x-addin-session'] === 'string' ? req.headers['x-addin-session'] : null;

    fetchLoginCaptchaServer(existingId)
      .then((result) => sendJson(res, 200, { success: true, ...result }))
      .catch((err) => {
        console.error('Captcha fetch error:', err);
        sendJson(res, 502, { success: false, message: err.message || 'Could not load the login CAPTCHA.' });
      });
    return;
  }

  if (req.method === 'POST' && pathname === '/api/auth/login') {
    readJsonBody(req)
      .then((payload) => {
        const username = typeof payload.username === 'string' ? payload.username.trim() : '';
        const password = typeof payload.password === 'string' ? payload.password : '';
        const captchaCode = typeof payload.captchaCode === 'string' ? payload.captchaCode.trim() : '';

        if (!username || !password || !captchaCode) {
          sendJson(res, 400, { success: false, message: 'Email/mobile number, password, and CAPTCHA code are required.' });
          return;
        }

        const session = getSessionFromRequest(req);
        return loginToTanyoServer(session, { username, password, captchaCode }).then((result) =>
          sendJson(res, result.statusCode, result.body),
        );
      })
      .catch((err) => {
        console.error('Login error:', err);
        sendJson(res, err.statusCode || 502, { success: false, message: err.message || 'Login request failed.' });
      });
    return;
  }

  if (req.method === 'POST' && pathname === '/api/auth/logout') {
    const sessionId = req.headers['x-addin-session'];
    if (sessionId && typeof sessionId === 'string') {
      sessions.delete(sessionId);
    }
    sendJson(res, 200, { success: true });
    return;
  }

  if (req.method === 'GET' && pathname === '/api/images/proxy') {
    const targetUrlRaw = fullUrl.searchParams.get('url');
    let targetUrl;
    try {
      targetUrl = targetUrlRaw ? new URL(targetUrlRaw) : null;
    } catch (err) {
      targetUrl = null;
    }

    if (!targetUrl || !isAllowedImageHost(targetUrl)) {
      sendJson(res, 400, { success: false, message: 'Missing or disallowed url parameter.' });
      return;
    }

    fetchImageBytes(targetUrl.toString())
      .then((result) => {
        if (result.statusCode !== 200) {
          sendJson(res, 502, { success: false, message: `Image host returned status ${result.statusCode}.` });
          return;
        }
        res.writeHead(200, { 'Content-Type': result.contentType });
        res.end(result.bodyBuffer);
      })
      .catch((err) => {
        console.error('Image proxy error:', err);
        sendJson(res, 502, { success: false, message: err.message || 'Could not fetch the image.' });
      });
    return;
  }

  if (SERVE_STATIC && req.method === 'GET') {
    serveStaticFile(res, pathname);
    return;
  }

  res.writeHead(404, { 'Content-Type': 'text/plain' });
  res.end('Not found');
}

httpLib.createServer(handleRequest).listen(PORT, () => {
  console.log(`\nTanyo auth proxy listening on http://localhost:${PORT}`);
  console.log(`Target Tanyo origin: ${TANYO_ORIGIN}`);
  console.log(SERVE_STATIC ? `Serving static build from: ${STATIC_ROOT}` : 'Static build not found, API-only mode.');
});
