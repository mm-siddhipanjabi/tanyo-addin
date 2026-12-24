// Ensures the trusted Office Add-in dev certificate exists, then runs the
// Tanyo auth proxy (plain HTTP, localhost-only) alongside `ng serve` (HTTPS,
// trusted cert) so Excel's WebView accepts https://localhost:4200. The
// Angular dev server forwards /api/* to the proxy per proxy.conf.json, so
// the browser only ever talks to one origin.
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');
const { ensureCertificatesAreInstalled } = require('office-addin-dev-certs');
const { localhostCertificatePath, localhostKeyPath } = require('office-addin-dev-certs/lib/defaults');

(async () => {
  if (fs.existsSync(localhostCertificatePath) && fs.existsSync(localhostKeyPath)) {
    console.log('Dev certificates already present, skipping trust-store check.');
  } else {
    console.log('Setting up Office Add-in dev certificates (this may prompt you to trust a certificate)...');
    await ensureCertificatesAreInstalled();
  }

  const proxy = spawn('node', [path.join(__dirname, '..', 'server', 'server.js')], {
    stdio: 'inherit',
    shell: true,
    env: { ...process.env, PORT: '3001' },
  });

  const ngServe = spawn(
    'npx',
    [
      'ng',
      'serve',
      '--ssl',
      '--ssl-cert',
      localhostCertificatePath,
      '--ssl-key',
      localhostKeyPath,
      '--port',
      '4200',
      '--proxy-config',
      'proxy.conf.json',
    ],
    { stdio: 'inherit', shell: true },
  );

  const shutdown = (code) => {
    proxy.kill();
    ngServe.kill();
    process.exit(code ?? 0);
  };

  proxy.on('exit', (code) => shutdown(code));
  ngServe.on('exit', (code) => shutdown(code));
  process.on('SIGINT', () => shutdown(0));
  process.on('SIGTERM', () => shutdown(0));
})();
