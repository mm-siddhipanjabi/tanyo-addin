// Ensures the trusted Office Add-in dev certificate exists, then runs `ng serve`
// with it so Excel's WebView accepts https://localhost:4200 in development.
const { spawnSync } = require('child_process');
const { ensureCertificatesAreInstalled } = require('office-addin-dev-certs');
const { localhostCertificatePath, localhostKeyPath } = require('office-addin-dev-certs/lib/defaults');

(async () => {
  await ensureCertificatesAreInstalled();

  const result = spawnSync(
    'npx',
    ['ng', 'serve', '--ssl', '--ssl-cert', localhostCertificatePath, '--ssl-key', localhostKeyPath, '--port', '4200'],
    { stdio: 'inherit', shell: true },
  );
  process.exit(result.status ?? 0);
})();
