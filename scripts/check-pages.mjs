// Test the compiled Pages app in the actual Workers runtime without a Gemini key.
// Run after npm run build:pages. The emulator and its child processes are closed afterward.
import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const wrangler = fileURLToPath(new URL('../node_modules/wrangler/bin/wrangler.js', import.meta.url));
const child = spawn(process.execPath, [wrangler, 'pages', 'dev', 'dist', '--port', '8788'], {
  cwd: root,
  env: { ...process.env, CLOUDFLARE_LOAD_DEV_VARS_FROM_DOT_ENV: 'false', WRANGLER_HIDE_BANNER: 'true', BROWSER: 'none' },
  stdio: ['ignore', 'pipe', 'pipe'],
});

try {
  const base = await new Promise((resolve, reject) => {
    let output = '';
    const timer = setTimeout(() => reject(new Error(`Pages startup timed out.\n${output}`)), 45000);
    child.once('error', (error) => { clearTimeout(timer); reject(error); });
    child.once('exit', (code) => { clearTimeout(timer); reject(new Error(`Pages exited with ${code}.\n${output}`)); });
    const read = (chunk) => {
      output += chunk;
      const ready = /Ready on (https?:\/\/[^\s\u001b]+)/.exec(output);
      if (ready) { clearTimeout(timer); resolve(ready[1]); }
    };
    child.stdout.on('data', read);
    child.stderr.on('data', read);
  });
  const get = (path, options = {}) => fetch(new URL(path, base), { ...options, signal: AbortSignal.timeout(15000) });
  const [page, config, xml, head, missing, noKey, crossOrigin] = await Promise.all([
    get('/'), get('/api/config'), get('/manifest.xml'), get('/manifest.xml', { method: 'HEAD' }), get('/api/not-a-route'),
    get('/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ prompt: 'Test', selection: null, history: [] }) }),
    get('/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json', Origin: 'https://other.example', 'x-gemini-key': 'unused-test-key' }, body: '{}' }),
  ]);
  assert.equal(page.status, 200);
  const html = await page.text();
  assert.ok(html.includes('id="root"'), 'SPA HTML served');
  assert.equal(page.headers.get('x-frame-options'), null, 'Allow embedding in Excel');
  assert.equal(page.headers.get('x-content-type-options'), 'nosniff');
  const assetPath = /src="(\/assets\/[^\"]+\.js)"/.exec(html)?.[1];
  assert.ok(assetPath, 'Built JS asset referenced');
  const asset = await get(assetPath);
  assert.equal(asset.status, 200);
  assert.match(asset.headers.get('cache-control') || '', /immutable/);
  assert.equal(config.status, 200);
  const settings = await config.json();
  assert.equal(settings.configured, false);
  assert.ok(settings.model);
  assert.equal(config.headers.get('cache-control'), 'no-store');
  assert.equal(xml.status, 200);
  const manifest = await xml.text();
  assert.ok(manifest.includes(`${new URL(base).origin}/?host=excel`));
  assert.ok(!manifest.includes('https://localhost:3000'));
  assert.match(xml.headers.get('content-type') || '', /application\/xml/);
  assert.match(xml.headers.get('content-disposition') || '', /attachment/);
  assert.equal(head.status, 200);
  assert.equal(await head.text(), '');
  assert.match(head.headers.get('content-disposition') || '', /attachment/);
  assert.equal(missing.status, 404);
  assert.match(missing.headers.get('content-type') || '', /application\/json/);
  assert.equal(noKey.status, 401);
  assert.equal(crossOrigin.status, 403);
  console.log('PASS Pages runtime: UI, cached assets, embedding headers, config, dynamic manifest + HEAD, API routing, required caller key, same-origin check.');
} finally {
  if (child.pid && child.exitCode === null) {
    if (process.platform === 'win32') spawnSync('taskkill', ['/PID', String(child.pid), '/T', '/F'], { stdio: 'ignore' });
    else child.kill('SIGTERM');
  }
}
