// An isolated, key-free Chrome smoke test for chart creation and reply sizing.
// Run with the local dev server running: node scripts/check-chart-ui.mjs
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';

const root = path.resolve('.taste-skill');
await fs.mkdir(root, { recursive: true });
const candidates = [process.env.CHROME_PATH, 'C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', '/usr/bin/google-chrome', '/usr/bin/chromium', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'];
let chromePath;
for (const candidate of candidates.filter(Boolean)) { try { await fs.access(candidate); chromePath = candidate; break; } catch {} }
if (!chromePath) throw new Error('Set CHROME_PATH to a Chrome or Edge executable.');
const temporary = path.join(os.tmpdir(), 'opencode');
await fs.mkdir(temporary, { recursive: true });
const profile = await fs.mkdtemp(path.join(temporary, 'chart-check-'));
const chrome = spawn(chromePath, ['--headless=new', '--no-first-run', '--no-default-browser-check', '--disable-gpu', '--remote-debugging-port=0', `--user-data-dir=${profile}`, 'about:blank'], { stdio: ['ignore', 'ignore', 'pipe'] });
let socket;
try {
  const endpoint = await new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('Chrome startup timed out.')), 15000);
    chrome.once('error', (error) => { clearTimeout(timer); reject(error); });
    let output = '';
    chrome.stderr.on('data', (chunk) => {
      output += chunk;
      const match = /DevTools listening on (ws:\/\/[^\s]+)/.exec(output);
      if (match) { clearTimeout(timer); resolve(match[1]); }
    });
  });
  socket = new WebSocket(endpoint);
  await once(socket, 'open');
  let id = 0;
  let session;
  const pending = new Map();
  const errors = [];
  function send(method, params = {}, sessionId = session) {
    return new Promise((resolve, reject) => {
      const messageId = ++id;
      const timer = setTimeout(() => { pending.delete(messageId); reject(new Error(`${method} timed out`)); }, 20000);
      pending.set(messageId, { resolve, reject, timer });
      socket.send(JSON.stringify({ id: messageId, method, params, ...(sessionId ? { sessionId } : {}) }));
    });
  }
  socket.addEventListener('message', ({ data }) => {
    const message = JSON.parse(data);
    if (message.id && pending.has(message.id)) {
      const item = pending.get(message.id);
      clearTimeout(item.timer); pending.delete(message.id);
      if (message.error) item.reject(new Error(JSON.stringify(message.error))); else item.resolve(message.result);
    }
    if (message.method === 'Runtime.exceptionThrown') errors.push(message.params.exceptionDetails.text);
    if (message.method === 'Fetch.requestPaused') {
      // Even a server with a real key remains in local sample mode for this test.
      void send('Fetch.fulfillRequest', { requestId: message.params.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: 'application/json' }], body: Buffer.from(JSON.stringify({ configured: false, model: 'gemini-helium' })).toString('base64') }).catch((error) => errors.push(error.message));
    }
  });
  const target = await send('Target.createTarget', { url: 'about:blank' });
  session = (await send('Target.attachToTarget', { targetId: target.targetId, flatten: true })).sessionId;
  await send('Page.enable');
  await send('Runtime.enable');
  await send('Fetch.enable', { patterns: [{ urlPattern: '*/api/config' }] });
  const evaluate = async (expression) => {
    const result = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  const wait = (condition) => evaluate(`new Promise((resolve, reject) => { const end = Date.now() + 15000; function check() { if (${condition}) return resolve(true); if (Date.now() > end) return reject(new Error('Condition timed out: ' + ${JSON.stringify(condition)})); requestAnimationFrame(check); } check(); })`);
  const click = (selector) => evaluate(`document.querySelector(${JSON.stringify(selector)}).click()`);
  const submit = async (text) => {
    await evaluate('document.querySelector("#prompt").focus()');
    await send('Input.insertText', { text });
    await evaluate('document.querySelector(".composer").requestSubmit()');
    await wait('document.querySelector(".message--assistant") && !document.querySelector(".thinking")');
  };
  for (const width of [1440, 390]) {
    await send('Emulation.setDeviceMetricsOverride', { width, height: width === 1440 ? 1000 : 844, deviceScaleFactor: 1, mobile: false });
    await send('Page.navigate', { url: process.env.CHECK_URL || 'http://localhost:3000' });
    await wait('document.querySelector(".starter:not(:disabled)") && document.querySelector(".attach-label input")');
    await click('.attach-label input');
    await submit('Create a chart');
    assert.equal(await evaluate('document.querySelectorAll(".proposal").length'), 0, 'Detached cells must not produce a chart');
    const height = await evaluate('document.querySelector(".message--assistant").getBoundingClientRect().height');
    assert.ok(height < 260, `Reply inherited panel height at ${width}px: ${height}`);
    await click('[aria-label="New conversation"]');
    await click('.attach-label input');
    for (const type of (width === 1440 ? ['column', 'bar', 'line', 'pie'] : ['column'])) {
      await submit(`Create a ${type} chart of revenue`);
      await wait('document.querySelector(".proposal .recharts-surface") && document.querySelector(".proposal .primary-button")');
      assert.equal(await evaluate('document.querySelector(".proposal .primary-button").textContent'), 'Create chart');
      await click('.proposal .primary-button');
      await wait('document.querySelector(".proposal .primary-button").textContent === "Chart created" && document.querySelector(".workbook-chart .recharts-surface")');
      assert.equal(await evaluate('document.querySelector(".workbook-chart .chart-source").textContent.includes("Revenue: F2:F9")'), true);
      assert.equal(await evaluate('document.querySelector(".proposal .primary-button").disabled'), true, 'Prevent double application');
      assert.equal(await evaluate('document.querySelector(".assistant").scrollWidth <= document.querySelector(".assistant").clientWidth'), true, 'No task-pane overflow');
      if (type === 'column') {
        await evaluate('document.querySelector(".chat-scroll").scrollTop = 0; window.scrollTo(0, 0); document.fonts.ready');
        const screenshot = await send('Page.captureScreenshot', { format: 'png' });
        await fs.writeFile(path.join(root, `chart-${width}.png`), Buffer.from(screenshot.data, 'base64'));
      }
      console.log(`PASS ${width}px ${type}: preview, exact source, create, duplicate-apply guard; compact reply ${Math.round(height)}px`);
      await click('[aria-label="New conversation"]');
    }
  }
  assert.deepEqual(errors, [], 'No uncaught browser exceptions');
  await send('Browser.close');
} finally {
  socket?.close();
  chrome.kill();
  await fs.rm(profile, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }).catch(() => {});
}
