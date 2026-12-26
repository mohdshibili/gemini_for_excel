// Isolated, key-free Chrome checks for charts, themes, and Excel-sized panes.
// Run with the local dev server running: node scripts/check-chart-ui.mjs
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';

const root = path.resolve('.taste-skill');
const excelSample = [
  ['Month', 'Region', 'Product', 'Units', 'Revenue'],
  ['Jan', 'North', 'Widgets', 120, 2400], ['Feb', 'North', 'Widgets', 150, 3000],
  ['Mar', 'North', 'Widgets', 130, 2600], ['Jan', 'South', 'Gadgets', 200, 5000],
  ['Feb', 'South', 'Gadgets', 180, 4500], ['Mar', 'South', 'Gadgets', 220, 5500],
  ['Jan', 'East', 'Gizmos', 90, 1800], ['Feb', 'East', 'Gizmos', 110, 2200],
  ['Mar', 'East', 'Gizmos', 100, 2000], ['Total', '', '', 1300, 29000],
];
// Mock only the Office host and API boundary; run the real app and Excel adapter.
const officeStub = `
  window.__officeMockTheme = { isDarkTheme: true, bodyBackgroundColor: '#181818' };
  window.Office = { HostType: { Excel: 'Excel' }, EventType: { DocumentSelectionChanged: 'selection' },
    onReady: (callback) => callback({ host: 'Excel' }),
    context: { get officeTheme() { return window.__officeMockTheme; }, requirements: { isSetSupported: () => true },
      document: { addHandlerAsync() {}, removeHandlerAsync() {} } } };
  const values = ${JSON.stringify(excelSample)};
  const sheet = { id: 'sheet-1', name: 'Sheet1', load() {} };
  const range = { address: 'Sheet1!C4:G14', cellCount: 55, values, formulas: values, worksheet: sheet, load() {} };
  window.Excel = { run: async (callback) => callback({ workbook: { getSelectedRange: () => range }, sync: async () => {} }) };
`;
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
      // Intercept every Gemini-bound request, including the mock Office host.
      const url = message.params.request.url;
      const office = url.includes('appsforoffice.microsoft.com');
      const chat = url.endsWith('/api/chat');
      const body = office ? officeStub : JSON.stringify(chat ? {
        message: 'Here’s the sales data for your selected range. Review the cells below, then apply the changes to your workbook.',
        actions: [{ kind: 'values', label: 'Sales by month and region', range: 'C4:G14', cells: excelSample }],
      } : { configured: url.includes('config') && Boolean(mockHost), model: 'gemini-3.5-flash-lite' });
      void send('Fetch.fulfillRequest', { requestId: message.params.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: office ? 'text/javascript' : 'application/json' }], body: Buffer.from(body).toString('base64') }).catch((error) => errors.push(error.message));
    }
  });
  const target = await send('Target.createTarget', { url: 'about:blank' });
  session = (await send('Target.attachToTarget', { targetId: target.targetId, flatten: true })).sessionId;
  await send('Page.enable');
  await send('Runtime.enable');
  let mockHost = false;
  await send('Fetch.enable', { patterns: [{ urlPattern: '*/api/*' }, { urlPattern: 'https://appsforoffice.microsoft.com/*' }] });
  const evaluate = async (expression) => {
    const result = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  const wait = (condition) => evaluate(`new Promise((resolve, reject) => { const end = Date.now() + 15000; function check() { if (${condition}) return resolve(true); if (Date.now() > end) return reject(new Error('Condition timed out: ' + ${JSON.stringify(condition)})); requestAnimationFrame(check); } check(); })`);
  const click = (selector) => evaluate(`document.querySelector(${JSON.stringify(selector)}).click()`);
  const capture = async (name) => {
    await evaluate('document.fonts.ready');
    const screenshot = await send('Page.captureScreenshot', { format: 'png' });
    await fs.writeFile(path.join(root, `${name}.png`), Buffer.from(screenshot.data, 'base64'));
  };
  const mediaTheme = (value) => send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value }, { name: 'prefers-reduced-motion', value: 'reduce' }] });
  const hasTheme = (value) => wait(`document.documentElement.dataset.theme === ${JSON.stringify(value)}`);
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
    await mediaTheme('light');
    await click('[aria-label="Settings"]');
    await click('input[name="appearance"][value="light"]');
    await hasTheme('light');
    await click('[aria-label="Close dialog"]');
    await capture(`theme-light-${width}`);
    await click('[aria-label="Switch to dark theme"]');
    await hasTheme('dark');
    await send('Page.reload');
    await wait('document.querySelector(".starter:not(:disabled)")');
    await hasTheme('dark');
    await capture(`theme-dark-${width}`);
    await click('[aria-label="Settings"]');
    await capture(`theme-settings-${width}`);
    await click('input[name="appearance"][value="system"]');
    await hasTheme('light');
    await mediaTheme('dark');
    await hasTheme('dark');
    await click('[aria-label="Close dialog"]');
    console.log(`PASS ${width}px themes: manual toggle, persistence, Auto, live system changes, settings`);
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

  // Match the real task pane, including a dark Excel host on a light OS.
  mockHost = true;
  await mediaTheme('light');
  for (const width of [600, 390, 320]) {
    await send('Emulation.setDeviceMetricsOverride', { width, height: 800, deviceScaleFactor: 1, mobile: false });
    await evaluate('localStorage.removeItem("gemini-excel-theme")');
    await send('Page.navigate', { url: `${process.env.CHECK_URL || 'http://localhost:3000'}/?host=excel` });
    await wait('document.querySelector(".excel-host .starter:not(:disabled)")');
    await hasTheme('dark');
    await capture(`excel-dark-welcome-${width}`);
    await submit('Create a monthly sales table');
    await wait('document.querySelector(".proposal-table thead")');
    assert.equal(await evaluate('document.querySelector(".proposal-table thead").textContent'), 'CDEFG');
    assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true, 'No page overflow');
    assert.equal(await evaluate('document.querySelector(".assistant").scrollWidth <= innerWidth'), true, 'No pane overflow');
    assert.equal(await evaluate('document.querySelector(".composer").getBoundingClientRect().bottom < innerHeight'), true, 'Composer remains visible');
    await evaluate('document.querySelector(".chat-scroll").scrollTop = 0');
    await capture(`excel-dark-proposal-${width}`);
    await click('[aria-label="Switch to light theme"]');
    await hasTheme('light');
    await capture(`excel-light-proposal-${width}`);
    await click('[aria-label="Settings"]');
    await click('input[name="appearance"][value="system"]');
    await hasTheme('dark');
    await click('[aria-label="Close dialog"]');
    // Legacy theme colors and unsupported Office theme hosts use sensible fallbacks.
    await evaluate('window.__officeMockTheme = { bodyBackgroundColor: "#ffffff" }; window.dispatchEvent(new Event("focus"))');
    await hasTheme('light');
    await evaluate('window.__officeMockTheme = { bodyBackgroundColor: "#222222" }; window.dispatchEvent(new Event("focus"))');
    await hasTheme('dark');
    await evaluate('window.__officeMockTheme = undefined; window.dispatchEvent(new Event("focus"))');
    await hasTheme('light');
    console.log(`PASS ${width}px Excel mock: Office dark theme, legacy colors, system fallback, table headers, composer and overflow`);
  }
  await send('Page.addScriptToEvaluateOnNewDocument', { source: `Storage.prototype.getItem = Storage.prototype.setItem = () => { throw new DOMException('Blocked', 'SecurityError'); };` });
  await send('Page.reload');
  await wait('document.querySelector(".excel-host .starter:not(:disabled)")');
  await hasTheme('dark');
  await click('[aria-label="Switch to light theme"]');
  await hasTheme('light');
  console.log('PASS storage unavailable: app loads and manual theme still works');
  assert.deepEqual(errors, [], 'No uncaught browser exceptions');
  await send('Browser.close');
} finally {
  socket?.close();
  chrome.kill();
  await fs.rm(profile, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }).catch(() => {});
}
