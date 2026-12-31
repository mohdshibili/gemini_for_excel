// Isolated, key-free Chrome checks for context modes, formatting, charts, and themes.
// Run with the local dev server running: node scripts/check-chart-ui.mjs
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const root = path.resolve('.taste-skill');
const sourceFile = await fs.readFile(new URL('../tests/fixtures/edited-copy-source.xlsx', import.meta.url));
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
  window.Office = { FileType: { Compressed: 'compressed' }, AsyncResultStatus: { Succeeded: 'ok' }, HostType: { Excel: 'Excel' }, EventType: { DocumentSelectionChanged: 'selection' },
    onReady: (callback) => callback({ host: 'Excel' }),
    context: { get officeTheme() { return window.__officeMockTheme; }, requirements: { isSetSupported: () => true },
      document: { addHandlerAsync() {}, removeHandlerAsync() {}, getFileAsync(type, options, cb) {
        const data = Uint8Array.from(atob(window.__exportSource ?? '${sourceFile.toString('base64')}'), char => char.charCodeAt(0));
        cb({status:'ok',value:{size:data.length, sliceCount:Math.ceil(data.length / 4096), getSliceAsync(i, done) {
          done({status:'ok',value:{data:data.slice(i*4096,(i+1)*4096)}});
        }, closeAsync(done) { window.__fileClosed = true; done({status:'ok'}); }}});
      } } } };
  const values = ${JSON.stringify(excelSample)};
  window.__selectedAddress = 'A1';
  window.__officeRanges = {};
  window.__tablesCreated = [];
  window.__pivotSheets = 0;
  const newReport = () => {
    window.__pivotSheets++;
    const fields = { add() {}, getItem(name) { return name; } };
    return { getRange: address => ({ address }), activate() {}, pivotTables: { add: () => ({
      hierarchies: fields, rowHierarchies: fields, columnHierarchies: fields, dataHierarchies: { add: () => ({}) }
    }) } };
  };
  const tables = { load() {}, items: [], add(target, headers) { window.__tablesCreated.push([target.address, headers]); } };
  const sheet = { id: 'sheet-1', name: 'Sheet1', tables, load() {}, getRange: (address) => range(address), getUsedRangeOrNullObject: () => range('C4:G14') };
  function range(address) {
    const data = address === 'C4:G14' ? values : address === 'BI12:BO23' ? Array.from({length:12}, () => Array(7).fill('')) : [['']];
    let stored = data, inputs = structuredClone(data);
    const literal = v => typeof v === 'string' && v.startsWith("'") ? v.slice(1) : v;
    return window.__officeRanges[address] ??= { address: 'Sheet1!' + address, cellCount: data.length*data[0].length, isNullObject: false,
      get values() { return stored; }, set values(next) { stored = next.map(row => row.map(literal)); inputs = structuredClone(stored); },
      get formulas() { return inputs; }, set formulas(next) { inputs = next.map(row => row.map(literal)); stored = next.map(row => row.map(v => typeof v === 'string' && v.startsWith('=') ? 10 : literal(v))); },
      get valueTypes() { return stored.map(row => row.map(v => v === '' ? 'Empty' : typeof v === 'number' ? 'Double' : 'String')); },
      hasSpill: false, savedAsArray: false, getTables() { return { load() {}, items: [] }; }, getMergedAreasOrNullObject() { return { isNullObject: true }; }, worksheet: sheet, load() {},
      conditionalFormats: { items: [], load() {}, add(type) {
        const rule = { type, custom: { rule: { load() {} }, format: { fill: { load() {} }, font: { load() {} } } } };
        this.items.push(rule); return rule;
      } }, format: { fill: {}, font: {}, autofitColumns() {} } };
  }
  window.Excel = { createWorkbook: async base64 => { if (!window.__fileClosed) throw new Error('Export left open'); window.__openedCopy = base64; }, HorizontalAlignment: { left: 'Left', center: 'Center', right: 'Right' }, run: async (callback) => callback({ workbook: {
    application: { load() {}, calculationMode: 'Automatic', calculationState: 'Done' }, functions: { date: () => ({ load() {}, value: 1462 }) }, getSelectedRange: () => range(window.__selectedAddress), worksheets: { getActiveWorksheet: () => sheet, getItem: () => sheet, add: newReport }
  }, sync: async () => {} }) };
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
  const requests = [];
  const testKey = 'test-only-connection-key';
  let usedTestKey = false;
  let mockHost = false;
  let serverConfigured = true;
  let configStatus = 200;
  let failNextChat = false;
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
      const input = chat ? JSON.parse(message.params.request.postData) : null;
      if (input) {
        requests.push(input);
        usedTestKey = Object.entries(message.params.request.headers).some(([name, value]) => name.toLowerCase() === 'x-gemini-key' && value === testKey);
      }
      const sampleRows = [Array.from({length:7}, (_,i) => `Column ${i+1}`), ...Array.from({length:11}, (_,r) => Array.from({length:7}, (_,c) => r*7+c+1))];
      const advanced = {
        'Correct the holiday dates': { message: 'Five holiday dates for 2024.', actions: [
          {kind:'values', label:'Write dates', range:'E2:E6', cells:[[45292],[45439],[45477],[45537],[45651]]},
          {kind:'format', label:'Format dates', range:'E2:E6', format:{numberFormat:'yyyy-mm-dd', autofitColumns:true}},
        ]},
        'Calculate, then replace the result': input?.agent?.completed.length ? { message: 'Replace the calculated result.', actions: [{ kind: 'values', label: 'Fixed total', range: 'A1', cells: [[20]] }] } : { message: 'Calculate the first total.', actions: [{ kind: 'formulas', label: 'Compute total', range: 'A1', cells: [['=5+5']] }], nextStep: 'Inspect the result and replace it with a fixed total.' },
        'Fill selected cells': { message: 'Preview the 84 new values.', actions: [{kind:'values', range:'BI12:BO23', label:'Sales rows', cells:sampleRows}] },
        'create a sample data table': { message: 'Sample records', actions: [{ kind: 'values', range: 'BI12:BO23', label: 'Sample records', cells: sampleRows }] },
        'Convert this range into an Excel Table': { message: 'Use the existing records as the table source.', actions: [{ kind: 'table', range: 'BI12:BO23', label: 'Create Excel Table' }] },
        'Chart in an edited copy': { message: 'Add a note, a formula and a revenue chart.', actions: [
          {kind:'values', range:'I4', label:'Note', cells:[['=Revenue & units']]},
          {kind:'formulas', range:'I5', label:'Double revenue', cells:[['=G5*2']]},
          {kind:'chart', range:'C4:G7', categories:'C5:C7', series:[{name:'Revenue',range:'G5:G7'}], chartType:'column', title:'Revenue & units', label:'Revenue chart'},
        ]},
        'Create a PivotTable': { message: 'Group revenue by region.', actions: [{ kind: 'pivot', range: 'C4:G14', label: 'Revenue by region', rows: ['Region'], columns: [], measures: [{ field: 'Revenue', aggregate: 'sum' }] }] },
        'Draft Power Query M': { message: 'Use a named table called Orders.', actions: [], draft: { language: 'power-query-m', code: 'let Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content]\nin Source' } },
        'Draft VBA': { message: 'Review the macro in Excel.', actions: [], draft: { language: 'vba', code: 'Sub FitColumns()\n    Selection.Columns.AutoFit\nEnd Sub' } },
      };
      const answer = advanced[input?.prompt] ?? (input && /color/i.test(input.prompt) ? {
        message: 'Review the header, body, and total colors. All values and formulas are preserved.',
        actions: input.selection ? [
          { kind: 'format', label: 'Body colors', range: 'C4:G14', format: { fillColor: '#E8F3EC', fontColor: '#173F2D' } },
          { kind: 'format', label: 'Header', range: 'C4:G4', format: { fillColor: '#215B41', fontColor: '#FFFFFF', bold: true } },
          { kind: 'format', label: 'Total row', range: 'C14:G14', format: { fillColor: '#D4E8DB', fontColor: '#173F2D', bold: true } },
        ] : [],
      } : {
        message: 'Here’s the sales data for your selected range. Review the cells below, then apply the changes to your workbook.',
        actions: [{ kind: 'values', label: 'Sales by month and region', range: 'C4:G14', cells: excelSample }],
      });
      const failed = chat && failNextChat;
      if (failed) failNextChat = false;
      const body = office ? officeStub : JSON.stringify(failed ? {error:'Plan could not finish.'} : chat ? answer : { configured: mockHost && serverConfigured, model: 'gemini-3.5-flash-lite' });
      void send('Fetch.fulfillRequest', { requestId: message.params.requestId, responseCode: failed ? 502 : url.endsWith('/api/config') ? configStatus : 200, responseHeaders: [{ name: 'Content-Type', value: office ? 'text/javascript' : 'application/json' }], body: Buffer.from(body).toString('base64') }).catch((error) => errors.push(error.message));
    }
  });
  let targetId;
  async function openPane() {
    if (targetId) await send('Target.closeTarget', { targetId }, null);
    ({ targetId } = await send('Target.createTarget', { url: 'about:blank' }, null));
    session = (await send('Target.attachToTarget', { targetId, flatten: true }, null)).sessionId;
    await send('Page.enable');
    await send('Runtime.enable');
    await send('Fetch.enable', { patterns: [{ urlPattern: '*/api/*' }, { urlPattern: 'https://appsforoffice.microsoft.com/*' }] });
  }
  await openPane();
  const evaluate = async (expression) => {
    const result = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
    return result.result.value;
  };
  const wait = async (condition) => {
    const deadline = Date.now() + 15000;
    for (;;) {
      try {
        return await evaluate(`new Promise((resolve, reject) => { function check() { if (${condition}) return resolve(true); if (Date.now() > ${deadline}) return reject(new Error('Condition timed out: ' + ${JSON.stringify(condition)})); requestAnimationFrame(check); } check(); })`);
      } catch (error) {
        // A navigation can replace the document between its start and our first check.
        if (Date.now() >= deadline || !/target navigated or closed|execution context was destroyed|cannot find context with specified id/i.test(error.message)) throw error;
      }
    }
  };
  const click = async (selector) => {
    const element = `document.querySelector(${JSON.stringify(selector)})`;
    await wait(`${element} && !${element}.disabled`);
    await evaluate(`${element}.click()`);
  };
  const pressKey = async (key, keyCode, text = '') => {
    const event = { key, code: key, windowsVirtualKeyCode: keyCode };
    await send('Input.dispatchKeyEvent', { ...event, type: 'keyDown', text });
    await send('Input.dispatchKeyEvent', { ...event, type: 'keyUp' });
  };
  const contextMode = async (mode) => {
    await click('.scope-trigger[aria-expanded="false"]');
    await click(`.scope-panel:not([hidden]) input[name="worksheet-scope"][value="${mode}"]`);
    if (mode === 'none') assert.equal(await evaluate('document.querySelector(".worksheet-tools")'), null);
    else await wait(`document.querySelector('.context-detail')?.textContent.includes('!')`);
    await click('.scope-trigger[aria-expanded="true"]');
  };
  const enableAutoApply = async () => {
    await click('.scope-trigger[aria-expanded="false"]');
    assert.equal(await evaluate('document.querySelector(".edit-mode input").checked'), false);
    await click('.scope-panel:not([hidden]) .edit-mode input');
    await click('.scope-trigger[aria-expanded="true"]');
    assert.equal(await evaluate('document.querySelector(".auto-apply-status").innerText'), 'Auto-apply on');
  };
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
    await wait('document.querySelector(".hero-actions a[href=\'/demo\']")');
    assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true, 'Landing fits viewport');
    await capture(`landing-${width}`);
    await click('a[href="#examples"]');
    await click('.example-picker button:nth-child(2)');
    assert.equal(await evaluate('document.querySelector(".formula-result code").textContent'), '=D2*E2');
    await click('.platform-picker button:nth-child(2)');
    assert.ok(await evaluate('document.querySelector("#platform-guide").textContent.includes("Trusted Add-in Catalogs")'));
    await click('.report-link');
    await wait('document.querySelector(".starter:not(:disabled)") && document.querySelector(".scope-trigger")');
    assert.equal(await evaluate('document.querySelector("#prompt").value'), 'Calculate revenue from units and unit price');
    assert.equal(await evaluate('document.querySelectorAll(".message").length'), 0, 'Example is a draft until sent');
    await mediaTheme('light');
    await click('.scope-trigger');
    await click('.scope-panel:not([hidden]) .scope-note button');
    await click('input[name="appearance"][value="light"]');
    await hasTheme('light');
    await click('[aria-label="Close dialog"]');
    await capture(`theme-light-${width}`);
    assert.equal(await evaluate('document.querySelector(".examples").open'), false, 'Examples start collapsed');
    await click('.examples summary');
    await click('.starter');
    await wait('document.querySelector(".message--assistant")?.textContent.includes("North: 10,530")');
    assert.equal(await evaluate('document.querySelectorAll(".proposal").length'), 0, 'Comparison is read-only');
    await click('[aria-label="New conversation"]');
    await click('[aria-label="Switch to dark theme"]');
    await hasTheme('dark');
    const previousLoad = await evaluate('performance.timeOrigin');
    await send('Page.reload');
    await wait(`performance.timeOrigin !== ${previousLoad}`);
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
    await contextMode('none');
    await submit('Create a chart');
    assert.equal(await evaluate('document.querySelectorAll(".proposal").length'), 0, 'Detached cells must not produce a chart');
    const height = await evaluate('document.querySelector(".message--assistant").getBoundingClientRect().height');
    assert.ok(height < 260, `Reply inherited panel height at ${width}px: ${height}`);
    await click('[aria-label="New conversation"]');
    await contextMode('sheet');
    await click('[aria-label="F20: empty"]');
    await submit('Add colors');
    await wait('document.querySelector(".format-preview")');
    assert.equal(await evaluate('document.querySelector(".proposal details").open'), false, 'Multiple formats start as compact summaries');
    await click('.proposal details summary');
    await wait('document.querySelector(".proposal details").open');
    await click('.proposal .primary-button');
    await wait('document.querySelector(".proposal .primary-button").textContent === "Applied"');
    assert.equal(await evaluate(`getComputedStyle(document.querySelector('[aria-label="A1: Month"]')).backgroundColor`), 'rgb(33, 91, 65)');
    assert.equal(await evaluate('document.querySelector("#range").value'), 'F20');
    console.log(`PASS ${width}px sample: whole sheet with one unrelated cell selected, format preview, visible colors, values preserved`);
    await click('[aria-label="New conversation"]');
    await submit('Calculate revenue');
    await click('.proposal-heading');
    assert.equal(await evaluate('document.querySelector(".change-report").open'), true);
    assert.deepEqual(await evaluate('Array.from(document.querySelector(".comparison-table tbody tr").cells, c => c.textContent)'), ['F2','1890','=D2*E2']);
    const theme = width === 1440 ? 'light' : 'dark';
    await mediaTheme(theme);
    await hasTheme(theme);
    assert.deepEqual(await evaluate(`(() => { const cell = document.querySelector('.comparison-table .formula-cell'); const style = getComputedStyle(cell); return [style.color, style.backgroundColor === getComputedStyle(cell.previousElementSibling).backgroundColor]; })()`), [theme === 'light' ? 'rgb(33, 99, 68)' : 'rgb(140, 219, 181)', true]);
    await click('.proposal .primary-button');
    await wait('document.querySelector(".proposal .secondary-button")?.textContent.includes("Undo cell edit")');
    await wait('document.querySelectorAll(".spreadsheet .formula-cell").length === 8');
    assert.deepEqual(await evaluate(`(() => { const button = document.querySelector('[aria-label="F2: 1890, formula"]'); const style = getComputedStyle(button); return [button.title, style.color, style.backgroundColor]; })()`), ['=D2*E2', 'rgb(33, 99, 68)', 'rgb(232, 243, 236)']);
    await click('.proposal .secondary-button');
    await wait('document.querySelector(".proposal .primary-button").textContent === "Undone"');
    await wait('!document.querySelector(".spreadsheet .formula-cell")');
    assert.deepEqual(await evaluate(`(() => { const style = getComputedStyle(document.querySelector('[aria-label="F2: 1890"]')); return [style.color, style.backgroundColor]; })()`), ['rgb(23, 63, 45)', 'rgb(232, 243, 236)'], 'Undo restores the original text color and preserves the custom fill');
    await click('[aria-label="New conversation"]');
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
    const example = 'Calculate revenue for each row, then chart the results';
    await submit(example);
    await wait('document.querySelector(".proposal .primary-button").textContent === "Apply and continue"');
    await click('.proposal .secondary-button');
    await wait('document.querySelector(".task-outcome")?.textContent.includes("Task stopped")');
    assert.equal(await evaluate('document.querySelector(".proposal .primary-button").disabled'), true);
    assert.equal(await evaluate('document.querySelectorAll(".spreadsheet .formula-cell").length'), 0);
    await click('[aria-label="New conversation"]');
    await submit(example);
    await click('.proposal .primary-button');
    await wait('document.querySelectorAll(".message--assistant").length === 2 && document.querySelector(".message--assistant:last-child .chart-source")');
    assert.equal(await evaluate('document.querySelectorAll(".spreadsheet .formula-cell").length'), 8);
    assert.match(await evaluate('document.querySelector(".message--assistant:last-child .message-byline").textContent'), /Step 2/);
    assert.match(await evaluate('document.querySelector(".message--assistant:last-child .chart-source").textContent'), /Revenue: F2:F9/);
    await click('.message--assistant:last-child .primary-button');
    await wait('document.querySelector(".message--assistant:last-child .primary-button").textContent === "Chart created"');
    console.log(`PASS ${width}px local agent: stop before a write, then approve revenue formulas and chart the calculated results`);
  }

  mockHost = true;
  // A connected browser workbook must show all cells that it accepts, including
  // new rows and columns beyond the initial six-column sample.
  await openPane();
  await send('Page.navigate', { url: `${process.env.CHECK_URL || 'http://localhost:3000'}/demo` });
  await wait('document.querySelector(".browser-host .starter:not(:disabled)")');
  await submit('Create a monthly sales table');
  await click('.proposal .primary-button');
  await wait('document.querySelector(".proposal .primary-button").textContent === "Applied"');
  await click('[aria-label="G14: 29000"]');
  await wait('document.querySelector("#range").value === "G14"');
  await evaluate(`const field = document.querySelector('#range'); field.focus(); field.select()`);
  await send('Input.insertText', { text: 'I31' });
  await evaluate('document.querySelector(".sheet-toolbar form").requestSubmit()');
  await click('[aria-label="I31: empty"]');
  assert.equal(await evaluate('document.querySelector(".spreadsheet tbody").rows.length'), 31);
  await evaluate(`document.querySelector('[aria-label="I31: empty"]').dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowLeft',bubbles:true}))`);
  await wait('document.querySelector("#range").value === "H31"');
  console.log('PASS connected browser sample: wider writes, grid growth and keyboard selection through row 31');
  // Match the real task pane, including a dark Excel host on a light OS.
  await mediaTheme('light');
  for (const width of [600, 390, 320]) {
    await send('Emulation.setDeviceMetricsOverride', { width, height: 800, deviceScaleFactor: 1, mobile: false });
    await evaluate('localStorage.removeItem("gemini-excel-theme")');
    await send('Page.navigate', { url: `${process.env.CHECK_URL || 'http://localhost:3000'}/?host=excel` });
    await wait('document.querySelector(".excel-host .starter:not(:disabled)")');
    await hasTheme('dark');
    await capture(`excel-dark-welcome-${width}`);
    assert.doesNotMatch(await evaluate('document.querySelector(".composer-area").innerText'), /Auto-apply|Highlight formulas|Shares used cells|C4:G14/);
    await evaluate('document.querySelector(".scope-trigger").focus()');
    await pressKey('Enter', 13, '\r');
    assert.equal(await evaluate('document.querySelector(".scope-trigger").getAttribute("aria-expanded")'), 'true', 'Enter opens worksheet options');
    await wait('document.querySelector(".scope-panel:not([hidden]) .context-detail")?.innerText.includes("Sheet1!C4:G14")');
    assert.ok(await evaluate('(() => { const r = document.querySelector(".scope-panel").getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= document.querySelector(".composer").getBoundingClientRect().top; })()'), 'Options fit above the composer');
    if (width === 320) await capture('excel-dark-worksheet-options');
    await pressKey('Tab', 9);
    assert.equal(await evaluate('document.activeElement.name'), 'worksheet-scope');
    await pressKey('Escape', 27);
    await wait('document.querySelector(".scope-panel").hidden && document.activeElement.matches(".scope-trigger")');
    await click('.scope-trigger');
    const promptPoint = await evaluate('(() => { const r = document.querySelector("#prompt").getBoundingClientRect(); return {x:r.x + 6, y:r.y + 6}; })()');
    await send('Input.dispatchMouseEvent', { type: 'mousePressed', button: 'left', clickCount: 1, ...promptPoint });
    await send('Input.dispatchMouseEvent', { type: 'mouseReleased', button: 'left', clickCount: 1, ...promptPoint });
    await wait('document.querySelector(".scope-panel").hidden && document.activeElement.matches("#prompt")');
    await submit('Create a monthly sales table');
    await wait('document.querySelector(".proposal-table thead")');
    assert.equal(await evaluate('document.querySelector(".proposal-details").open'), false);
    const cardHeight = await evaluate('document.querySelector(".proposal").getBoundingClientRect().height');
    const touchTargets = await evaluate('matchMedia("(any-pointer: coarse)").matches');
    assert.ok(cardHeight <= (touchTargets ? 135 : 110), `Collapsed proposal used ${cardHeight}px at ${width}px width`);
    assert.equal(await evaluate('document.querySelector(".proposal-table thead").textContent'), 'CDEFG');
    assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true, 'No page overflow');
    assert.equal(await evaluate('document.querySelector(".assistant").scrollWidth <= innerWidth'), true, 'No pane overflow');
    assert.equal(await evaluate('document.querySelector(".composer").getBoundingClientRect().bottom < innerHeight'), true, 'Composer remains visible');
    await evaluate('document.querySelector(".chat-scroll").scrollTop = 0');
    await capture(`excel-dark-proposal-${width}`);
    await click('[aria-label="Switch to light theme"]');
    await hasTheme('light');
    await capture(`excel-light-proposal-${width}`);
    for (const mode of ['sheet', 'selection', 'none']) {
      await click('[aria-label="New conversation"]');
      await evaluate(`window.__selectedAddress = ${JSON.stringify(mode === 'selection' ? 'C4:G14' : 'A1')}`);
      await contextMode(mode);
      await submit('add colors');
      const request = requests.at(-1);
      if (mode === 'none') {
        assert.equal(request.selection, null, 'No cells must not upload worksheet data');
        assert.equal(await evaluate('document.querySelectorAll(".proposal").length'), 0);
      } else {
        assert.equal(request.selection.address, 'C4:G14', 'Upload actual used range/selection, including offset');
        assert.equal(request.selection.scope ?? 'selection', mode);
        assert.deepEqual(request.selection.values, excelSample);
        await wait('document.querySelectorAll(".format-preview").length === 3');
        await click('.proposal .primary-button');
        await wait('document.querySelector(".proposal .primary-button").textContent === "Applied"');
        assert.equal(await evaluate('window.__officeRanges["C4:G4"].format.fill.color'), '#215B41');
        assert.equal(await evaluate('window.__officeRanges["C14:G14"].format.font.bold'), true);
        assert.deepEqual(await evaluate('window.__officeRanges["C4:G14"].values'), excelSample, 'Formatting preserves all cell values');
        assert.equal(await evaluate('document.querySelector(".composer").getBoundingClientRect().bottom < innerHeight'), true);
        assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true);
        if (mode === 'sheet') {
          await evaluate('document.querySelector(".chat-scroll").scrollTop = 0');
          await capture(`excel-colors-${width}`);
        }
      }
    }
    console.log(`PASS ${width}px Excel mock: full sheet without selection, attached offset selection, no cells, native format application`);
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
  // Destroy the pane between checks: a new document must restore both the settings UI and the chat request.
  const reopenExcel = async (initScript) => {
    await openPane();
    if (initScript) await send('Page.addScriptToEvaluateOnNewDocument', { source: initScript });
    await send('Page.navigate', { url: `${process.env.CHECK_URL || 'http://localhost:3000'}/?host=excel` });
    await wait('document.querySelector(".excel-host [aria-label=Settings]:not(:disabled)")');
  };
  const edit = async (selector, text) => {
    await evaluate(`document.querySelector(${JSON.stringify(selector)}).select()`);
    await send('Input.insertText', { text });
  };
  await reopenExcel();
  await contextMode('selection');
  await evaluate('window.__selectedAddress = "E2:E6"; window.Excel.run(async ctx => { ctx.workbook.getSelectedRange().formulas = Array(5).fill(["=DATE(2024,1,1)"]); })');
  await submit('Correct the holiday dates');
  assert.equal(requests.at(-1).selection.dateSystem, '1900');
  assert.match(await evaluate('document.querySelector(".review-note").textContent'), /Replaces 5 existing formulas/);
  await click('.proposal-heading');
  const holidays = ['2024-01-01', '2024-05-27', '2024-07-04', '2024-09-02', '2024-12-25'];
  assert.equal(await evaluate('document.querySelector(".change-report").open'), true);
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".comparison-table tbody tr"), tr => tr.lastChild.textContent)'), holidays);
  await click('.proposal-details details:not(.change-report) summary');
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".proposal-table:not(.comparison-table) tbody td"), td => td.textContent)'), holidays);
  await click('.proposal .primary-button');
  await wait('document.querySelector(".proposal .primary-button").textContent === "Applied"');
  assert.equal(await evaluate('document.querySelector(".proposal-details").open'), false);
  assert.deepEqual(await evaluate('window.__officeRanges["E2:E6"].values.flat()'), [45292, 45439, 45477, 45537, 45651]);
  await click('[aria-label="New conversation"]');
  await submit('Correct the holiday dates');
  await evaluate(`const dest = window.__officeRanges['E2:E6']; const setter = Object.getOwnPropertyDescriptor(dest, 'values').set; Object.defineProperty(dest, 'values', {set(dates) { setter.call(this, dates.map(() => dates[0])); }});`);
  await click('.proposal .primary-button');
  await wait('document.querySelector(".proposal [role=alert]")?.textContent.includes("E3 did not match")');
  assert.equal(await evaluate('document.querySelector(".proposal .primary-button, .error-banner")'), null, 'No retry button or duplicate alert for a partially confirmed write');
  assert.equal(await evaluate('document.querySelector(".toast")'), null, 'No stale success message beside a failed verification');
  await capture('excel-holiday-verification');
  await reopenExcel();
  await contextMode('selection');
  console.log('PASS fixed holiday dates, readable preview, compact receipt and inline verification failure at E3');
  await enableAutoApply();
  await submit('Calculate, then replace the result');
  await wait('document.querySelectorAll(".message--assistant").length === 2 && document.querySelector(".message--assistant:last-child .review-note")');
  assert.equal(requests.at(-1).selection.values[0][0], 10);
  assert.equal(requests.at(-1).selection.formulas[0][0], '=5+5');
  assert.equal(requests.at(-1).agent.completed[0].operations[0].range, 'A1');
  assert.match(await evaluate('document.querySelector(".message--assistant:last-child .review-note").textContent'), /Replaces 1 existing formula/);
  assert.equal(await evaluate('window.__officeRanges.A1.formulas[0][0]'), '=5+5');
  await reopenExcel();
  await contextMode('selection');
  await submit('Calculate, then replace the result');
  assert.equal(await evaluate('window.__officeRanges.A1.formulas[0][0]'), '');
  await evaluate('window.__selectedAddress = "BI12:BO23"');
  failNextChat = true;
  await click('.proposal .primary-button');
  await wait('document.querySelector(".task-outcome")?.textContent.includes("Applied changes remain")');
  assert.equal(requests.at(-1).selection.address, 'A1');
  assert.equal(await evaluate('document.querySelectorAll(".message--user").length'), 1);
  assert.equal(await evaluate('document.querySelector("#prompt").value'), '');
  assert.equal(await evaluate('window.__officeRanges.A1.formulas[0][0]'), '=5+5');
  await reopenExcel();
  console.log('PASS Excel agent: verified calculation read-back, per-step auto-apply guard, pinned selection, failure after a confirmed write');
  await submit('Chart in an edited copy');
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".comparison-table tbody tr"), tr => tr.lastElementChild.classList.contains("formula-cell"))'), [false, true], 'Literal = text remains an ordinary value; the actual formula is highlighted');
  await click('.proposal .secondary-button');
  await wait('document.querySelector(".proposal .primary-button")?.textContent === "Copy opened" || document.querySelector(".error-banner")');
  assert.equal(await evaluate('document.querySelector(".error-banner")?.textContent ?? null'), null);
  assert.match(await evaluate('document.querySelector(".change-report summary").textContent'), /2 cells verified · 2 changed/);
  assert.equal(await evaluate('window.__officeRanges.I4'), undefined, 'No live write for an edited copy');
  const editedFile = Buffer.from(await evaluate('window.__openedCopy'), 'base64');
  const originalParts = unzipSync(sourceFile), editedParts = unzipSync(editedFile);
  for (const part of ['xl/worksheets/sheet2.xml','xl/charts/chart1.xml']) assert.deepEqual(editedParts[part], originalParts[part], `Preserved ${part}`);
  const copiedStyles = strFromU8(editedParts['xl/styles.xml']);
  assert.ok(copiedStyles.includes(strFromU8(originalParts['xl/styles.xml']).match(/<fonts .*?<\/cellStyles>/s)[0]), 'Original fonts, fills, formats and named styles preserved');
  const textStyle = '<dxf><font><color rgb="FF216344"/></font></dxf>';
  assert.ok(copiedStyles.includes(`<dxfs count="1">${textStyle}</dxfs>`), 'The formula rule specifies only font color');
  assert.match(strFromU8(editedParts['xl/worksheets/sheet1.xml']), /<conditionalFormatting sqref="I5"><cfRule type="expression" dxfId="0" priority="1"><formula>_xlfn\.ISFORMULA\(I5\)<\/formula>/);
  const insertedChart = strFromU8(editedParts['xl/charts/chart2.xml']);
  assert.match(insertedChart, /'Sheet1'!\$G\$5:\$G\$7/);
  assert.match(insertedChart, /Revenue &amp; units/);
  assert.match(strFromU8(editedParts['xl/worksheets/sheet1.xml']), /<f>G5\*2<\/f>/);
  await fs.writeFile(path.join(root, 'verified-edited-copy.xlsx'), editedFile);
  await click('[aria-label="New conversation"]');

  // Two rules share the old style. Only the formula highlight should move to the new style.
  const legacyParts = unzipSync(sourceFile);
  const legacyStyle = '<dxf><font><color rgb="FFFFFFFF"/></font><fill><patternFill><bgColor rgb="FF194C40"/></patternFill></fill></dxf>';
  legacyParts['xl/styles.xml'] = strToU8(strFromU8(legacyParts['xl/styles.xml']).replace('<dxfs count="0"/>', `<dxfs count="1">${legacyStyle}</dxfs>`));
  const legacyGroup = '<conditionalFormatting sqref="I5:I9"><cfRule type="expression" dxfId="0" priority="1"><formula>_xlfn.ISFORMULA(I5)</formula></cfRule><cfRule type="expression" dxfId="0" priority="2"><formula>I5&gt;100</formula></cfRule></conditionalFormatting>';
  legacyParts['xl/worksheets/sheet1.xml'] = strToU8(strFromU8(legacyParts['xl/worksheets/sheet1.xml']).replace('<pageMargins ', `${legacyGroup}<pageMargins `));
  await evaluate(`window.__exportSource = '${Buffer.from(zipSync(legacyParts)).toString('base64')}'; window.__openedCopy = null`);
  await submit('Chart in an edited copy');
  await click('.proposal .secondary-button');
  await wait('window.__openedCopy');
  const upgradedParts = unzipSync(Buffer.from(await evaluate('window.__openedCopy'), 'base64'));
  const upgradedSheet = strFromU8(upgradedParts['xl/worksheets/sheet1.xml']);
  assert.ok(strFromU8(upgradedParts['xl/styles.xml']).includes(`<dxfs count="2">${legacyStyle}${textStyle}</dxfs>`));
  assert.ok(upgradedSheet.includes(legacyGroup.replace('dxfId="0"', 'dxfId="1"')), 'The legacy highlight changed in place without touching the other rule');
  assert.equal(upgradedSheet.match(/<conditionalFormatting /g).length, 1);
  await click('[aria-label="New conversation"]');
  await evaluate('window.__officeRanges["C4:G14"].values[1][4] = 99; window.__openedCopy = null');
  await submit('Chart in an edited copy');
  await click('.proposal .secondary-button');
  await wait('document.querySelector(".error-banner")?.textContent.includes("no longer match")');
  assert.equal(await evaluate('window.__openedCopy'), null, 'A stale export never opens a copy');
  await reopenExcel();
  console.log('PASS sliced XLSX export, verified value/formula writes, preserved second sheet/style/existing chart, additional linked chart, stale copy rejection');
  await evaluate('window.__selectedAddress = "BI12:BO23"');
  await contextMode('selection');
  await wait('document.querySelector(".context-detail").textContent.includes("BI12:BO23")');
  await submit('Fill selected cells');
  await click('.proposal-heading');
  assert.equal(await evaluate('document.querySelector(".change-report").open'), true);
  assert.match(await evaluate('document.querySelector(".change-report summary").textContent'), /Compare 84 cell changes/);
  assert.deepEqual(await evaluate('Array.from(document.querySelector(".comparison-table tbody tr").cells, c => c.textContent)'), ['BI12','(blank)','"Column 1"']);
  for (let page = 1; page <= 6; page++) await click('.change-pages button:last-child');
  assert.match(await evaluate('document.querySelector(".change-pages span").textContent'), /73–84 of 84/);
  assert.equal(await evaluate('document.querySelector(".comparison-table tbody tr:last-child th").textContent'), 'BO23');
  assert.equal(await evaluate('document.querySelector(".change-pages button:last-child").disabled'), true);
  assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true);
  await send('Emulation.setDeviceMetricsOverride', { width: 360, height: 840, deviceScaleFactor: 1, mobile: false });
  await evaluate('document.querySelector(".change-report").scrollIntoView({block:"start"})');
  await capture('excel-cell-comparison');
  await click('.proposal .primary-button');
  await wait('document.querySelector(".proposal .secondary-button")?.textContent.includes("Undo cell edit")');
  await evaluate('window.__officeRanges["BI12:BO23"].values[11][6] = 999');
  await click('.proposal .secondary-button');
  await wait('document.querySelector(".error-banner")?.textContent.includes("BO23 has changed")');
  assert.equal(await evaluate('window.__officeRanges["BI12:BO23"].values[0][0]'), 'Column 1');
  await evaluate('window.__officeRanges["BI12:BO23"].values[11][6] = 77');
  await click('.proposal .secondary-button');
  await wait('document.querySelector(".proposal .primary-button").textContent === "Undone"');
  assert.equal(await evaluate('window.__officeRanges["BI12:BO23"].values.flat().every(v => v === "")'), true);
  await submit('Fill selected cells');
  await wait('document.querySelectorAll(".message--assistant").length === 2');
  assert.match(requests.at(-1).history.at(-1).text, /undone/i);
  await click('[aria-label="New conversation"]');
  console.log('PASS Excel compare all 84 cells before Apply, conflict refusal, verified Undo, and fresh chat context');
  await enableAutoApply();
  await submit('Fill selected cells');
  await wait('document.querySelector(".proposal .secondary-button")?.textContent === "Undo cell edit"');
  await click('.proposal .secondary-button');
  await wait('document.querySelector(".proposal .primary-button").textContent === "Undone"');
  await click('[aria-label="New conversation"]');
  await evaluate('const target = window.__officeRanges["BI12:BO23"]; const originals = structuredClone(target.formulas); originals[0][0] = "=5+5"; target.formulas = originals');
  await submit('Fill selected cells');
  assert.match(await evaluate('document.querySelector(".review-note").textContent'), /Replaces 1 existing formula/);
  assert.equal(await evaluate('window.__officeRanges["BI12:BO23"].formulas[0][0]'), '=5+5');
  await evaluate('window.__officeRanges["BI12:BO23"].formulas = window.__officeRanges["BI12:BO23"].formulas.map(row => row.map(() => ""))');
  await click('[aria-label="New conversation"]');
  console.log('PASS Auto-apply offers Undo for a cell edit and requires review before replacing an existing formula');
  failNextChat = true;
  await edit('#prompt', 'create a sample data table');
  await click('[aria-label="Send message"]');
  await wait('document.querySelector(".error-banner") && document.querySelector("#prompt").value === "create a sample data table"');
  assert.equal(await evaluate('document.querySelectorAll(".message--user").length'), 0);
  await click('[aria-label="Send message"]');
  await wait('document.querySelector(".proposal .primary-button")?.textContent === "Applied"');
  assert.equal(await evaluate('document.querySelectorAll(".message--user").length'), 1);
  assert.deepEqual(requests.at(-1).history, []);
  assert.deepEqual(await evaluate('window.__tablesCreated'), []);
  assert.equal(await evaluate('window.__officeRanges["BI12:BO23"].values[11][6]'), 77);
  assert.match(await evaluate('document.querySelector(".change-report summary").textContent'), /84 cells verified · 84 changed/);
  await click('[aria-label="New conversation"]');
  await submit('Convert this range into an Excel Table');
  await wait('document.querySelector(".proposal .primary-button")?.textContent === "Applied"');
  assert.deepEqual(await evaluate('window.__tablesCreated'), [['Sheet1!BI12:BO23', true]]);
  console.log('PASS restored draft, clean retry and 84 ordinary cells; native Excel Table only on explicit conversion');
  await click('[aria-label="New conversation"]');
  await contextMode('sheet');
  await submit('Create a PivotTable');
  await wait('document.querySelector(".proposal .primary-button")?.textContent === "Create PivotTable"');
  assert.equal(await evaluate('window.__pivotSheets'), 0, 'A new worksheet needs explicit review even in Auto-apply');
  assert.match(await evaluate('document.querySelector(".proposal").textContent'), /A1 on a new worksheet/);
  await click('.proposal .primary-button');
  await wait('document.querySelector(".proposal .primary-button")?.textContent === "Applied"');
  assert.equal(await evaluate('window.__pivotSheets'), 1);
  await click('[aria-label="New conversation"]');
  await contextMode('none');
  await evaluate(`Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { async writeText(text) { window.__copiedCode = text; } } })`);
  for (const [prompt, code] of [['Draft Power Query M', 'let Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content]\nin Source'], ['Draft VBA', 'Sub FitColumns()\n    Selection.Columns.AutoFit\nEnd Sub']]) {
    await submit(prompt);
    await wait('document.querySelector(".code-draft button")');
    assert.equal(await evaluate('document.querySelectorAll(".proposal").length'), 0);
    await click('.code-draft button');
    assert.equal(await evaluate('window.__copiedCode'), code);
    assert.equal(await evaluate('document.documentElement.scrollWidth <= innerWidth'), true);
    await click('[aria-label="New conversation"]');
  }
  console.log('PASS reviewed native PivotTable; M and VBA copy only code, without workbook actions or pane overflow');
  const openSettings = () => click('[aria-label="Settings"]');
  const saveSettings = async () => {
    await click('dialog button[type="submit"]');
    await wait('!document.querySelector("dialog")');
  };
  serverConfigured = false;
  await reopenExcel();
  const chatsBeforeHighlight = requests.length;
  await click('.scope-trigger');
  await click('.scope-panel:not([hidden]) .formula-command');
  await wait('document.querySelector(".toast")?.textContent.includes("C4:G14")');
  assert.equal(await evaluate('window.__officeRanges["C4:G14"].conditionalFormats.items[0].custom.rule.formulaR1C1'), '=ISFORMULA(RC)');
  assert.deepEqual(await evaluate('(() => { const {font, fill} = window.__officeRanges["C4:G14"].conditionalFormats.items[0].custom.format; return [font.color, fill.color ?? null]; })()'), ['#216344', null]);
  assert.equal(requests.length, chatsBeforeHighlight, 'Existing cells can be highlighted without Gemini or a key');
  await openSettings();
  assert.equal(await evaluate('document.querySelector("#model").value'), 'gemini-3.5-flash-lite');
  await edit('#api-key', testKey);
  await edit('#model', 'gemini-profile-test');
  await saveSettings();
  await reopenExcel();
  await openSettings();
  assert.equal(await evaluate('document.querySelector("#api-key").value'), testKey);
  assert.equal(await evaluate('document.querySelector("#model").value'), 'gemini-profile-test');
  await edit('#api-key', 'unsaved-draft');
  await click('[aria-label="Close dialog"]');
  await submit('add colors');
  assert.ok(usedTestKey, 'The first chat in a new pane uses the saved key');
  assert.equal(requests.at(-1).model, 'gemini-profile-test', 'Saved model takes priority over server config');

  configStatus = 503;
  await reopenExcel();
  await openSettings();
  assert.equal(await evaluate('document.querySelector("#api-key").value'), testKey, 'A config outage does not erase the connection');
  await click('.dialog-actions .text-button');
  await saveSettings();
  configStatus = 200;
  await reopenExcel();
  await openSettings();
  assert.equal(await evaluate('document.querySelector("#api-key").value'), '');
  assert.equal(await evaluate('document.querySelector("#model").value'), 'gemini-profile-test', 'Clearing the key preserves the model');

  await edit('#api-key', testKey);
  await click('.remember-key input');
  await edit('#model', 'gemini-session-test');
  await saveSettings();
  await submit('add colors');
  assert.ok(usedTestKey, 'Opt-out still allows chat in the current pane');
  await reopenExcel();
  await openSettings();
  assert.equal(await evaluate('document.querySelector(".remember-key input").checked'), false);
  assert.equal(await evaluate('document.querySelector("#api-key").value'), '');
  assert.equal(await evaluate('document.querySelector("#model").value'), 'gemini-session-test');
  await click('[aria-label="Close dialog"]');
  console.log('PASS connection settings: fresh pane restores key/model, cancelled edits, config failure, clearing, session-only key');

  serverConfigured = true;
  await reopenExcel(`Storage.prototype.getItem = Storage.prototype.setItem = () => { throw new DOMException('Blocked', 'SecurityError'); }; Object.defineProperty(window, 'indexedDB', { get() { throw new DOMException('Blocked', 'SecurityError'); } });`);
  await wait('document.querySelector(".excel-host .starter:not(:disabled)")');
  await hasTheme('dark');
  await click('[aria-label="Switch to light theme"]');
  await hasTheme('light');
  await openSettings();
  await edit('#api-key', testKey);
  await edit('#model', 'gemini-blocked-test');
  await saveSettings();
  await wait('document.querySelector(".error-banner")?.textContent.includes("for this session only")');
  await submit('add colors');
  assert.ok(usedTestKey);
  assert.equal(requests.at(-1).model, 'gemini-blocked-test');
  await reopenExcel();
  await openSettings();
  assert.equal(await evaluate('document.querySelector("#model").value'), 'gemini-session-test', 'Failed save leaves the prior durable record intact');
  console.log('PASS storage unavailable: warning, usable session connection, prior settings preserved, manual theme still works');
  assert.deepEqual(errors, [], 'No uncaught browser exceptions');
  await send('Browser.close');
} finally {
  socket?.close();
  chrome.kill();
  await fs.rm(profile, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }).catch(() => {});
}
