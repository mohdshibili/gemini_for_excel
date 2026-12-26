import { lazy, Suspense, useCallback, useEffect, useRef, useState, type FormEvent } from 'react';
import { ArrowDownToLine, ArrowRight, ArrowUp, Asterisk, ChartColumn, Check, CheckCheck, ChevronDown, CircleHelp, Copy, ExternalLink, FileSpreadsheet, Grid2X2, KeyRound, LoaderCircle, MessageSquarePlus, PanelRightClose, RotateCcw, Settings2, Sigma, Sparkles, Square, Table2, WandSparkles, X } from 'lucide-react';
import { type Answer, type Selection, DEFAULT_MODEL, columnName, literalCell, parseRange, validateAnswer } from '../shared/contracts';
import { connectWorkbook, DemoWorkbook, type Workbook } from './workbook';
import { demoAnswer } from './demo';

type Message = { id: string; role: 'user' | 'assistant'; text: string; answer?: Answer; snapshot?: Selection | null; sample?: boolean; applied?: boolean };
const ChartPreview = lazy(() => import('./ChartPreview'));
const starters = [
  { icon: Sigma, title: 'Write a formula', detail: 'Describe it. Get the formula.', prompt: 'Calculate revenue in column F using units in D and unit price in E.' },
  { icon: ChartColumn, title: 'Create a chart', detail: 'Give your selected data a visual.', prompt: 'Create a column chart of revenue using the month labels. Keep each selected data row as a separate observation.' },
  { icon: WandSparkles, title: 'Clean things up', detail: 'Turn messy cells into useful data.', prompt: 'Trim extra whitespace in the selected text cells. Preserve numeric values and formulas.' },
];
const errorText = (error: unknown) => error instanceof Error ? error.message : 'Something went wrong. Please try again.';

export function App() {
  const [workbook, setWorkbook] = useState<Workbook | null>(null);
  const [bootError, setBootError] = useState('');
  const [selection, setSelection] = useState<Selection | null>(null);
  const [selectionError, setSelectionError] = useState('');
  const [messages, setMessages] = useState<Message[]>([]);
  const [prompt, setPrompt] = useState('');
  const [attached, setAttached] = useState(true);
  const [busy, setBusy] = useState(false);
  const [applying, setApplying] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const [settings, setSettings] = useState(false);
  const [help, setHelp] = useState(false);
  const [key, setKey] = useState('');
  const [model, setModel] = useState(DEFAULT_MODEL);
  const [serverKey, setServerKey] = useState(false);
  const [configReady, setConfigReady] = useState(false);
  const [revision, setRevision] = useState(0);
  const controller = useRef<AbortController | null>(null);
  const requestBusy = useRef(false);
  const bottom = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const hasKey = Boolean(key || serverKey);
  const sample = workbook?.mode === 'demo' && !hasKey;

  useEffect(() => {
    let alive = true;
    connectWorkbook().then((w) => { if (alive) setWorkbook(w); }).catch((e) => { if (alive) setBootError(errorText(e)); });
    fetch('/api/config').then(async (response) => {
      if (!response.ok) throw new Error('The local API server is unavailable. Run npm run dev.');
      return response.json();
    }).then((config: { configured: boolean; model: string }) => {
      if (alive) { setServerKey(config.configured); setModel(config.model); setConfigReady(true); }
    }).catch((e) => { if (alive) { setError(errorText(e)); setConfigReady(true); } });
    return () => { alive = false; controller.current?.abort(); };
  }, []);

  const refreshSelection = useCallback(async () => {
    if (!workbook) return;
    try { setSelection(await workbook.readSelection()); setSelectionError(''); setRevision((r) => r + 1); }
    catch (e) { setSelection(null); setSelectionError(errorText(e)); }
  }, [workbook]);
  useEffect(() => { void refreshSelection(); return workbook?.subscribe(() => { void refreshSelection(); }); }, [workbook, refreshSelection]);
  useEffect(() => { bottom.current?.scrollIntoView({ behavior: 'instant', block: 'end' }); }, [messages, busy]);
  useEffect(() => { if (!notice) return; const timer = setTimeout(() => setNotice(''), 3500); return () => clearTimeout(timer); }, [notice]);

  async function send(event?: FormEvent, supplied?: string) {
    event?.preventDefault();
    const text = (supplied ?? prompt).trim();
    if (!text || !workbook || requestBusy.current) return;
    if (!hasKey && workbook.mode === 'excel') { setSettings(true); setError('Connect your Gemini API key to start.'); return; }
    requestBusy.current = true;
    setBusy(true); setError('');
    let snapshot: Selection | null = null;
    const abort = new AbortController();
    controller.current = abort;
    try {
      if (attached) { snapshot = await workbook.readSelection(); setSelection(snapshot); }
      const userMessage: Message = { id: crypto.randomUUID(), role: 'user', text, snapshot };
      setMessages((current) => [...current, userMessage]);
      setPrompt('');
      let answer: Answer;
      if (sample) answer = validateAnswer(demoAnswer(text, snapshot), snapshot);
      else {
        const response = await fetch('/api/chat', {
          method: 'POST', signal: abort.signal,
          headers: { 'Content-Type': 'application/json', ...(key ? { 'x-gemini-key': key } : {}) },
          body: JSON.stringify({ prompt: text, model, selection: snapshot, history: messages.slice(-12).map((m) => ({ role: m.role, text: m.text + (m.applied ? '\n[Changes were applied by the user.]' : '') })) }),
        });
        const body = await response.json();
        if (!response.ok) throw new Error(body.error || 'The request failed. Please try again.');
        answer = validateAnswer(body, snapshot);
      }
      if (!abort.signal.aborted) setMessages((current) => [...current, { id: crypto.randomUUID(), role: 'assistant', text: answer.message, answer, snapshot, sample }]);
    } catch (e) {
      if (abort.signal.aborted) setNotice('Request stopped.');
      else { setError(errorText(e)); setPrompt(text); }
    } finally { setBusy(false); requestBusy.current = false; controller.current = null; }
  }

  async function apply(message: Message) {
    if (!workbook || !message.snapshot || !message.answer || applying) return;
    setApplying(true); setError('');
    try {
      await workbook.apply(message.answer.actions, message.snapshot);
      setMessages((current) => current.map((m) => m.id === message.id ? { ...m, applied: true } : m));
      setNotice(workbook.mode === 'demo' ? 'Changes applied to the sample workbook.' : 'Changes applied to your workbook.');
      await refreshSelection();
    } catch (e) { setError(errorText(e)); }
    finally { setApplying(false); }
  }

  const newChat = () => { if (busy || applying) return; setMessages([]); setError(''); setPrompt(''); input.current?.focus(); };
  const copy = async (text: string) => { try { await navigator.clipboard.writeText(text); setNotice('Copied to clipboard.'); } catch { setError('Clipboard access is unavailable. Select and copy the text instead.'); } };

  if (bootError) return <main className="boot-state"><Asterisk size={40} /><h1>Let’s connect to Excel.</h1><p>{bootError}</p><a className="primary-button" href="/">Open browser demo <ArrowRight size={16} /></a></main>;
  if (!workbook) return <main className="boot-state"><LoaderCircle className="spin" size={28} /><p>Opening your workspace…</p></main>;

  return <div className={`app ${workbook.mode === 'excel' ? 'excel-host' : 'browser-host'}`}>
    {workbook.mode === 'demo' && <header className="workspace-header">
      <a className="workspace-brand" href="/" aria-label="Gemini for Excel home"><span className="brand-mark"><Asterisk size={25} /></span><span>Gemini <span className="brand-for">for Excel</span></span></a>
      <div className="header-actions"><span className="preview-tag">Browser preview</span><button className="text-button setup-button" onClick={() => setHelp(true)}>Open in Excel <ArrowUp className="diagonal" size={16} /></button><button className="icon-button" aria-label="Setup help" onClick={() => setHelp(true)}><CircleHelp size={19} /></button></div>
    </header>}
    <main className="workspace wrap">
      {workbook instanceof DemoWorkbook && <WorkbookPreview workbook={workbook} revision={revision} onError={setError} onReset={() => { workbook.reset(); newChat(); }} />}
      <aside className="assistant" aria-label="Gemini assistant">
        <header className="assistant-header"><div className="assistant-title"><Asterisk size={24} strokeWidth={1.8} /><span>Gemini</span><span className="assistant-subtitle">for Excel</span></div><div className="toolbar-actions"><button className="icon-button" aria-label="New conversation" title="New conversation" disabled={busy || applying} onClick={newChat}><MessageSquarePlus size={18} /></button><button className="icon-button" aria-label="Settings" title="Settings" onClick={() => setSettings(true)}><Settings2 size={18} /></button></div></header>
        <div className="connection-row"><button className="connection-button" onClick={() => setSettings(true)}><span className={`status-dot ${hasKey ? 'connected' : ''}`} />{hasKey ? 'Gemini connected' : sample ? 'Sample mode' : 'Connect Gemini'}<ChevronDown size={13} /></button><span>{workbook.mode === 'excel' ? 'Excel connected' : 'Try it below'}</span></div>
        <div className="chat-scroll">
          {!messages.length && <section className="welcome">
            <div className="welcome-symbol"><Asterisk size={42} strokeWidth={1.35} /><span className="symbol-dot" /></div>
            <h1>A little help.<br />A lot less cell work.</h1>
            <p>Ask a question, build a formula, or make sense of your spreadsheet.</p>
            <div className="starters">{starters.map((starter) => <button key={starter.title} className="starter" disabled={busy || !configReady} onClick={() => { void send(undefined, starter.prompt); }}><span className="starter-icon"><starter.icon size={19} strokeWidth={1.65} /></span><span><strong>{starter.title}</strong><small>{starter.detail}</small></span><ArrowRight size={16} className="starter-arrow" /></button>)}</div>
          </section>}
          <div className="messages" aria-live="polite" aria-relevant="additions">{messages.map((message) => <article key={message.id} className={`message message--${message.role}`}>
            {message.role === 'assistant' && <div className="message-byline"><Asterisk size={18} />Gemini {message.sample && <span>Sample response</span>}</div>}
            {message.role === 'user' && message.snapshot && <div className="message-context"><Grid2X2 size={12} />{message.snapshot.sheetName}!{message.snapshot.address}</div>}
            <p className="message-text">{message.text}</p>
            {!!message.answer?.actions.length && <Proposal message={message} mode={workbook.mode} applying={applying} busy={busy} onApply={() => { void apply(message); }} onCopy={() => { void copy(JSON.stringify(message.answer?.actions, null, 2)); }} />}
            {message.role === 'assistant' && <button className="copy-message" onClick={() => { void copy(message.text); }}><Copy size={13} />Copy response</button>}
          </article>)}</div>
          {busy && <div className="thinking" role="status"><Asterisk size={18} className="spin" /><span>{attached ? 'Working with your selection…' : 'Thinking…'}</span></div>}
          <div ref={bottom} />
        </div>
        <div className="composer-area">
          {(error || selectionError) && <div className="error-banner" role="alert"><span>{error || selectionError}</span><button aria-label="Dismiss error" className="icon-button" onClick={() => { setError(''); setSelectionError(''); }}><X size={16} /></button></div>}
          <div className="selection-row"><label className="attach-label"><input type="checkbox" checked={attached} onChange={(e) => setAttached(e.target.checked)} /><Grid2X2 size={14} /><span><strong>Include selected cells</strong><small>{selection ? `${selection.sheetName}!${selection.address}` : 'No selection'}{!attached && ' · Not included'}</small></span></label><button className="icon-button small" aria-label="Refresh selection" title="Refresh selection" onClick={() => { void refreshSelection(); }}><RotateCcw size={14} /></button></div>
          {!attached && <p className="attachment-hint">Include your selection to create charts or edit cells.</p>}
          <form className="composer" onSubmit={send}><label className="sr-only" htmlFor="prompt">Ask Gemini about your spreadsheet</label><textarea ref={input} id="prompt" value={prompt} maxLength={8000} rows={3} placeholder="What would you like to do?" onChange={(e) => setPrompt(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) { e.preventDefault(); void send(); } }} /><div className="composer-bottom"><span>{sample ? <><Sparkles size={13} />Try a sample prompt</> : <><Asterisk size={14} />{model.replace('gemini-', 'Gemini ')}</>}</span>{busy ? <button type="button" className="send-button" aria-label="Stop request" onClick={() => controller.current?.abort()}><Square size={15} fill="currentColor" /></button> : <button className="send-button" aria-label="Send message" type="submit" disabled={!prompt.trim() || !configReady || applying}><ArrowUp size={20} /></button>}</div></form>
          <p className="composer-footnote">{sample ? <>Local demo. <button onClick={() => setSettings(true)}>Connect your API key</button> for Gemini.</> : attached ? 'Selected cells and chat are sent to Google Gemini.' : 'Only your prompt and chat are sent to Google Gemini.'}</p>
        </div>
      </aside>
    </main>
    {workbook.mode === 'demo' && <footer className="workspace-footer"><span><span className="status-dot connected" />A workspace for thinking in cells.</span><span>Built with the Gemini API <Asterisk size={14} /></span></footer>}
    {notice && <div className="toast" role="status"><Check size={16} />{notice}</div>}
    {settings && <SettingsDialog apiKey={key} model={model} serverKey={serverKey} onClose={() => setSettings(false)} onSave={(newKey, newModel) => { setKey(newKey); setModel(newModel); setSettings(false); setError(''); setNotice('Settings saved for this session.'); }} />}
    {help && <Dialog title="Bring Gemini into Excel" onClose={() => setHelp(false)}><p className="dialog-intro">Keep the local server running, then load the add-in in Microsoft Excel.</p><ol className="setup-steps"><li><strong>Connect your key</strong><p>Open Settings and paste a Gemini API key, or set <code>GEMINI_API_KEY</code> in your <code>.env</code> file.</p></li><li><strong>Enable local HTTPS</strong><p>Run <code>npm run certs</code>, set <code>HTTPS=true</code> in <code>.env</code>, then restart <code>npm run dev</code>.</p></li><li><strong>Load the add-in</strong><p>On Windows with Excel installed, run <code>npm run sideload</code>. Or upload <code>manifest.xml</code> through Excel on the web’s add-in upload option.</p></li><li><strong>Open your assistant</strong><p>Choose <strong>Gemini</strong> on Excel’s Home ribbon. Select cells and ask your first question.</p></li></ol><a className="secondary-button" href="https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing" target="_blank" rel="noreferrer">Microsoft sideloading guide <ExternalLink size={15} /></a></Dialog>}
  </div>;
}

function Proposal({ message, mode, applying, busy, onApply, onCopy }: { message: Message; mode: Workbook['mode']; applying: boolean; busy: boolean; onApply: () => void; onCopy: () => void }) {
  const actions = message.answer!.actions;
  const charts = actions.filter((action) => action.kind === 'chart').length;
  const cells = actions.reduce((count, action) => count + (action.kind === 'chart' ? 0 : action.cells.flat().length), 0);
  const chartOnly = charts === actions.length;
  return <div className="proposal">
    <div className="proposal-heading"><span>{chartOnly ? <ChartColumn size={16} /> : <Table2 size={16} />}{chartOnly ? 'Chart preview' : 'Proposed changes'}</span><span>{[cells ? `${cells} cells` : '', charts ? `${charts} chart${charts > 1 ? 's' : ''}` : ''].filter(Boolean).join(' · ')}</span></div>
    {actions.map((action, i) => action.kind === 'chart' ? <Suspense key={i} fallback={<p className="chart-loading" role="status">Loading chart preview…</p>}><ChartPreview action={action} snapshot={message.snapshot!} /></Suspense> : <details key={i} open><summary><span>{action.label}</span><code>{action.range}</code></summary><div className="proposal-table-scroll"><table className="proposal-table"><tbody>{action.cells.slice(0, 30).map((row, ri) => <tr key={ri}><th>{parseRange(action.range).startRow + ri + 1}</th>{row.map((cell, ci) => <td key={ci}>{String(cell)}</td>)}</tr>)}</tbody></table>{action.cells.length > 30 && <p className="truncated-note">Showing 30 of {action.cells.length} rows. Copy the proposal to review all cells.</p>}</div></details>)}
    <div className="proposal-actions"><button className="primary-button" disabled={message.applied || applying || busy} onClick={onApply}>{message.applied ? <CheckCheck size={16} /> : applying ? <LoaderCircle size={16} className="spin" /> : chartOnly ? <ChartColumn size={16} /> : <Check size={16} />}{message.applied ? chartOnly ? 'Chart created' : 'Applied' : chartOnly ? `Create chart${charts > 1 ? 's' : ''}` : 'Apply changes'}</button><button className="icon-button" aria-label="Copy complete proposal" title="Copy complete proposal" onClick={onCopy}><Copy size={16} /></button></div>
    <p className="proposal-note">{message.snapshot?.sheetName} · {chartOnly ? `Adds ${charts > 1 ? 'charts' : 'a chart'} without replacing cells` : 'Replaces the cells shown above'}{mode === 'demo' ? ' in the sample workbook' : ''}.</p>
  </div>;
}

function WorkbookPreview({ workbook, revision, onError, onReset }: { workbook: DemoWorkbook; revision: number; onError: (message: string) => void; onReset: () => void }) {
  const [rangeText, setRangeText] = useState(workbook.address);
  const anchor = useRef({ row: 0, col: 0 });
  const r = parseRange(workbook.address);
  useEffect(() => setRangeText(workbook.address), [workbook, revision]);
  function select(row: number, col: number, extend: boolean) {
    if (!extend) anchor.current = { row, col };
    const a = anchor.current;
    workbook.select(extend ? `${columnName(Math.min(a.col, col))}${Math.min(a.row, row) + 1}:${columnName(Math.max(a.col, col))}${Math.max(a.row, row) + 1}` : `${columnName(col)}${row + 1}`);
  }
  function download() {
    const csv = workbook.data.map((row) => row.map((cell) => `"${String(literalCell(cell)).replace(/"/g, '""')}"`).join(',')).join('\r\n');
    const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
    const link = document.createElement('a'); link.href = url; link.download = 'sample-sales.csv'; link.click(); URL.revokeObjectURL(url);
  }
  return <section className="workbook-panel" aria-label="Sample workbook">
    <div className="workbook-heading"><div><div className="eyebrow">YOUR WORKBOOK, WITH A LITTLE MORE POSSIBILITY</div><h2>Room to think.<br /><span>Help with the details.</span></h2></div><p>Meet your new spreadsheet sidekick.<br /> Try a prompt with the sample data to get started.</p></div>
    <div className="sheet-window"><div className="file-header"><div><FileSpreadsheet size={19} /><strong>Monthly sales</strong><span>.xlsx</span></div><div className="file-actions"><span className="sample-label">Sample workbook</span><button className="icon-button" aria-label="Download sample CSV" title="Download sample CSV" onClick={download}><ArrowDownToLine size={17} /></button><button className="icon-button" aria-label="Reset sample workbook" title="Reset sample workbook" onClick={onReset}><RotateCcw size={16} /></button></div></div>
      <div className="sheet-toolbar"><form onSubmit={(e) => { e.preventDefault(); try { workbook.select(rangeText); onError(''); } catch (error) { onError(errorText(error)); } }}><label className="sr-only" htmlFor="range">Selected range</label><input id="range" value={rangeText} onChange={(e) => setRangeText(e.target.value)} aria-label="Selected range" /><ChevronDown size={12} /></form><span className="fx">ƒx</span><span className="formula-display">{r.rows * r.cols === 1 ? String(workbook.formulas[r.startRow]?.[r.startCol] ?? '') : 'Select a cell to view its value or formula'}</span></div>
      <div className="sheet-scroll"><table className="spreadsheet" aria-label="Sample sales data. Click a cell, then Shift-click to select a range."><thead><tr><th className="corner" aria-label="Row numbers" />{Array.from({ length: 6 }, (_, col) => <th key={col} className={col >= r.startCol && col <= r.endCol ? 'col-selected' : ''}>{columnName(col)}</th>)}</tr></thead><tbody>{Array.from({ length: 20 }, (_, row) => <tr key={row}><th className={row >= r.startRow && row <= r.endRow ? 'row-selected' : ''}>{row + 1}</th>{Array.from({ length: 6 }, (_, col) => {
        const value = workbook.data[row]?.[col] ?? '';
        const selected = row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol;
        const edges = selected ? `${row === r.startRow ? ' top-edge' : ''}${row === r.endRow ? ' bottom-edge' : ''}${col === r.startCol ? ' left-edge' : ''}${col === r.endCol ? ' right-edge' : ''}` : '';
        return <td key={col} className={`${row === 0 ? 'data-header ' : ''}${selected ? 'selected ' : ''}${typeof value === 'number' ? 'numeric ' : ''}${edges}`}><button aria-label={`${columnName(col)}${row + 1}: ${value === '' ? 'empty' : value}`} onClick={(e) => select(row, col, e.shiftKey)} onKeyDown={(e) => { const delta: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }; const move = delta[e.key]; if (!move) return; e.preventDefault(); const nextRow = Math.max(0, Math.min(19, row + move[0])); const nextCol = Math.max(0, Math.min(5, col + move[1])); select(nextRow, nextCol, e.shiftKey); const table = e.currentTarget.closest('table'); (table?.rows[nextRow + 1]?.cells[nextCol + 1]?.firstElementChild as HTMLButtonElement | null)?.focus(); }}>{typeof value === 'number' ? value.toLocaleString('en-US', { maximumFractionDigits: 2 }) : String(value)}</button></td>;
      })}</tr>)}</tbody></table></div><div className="sheet-bottom"><span className="sheet-tab"><Table2 size={14} />Sales</span><span>{r.rows * r.cols} cells selected</span></div>
    </div><div className="workbook-caption"><span><Grid2X2 size={15} />Click or Shift-click cells to change the selection.</span><button className="text-button" onClick={() => workbook.select('A1:F9')}>Select sample data <ArrowRight size={14} /></button></div>
    {!!workbook.charts.length && <section className="workbook-charts" aria-label="Created charts"><h3>Workbook charts <span>{workbook.charts.length}</span></h3>{workbook.charts.map((chart) => <div className="workbook-chart" key={chart.id}><Suspense fallback={<p className="chart-loading" role="status">Loading chart…</p>}><ChartPreview action={chart.action} snapshot={chart.snapshot} /></Suspense></div>)}<p className="chart-source">Sample charts capture the data when created. Charts created in Excel stay linked to their source cells.</p></section>}
    <div className="demo-disclaimer"><PanelRightClose size={17} /><p>This is a browser preview. Your sample edits stay in this tab.<br /><span>Load the add-in in Excel to work with your own workbook.</span></p></div>
  </section>;
}

function Dialog({ title, onClose, children }: { title: string; onClose: () => void; children: React.ReactNode }) {
  const ref = useRef<HTMLDialogElement>(null);
  useEffect(() => { const dialog = ref.current; dialog?.showModal(); return () => dialog?.close(); }, []);
  return <dialog ref={ref} className="dialog" onCancel={onClose} onClick={(e) => { if (e.target === e.currentTarget) { const bounds = e.currentTarget.getBoundingClientRect(); if (e.clientX < bounds.left || e.clientX > bounds.right || e.clientY < bounds.top || e.clientY > bounds.bottom) onClose(); } }} aria-labelledby="dialog-title"><div className="dialog-header"><h2 id="dialog-title">{title}</h2><button className="icon-button" aria-label="Close dialog" onClick={onClose}><X size={19} /></button></div>{children}</dialog>;
}

function SettingsDialog({ apiKey, model, serverKey, onClose, onSave }: { apiKey: string; model: string; serverKey: boolean; onClose: () => void; onSave: (key: string, model: string) => void }) {
  const [draftKey, setDraftKey] = useState(apiKey);
  const [draftModel, setDraftModel] = useState(model);
  const [show, setShow] = useState(false);
  const [error, setError] = useState('');
  return <Dialog title="Make it your assistant" onClose={onClose}><p className="dialog-intro">Connect Gemini to ask your own questions and work with your data.</p><form onSubmit={(e) => { e.preventDefault(); if (!/^gemini-[a-z0-9.-]+$/.test(draftModel.trim())) { setError('Enter a valid Gemini model ID.'); return; } onSave(draftKey.trim(), draftModel.trim()); }}><label className="field-label" htmlFor="api-key">Gemini API key {serverKey && <span>Server key configured</span>}</label><div className="key-field"><KeyRound size={17} /><input autoComplete="off" spellCheck={false} id="api-key" type={show ? 'text' : 'password'} value={draftKey} maxLength={256} placeholder={serverKey ? 'Optional: override server key' : 'Paste your API key'} onChange={(e) => setDraftKey(e.target.value)} /><button type="button" className="text-button" onClick={() => setShow(!show)}>{show ? 'Hide' : 'Show'}</button></div><p className="field-help">Kept in memory for this tab only. For a persistent connection, use your server’s <code>.env</code> file.</p><a className="inline-link" href="https://aistudio.google.com/apikey" target="_blank" rel="noreferrer">Get a key in Google AI Studio <ExternalLink size={13} /></a><label className="field-label model-label" htmlFor="model">Model</label><input className="text-input" id="model" value={draftModel} onChange={(e) => setDraftModel(e.target.value)} list="models" required maxLength={100} /><datalist id="models"><option value="gemini-helium" /><option value="gemini-3.8-flash" /><option value="gemini-3.5-flash-lite" /><option value="gemini-4-neon" /></datalist><p className="field-help">Use a text model available to your API project.</p><div className="data-note"><Grid2X2 size={18} /><p>When attached, your selected cells and formulas are sent to Google with your prompt and recent chat. Your entire workbook is never uploaded.</p></div>{error && <p className="field-error" role="alert">{error}</p>}<div className="dialog-actions"><button type="button" className="text-button" onClick={() => { setDraftKey(''); }}>{draftKey ? 'Clear key' : 'No session key'}</button><button className="primary-button" type="submit">Save settings <ArrowRight size={16} /></button></div></form></Dialog>;
}
