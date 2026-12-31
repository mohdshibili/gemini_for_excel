import { lazy, Suspense, useCallback, useEffect, useRef, useState, type FormEvent } from 'react';
import { ArrowDownToLine, ArrowRight, ArrowUp, Asterisk, ChartColumn, Check, CheckCheck, ChevronDown, Copy, ExternalLink, FileSpreadsheet, Grid2X2, KeyRound, LoaderCircle, MessageSquarePlus, Monitor, Moon, RotateCcw, Settings2, ShieldCheck, Square, Sun, Table2, WandSparkles, X } from 'lucide-react';
import { type Answer, type CellFormat, type ChatRequest, type ContextMode, type Selection, DEFAULT_MODEL, MAX_REQUEST_BYTES, columnName, literalCell, modelIdSchema, parseRange, sourceSnapshot } from '../shared/contracts';
import { connectWorkbook, DemoWorkbook, UnconfirmedWrite, type Workbook } from './workbook';
import { needsFormulaReview } from './auto-apply';
import { isCellWrite, summarizeChanges, type ChangeReport } from './change-report';
import { CellComparison } from './CellComparison';
import { agentExample, demoAnswer } from './demo';
import { runWorksheetTask } from './worksheet-task';
import { useTheme, type ThemePreference } from './theme';
import { loadConnection, storeConnection, type Connection } from './connection';
import { workbookExamples } from './examples';
import { FORMULA_FILL, FORMULA_TEXT } from './formula-highlight';
import './styles.css';

type Message = { id: string; role: 'user' | 'assistant'; text: string; answer?: Answer; snapshot?: Selection | null; sample?: boolean; applied?: boolean; editedCopy?: boolean; undone?: boolean; preview?: ChangeReport; report?: ChangeReport; unconfirmed?: boolean; reviewNote?: string; step?: number; stopped?: string };
const ChartPreview = lazy(() => import('./ChartPreview'));
const sheetExamples = ['Summarize this data', 'Create a chart', 'Add colors'];
const generalExamples = ['When should I use XLOOKUP?', 'Explain absolute cell references'];
const errorText = (error: unknown) => error instanceof Error ? error.message : 'Something went wrong. Please try again.';

function replyText(message: Message) {
  const draft = message.answer?.draft;
  return draft ? `${message.text}\n\n${draft.language} (manual draft):\n${draft.code}` : message.text;
}

export function App() {
  const [workbook, setWorkbook] = useState<Workbook | null>(null);
  const [bootError, setBootError] = useState('');
  const [selection, setSelection] = useState<Selection | null>(null);
  const [selectionError, setSelectionError] = useState('');
  const [messages, setMessages] = useState<Message[]>([]);
  const [prompt, setPrompt] = useState(() => {
    const params = new URLSearchParams(location.search);
    if (params.get('host') === 'excel') return '';
    return workbookExamples.find(({ id }) => id === params.get('example'))?.prompt ?? '';
  });
  const [contextMode, setContextMode] = useState<ContextMode>('sheet');
  const [busy, setBusy] = useState(false);
  const [awaitingStep, setAwaitingStep] = useState('');
  const [writeOperation, setWriteOperation] = useState<'apply' | 'undo' | 'highlight' | null>(null);
  const applying = writeOperation !== null;
  const [autoApply, setAutoApply] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const [settings, setSettings] = useState(false);
  const [connection, setConnection] = useState<Connection>({ key: '', model: DEFAULT_MODEL, rememberKey: true });
  const { key, model } = connection;
  const [serverKey, setServerKey] = useState(false);
  const [configReady, setConfigReady] = useState(false);
  const [revision, setRevision] = useState(0);
  const controller = useRef<AbortController | null>(null);
  const approval = useRef<(() => void) | null>(null);
  const requestBusy = useRef(false);
  const writeBusy = useRef(false);
  const contextReadId = useRef(0);
  const conversation = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const hasKey = Boolean(key || serverKey);
  const sample = workbook?.mode === 'demo' && !hasKey;
  const { theme, preference, setTheme } = useTheme(workbook?.mode === 'excel');

  useEffect(() => {
    let alive = true;
    connectWorkbook().then((w) => { if (alive) setWorkbook(w); }).catch((e) => { if (alive) setBootError(errorText(e)); });
    const configRequest = fetch('/api/config', { signal: AbortSignal.timeout?.(10000) }).then(async (response): Promise<{ configured: boolean; model: string }> => {
      if (!response.ok) throw new Error('Could not load the server settings.');
      return response.json();
    });
    void Promise.allSettled([configRequest, loadConnection()]).then(([config, saved]) => {
      if (!alive) return;
      const defaults = config.status === 'fulfilled' ? config.value : { configured: false, model: DEFAULT_MODEL };
      setServerKey(defaults.configured);
      setConnection((saved.status === 'fulfilled' && saved.value) || { key: '', model: defaults.model, rememberKey: true });
      if (saved.status === 'rejected') setError('Could not read the saved connection in this profile. Open Settings to enter it again.');
      else if (config.status === 'rejected') setError('Could not load the server settings. Check your connection.');
      setConfigReady(true);
    });
    return () => { alive = false; controller.current?.abort(); };
  }, []);

  const refreshSelection = useCallback(async () => {
    if (!workbook) return;
    const readId = ++contextReadId.current;
    setRevision((r) => r + 1);
    if (contextMode === 'none') { setSelection(null); setSelectionError(''); return; }
    try {
      const data = await (contextMode === 'sheet' ? workbook.readSheet() : workbook.readSelection());
      if (readId === contextReadId.current) { setSelection(data); setSelectionError(''); }
    } catch (e) { if (readId === contextReadId.current) { setSelection(null); setSelectionError(errorText(e)); } }
  }, [workbook, contextMode]);
  useEffect(() => {
    setSelection(null); setSelectionError('');
    void refreshSelection();
    let timer: ReturnType<typeof setTimeout>;
    const unsubscribe = workbook?.subscribe(() => { clearTimeout(timer); timer = setTimeout(() => { void refreshSelection(); }, 150); });
    return () => { ++contextReadId.current; clearTimeout(timer); unsubscribe?.(); };
  }, [workbook, refreshSelection]);
  const latest = messages.at(-1);
  useEffect(() => {
    const pane = conversation.current;
    if (!pane) return;
    const reply = pane.querySelector('.message:last-child');
    if ((awaitingStep || (!busy && latest?.preview)) && !latest?.unconfirmed && reply) {
      // Start a long review at the explanation, keeping the outer workbook in place.
      pane.scrollTop += reply.getBoundingClientRect().top - pane.getBoundingClientRect().top - 12;
    } else pane.scrollTop = pane.scrollHeight;
  }, [latest, busy, awaitingStep]);
  useEffect(() => { if (!notice) return; const timer = setTimeout(() => setNotice(''), 3500); return () => clearTimeout(timer); }, [notice]);

  async function waitForApproval(id: string, signal: AbortSignal) {
    signal.throwIfAborted();
    setAwaitingStep(id);
    try {
      await new Promise<void>((resolve, reject) => {
        const stop = () => reject(signal.reason);
        signal.addEventListener('abort', stop, { once: true });
        approval.current = () => { signal.removeEventListener('abort', stop); resolve(); };
      });
    } finally { approval.current = null; setAwaitingStep(''); }
    signal.throwIfAborted();
  }

  async function send(event?: FormEvent, supplied?: string) {
    event?.preventDefault();
    const text = (supplied ?? prompt).trim();
    if (!text || !workbook || requestBusy.current || writeBusy.current || !configReady) return;
    if (!hasKey && workbook.mode === 'excel') { setSettings(true); setError('Connect your Gemini API key to start.'); return; }
    requestBusy.current = true;
    setBusy(true); setError('');
    let snapshot: Selection | null = null;
    const abort = new AbortController();
    const userId = crypto.randomUUID();
    let lastReply = '';
    controller.current = abort;
    try {
      if (contextMode !== 'none') {
        snapshot = await (contextMode === 'sheet' ? workbook.readSheet() : workbook.readSelection());
        ++contextReadId.current;
        setSelection(snapshot); setSelectionError('');
      }
      abort.signal.throwIfAborted();
      const userMessage: Message = { id: userId, role: 'user', text, snapshot };
      setMessages((current) => [...current, userMessage]);
      setPrompt('');
      const history = messages.slice(-12).map((m) => ({ role: m.role, text: replyText(m).slice(0, 15900) + (m.undone ? '\n[Edit undone. Original cell contents restored.]' : m.unconfirmed ? '\n[Excel could not confirm these changes.]' : m.editedCopy ? '\n[Opened an edited copy. Original unchanged.]' : m.applied ? '\n[Changes applied to the worksheet.]' : m.stopped ? '\n[Task stopped before applying this step.]' : '') }));
      async function plan(selection: Selection | null, agent: ChatRequest['agent']) {
        if (sample) return demoAnswer(text, selection, agent);
        const payload = JSON.stringify({ prompt: text, model, selection, history, agent });
        if (new TextEncoder().encode(payload).byteLength > MAX_REQUEST_BYTES) throw new Error('The sheet data and chat exceed 2 MB. Choose Selection to share fewer cells, or start a new conversation.');
        const response = await fetch('/api/chat', {
          method: 'POST', signal: abort.signal,
          headers: { 'Content-Type': 'application/json', ...(key ? { 'x-gemini-key': key } : {}) },
          body: payload,
        });
        const body = await response.json();
        if (!response.ok) throw new Error(body.error || 'The request failed. Please try again.');
        return body;
      }
      await runWorksheetTask({ source: snapshot, workbook, signal: abort.signal, plan, present: async (answer, observation, step) => {
        const reply: Message = { id: crypto.randomUUID(), role: 'assistant', text: answer.message, answer, snapshot: observation, sample, step: answer.nextStep || step > 1 ? step : undefined };
        if (observation && answer.actions.some(isCellWrite)) reply.preview = summarizeChanges(answer.actions, observation);
        if (autoApply && answer.actions.some(action => action.kind === 'pivot')) reply.reviewNote = 'Review required: each PivotTable adds a worksheet.';
        else if (reply.preview?.replacedFormulas) {
          const count = reply.preview.replacedFormulas;
          reply.reviewNote = `Replaces ${count} existing ${count === 1 ? 'formula with a fixed value' : 'formulas with fixed values'}.`;
        } else if (autoApply && reply.preview?.possiblyReplacesFormula) reply.reviewNote = 'Review required: a destination starts with “=”. Confirm before replacing its contents with a fixed value.';
        else if (autoApply && observation && needsFormulaReview(answer.actions, observation)) reply.reviewNote = 'Review required: this plan uses a formula outside Auto-apply’s local arithmetic and aggregate functions.';
        lastReply = reply.id;
        setMessages(current => [...current, reply]);
        if (!observation || !answer.actions.length || (workbook.mode === 'demo' && answer.actions.some(a => a.kind === 'pivot'))) return;
        if (!autoApply || reply.reviewNote) {
          if (!answer.nextStep) return;
          await waitForApproval(reply.id, abort.signal);
        }
        const report = await apply(reply);
        if (!report && answer.nextStep) setMessages(current => current.map(m => m.id === reply.id ? { ...m, stopped: 'Task stopped. This step could not be confirmed.' } : m));
        return report;
      } });
    } catch (e) {
      if (lastReply) {
        const detail = abort.signal.aborted ? 'Task stopped.' : `Task stopped. ${errorText(e)}`;
        setMessages(current => current.map(m => m.id === lastReply ? { ...m, stopped: detail } : m));
      } else {
        setMessages(current => current.filter(message => message.id !== userId));
        setPrompt(text);
      }
      if (abort.signal.aborted) setNotice('Request stopped.');
      else if (!lastReply) setError(errorText(e));
    } finally { setBusy(false); requestBusy.current = false; controller.current = null; }
  }

  async function apply(message: Message, copy = false) {
    if (!workbook || !message.snapshot || !message.answer || message.undone || message.applied || message.editedCopy || message.unconfirmed || message.stopped || writeBusy.current) return;
    writeBusy.current = true;
    setWriteOperation('apply'); setError('');
    try {
      const write = copy ? workbook.openEditedCopy : workbook.apply;
      if (!write) throw new Error('This Excel host cannot open an edited copy.');
      const report = await write.call(workbook, message.answer.actions, message.snapshot);
      setMessages((current) => current.map((m) => m.id === message.id ? { ...m, applied: !copy, editedCopy: copy, preview: undefined, report } : m));
      setNotice(copy ? 'Edited copy opened in Excel. Save it to keep your changes.' : workbook.mode === 'demo' ? 'Changes applied to the sample workbook.' : 'Changes applied to your workbook.');
      await refreshSelection();
      return report;
    } catch (e) {
      if (e instanceof UnconfirmedWrite) setMessages(current => current.map(m => m.id === message.id ? { ...m, unconfirmed: true } : m));
      setError(errorText(e));
    } finally { writeBusy.current = false; setWriteOperation(null); }
  }

  async function undo(message: Message) {
    if (!workbook || !message.report || !message.applied || requestBusy.current || writeBusy.current) return;
    writeBusy.current = true;
    setWriteOperation('undo'); setError('');
    try {
      await workbook.undo(message.report);
      setMessages(current => current.map(m => m.id === message.id ? { ...m, applied: false, undone: true } : m));
      setNotice('Original cell contents restored.');
      await refreshSelection();
    } catch (e) {
      if (e instanceof UnconfirmedWrite) setMessages(current => current.map(m => m.id === message.id ? { ...m, applied: false, unconfirmed: true } : m));
      setError(errorText(e));
    } finally { writeBusy.current = false; setWriteOperation(null); }
  }

  async function highlightExisting() {
    if (!workbook || !selection || contextMode === 'none' || requestBusy.current || writeBusy.current) return;
    writeBusy.current = true;
    setWriteOperation('highlight'); setError('');
    try {
      const target = await (contextMode === 'sheet' ? workbook.readSheet() : workbook.readSelection());
      await workbook.apply([{ kind: 'format', label: 'Highlight formulas', range: target.address, format: { highlightFormulas: true } }], target);
      setNotice(`Formula highlighting is on in ${target.sheetName}!${target.address}.`);
    } catch (e) { setError(errorText(e)); }
    finally { writeBusy.current = false; setWriteOperation(null); }
  }

  const newChat = () => { if (busy || applying) return; workbook?.forgetUndo(); setMessages([]); setError(''); setPrompt(''); input.current?.focus(); };
  const copy = async (text: string) => { try { await navigator.clipboard.writeText(text); setNotice('Copied to clipboard.'); } catch { setError('Clipboard access is unavailable. Select and copy the text instead.'); } };

  async function saveConnection(next: Connection) {
    try {
      await storeConnection(next);
      setError('');
      setNotice(next.rememberKey || !next.key ? 'Connection saved on this device.' : 'Model saved. Key is for this session only.');
    } catch {
      setNotice('');
      setError('This profile could not save your connection. These settings work for this session only. Previously saved settings were not changed.');
    }
    setConnection(next);
    setSettings(false);
  }

  if (bootError) return <main className="boot-state"><Asterisk size={40} /><h1>Let’s connect to Excel.</h1><p>{bootError}</p><a className="primary-button" href="/demo">Open browser demo <ArrowRight size={16} /></a></main>;
  if (!workbook) return <main className="boot-state"><LoaderCircle className="spin" size={28} /><p>Opening your workspace…</p></main>;

  return <div className={`app ${workbook.mode === 'excel' ? 'excel-host' : 'browser-host'}`} style={{ '--formula-fill': FORMULA_FILL, '--formula-text': FORMULA_TEXT } as React.CSSProperties}>
    <main className="workspace wrap">
      {workbook instanceof DemoWorkbook && <WorkbookPreview workbook={workbook} revision={revision} onError={setError} onReset={() => { if (!busy && !applying) { workbook.reset(); newChat(); } }} />}
      <aside className="assistant" aria-label="Gemini assistant">
        <header className="assistant-header">
          <div className="assistant-title"><Asterisk size={22} aria-hidden="true" />Gemini <span>for Excel</span></div>
          <div className="toolbar-actions">
            {messages.length > 0 && <button className="icon-button" aria-label="New conversation" title="New conversation" disabled={busy || applying} onClick={newChat}><MessageSquarePlus size={17} /></button>}
            <button className="icon-button" aria-label={`Switch to ${theme === 'dark' ? 'light' : 'dark'} theme`} title="Switch theme" onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}>{theme === 'dark' ? <Sun size={17} /> : <Moon size={17} />}</button>
            <button className="icon-button" aria-label="Settings" title="Settings" disabled={!configReady} onClick={() => setSettings(true)}><Settings2 size={17} /></button>
          </div>
        </header>
        <div className={`chat-scroll${messages.length === 0 ? ' empty' : ''}`} ref={conversation}>
          {!messages.length && <section className="welcome">
             <h1>{contextMode === 'none' ? 'Ask about Excel.' : 'Give Gemini a task.'}</h1>
             {contextMode !== 'none' && <p className="agent-intro">{autoApply ? 'Gemini can apply edits and use the results in its next step.' : 'Gemini can work in steps. You review each edit.'}</p>}
            {workbook.mode === 'excel' && configReady && !hasKey ? <button className="welcome-link" onClick={() => setSettings(true)}>Connect your Gemini key <ArrowRight size={14} /></button> :
              <details className="examples"><summary>Example prompts <ChevronDown size={13} /></summary>
                <div>{(contextMode === 'none' ? generalExamples : sample ? ['Compare revenue by region', agentExample, 'Calculate revenue', ...sheetExamples.slice(1)] : [agentExample, ...sheetExamples]).map((example) => <button className="starter" key={example} disabled={busy || !configReady} onClick={() => { void send(undefined, example); }}>{example}<ArrowRight size={14} /></button>)}</div>
              </details>}
          </section>}
          <div className="messages" aria-live="polite" aria-relevant="additions">{messages.map((message) => <article key={message.id} className={`message message--${message.role}`}>
            {message.role === 'assistant' && <div className="message-byline"><Asterisk size={15} />{message.sample ? 'Local sample' : message.step ? 'Gemini agent' : 'Gemini'}{message.step && ` · Step ${message.step}`}<button className="icon-button" aria-label="Copy response" title="Copy response" onClick={() => { void copy(replyText(message)); }}><Copy size={14} /></button></div>}
            <p className="message-text">{message.text}</p>
            {message.answer?.draft && <CodeDraft draft={message.answer.draft} onCopy={copy} />}
            {!!message.answer?.actions.length && <Proposal message={message} mode={workbook.mode} applying={applying} busy={busy} onApprove={awaitingStep === message.id ? () => approval.current?.() : undefined} onStop={() => controller.current?.abort()} onApply={(copy) => { void apply(message, copy); }} onUndo={message.applied && message.report && message.report === workbook.undoableReport ? () => { void undo(message); } : undefined} onCopy={() => { void copy(JSON.stringify(message.answer?.actions, null, 2)); }} />}
            {message.stopped && <p className="task-outcome" role="status">{message.stopped}{message.applied && ' Applied changes remain in the workbook.'}</p>}
          </article>)}</div>
          {busy && !awaitingStep && <div className="thinking" role="status"><Asterisk size={18} className="spin" /><span>{applying ? 'Applying worksheet changes…' : latest?.applied && latest.answer?.nextStep ? 'Checking the updated cells for the next step…' : contextMode === 'sheet' ? 'Working with your sheet…' : contextMode === 'selection' ? 'Working with your selection…' : 'Thinking…'}</span></div>}
          {writeOperation === 'undo' && <div className="thinking" role="status"><LoaderCircle size={16} className="spin" />Restoring cell contents…</div>}
        </div>
        <div className="composer-area">
          {(error || selectionError) && <div className="error-banner" role="alert"><span>{error || selectionError}</span><button aria-label="Dismiss error" className="icon-button" onClick={() => { setError(''); setSelectionError(''); }}><X size={16} /></button></div>}
          <form className="composer" onSubmit={send}>
            <label className="sr-only" htmlFor="prompt">Ask Gemini about your spreadsheet</label>
            <textarea ref={input} id="prompt" value={prompt} readOnly={busy} maxLength={8000} rows={2} placeholder="Ask Gemini…" onChange={(e) => setPrompt(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) { e.preventDefault(); void send(); } }} />
            <div className="composer-bottom">
              <div className="context-picker"><Grid2X2 size={13} /><select id="context-mode" aria-label="Cells to share with Gemini" value={contextMode} disabled={busy || applying} onChange={(e) => setContextMode(e.target.value as ContextMode)}><option value="sheet">Whole sheet</option><option value="selection">Selection</option><option value="none">No cells</option></select><ChevronDown size={12} /></div>
              <span className="context-detail" title={selection ? `${selection.sheetName}!${selection.address} · ${selection.values.length * selection.values[0].length} cells` : undefined}>{contextMode === 'none' ? '' : selection ? `${selection.sheetName}!${selection.address}` : selectionError ? 'Unavailable' : 'Reading sheet…'}</span>
              {busy ? <button type="button" className="send-button" aria-label="Stop request" title={applying ? 'Stop after the current write' : 'Stop task'} onClick={() => controller.current?.abort()}><Square size={14} fill="currentColor" /></button> : <button className="send-button" aria-label="Send message" title="Send message (Enter)" type="submit" disabled={!prompt.trim() || !configReady || applying}><ArrowUp size={18} /></button>}
            </div>
          </form>
          {contextMode !== 'none' && <div className="edit-options"><label className="edit-mode"><input type="checkbox" checked={autoApply} disabled={busy || applying} onChange={e => setAutoApply(e.target.checked)} />Auto-apply edits<small>{autoApply ? 'Can replace cell contents' : 'Review before writing'}</small></label><button type="button" className="text-button formula-command" disabled={!selection || busy || applying} title={selection ? `Highlight formulas in ${selection.sheetName}!${selection.address}` : undefined} onClick={() => { void highlightExisting(); }}><span aria-hidden="true">ƒx</span>{writeOperation === 'highlight' ? 'Highlighting…' : 'Highlight formulas'}</button></div>}
          <p className="composer-footnote">{sample ? <>Local demo · <button disabled={!configReady} onClick={() => setSettings(true)}>Connect Gemini</button></> : contextMode === 'sheet' ? 'Shares used cells and chat with Gemini.' : contextMode === 'selection' ? 'Shares selected cells and chat with Gemini.' : 'Shares chat only. No cells are sent.'}</p>
        </div>
      </aside>
    </main>
    {notice && <div className="toast" role="status"><Check size={16} />{notice}</div>}
    {settings && <SettingsDialog connection={connection} serverKey={serverKey} theme={preference} onThemeChange={setTheme} onClose={() => setSettings(false)} onSave={saveConnection} />}
  </div>;
}

function CodeDraft({ draft, onCopy }: { draft: NonNullable<Answer['draft']>; onCopy: (code: string) => Promise<void> }) {
  const isQuery = draft.language === 'power-query-m';
  const name = isQuery ? 'Power Query M' : 'VBA';
  return <section className="code-draft" aria-label={`${name} draft`}>
    <header><strong>{name} draft</strong><button className="text-button" onClick={() => { void onCopy(draft.code); }}><Copy size={14} />Copy code</button></header>
    <pre tabIndex={0} aria-label={`${name} code`}><code>{draft.code}</code></pre>
    <p>{isQuery ? 'In Power Query Editor, open a blank query and paste this into Home → Advanced Editor. Review it before loading.' : 'In desktop Excel, open Developer → Visual Basic and paste this into the appropriate module. Review it before running; save as .xlsm to keep it.'}</p>
  </section>;
}

function Proposal({ message, mode, applying, busy, onApprove, onStop, onApply, onCopy, onUndo }: { message: Message; mode: Workbook['mode']; applying: boolean; busy: boolean; onApprove?: () => void; onStop: () => void; onApply: (copy?: boolean) => void; onCopy: () => void; onUndo?: () => void }) {
  const actions = message.answer!.actions;
  const charts = actions.filter((action) => action.kind === 'chart').length;
  const tables = actions.filter((action) => action.kind === 'table').length;
  const formats = actions.filter((action) => action.kind === 'format').length;
  const pivots = actions.filter(action => action.kind === 'pivot').length;
  const previewOnly = mode === 'demo' && pivots > 0;
  const cells = actions.reduce((count, action) => count + (action.kind === 'values' || action.kind === 'formulas' ? action.cells.flat().length : 0), 0);
  const chartOnly = charts === actions.length;
  const formatOnly = formats === actions.length;
  const finished = Boolean(message.applied || message.editedCopy || message.undone);
  const comparison = message.report ?? message.preview;
  const compareFirst = Boolean(comparison?.changed) && actions.every(isCellWrite);
  const compare = comparison?.checked && !message.undone && !message.unconfirmed
    ? <CellComparison report={comparison} sheet={message.snapshot!.sheetName} verified={!!message.report} expanded={compareFirst} /> : null;
  let stateLabel = chartOnly ? 'Chart preview' : formatOnly ? 'Formatting preview' : 'Proposed changes';
  let applyLabel = chartOnly ? `Create chart${charts > 1 ? 's' : ''}` : pivots === 1 && actions.length === 1 ? 'Create PivotTable' : 'Apply changes';
  if (message.unconfirmed) { stateLabel = 'Unconfirmed changes'; applyLabel = 'Check workbook'; }
  else if (message.undone) { stateLabel = 'Original contents restored'; applyLabel = 'Undone'; }
  else if (message.editedCopy) { stateLabel = 'Edited copy opened'; applyLabel = 'Copy opened'; }
  else if (message.applied) { stateLabel = 'Applied changes'; applyLabel = chartOnly ? 'Chart created' : 'Applied'; }
  else if (message.stopped) { stateLabel = 'Task stopped'; applyLabel = 'Stopped'; }
  else if (onApprove) applyLabel = 'Apply and continue';
  const canCopyFile = !message.answer?.nextStep && mode === 'excel' && actions.every(action => isCellWrite(action) || action.kind === 'chart') && !needsFormulaReview(actions, message.snapshot!) && Office.context.requirements.isSetSupported('CompressedFile', '1.1') && Office.context.requirements.isSetSupported('ExcelApi', '1.8') && typeof Office.context.document.getFileAsync === 'function';
  return <div className={`proposal ${finished ? 'proposal--applied' : ''}`}>
    <div className="proposal-heading"><span>{chartOnly ? <ChartColumn size={16} /> : formatOnly ? <WandSparkles size={16} /> : <Table2 size={16} />}{stateLabel}</span><span>{[cells ? `${cells} ${cells === 1 ? 'cell' : 'cells'}` : '', tables ? `${tables} table${tables > 1 ? 's' : ''}` : '', pivots ? `${pivots} PivotTable${pivots > 1 ? 's' : ''}` : '', charts ? `${charts} chart${charts > 1 ? 's' : ''}` : '', formats ? `${formats} style${formats > 1 ? 's' : ''}` : ''].filter(Boolean).join(' · ')}</span></div>
    {message.reviewNote && !finished && <p className="review-note">{message.reviewNote}</p>}
    {compareFirst && compare}
    {actions.map((action, i) => action.kind === 'chart' ? <Suspense key={i} fallback={<p className="chart-loading" role="status">Loading chart preview…</p>}><ChartPreview action={action} snapshot={sourceSnapshot(message.snapshot!, action.range, actions.slice(0, i))} /></Suspense> : <details key={i} open={!compareFirst && (action.kind !== 'format' || actions.length === 1)}>
      <summary>{action.kind === 'format' && action.format.fillColor && <i className="color-chip" aria-hidden="true" style={{ backgroundColor: action.format.fillColor }} />}<span>{action.label}</span><code>{action.range}</code></summary>
      {action.kind === 'pivot' ? <div className="format-preview"><dl>
        <div><dt>Rows</dt><dd>{action.rows.join(', ') || 'None'}</dd></div>
        {action.columns.length > 0 && <div><dt>Columns</dt><dd>{action.columns.join(', ')}</dd></div>}
        <div><dt>Values</dt><dd>{action.measures.map(m => `${m.aggregate} of ${m.field}`).join(', ')}</dd></div>
        <div><dt>Destination</dt><dd>A1 on a new worksheet</dd></div>
      </dl></div> : action.kind === 'table' ? <p className="proposal-note">{mode === 'excel' ? 'Excel table with headers and column filters.' : 'Table in the sample grid. Excel adds column filters in the workbook.'}</p> : action.kind === 'format' ? <FormatPreview format={action.format} /> : <div className="proposal-table-scroll"><table className="proposal-table"><caption className="sr-only">{action.label}: {action.range}</caption><thead><tr><th scope="col" aria-label="Row" />{action.cells[0].map((_, ci) => <th scope="col" key={ci}>{columnName(parseRange(action.range).startCol + ci)}</th>)}</tr></thead><tbody>{action.cells.slice(0, 30).map((row, ri) => <tr key={ri}><th scope="row">{parseRange(action.range).startRow + ri + 1}</th>{row.map((cell, ci) => <td key={ci} className={typeof cell === 'number' ? 'numeric' : action.kind === 'formulas' ? 'formula-cell' : undefined}>{String(cell)}</td>)}</tr>)}</tbody></table>{action.cells.length > 30 && <p className="truncated-note">Showing 30 of {action.cells.length} rows. Copy the proposal to review all cells.</p>}</div>}
    </details>)}
    {!compareFirst && compare}
    {message.answer?.nextStep && !finished && !message.stopped && !message.unconfirmed && <p className="agent-next"><strong>Next:</strong> {message.answer.nextStep}</p>}
    <div className="proposal-actions">
      {previewOnly ? <span className="pivot-hint">Open the add-in in Excel to create this report.</span> : <button className="primary-button" disabled={finished || !!message.stopped || message.unconfirmed || applying || (busy && !onApprove)} onClick={onApprove ?? (() => onApply())}>{finished ? <CheckCheck size={16} /> : applying ? <LoaderCircle size={16} className="spin" /> : chartOnly ? <ChartColumn size={16} /> : <Check size={16} />}{applyLabel}</button>}
      {onApprove && <button className="secondary-button" onClick={onStop}>Stop task</button>}
      {onUndo && <button className="secondary-button" disabled={applying || busy} onClick={onUndo}><RotateCcw size={15} aria-hidden="true" />Undo cell edit</button>}
      {canCopyFile && !finished && !message.unconfirmed && <button className="secondary-button" disabled={applying || busy} onClick={() => onApply(true)}>Open edited copy</button>}
      <button className="icon-button" aria-label="Copy complete proposal" title="Copy complete proposal" onClick={onCopy}><Copy size={16} /></button>
    </div>
    <p className="proposal-note">{message.snapshot?.sheetName} · {message.undone ? 'Original cell contents restored' : message.editedCopy ? 'Original unchanged. Save the new workbook to keep the edits' : previewOnly ? 'Layout preview only' : chartOnly ? `Adds ${charts > 1 ? 'charts' : 'a chart'} without replacing cells` : formatOnly ? 'Changes formatting; preserves values and formulas' : 'Applies the changes shown above'}{mode === 'demo' ? ' in the sample workbook' : ''}.</p>
  </div>;
}

function cellStyle(format?: CellFormat): React.CSSProperties | undefined {
  if (!format) return undefined;
  return { backgroundColor: format.fillColor, color: format.fontColor, fontWeight: format.bold === undefined ? undefined : format.bold ? 700 : 400, fontStyle: format.italic === undefined ? undefined : format.italic ? 'italic' : 'normal', fontSize: format.fontSize ? `${format.fontSize}pt` : undefined, textAlign: format.horizontalAlignment };
}

function FormatPreview({ format }: { format: CellFormat }) {
  const labels: Record<keyof CellFormat, string> = { fillColor: 'Fill', fontColor: 'Text', highlightFormulas: 'Highlight formulas', bold: 'Bold', italic: 'Italic', fontSize: 'Font size', numberFormat: 'Number format', horizontalAlignment: 'Alignment', wrapText: 'Wrap text', autofitColumns: 'Autofit columns' };
  return <div className="format-preview"><div className="format-swatch" style={cellStyle(format.highlightFormulas ? { ...format, fillColor: FORMULA_FILL, fontColor: FORMULA_TEXT } : format)} aria-label="Text style sample">{format.highlightFormulas ? 'ƒx 123' : 'Aa 123'}</div><dl>{Object.entries(format).map(([key, value]) => <div key={key}><dt>{labels[key as keyof CellFormat]}</dt><dd>{typeof value === 'boolean' ? value ? 'On' : 'Off' : String(value)}</dd></div>)}</dl></div>;
}

function WorkbookPreview({ workbook, revision, onError, onReset }: { workbook: DemoWorkbook; revision: number; onError: (message: string) => void; onReset: () => void }) {
  const [rangeText, setRangeText] = useState(workbook.address);
  const anchor = useRef({ row: 0, col: 0 });
  const r = parseRange(workbook.address);
  const { visibleRows, visibleColumns } = workbook;
  useEffect(() => setRangeText(workbook.address), [workbook, revision]);
  function select(row: number, col: number, extend: boolean) {
    if (!extend) anchor.current = { row, col };
    const a = anchor.current;
    workbook.select(extend ? `${columnName(Math.min(a.col, col))}${Math.min(a.row, row) + 1}:${columnName(Math.max(a.col, col))}${Math.max(a.row, row) + 1}` : `${columnName(col)}${row + 1}`);
  }
  function download() {
    const width = workbook.data.reduce((max, row) => Math.max(max, row.length), 0);
    const csv = Array.from(workbook.data, row => Array.from({ length: width }, (_, col) => {
      const value = literalCell(row?.[col] ?? '');
      return `"${String(value).replace(/"/g, '""')}"`;
    }).join(',')).join('\r\n');
    const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
    const link = document.createElement('a'); link.href = url; link.download = 'sample-sales.csv'; link.click(); URL.revokeObjectURL(url);
  }
  return <section className="workbook-panel" aria-label="Sample workbook">
    <div className="sheet-window"><div className="file-header"><div><FileSpreadsheet size={19} /><strong>Monthly sales</strong><span>.xlsx</span></div><div className="file-actions"><span className="sample-label">Sample workbook</span><button className="icon-button" aria-label="Download sample CSV" title="Download sample CSV" onClick={download}><ArrowDownToLine size={17} /></button><button className="icon-button" aria-label="Reset sample workbook" title="Reset sample workbook" onClick={onReset}><RotateCcw size={16} /></button></div></div>
      <div className="sheet-toolbar"><form onSubmit={(e) => { e.preventDefault(); try { workbook.select(rangeText); onError(''); } catch (error) { onError(errorText(error)); } }}><label className="sr-only" htmlFor="range">Selected range</label><input id="range" value={rangeText} onChange={(e) => setRangeText(e.target.value)} aria-label="Selected range" /><ChevronDown size={12} /></form><span className="fx">ƒx</span><span className="formula-display">{r.rows * r.cols === 1 ? String(workbook.formulas[r.startRow]?.[r.startCol] ?? '') : 'Select a cell to view its value or formula'}</span></div>
      <div className="sheet-scroll"><table className="spreadsheet" style={{ minWidth: Math.max(580, 36 + visibleColumns * 90) }} aria-label="Sample sales data. Click a cell, then Shift-click to select a range."><thead><tr><th className="corner" aria-label="Row numbers" />{Array.from({ length: visibleColumns }, (_, col) => <th key={col} className={col >= r.startCol && col <= r.endCol ? 'col-selected' : ''}>{columnName(col)}</th>)}</tr></thead><tbody>{Array.from({ length: visibleRows }, (_, row) => <tr key={row}><th className={row >= r.startRow && row <= r.endRow ? 'row-selected' : ''}>{row + 1}</th>{Array.from({ length: visibleColumns }, (_, col) => {
        const value = workbook.data[row]?.[col] ?? '';
        const formula = workbook.hasFormula(row, col);
        const base = workbook.formats.get(`${row}:${col}`);
        const format = formula ? { ...base, fillColor: FORMULA_FILL, fontColor: FORMULA_TEXT } : base;
        const selected = row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol;
        const edges = selected ? `${row === r.startRow ? ' top-edge' : ''}${row === r.endRow ? ' bottom-edge' : ''}${col === r.startCol ? ' left-edge' : ''}${col === r.endCol ? ' right-edge' : ''}` : '';
        return <td key={col} className={`${row === 0 ? 'data-header ' : ''}${selected ? 'selected ' : ''}${typeof value === 'number' ? 'numeric ' : ''}${formula ? 'formula-cell ' : ''}${edges}`}><button style={cellStyle(format)} title={formula ? String(workbook.formulas[row][col]) : undefined} aria-label={`${columnName(col)}${row + 1}: ${value === '' ? 'empty' : value}${formula ? ', formula' : ''}`} onClick={(e) => select(row, col, e.shiftKey)} onKeyDown={(e) => { const delta: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }; const move = delta[e.key]; if (!move) return; e.preventDefault(); const nextRow = Math.max(0, Math.min(visibleRows - 1, row + move[0])); const nextCol = Math.max(0, Math.min(visibleColumns - 1, col + move[1])); select(nextRow, nextCol, e.shiftKey); const table = e.currentTarget.closest('table'); (table?.rows[nextRow + 1]?.cells[nextCol + 1]?.firstElementChild as HTMLButtonElement | null)?.focus(); }}>{formula && <span className="fx-mark" aria-hidden="true">ƒx</span>}{typeof value === 'number' ? value.toLocaleString('en-US', { maximumFractionDigits: 2 }) : String(value)}</button></td>;
      })}</tr>)}</tbody></table></div><div className="sheet-bottom"><span className="sheet-tab"><Table2 size={14} />Sales</span><span>{r.rows * r.cols} cells selected</span></div>
    </div>{workbook.tables.length > 0 && <p className="chart-source">Tables in Sales: {workbook.tables.join(' · ')}</p>}<div className="workbook-caption"><button className="text-button" onClick={() => workbook.select('A1:F9')}>Select sample data</button><a className="text-button" href="/#install" target="_blank" rel="noreferrer">Install in Excel <ExternalLink size={13} /></a></div>
    {!!workbook.charts.length && <section className="workbook-charts" aria-label="Created charts"><h3>Workbook charts <span>{workbook.charts.length}</span></h3>{workbook.charts.map((chart) => <div className="workbook-chart" key={chart.id}><Suspense fallback={<p className="chart-loading" role="status">Loading chart…</p>}><ChartPreview action={chart.action} snapshot={chart.snapshot} /></Suspense></div>)}<p className="chart-source">Sample charts capture the data when created. Charts created in Excel stay linked to their source cells.</p></section>}
  </section>;
}

function Dialog({ title, onClose, children }: { title: string; onClose: () => void; children: React.ReactNode }) {
  const ref = useRef<HTMLDialogElement>(null);
  useEffect(() => { const dialog = ref.current; dialog?.showModal(); return () => dialog?.close(); }, []);
  return <dialog ref={ref} className="dialog" onCancel={(event) => { event.preventDefault(); onClose(); }} onClick={(e) => { if (e.target === e.currentTarget) { const bounds = e.currentTarget.getBoundingClientRect(); if (e.clientX < bounds.left || e.clientX > bounds.right || e.clientY < bounds.top || e.clientY > bounds.bottom) onClose(); } }} aria-labelledby="dialog-title"><div className="dialog-header"><h2 id="dialog-title">{title}</h2><button className="icon-button" aria-label="Close dialog" onClick={onClose}><X size={19} /></button></div>{children}</dialog>;
}

function SettingsDialog({ connection, serverKey, theme, onThemeChange, onClose, onSave }: { connection: Connection; serverKey: boolean; theme: ThemePreference; onThemeChange: (theme: ThemePreference) => void; onClose: () => void; onSave: (next: Connection) => Promise<void> }) {
  const [draftKey, setDraftKey] = useState(connection.key);
  const [draftModel, setDraftModel] = useState(connection.model);
  const [rememberKey, setRememberKey] = useState(connection.rememberKey);
  const [saving, setSaving] = useState(false);
  const [show, setShow] = useState(false);
  const [error, setError] = useState('');
  function submit(event: FormEvent) {
    event.preventDefault();
    if (saving) return;
    const model = draftModel.trim();
    if (!modelIdSchema.safeParse(model).success) { setError('Enter a valid Gemini model ID.'); return; }
    setSaving(true);
    void onSave({ key: draftKey.trim(), model, rememberKey });
  }
  return <Dialog title="Settings" onClose={() => { if (!saving) onClose(); }}>
    <fieldset className="appearance-field">
      <legend className="field-label">Appearance</legend>
      <div className="theme-options">{([{ value: 'light', label: 'Light', icon: Sun }, { value: 'dark', label: 'Dark', icon: Moon }, { value: 'system', label: 'Auto', icon: Monitor }] as const).map((option) => <label className="theme-option" key={option.value}><input type="radio" name="appearance" value={option.value} checked={theme === option.value} onChange={() => onThemeChange(option.value)} /><span><option.icon size={18} />{option.label}</span></label>)}</div>
      <p className="field-help">Saved on this device. Auto follows Excel’s theme where available, otherwise your system.</p>
    </fieldset>
    <form onSubmit={submit}><fieldset className="connection-fields" disabled={saving}>
      <label className="field-label" htmlFor="api-key">Gemini API key {serverKey && <span>Server key configured</span>}</label>
      <div className="key-field"><KeyRound size={17} /><input autoComplete="off" spellCheck={false} id="api-key" type={show ? 'text' : 'password'} value={draftKey} maxLength={256} placeholder={serverKey ? 'Optional: override server key' : 'Paste your API key'} onChange={(e) => setDraftKey(e.target.value)} /><button type="button" className="text-button" aria-label={show ? 'Hide API key' : 'Show API key'} onClick={() => setShow(!show)}>{show ? 'Hide' : 'Show'}</button></div>
      <label className="remember-key"><input type="checkbox" checked={rememberKey} onChange={(event) => setRememberKey(event.target.checked)} />Remember key on this device</label>
      <a className="inline-link" href="https://aistudio.google.com/apikey" target="_blank" rel="noreferrer">Get a key in Google AI Studio <ExternalLink size={13} /></a>
      <label className="field-label model-label" htmlFor="model">Model</label>
      <input className="text-input" id="model" value={draftModel} onChange={(e) => setDraftModel(e.target.value)} list="models" required maxLength={100} />
      <datalist id="models"><option value="gemini-helium" /><option value="gemini-3.8-flash" /><option value="gemini-3.5-flash-lite" /><option value="gemini-4-neon" /></datalist>
      <p className="field-help">Your model choice is saved in this Excel or browser profile.</p>
      <div className="data-note"><ShieldCheck size={18} /><p>Whole sheet shares the active sheet’s used range, up to 20,000 cells. Selection shares up to 2,000 selected cells. No cells shares only your prompt and recent chat. Other worksheets are not included.</p></div>
      {error && <p className="field-error" role="alert">{error}</p>}
      <div className="dialog-actions"><button type="button" className="text-button" disabled={!draftKey} onClick={() => { setDraftKey(''); }}>Clear key</button><button className="primary-button" type="submit">{saving ? 'Saving…' : 'Save connection'} <ArrowRight size={16} /></button></div>
    </fieldset></form>
  </Dialog>;
}
