import { useEffect, useRef, useState } from 'react';
import { ChevronDown, Grid2X2, MessageSquare, Scan } from 'lucide-react';
import type { ContextMode, Selection } from '../shared/contracts';

const scopes = [
  { value: 'sheet', label: 'Whole sheet', icon: Grid2X2, sharing: 'Shares used cells and chat with Gemini.' },
  { value: 'selection', label: 'Selection', icon: Scan, sharing: 'Shares selected cells and chat with Gemini.' },
  { value: 'none', label: 'No cells', icon: MessageSquare, sharing: 'Shares chat only. No cells are sent.' },
] as const;

type WorksheetOptionsProps = {
  mode: ContextMode;
  onModeChange: (mode: ContextMode) => void;
  selection: Selection | null;
  readFailed: boolean;
  autoApply: boolean;
  onAutoApplyChange: (enabled: boolean) => void;
  locked: boolean;
  onHighlight: () => void;
  onConnect?: () => void;
};

export function WorksheetOptions({ mode, onModeChange, selection, readFailed, autoApply, onAutoApplyChange, locked, onHighlight, onConnect }: WorksheetOptionsProps) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const scope = scopes.find(option => option.value === mode)!;
  const editsOn = autoApply && mode !== 'none';
  const range = selection ? `${selection.sheetName}!${selection.address}` : readFailed ? 'Range unavailable' : 'Reading cells…';
  const cellCount = selection ? selection.values.length * selection.values[0].length : 0;

  useEffect(() => {
    if (!open) return;
    const dismissOutside = (event: PointerEvent) => {
      if (event.target instanceof Node && !root.current?.contains(event.target)) setOpen(false);
    };
    document.addEventListener('pointerdown', dismissOutside, true);
    return () => document.removeEventListener('pointerdown', dismissOutside, true);
  }, [open]);

  function close() {
    setOpen(false);
    trigger.current?.focus();
  }

  return <div className="worksheet-options" ref={root}
    onBlur={event => { if (event.relatedTarget && !event.currentTarget.contains(event.relatedTarget)) setOpen(false); }}
    onKeyDown={event => {
      if (open && event.key === 'Escape') { event.preventDefault(); close(); }
    }}>
    <button ref={trigger} type="button" className="scope-trigger" aria-expanded={open} aria-controls="worksheet-options-panel"
      aria-label={`Worksheet options: ${scope.label}${editsOn ? ', Auto-apply on' : ''}`}
      title={mode === 'none' ? 'Worksheet options' : `Worksheet options · ${range}`} onClick={event => { event.currentTarget.focus(); setOpen(!open); }}>
      <scope.icon size={14} aria-hidden="true" />{scope.label}<ChevronDown size={12} aria-hidden="true" />
    </button>
    {editsOn && <span className="auto-apply-status">Auto-apply on</span>}
    <div id="worksheet-options-panel" className="scope-panel" hidden={!open}>
      <fieldset className="scope-field" disabled={locked}>
        <legend>Worksheet context</legend>
        <div className="scope-choices">{scopes.map(option => <label key={option.value}>
          <input type="radio" name="worksheet-scope" value={option.value} checked={mode === option.value} onChange={() => onModeChange(option.value)} />
          <span>{option.label}</span>
        </label>)}</div>
      </fieldset>
      {mode !== 'none' && <p className="context-detail">{range}{selection && <> · {cellCount} {cellCount === 1 ? 'cell' : 'cells'}</>}</p>}
      <p className="scope-note">{onConnect ? <>Local demo. <button type="button" onClick={() => { close(); onConnect(); }}>Connect Gemini</button></> : scope.sharing}</p>
      {mode !== 'none' && <div className="worksheet-tools">
        <label className="edit-mode"><span>Auto-apply edits<small>Can replace existing cell contents.</small></span>
          <input type="checkbox" checked={autoApply} disabled={locked} onChange={event => onAutoApplyChange(event.target.checked)} />
        </label>
        <button className="formula-command" type="button" disabled={!selection || locked} onClick={() => { close(); onHighlight(); }}>
          <span aria-hidden="true">ƒx</span>Highlight formulas
        </button>
      </div>}
    </div>
  </div>;
}
