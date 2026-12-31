import { MAX_AGENT_STEPS, checkContinuation, validateAnswer, type Action, type AgentStepReceipt, type Answer, type ChatRequest, type Selection } from '../shared/contracts';
import type { ChangeReport } from './change-report';
import type { Workbook } from './workbook';

// Labels describe the review UI. Changing a label or spelling $a$1 as A1 does
// not make an already-applied operation a new one.
function operationKey({ label: _label, ...action }: Action) {
  const address = (range: string) => range.toUpperCase().replaceAll('$', '').replace(/^([^:]+):\1$/, '$1');
  if (action.kind === 'chart') return JSON.stringify({ ...action, range: address(action.range), categories: address(action.categories), series: action.series.map(s => ({ ...s, range: address(s.range) })) });
  return JSON.stringify({ ...action, range: address(action.range) });
}

export async function runWorksheetTask(options: {
  source: Selection | null; workbook: Workbook; signal: AbortSignal;
  plan: (snapshot: Selection | null, agent: ChatRequest['agent']) => Promise<unknown>;
  present: (answer: Answer, snapshot: Selection | null, step: number) => Promise<ChangeReport | undefined>;
}) {
  const { source, workbook, signal, plan, present } = options;
  const completed: AgentStepReceipt[] = [];
  const applied = new Set<string>();
  let snapshot = source;
  for (let step = 1; step <= MAX_AGENT_STEPS; step++) {
    signal.throwIfAborted();
    const agent = source ? { completed } : undefined;
    const answer = validateAnswer(await plan(snapshot, agent), snapshot);
    signal.throwIfAborted();
    checkContinuation(answer, agent);
    const keys = answer.actions.map(operationKey);
    if (keys.some(key => applied.has(key))) throw new Error('Gemini proposed an operation already applied in this task. The repeated step was not run.');
    const report = await present(answer, snapshot, step);
    if (!answer.nextStep || !report || !source) return;
    completed.push({ operations: answer.actions.map(({ kind, range, label }) => ({ kind, range, label })), cellsChanged: report.changed, nextStep: answer.nextStep });
    keys.forEach(key => applied.add(key));
    signal.throwIfAborted();
    snapshot = await workbook.readAfterStep(source, answer.actions, signal);
    const sameScope = (snapshot.scope ?? 'selection') === (source.scope ?? 'selection');
    if (!sameScope || snapshot.sheetId !== source.sheetId || (source.scope !== 'sheet' && snapshot.address !== source.address)) throw new Error('The shared worksheet or range is no longer available.');
  }
}
