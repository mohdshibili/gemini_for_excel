import { describe, expect, it, vi } from 'vitest';
import { generateAnswer } from '../server/gemini';
import { MAX_AGENT_STEPS, requestSchema, type Answer, type ChatRequest, type Selection } from '../shared/contracts';
import { DemoWorkbook } from '../src/workbook';
import { runWorksheetTask } from '../src/worksheet-task';

const first = { message: 'Calculate revenue.', script: `writeFormulas([['=D2*E2']],1,5)`, nextStep: 'Chart the result.' };
const chart: Answer = { message: 'Calculated revenue for January.', actions: [{ kind: 'chart', label: 'Revenue', chartType: 'column', title: 'January revenue', range: 'A1:F2', categories: 'A2', series: [{ name: 'Revenue', range: 'F2' }] }] };
const reply = (data: unknown) => Response.json({ output_text: JSON.stringify(data) });

describe('multi-step worksheet tasks', () => {
  it('passes verified receipts and fresh calculated values to Gemini after applying, even when the user selects a different range', async () => {
    const book = new DemoWorkbook();
    book.select('A1:F2');
    book.data[1][5] = book.formulas[1][5] = 0;
    const source = await book.readSelection();
    const provider = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(first)).mockResolvedValueOnce(reply(chart));
    const signal = new AbortController().signal;
    await runWorksheetTask({ source, signal, workbook: book,
      plan: (selection, agent) => {
        const request = requestSchema.parse({ prompt: 'Calculate and chart revenue.', selection, agent });
        return generateAnswer(request, 'test', 'gemini-test', signal, provider);
      },
      present: async (answer, snapshot, step) => {
        if (step === 1) book.select('K15');
        return book.apply(answer.actions, snapshot!);
      },
    });
    expect(provider).toHaveBeenCalledTimes(2);
    const [initial, next] = provider.mock.calls.map(([, init]) => JSON.parse(JSON.parse(String(init?.body)).input));
    expect(initial.applied_steps).toEqual([]);
    expect(initial.workbook_context.values[1][5]).toBe(0);
    expect(next.user_request).toBe(initial.user_request);
    expect(next.workbook_context.address).toBe('A1:F2');
    expect(next.workbook_context.values[1][5]).toBe(1890);
    expect(next.workbook_context.formulas[1][5]).toBe('=D2*E2');
    expect(next.applied_steps).toEqual([{ operations: [{ label: 'Write formulas', kind: 'formulas', range: 'F2' }], cellsChanged: 1, nextStep: first.nextStep }]);
    expect(book.charts[0].snapshot.values[1][5]).toBe(1890);
    expect(book.address).toBe('K15');
  });

  it('keeps confirmed work and stops before a duplicate, failed read, cancellation or the step limit', async () => {
    for (const scenario of ['duplicate', 'read failure', 'cancelled', 'limit'] as const) {
      const book = new DemoWorkbook(), source = await book.readSheet();
      const abort = new AbortController();
      if (scenario === 'read failure') vi.spyOn(book, 'readAfterStep').mockRejectedValue(new Error('Sheet was deleted'));
      const plan = vi.fn(async (_snapshot: Selection | null, agent: ChatRequest['agent']) => {
        const step = agent!.completed.length + 1;
        const range = scenario === 'duplicate' && step > 1 ? '$G$1:$G$1' : `G${step}`;
        return { message: 'Create report', nextStep: 'Check the result', actions: [{ kind: 'values', label: `Write report ${step}`, range, cells: [[42]] }] };
      });
      const run = runWorksheetTask({ source, workbook: book, signal: abort.signal, plan, present: async (answer, observation) => {
        const report = await book.apply(answer.actions, observation!);
        if (scenario === 'cancelled') abort.abort(new Error('Stopped by user'));
        return report;
      } });
      const expected = { duplicate: 'already applied', 'read failure': 'deleted', cancelled: 'Stopped by user', limit: 'No follow-up steps' };
      await expect(run).rejects.toThrow(expected[scenario]);
      expect(plan).toHaveBeenCalledTimes(scenario === 'limit' ? MAX_AGENT_STEPS : scenario === 'duplicate' ? 2 : 1);
      expect(book.data[0][6]).toBe(42);
      if (scenario === 'limit') expect(book.data[MAX_AGENT_STEPS - 1][6]).toBeUndefined();
    }
  });

  it('rejects follow-ups without an edit, shared cells or a compatible client', async () => {
    const book = new DemoWorkbook(), source = await book.readSheet();
    expect(requestSchema.safeParse({ selection: null, prompt: 'hi', agent: { completed: [] } }).success).toBe(false);
    const final = { message: 'Final response.', actions: [] };
    for (const invalid of [first, { ...final, nextStep: 'Keep going.' }]) {
      const provider = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(invalid)).mockResolvedValueOnce(reply(final));
      expect(await generateAnswer({ selection: source, prompt: 'Tell me about revenue.', history: [] }, 'key', 'gemini-test', undefined, provider)).toEqual(final);
      expect(provider).toHaveBeenCalledTimes(2);
    }
  });
});
