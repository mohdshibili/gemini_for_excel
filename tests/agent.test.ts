import { describe, expect, it, vi } from 'vitest';
import { generateAnswer } from '../server/gemini';
import { calculateRange } from '../shared/range-stats';
import type { Selection } from '../shared/contracts';

const values = [['Region', 'Revenue'], ['North', 100], ['South', -20], ['North', 50], ['South', '']];
const snapshot: Selection = { sheetId: 'sales', sheetName: 'Sales', address: 'C4:D8', values, formulas: values };
const input = { prompt: 'Compare revenue by region', selection: snapshot, history: [] };
const call = { range: 'D5:D8', groupBy: 'C5:C8' };
const toolStep = { message: 'Check revenue by region.', actions: [], calculations: [call] };
const answer = { message: 'North: 150; South: −20 (D5:D8, grouped by C5:C8).', actions: [] };
const reply = (step: unknown) => Response.json({ output_text: JSON.stringify(step) });

describe('Gemini worksheet agent', () => {
  it('uses snapshot values for totals and group comparisons, including negatives and blanks', () => {
    expect(calculateRange(snapshot, call)).toMatchObject({ count: 3, skipped: 1, sum: 130, min: -20, max: 100, average: 130 / 3, groups: [
      { label: 'North', count: 2, sum: 150, average: 75 }, { label: 'South', count: 1, skipped: 1, sum: -20 },
    ] });
    expect(calculateRange(snapshot, { range: 'C4:C8' })).toMatchObject({ count: 0, skipped: 5, sum: 0, average: null, min: null, max: null });
  });

  it('passes real tool results into the next stateless call, then validates the final answer', async () => {
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(toolStep)).mockResolvedValueOnce(reply(answer));
    expect(await generateAnswer(input, 'key', 'gemini-custom', undefined, fetcher)).toEqual(answer);
    const bodies = fetcher.mock.calls.map(([, init]) => JSON.parse(init!.body as string));
    expect(bodies).toHaveLength(2);
    expect(bodies.every((body) => body.store === false && body.model === 'gemini-custom')).toBe(true);
    const second = JSON.parse(bodies[1].input);
    expect(second.calculator_results).toEqual([calculateRange(snapshot, call)]);
    expect(second.workbook_context.values).toEqual(values);
  });

  it('supports range correction and stops offering the tool after two rounds', async () => {
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply({ ...toolStep, calculations: [{ range: 'A1' }] }))
      .mockResolvedValueOnce(reply(toolStep)).mockResolvedValueOnce(reply(answer));
    await generateAnswer(input, 'key', 'gemini-custom', undefined, fetcher);
    const last = JSON.parse(fetcher.mock.calls[2][1]!.body as string);
    expect(last.response_format.schema.properties).not.toHaveProperty('calculations');
    expect(JSON.parse(last.input).calculator_results).toEqual([{ range: 'A1', error: 'The calculation must stay inside the shared cells.' }, calculateRange(snapshot, call)]);
    expect(() => calculateRange(snapshot, { ...call, groupBy: 'C4:C7' })).toThrow('same rows');
  });

  it('rejects repeated tool requests, mixed writes and tools, and tools in No cells mode', async () => {
    const repeated = vi.fn<typeof fetch>().mockImplementation(async () => reply(toolStep));
    await expect(generateAnswer(input, 'key', 'gemini-custom', undefined, repeated)).rejects.toMatchObject({ status: 502 });
    expect(repeated).toHaveBeenCalledTimes(3);
    const noCells = vi.fn<typeof fetch>().mockResolvedValue(reply(toolStep));
    await expect(generateAnswer({ ...input, selection: null }, 'key', 'gemini-custom', undefined, noCells)).rejects.toMatchObject({ status: 502 });
    expect(noCells).toHaveBeenCalledTimes(1);
    const mixed = vi.fn<typeof fetch>().mockResolvedValue(reply({ ...toolStep, actions: [{ kind: 'values', label: 'Write', range: 'D5', cells: [[1000]] }] }));
    await expect(generateAnswer(input, 'key', 'gemini-custom', undefined, mixed)).rejects.toMatchObject({ status: 502 });
    expect(mixed).toHaveBeenCalledTimes(1);
  });

  it('honors cancellation before issuing another call', async () => {
    const controller = new AbortController();
    const fetcher = vi.fn<typeof fetch>().mockImplementation(async () => { controller.abort(); return reply(toolStep); });
    await expect(generateAnswer(input, 'key', 'gemini-custom', controller.signal, fetcher)).rejects.toMatchObject({ status: 499 });
    expect(fetcher).toHaveBeenCalledTimes(1);
  });
});
