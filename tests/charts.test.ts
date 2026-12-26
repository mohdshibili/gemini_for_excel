import { describe, expect, it, vi } from 'vitest';
import { chartData, validateAnswer, type ChartAction, type Selection } from '../shared/contracts';
import { DemoWorkbook } from '../src/workbook';
import { demoAnswer } from '../src/demo';
import { generateAnswer } from '../server/gemini';

const values = [['Month', 'Units', 'Revenue'], ['Jan', 3, 120], ['Feb', 5, 200]];
const snapshot: Selection = { sheetId: 'id', sheetName: 'Sales', address: 'B2:D4', values, formulas: structuredClone(values) };
const chart: ChartAction = { kind: 'chart', label: 'Revenue chart', range: 'B2:D4', chartType: 'column', title: 'Monthly revenue', categories: 'B3:B4', series: [{ name: 'Revenue', range: 'D3:D4' }] };
const validate = (action: unknown, selection: Selection | null = snapshot) => validateAnswer({ message: 'Preview ready', actions: [action] }, selection);

describe('Chart proposals', () => {
  it('uses actual snapshot values with offset source ranges and nonadjacent series', () => {
    const action = { ...chart, series: [{ name: 'Units', range: 'C3:C4' }, ...chart.series] };
    expect(validate(action).actions).toEqual([action]);
    expect(chartData(action, snapshot)).toEqual([{ category: 'Jan', values: [3, 120] }, { category: 'Feb', values: [5, 200] }]);
  });
  it('rejects absent selections, external references, out-of-source and misaligned data', () => {
    expect(() => validate(chart, null)).toThrow('without an attached selection');
    for (const action of [
      { ...chart, range: 'A1:D4' },
      { ...chart, categories: 'A3:A4' },
      { ...chart, categories: 'B3:C4' },
      { ...chart, series: [{ name: 'Outside', range: 'E3:E4' }] },
      { ...chart, series: [{ name: 'Short', range: 'D4' }] },
      { ...chart, series: [{ name: 'External', range: 'Other!D3:D4' }] },
    ]) expect(() => validate(action)).toThrow();
  });
  it('requires numeric series and sensible pie data without coercing blanks or strings', () => {
    for (const value of ['', '120', '#N/A', true]) {
      const changed = structuredClone(snapshot);
      changed.values[1][2] = value;
      expect(() => validate(chart, changed)).toThrow('numbers only');
    }
    expect(validate({ ...chart, chartType: 'pie' }).actions).toHaveLength(1);
    for (const values of [[-10, 20], [0, 0]]) {
      const changed = structuredClone(snapshot);
      values.forEach((value, index) => { changed.values[index + 1][2] = value; });
      expect(() => validate({ ...chart, chartType: 'pie' }, changed)).toThrow('nonnegative series');
      expect(validate({ ...chart, chartType: 'bar' }, changed).actions).toHaveLength(1);
    }
    expect(() => validate({ ...chart, chartType: 'pie', series: [...chart.series, { name: 'Units', range: 'C3:C4' }] })).toThrow('one nonnegative');
  });
  it('allows multiple charts of the same source but refuses simultaneous source edits', () => {
    expect(validateAnswer({ message: 'Charts', actions: [chart, { ...chart, chartType: 'line' }] }, snapshot).actions).toHaveLength(2);
    expect(() => validateAnswer({ message: 'Edit and chart', actions: [chart, { label: 'Edit', kind: 'values', range: 'D3', cells: [[500]] }] }, snapshot)).toThrow('source cells first');
  });
  it('passes a mocked Gemini chart response through the real response validator', async () => {
    const result = { message: 'Review the chart below.', actions: [chart] };
    const fetcher = vi.fn<typeof fetch>().mockResolvedValue(new Response(JSON.stringify({ output_text: JSON.stringify(result) })));
    expect(await generateAnswer({ prompt: 'Create a chart', selection: snapshot, history: [] }, 'key', 'gemini-helium', undefined, fetcher)).toEqual(result);
  });
});

describe('Sample workbook charts', () => {
  it.each(['column', 'bar', 'line', 'pie'])('previews and creates a %s chart without changing cells', async (type) => {
    const book = new DemoWorkbook();
    const selection = await book.readSelection();
    const answer = demoAnswer(`Create a ${type} chart of revenue`, selection);
    expect(answer.actions[0]).toMatchObject({ kind: 'chart', chartType: type, categories: 'A2:A9', series: [{ name: 'Revenue', range: 'F2:F9' }] });
    book.select('A20');
    await book.apply(answer.actions, selection);
    expect(book.charts).toHaveLength(1);
    expect(chartData(book.charts[0].action, book.charts[0].snapshot)[0]).toEqual({ category: 'January', values: [1890] });
    expect(book.data).toEqual(selection.values);
    expect(book.address).toBe('A20');
    book.reset();
    expect(book.charts).toHaveLength(0);
  });
  it('does not produce a chart without an attachment or from stale source data', async () => {
    expect(demoAnswer('Create a chart', null).actions).toEqual([]);
    const book = new DemoWorkbook();
    const selection = await book.readSelection();
    const answer = demoAnswer('Create a chart', selection);
    book.data[1][5] = 0;
    await expect(book.apply(answer.actions, selection)).rejects.toThrow('changed since');
    expect(book.charts).toHaveLength(0);
  });
});
