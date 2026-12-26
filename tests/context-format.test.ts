import { describe, expect, it, vi } from 'vitest';
import { generateAnswer } from '../server/gemini';
import { handlePagesApi } from '../server/pages';
import { requestSchema, validateAnswer, type Selection } from '../shared/contracts';
import { DemoWorkbook } from '../src/workbook';
import { demoAnswer } from '../src/demo';

const values = [['Month', 'Revenue'], ['Jan', 100], ['Total', 100]];
const context: Selection = { sheetId: 'sheet-1', sheetName: 'Sales', address: 'C4:D6', values, formulas: values };
const format = { kind: 'format', label: 'Header', range: 'C4:D4', format: { fillColor: '#215B41', fontColor: '#FFFFFF', bold: true } };

describe('Context-aware formatting', () => {
  it('passes current offset selection and formatting capability even after a misleading prior reply', async () => {
    const answer = { message: 'Review the header colors.', actions: [format] };
    const fetcher = vi.fn<typeof fetch>().mockResolvedValue(new Response(JSON.stringify({ output_text: JSON.stringify(answer) })));
    expect(await generateAnswer({ prompt: 'add colors', selection: context, history: [{ role: 'assistant', text: 'Please select a range.' }] }, 'key', 'gemini-helium', undefined, fetcher)).toEqual(answer);
    const body = JSON.parse(fetcher.mock.calls[0][1]!.body as string);
    const input = JSON.parse(body.input);
    expect(input.workbook_context).toEqual({ ...context, scope: 'selection' });
    expect(input.context_status).toContain('Data is attached');
    expect(body.system_instruction).toContain('kind format');
    expect(body.response_format).toEqual({ type: 'text', mime_type: 'application/json' });
  });
  it('accepts overlapping body/header formatting while retaining selection and color validation', () => {
    expect(validateAnswer({ message: 'Colors', actions: [{ ...format, range: context.address }, format] }, context).actions).toHaveLength(2);
    for (const action of [{ ...format, range: 'A1' }, { ...format, format: {} }, { ...format, format: { fillColor: 'url(https://example.com)' } }, { ...format, format: { fontSize: 500 } }]) {
      expect(() => validateAnswer({ message: 'Colors', actions: [action] }, context)).toThrow();
    }
    expect(() => validateAnswer({ message: 'Colors', actions: [format] }, null)).toThrow('without an attached');
    expect(validateAnswer({ message: 'Create', actions: [{ kind: 'values', label: 'New table', range: 'G1', cells: [['Name']] }] }, { ...context, scope: 'sheet' }).actions).toHaveLength(1);
  });
  it('permits a complete 20,000-cell sheet, rejects excess instead of silently truncating, and preserves smaller selection limits', () => {
    const values = Array.from({ length: 20000 }, () => [1]);
    const large = { ...context, scope: 'sheet', address: 'A1:A20000', values, formulas: values };
    expect(requestSchema.safeParse({ prompt: 'summarize', selection: large }).success).toBe(true);
    expect(requestSchema.safeParse({ prompt: 'summarize', selection: { ...large, scope: 'selection' } }).success).toBe(false);
    expect(requestSchema.safeParse({ prompt: 'summarize', selection: { ...large, address: 'A1:A20001', values: [...values, [1]], formulas: [...values, [1]] } }).success).toBe(false);
    expect(validateAnswer({ message: 'Color', actions: [{ ...format, range: large.address }] }, { ...large, scope: 'sheet' }).actions).toHaveLength(1);
  });
  it('round-trips sheet scope and formatting through the deployed Pages handler', async () => {
    const data = { prompt: 'add colors', selection: { ...context, scope: 'sheet' }, history: [] };
    const answer = { message: 'Review colors', actions: [format] };
    const generate = vi.fn<typeof generateAnswer>().mockResolvedValue(validateAnswer(answer, context));
    const request = new Request('https://app.test/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-gemini-key': 'test-key' }, body: JSON.stringify(data) });
    const response = await handlePagesApi(request, {}, generate);
    expect(response.status).toBe(200);
    expect(await response.json()).toEqual(answer);
    expect(generate.mock.calls[0][0]).toEqual(data);
  });
  it('reads all sample data despite a single selected cell and applies styles without changing formulas or values', async () => {
    const book = new DemoWorkbook();
    book.select('F20');
    const snapshot = await book.readSheet();
    expect(snapshot).toMatchObject({ scope: 'sheet', address: 'A1:F9' });
    const answer = validateAnswer(demoAnswer('add colors', snapshot), snapshot);
    await book.apply(answer.actions, snapshot);
    expect(book.formats.get('0:0')).toMatchObject({ fillColor: '#215B41', fontColor: '#FFFFFF', bold: true });
    expect(book.formats.get('1:0')).toMatchObject({ fillColor: '#E8F3EC' });
    expect(book.data).toEqual(snapshot.values);
    expect(book.formulas).toEqual(snapshot.formulas);
    expect(book.address).toBe('F20');
    book.data[9] = ['Added'];
    await expect(book.apply(answer.actions, snapshot)).rejects.toThrow('changed since');
    book.reset();
    expect(book.formats.size).toBe(0);
  });
});
