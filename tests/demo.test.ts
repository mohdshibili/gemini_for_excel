import { expect, it } from 'vitest';
import { demoAnswer } from '../src/demo';
import { DemoWorkbook } from '../src/workbook';

it('calculates the sample revenue and does not replace formulas during a later cleanup', async () => {
  const book = new DemoWorkbook();
  const original = await book.readSelection();
  const answer = demoAnswer('Calculate revenue', original);
  await book.apply(answer.actions, original);
  expect(book.data[8][5]).toBe(3060);
  const cleanup = demoAnswer('Trim text cells', await book.readSelection());
  expect(cleanup.actions).toEqual([]);
  expect(book.formulas[8][5]).toBe('=D9*E9');
});

it('keeps a formula-looking literal unmarked, even when a neighboring formula has the same spelling and display', async () => {
  const book = new DemoWorkbook();
  await book.apply([{ kind: 'values', label: 'Text', range: 'A2', cells: [['=1+1']] },
    { kind: 'formulas', label: 'Formula', range: 'B2', cells: [['=1+1']] }], await book.readSelection());
  expect(book.data[1][0]).toBe(book.data[1][1]);
  expect(book.hasFormula(1, 0)).toBe(false);
  expect(book.hasFormula(1, 1)).toBe(true);
  const edit = await book.apply([{ kind: 'values', label: 'Freeze result', range: 'B2', cells: [[2]] }], await book.readSelection());
  expect(book.hasFormula(1, 1)).toBe(false);
  await book.apply([{ kind: 'format', label: 'Highlight formulas', range: 'A1:F9', format: { highlightFormulas: true } }], await book.readSelection());
  await book.undo(edit);
  expect(book.hasFormula(1, 1)).toBe(true);
  book.reset();
  expect(book.hasFormula(1, 1)).toBe(false);
});

it('only cleans changed text cells, leaving numeric cells untouched', async () => {
  const book = new DemoWorkbook();
  book.data[1][0] = ' January ';
  book.formulas[1][0] = ' January ';
  const selection = await book.readSelection();
  const answer = demoAnswer('Clean whitespace', selection);
  expect(answer.actions).toEqual([{ label: 'Trim extra spaces', range: 'A2', kind: 'values', cells: [['January']] }]);
  await book.apply(answer.actions, selection);
  expect(book.data[1][0]).toBe('January');
  expect(book.data[1][3]).toBe(42);
});

it('queues concurrent sheet writes, rejects a stale follower, and accepts a new snapshot after failure', async () => {
  const book = new DemoWorkbook(), before = await book.readSheet();
  const write = (n: number) => [{ label: 'Set units', kind: 'values' as const, range: 'D2', cells: [[n]] }];
  const first = book.apply(write(8), before), second = book.apply(write(9), before);
  await expect(first).resolves.toMatchObject({ checked: 1, changed: 1, changes: [{address:'D2',before:42,after:8}] });
  await expect(second).rejects.toThrow('changed since');
  expect(book.data[1][3]).toBe(8);
  await expect(book.apply(write(9), await book.readSheet())).resolves.toMatchObject({ changed: 1 });
});

it('counts a formula-to-value replacement even when the displayed value stays the same', async () => {
  const book = new DemoWorkbook();
  const source = await book.readSelection();
  await book.apply(demoAnswer('Calculate revenue', source).actions, source);
  const report = await book.apply([{kind:'values', range:'F2', label:'Fix revenue', cells:[[1890]]}], await book.readSheet());
  expect(report).toMatchObject({ changed: 1, replacedFormulas: 1, changes: [{address:'F2',before:'=D2*E2',after:1890}] });
});
