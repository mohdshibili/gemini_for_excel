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
