import { afterEach, expect, it, vi } from 'vitest';
import { type Cell, type Matrix, type Selection } from '../shared/contracts';
import { DemoWorkbook, ExcelWorkbook, UnconfirmedWrite } from '../src/workbook';
import { conditionalFormatsFixture } from './fixtures/conditional-formats';

afterEach(() => vi.unstubAllGlobals());

// Keep formula identity separate from calculated values, as Excel does. In particular
// '=A1' as text is not the same input as a formula whose current result is '=A1'.
function excelFixture() {
  const initial: Matrix = [['00123', '=literal', '=A2*2', '', false]];
  let inputs = structuredClone(initial), flags = [[false, false, true, false, false]];
  let calculated: Cell = 10;
  const assign = (matrix: Matrix, allowFormulas: boolean) => {
    flags = matrix.map(row => row.map(v => allowFormulas && typeof v === 'string' && v.startsWith('=')));
    inputs = matrix.map(row => row.map(v => typeof v === 'string' && v.startsWith("'") ? v.slice(1) : v));
  };
  const range = {
    conditionalFormats: conditionalFormatsFixture().collection('A1:E1'),
    address: 'Sales!A1:E1', load() {}, hasSpill: false, savedAsArray: false,
    getTables: () => ({ load() {}, items: [] }), getMergedAreasOrNullObject: () => ({ isNullObject: true }),
    getCell: (r: number, c: number) => ({ r, c }),
    get formulas() { return structuredClone(inputs); }, set formulas(v: Matrix) { assign(v, true); },
    get values() { return inputs.map((row, r) => row.map((v, c) => flags[r][c] ? calculated : v)); }, set values(v: Matrix) { assign(v, false); },
    get valueTypes() { return this.values.map(row => row.map(v => v === '' ? 'Empty' : typeof v === 'number' ? 'Double' : typeof v === 'string' ? 'String' : 'Boolean')); },
  };
  const sheet = { id: 'stable-id', name: 'Renamed', load() {}, getRange: () => range };
  const snapshot: Selection = { sheetId: sheet.id, sheetName: 'Sales', address: 'A1:E1', values: range.values, formulas: range.formulas };
  const getItem = vi.fn(() => sheet), sync = vi.fn().mockResolvedValue(undefined);
  const functions = { date: () => ({ load() {}, value: 1462 }), isFormula: ({ r, c }: { r: number; c: number }) => ({ load() {}, value: flags[r][c] }) };
  const context = { workbook: { worksheets: { getItem }, functions }, sync };
  vi.stubGlobal('Excel', { run: (work: (ctx: typeof context) => unknown) => work(context) });
  const supported = vi.fn(() => true);
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: supported } } });
  const book = new ExcelWorkbook();
  const write = () => book.apply([{kind:'values', range:snapshot.address, label:'Replace row', cells:[[1, '=new text', 3, 'new', true]]}], snapshot);
  return { book, write, range, snapshot, getItem, sync, supported, recalculate: (v: Cell) => { calculated = v; } };
}

it('restores mixed inputs without evaluating literals, follows the sheet ID, and consumes the receipt', async () => {
  const {book, write, range, snapshot, getItem, recalculate} = excelFixture();
  const report = await write();
  expect(book.undoableReport).toBe(report);
  recalculate(14);
  await book.undo(report);
  expect(range.formulas).toEqual(snapshot.formulas);
  expect(range.values).toEqual([['00123', '=literal', 14, '', false]]);
  expect(getItem).toHaveBeenLastCalledWith('stable-id');
  await expect(book.undo(report)).rejects.toThrow('latest applied cell edit');
});

it('refuses an intervening native formula whose spelling and displayed result match the written literal', async () => {
  const {book, write, range, recalculate} = excelFixture(), report = await write();
  recalculate('=new text');
  range.formulas = [[1, '=new text', 3, 'new', true]];
  await expect(book.undo(report)).rejects.toThrow('B1 has changed');
  expect(range.values[0][0]).toBe(1);
});

it('distinguishes a verified native formula from identical text when Excel echoes its spelling', async () => {
  const formula = '=A2*2';
  const genuine = excelFixture();
  const action = { kind: 'formulas' as const, label: 'Calculate', range: genuine.snapshot.address, cells: [Array(5).fill(formula)] };
  genuine.recalculate(formula);
  await expect(genuine.book.apply([action], { ...genuine.snapshot, values: genuine.range.values })).resolves.toMatchObject({ checked: 5 });

  const text = excelFixture();
  Object.defineProperty(text.range, 'formulas', { ...Object.getOwnPropertyDescriptor(text.range, 'formulas'), set(matrix: Matrix) { text.range.values = matrix; } });
  await expect(text.book.apply([action], text.snapshot)).rejects.toThrow('Excel did not store a formula in A1');
  expect(text.book.undoableReport).toBeUndefined();
});

it('keeps normal Apply available for older Excel and special ranges without offering a lossy undo', async () => {
  const old = excelFixture(); old.supported.mockReturnValue(false);
  await old.write(); expect(old.book.undoableReport).toBeUndefined();
  const spill = excelFixture(); spill.range.hasSpill = true;
  await spill.write(); expect(spill.book.undoableReport).toBeUndefined();
});

it('retires the receipt if Excel fails to confirm a restore', async () => {
  const {book, write, sync} = excelFixture(), report = await write();
  // Read targets, resolve the ambiguous literal, then fail at the write sync.
  sync.mockResolvedValueOnce(undefined).mockResolvedValueOnce(undefined).mockRejectedValueOnce(new Error('Sync failed'));
  await expect(book.undo(report)).rejects.toBeInstanceOf(UnconfirmedWrite);
  expect(book.undoableReport).toBeUndefined();
});

it('checks all destinations before undoing any, leaves unrelated user edits alone and restores new blanks', async () => {
  const book = new DemoWorkbook(), source = await book.readSheet();
  const report = await book.apply([{kind:'values', range:'A2', label:'Rename', cells:[['First']]}, {kind:'formulas', range:'B12', label:'Sum', cells:[['=SUM(D2:D4)']]}], source);
  book.select('F20');
  book.formulas[11][1] = 'manual';
  await expect(book.undo(report)).rejects.toThrow('B12 has changed');
  expect(book.data[1][0]).toBe('First');
  book.formulas[11][1] = '=SUM(D2:D4)';
  book.data[3][2] = book.formulas[3][2] = 'edited later';
  await book.undo(report);
  expect(book.data[1][0]).toBe(source.values[1][0]);
  expect(book.data[11][1]).toBe('');
  expect(book.data[3][2]).toBe('edited later');
  expect(book.address).toBe('F20');
});

it('serializes undo against a newer apply and does not offer partial undo for mixed plans', async () => {
  const book = new DemoWorkbook();
  const one = {kind:'values' as const, range:'D2', label:'Units', cells:[[15]]};
  const first = await book.apply([one], await book.readSheet());
  const second = book.apply([{...one, cells:[[16]]}, {kind:'format', label:'Bold', range:'D2', format:{bold:true}}], await book.readSheet());
  const late = book.undo(first);
  await second; await expect(late).rejects.toThrow('latest applied cell edit');
  expect(book.data[1][3]).toBe(16);
  expect(book.undoableReport).toBeUndefined();
});
