import { afterEach, describe, expect, it, vi } from 'vitest';
import { ExcelWorkbook, UnconfirmedWrite } from '../src/workbook';
import { type ChartAction, type Matrix, type PivotAction, type Selection } from '../shared/contracts';
import { generateAnswer } from '../server/gemini';
import { handlePagesApi } from '../server/pages';
import { conditionalFormatsFixture } from './fixtures/conditional-formats';

afterEach(() => vi.unstubAllGlobals());

// Representative General-format conversions by Excel's values setter. A leading
// text-entry apostrophe suppresses conversion; the apostrophe isn't read back.
const generalFormat = new Map<string, string | number | boolean>([
  ['2023-01-02', 44928], ['1/2/2023', 44928], ['00123', 123], ['TRUE', true],
]);
function cellContents(initial: Matrix = []) {
  let values = structuredClone(initial), formulas = structuredClone(initial);
  const sent = vi.fn();
  return {
    sent, load: vi.fn(), get values() { return values; }, get formulas() { return formulas; },
    set values(matrix: Matrix) {
      sent(matrix);
      values = matrix.map(row => row.map(v => typeof v !== 'string' ? v : v.startsWith("'") ? v.slice(1) : generalFormat.get(v) ?? v));
      formulas = structuredClone(values);
    },
    set formulas(matrix: Matrix) { formulas = matrix; },
  };
}

function host(values: (string | number)[][] = [[5, 10]], address = 'A1:B1') {
  const conditional = conditionalFormatsFixture();
  const target = Object.assign(cellContents(), { conditionalFormats: conditional.collection('B1'), numberFormat: [] as string[][], format: { fill: { color: '' }, font: { color: '', bold: false, italic: false, size: 11 }, wrapText: false, horizontalAlignment: '', autofitColumns: vi.fn() } });
  const firstSeries = { name: '', setValues: vi.fn(), setXAxisValues: vi.fn() };
  const nextSeries = { name: '', setValues: vi.fn(), setXAxisValues: vi.fn() };
  const chart = { title: { text: '', visible: false }, legend: { visible: false }, width: 0, height: 0, setPosition: vi.fn(), series: { getItemAt: vi.fn(() => firstSeries), add: vi.fn(() => nextSeries) } };
  const chartAdd = vi.fn(() => chart);
  const chartRanges = new Map<string, { address: string }>();
  const tables = { load: vi.fn(), items: [] as { getRange: () => { load: () => { address: string } } }[], add: vi.fn() };
  const sheet = { tables, id: 'sheet-id', name: 'Renamed sales', load: vi.fn(), getUsedRangeOrNullObject: vi.fn(() => original), charts: { add: chartAdd }, getRange: vi.fn((range: string): unknown => {
    if (range === address) return original;
    if (address === 'A1:B1') return target;
    if (!chartRanges.has(range)) chartRanges.set(range, { address: range });
    return chartRanges.get(range);
  }) };
  const original = Object.assign(cellContents(values), { conditionalFormats: conditional.collection(address), format: target.format, address: `'Renamed sales'!${address}`, cellCount: values.length * values[0].length, isNullObject: false, worksheet: sheet });
  const getItem = vi.fn(() => sheet);
  const sync = vi.fn().mockResolvedValue(undefined);
  const getSelectedRange = vi.fn(() => original);
  const getActiveWorksheet = vi.fn(() => sheet);
  const dataField = { summarizeBy: '' };
  const pivot = { hierarchies: { getItem: vi.fn((name: string) => ({ name })) }, rowHierarchies: { add: vi.fn() }, columnHierarchies: { add: vi.fn() }, dataHierarchies: { add: vi.fn(() => dataField) } };
  const report = { getRange: vi.fn(() => ({ address: 'Report!A1' })), pivotTables: { add: vi.fn(() => pivot) }, activate: vi.fn() };
  const addSheet = vi.fn(() => report);
  const application = { load: vi.fn(), calculationMode: 'Automatic', calculationState: 'Done' };
  const epoch = { load: vi.fn(), value: 1462 };
  const functions = { date: vi.fn(() => epoch) };
  const run = vi.fn(async (callback: (context: unknown) => Promise<unknown>) => callback({ workbook: { application, functions, getSelectedRange, worksheets: { getItem, getActiveWorksheet, add: addSheet } }, sync }));
  vi.stubGlobal('Excel', { run, HorizontalAlignment: { left: 'Left', center: 'Center', right: 'Right' }, ChartType: { columnClustered: 'ColumnClustered', barClustered: 'BarClustered', line: 'Line', pie: 'Pie' }, ChartSeriesBy: { columns: 'Columns' } });
  const supported = vi.fn(() => true);
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: supported } } });
  return { application, conditional, epoch, target, original, getItem, getSelectedRange, getActiveWorksheet, sheet, sync, run, chart, chartAdd, firstSeries, nextSeries, supported, addSheet, report, pivot, dataField };
}
const snapshot: Selection = { sheetId: 'sheet-id', sheetName: 'Sales', address: 'A1:B1', values: [[5, 10]], formulas: [[5, 10]] };

describe('Office.js writes', () => {
  it('observes the original worksheet by ID, checks calculation and never follows the active selection or tab', async () => {
    const mock = host(), book = new ExcelWorkbook(), signal = new AbortController().signal;
    const actions = [{ kind: 'formulas' as const, range: 'B1', label: 'Double', cells: [['=A1*2']] }];
    mock.original.formulas = [[5, '=A1*2']];
    for (const pinned of [snapshot, { ...snapshot, scope: 'sheet' as const }]) {
      const after = await book.readAfterStep(pinned, actions, signal);
      expect(after).toMatchObject({ sheetId: snapshot.sheetId, values: [[5, 10]], formulas: [[5, '=A1*2']] });
      expect(mock.getItem).toHaveBeenCalledWith(pinned.sheetId);
    }
    expect(mock.getSelectedRange).not.toHaveBeenCalled();
    expect(mock.getActiveWorksheet).not.toHaveBeenCalled();
    mock.application.calculationMode = 'Manual';
    await expect(book.readAfterStep(snapshot, actions, signal)).rejects.toThrow('automatic calculation');
    mock.original.values = [[5, 10]];
    await expect(book.readAfterStep(snapshot, [{ kind: 'values', range: 'B1', label: 'Total', cells: [[10]] }], signal)).resolves.toMatchObject({ values: [[5, 10]] });
  });
  it('recovers the blank Sheet1!A1 request through the Pages API and writes the whole matrix in Excel', async () => {
    const mock = host([['']], 'A1');
    mock.original.isNullObject = true;
    const book = new ExcelWorkbook(), selection = await book.readSheet();
    const fetcher = vi.fn<typeof fetch>(async () => Response.json({ output_text: JSON.stringify({ message: 'Sample', script: `write('A1', [['Units'], [3]]);` }) }));
    const request = new Request('https://excel.test/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-gemini-key': 'test' }, body: JSON.stringify({ prompt: 'create a sample data', selection, history: [] }) });
    const response = await handlePagesApi(request, {}, (input, key, model, signal) => generateAnswer(input, key, model, signal, fetcher));
    expect(response.status).toBe(200);
    const answer = await response.json();
    expect(answer.message).toContain('built-in example');
    expect(fetcher).toHaveBeenCalledTimes(2);
    const dest = cellContents(Array.from({ length: 9 }, () => Array(6).fill('')));
    const originalGet = mock.sheet.getRange.getMockImplementation()!;
    mock.sheet.getRange.mockImplementation(address => address === 'A1:F9' ? dest : originalGet(address));
    await book.apply(answer.actions, selection);
    expect(dest.values[0]).toEqual(['Month', 'Region', 'Product', 'Units', 'Unit price', 'Revenue']);
    expect(dest.values[8][5]).toBe(3060);
  });
  it('creates a native table over the staged BI12:BO23 values, and checks existing tables before any writes', async () => {
    const blank = Array.from({ length: 12 }, () => Array<string>(7).fill(''));
    const mock = host(blank, 'BI12:BO23');
    const book = new ExcelWorkbook(), before = await book.readSelection();
    const cells = [['Date', 'Product', 'Region', 'Units', 'Price', 'Revenue', 'Status'], ...blank.slice(1)];
    const actions = [{ kind: 'values' as const, range: before.address, label: 'Sample rows', cells }, { kind: 'table' as const, range: before.address, label: 'Orders' }];
    mock.sheet.tables.items.push({ getRange: () => ({ load: () => ({ address: "'Renamed sales'!BN23:BP40" }) }) });
    await expect(book.apply(actions, before)).rejects.toThrow('overlaps');
    expect(mock.sheet.tables.add).not.toHaveBeenCalled();
    expect(mock.original.values).toEqual(blank);
    mock.sheet.tables.items = [];
    await book.apply(actions, before);
    expect(mock.original.values).toEqual(cells);
    expect(mock.sheet.tables.add).toHaveBeenCalledExactlyOnceWith(mock.original, true);
  });
  it('creates the requested 20-row sales table when the third Gemini action has no preview label', async () => {
    const mock = host([['']], 'A1');
    mock.original.isNullObject = true;
    const book = new ExcelWorkbook();
    const selection = await book.readSheet();
    const prompt = 'create a data table of sales of 20 rows of items, which have date, zone, sales person, category, type, payment type, unit price ($), quantity and total as columns';
    const headers = ['Date', 'Zone', 'Sales Person', 'Category', 'Type', 'Payment Type', 'Unit Price ($)', 'Quantity', 'Total'];
    const rows = Array.from({ length: 20 }, (_, i) => {
      const price = 10.25 + i, quantity = 1 + i % 4;
      return [46023 + i, 'East', 'Alex', 'Office', 'Retail', 'Card', price, quantity, price * quantity];
    });
    const cells = [headers, ...rows];
    const actions = [
      { kind: 'values', label: 'Fictional sales', startCell: 'A1', cells },
      { kind: 'format', label: 'Sale dates', range: 'A2:A21', format: { numberFormat: 'yyyy-mm-dd' } },
      { kind: 'table', range: 'A1:I21' },
    ];
    const fetcher = vi.fn<typeof fetch>(async () => Response.json({ output_text: JSON.stringify({ message: '20 fictional sales records.', actions }) }));
    const request = new Request('https://excel.test/api/chat', { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-gemini-key': 'test' }, body: JSON.stringify({ prompt, selection }) });
    const response = await handlePagesApi(request, {}, (input, key, model, signal) => generateAnswer(input, key, model, signal, fetcher));
    const answer = await response.json();
    expect(response.status, JSON.stringify(answer)).toBe(200);
    expect(fetcher).toHaveBeenCalledOnce();
    expect(answer.actions[2]).toEqual({ kind: 'table', range: 'A1:I21', label: 'Create Excel table' });

    const dest = cellContents(cells.map(row => row.map(() => '')));
    const dates = { numberFormat: [] };
    const originalGet = mock.sheet.getRange.getMockImplementation()!;
    mock.sheet.getRange.mockImplementation(address => address === 'A1:I21' ? dest : address === 'A2:A21' ? dates : originalGet(address));
    await book.apply(answer.actions, selection);
    expect(dest.values).toEqual(cells);
    expect(dates.numberFormat).toEqual(rows.map(() => ['yyyy-mm-dd']));
    expect(mock.sheet.tables.add).toHaveBeenCalledExactlyOnceWith(dest, true);
  });
  it('uses the pinned worksheet ID, escapes literal formulas and tolerates sheet renaming', async () => {
    const mock = host();
    await new ExcelWorkbook().apply([{ label: 'Literal text', kind: 'values', range: 'A1', cells: [['=not_a_formula']] }], snapshot);
    expect(mock.getItem).toHaveBeenCalledWith('sheet-id');
    expect(mock.sheet.getRange).toHaveBeenCalledWith('A1');
    expect(mock.target.sent).toHaveBeenCalledWith([["'=not_a_formula"]]);
    expect(mock.target.values).toEqual([['=not_a_formula']]);
    expect(mock.sync).toHaveBeenCalledTimes(3);
  });
  it('applies a mixed typed proposal through Office.js without inferring meaning from headers', async () => {
    const mock = host(Array.from({ length: 3 }, () => ['', '', '']), 'A1:C3');
    const book = new ExcelWorkbook(), selection = await book.readSelection();
    const cells = [['X', 'Y', 'Z'], [{ text: '00123' }, { date: '2024-02-29' }, { formula: '=B2+1' }],
      [{ text: '=B3+1' }, { date: '2024-03-01' }, { formula: '=B3+1' }]];
    const fetcher = vi.fn<typeof fetch>(async () => Response.json({ output_text: JSON.stringify({ message: 'Two observations', actions: [{ kind: 'table', startCell: 'A1', cells }] }) }));
    const answer = await generateAnswer({ prompt: 'Log these observations', selection, history: [] }, 'test', 'gemini-test', undefined, fetcher);
    const ranges = new Map(['A1:C1', 'A2:A3', 'B2:B3', 'C2:C3'].map(address => [address, Object.assign(cellContents(), { conditionalFormats: mock.conditional.collection(address), numberFormat: [] as string[][], format: mock.target.format })]));
    const getRange = mock.sheet.getRange.getMockImplementation()!;
    mock.sheet.getRange.mockImplementation(address => ranges.get(address) ?? getRange(address));
    expect((await book.apply(answer.actions, selection)).checked).toBe(9);
    expect(ranges.get('A2:A3')!.values).toEqual([['00123'], ['=B3+1']]);
    expect(ranges.get('B2:B3')!.values).toEqual([[45351], [45352]]);
    expect(ranges.get('B2:B3')!.numberFormat).toEqual([['yyyy-mm-dd'], ['yyyy-mm-dd']]);
    expect(ranges.get('C2:C3')!.formulas).toEqual([['=B2+1'], ['=B3+1']]);
    expect(mock.conditional.rules.map(rule => rule.address)).toEqual(['C2:C3']);
    expect(mock.sheet.tables.add).toHaveBeenCalledExactlyOnceWith(mock.original, true);
  });
  it.each([
    { epoch: 1462, system: '1900', dates: [45292, 45439, 45477, 45537, 45651] },
    { epoch: 0, system: '1904', dates: [43830, 43977, 44015, 44075, 44189] },
  ])('repairs E2:E6 as five distinct fixed holidays in a $system workbook', async ({ epoch, system, dates }) => {
    const mock = host(Array.from({ length: 5 }, () => [dates[0]]), 'E2:E6');
    mock.epoch.value = epoch;
    mock.original.formulas = dates.map(() => ['=DATE(2024,1,1)']);
    const book = new ExcelWorkbook(), selection = await book.readSelection();
    expect(selection.dateSystem).toBe(system);
    const cells = ['2024-01-01', '2024-05-27', '2024-07-04', '2024-09-02', '2024-12-25'].map(date => [{ date }]);
    const fetcher = vi.fn<typeof fetch>(async () => Response.json({ output_text: JSON.stringify({ message: 'Correct the holiday dates.', actions: [{ kind: 'values', range: 'E2:E6', cells }] }) }));
    const answer = await generateAnswer({ selection, prompt: 'Fix the holiday dates', history: [] }, 'test', 'gemini-test', undefined, fetcher);
    mock.epoch.value = epoch === 0 ? 1462 : 0;
    await expect(book.apply(answer.actions, selection)).rejects.toThrow('changed since');
    expect(mock.original.sent).not.toHaveBeenCalled();
    mock.epoch.value = epoch;
    expect(await book.apply(answer.actions, selection)).toMatchObject({ checked: 5, changed: 5, replacedFormulas: 5 });
    expect(mock.original.sent).toHaveBeenCalledExactlyOnceWith(dates.map(serial => [serial]));
    expect(mock.original.formulas).toEqual(mock.original.values);
    expect(mock.original).toHaveProperty('numberFormat', Array(5).fill(['yyyy-mm-dd']));
  });
  it('verifies the exact types in a new table even when Excel would normally convert its text', async () => {
    const blank = Array.from({ length: 3 }, () => Array<string>(6).fill(''));
    const mock = host(blank, 'A1:F3');
    const book = new ExcelWorkbook(), before = await book.readSelection();
    const cells = [['Date as supplied', 'ID', 'Label', 'Note', 'Active', 'Amount'],
      ['2023-01-02', '00123', 'TRUE', '=example', true, 42],
      ['1/2/2023', 123, "'quoted", '', false, 0]];
    const report = await book.apply([{ kind: 'values', range: before.address, label: 'Write records', cells },
      { kind: 'table', range: before.address, label: 'Create table' }], before);
    expect(report.checked).toBe(18);
    expect(mock.original.values).toEqual(cells);
    expect(mock.sheet.tables.add).toHaveBeenCalledExactlyOnceWith(mock.original, true);
  });
  it('writes intentional formulas through the formula API', async () => {
    const mock = host();
    await new ExcelWorkbook().apply([{ label: 'Formula', kind: 'formulas', range: 'B1', cells: [['=A1*2']] }], snapshot);
    expect(mock.target.formulas).toEqual([['=A1*2']]);
    expect(mock.target.values).toEqual([]);
    expect(mock.conditional.rules).toMatchObject([{ address: 'B1', type: 'Custom', stopIfTrue: false, custom: { rule: { formulaR1C1: '=ISFORMULA(RC)' }, format: { fill: { color: '' }, font: { color: '#216344' } } } }]);
  });
  it('reuses a covering live highlight across pane sessions without changing values or unrelated formatting rules', async () => {
    const mock = host();
    const existing = mock.conditional.collection('A1').add('Custom');
    existing.custom.rule.formulaR1C1 = '=RC>100';
    existing.custom.format.fill.color = '#FFCC00';
    const action = { kind: 'format' as const, label: 'Highlight formulas', range: 'A1:B1', format: { highlightFormulas: true as const } };
    await new ExcelWorkbook().apply([{ ...action, range: 'B1' }], snapshot);
    await new ExcelWorkbook().apply([action], snapshot); // partial overlap alone is insufficient
    await new ExcelWorkbook().apply([action], snapshot);
    await new ExcelWorkbook().apply([{ ...action, range: 'B1' }], snapshot);
    expect(mock.conditional.rules.map(rule => rule.address)).toEqual(['A1', 'B1', 'A1:B1']);
    expect(existing.custom.format.fill.color).toBe('#FFCC00');
    expect(mock.original.format.fill.color).toBe('');
    expect(mock.original.values).toEqual(snapshot.values);
  });
  it('upgrades the old formula fill in place without clearing the cell fill or changing other rules', async () => {
    const mock = host();
    mock.original.format.fill.color = '#FFE5A0';
    mock.original.format.font.color = '#39415F';
    const rules = mock.conditional.collection('A1:B1');
    const legacy = rules.add('Custom');
    legacy.stopIfTrue = false;
    legacy.custom.rule.formulaR1C1 = '=ISFORMULA(R[0]C[0])';
    legacy.custom.format.fill.color = '#194C40';
    legacy.custom.format.font.color = '#FFFFFF';
    const other = rules.add('Custom');
    other.stopIfTrue = false;
    other.custom.rule.formulaR1C1 = legacy.custom.rule.formulaR1C1;
    other.custom.format.fill.color = '#FADBA7';
    other.custom.format.font.color = '#FFFFFF';

    const action = { kind: 'format' as const, label: 'Highlight formulas', range: 'A1:B1', format: { highlightFormulas: true as const } };
    await new ExcelWorkbook().apply([action], snapshot);
    await new ExcelWorkbook().apply([action], snapshot);
    expect(rules.items).toHaveLength(2);
    expect(legacy.custom.format).toMatchObject({ fill: { color: '' }, font: { color: '#216344' } });
    expect(other.custom.format).toMatchObject({ fill: { color: '#FADBA7' }, font: { color: '#FFFFFF' } });
    expect(mock.original.format).toMatchObject({ fill: { color: '#FFE5A0' }, font: { color: '#39415F' } });
  });
  it('preserves formula writes on older Excel but explains when explicit highlighting is unavailable', async () => {
    const mock = host(); mock.supported.mockReturnValue(false);
    const book = new ExcelWorkbook();
    await book.apply([{ kind: 'formulas', label: 'Formula', range: 'B1', cells: [['=A1*2']] }], snapshot);
    expect(mock.target.formulas).toEqual([['=A1*2']]);
    expect(mock.conditional.rules).toEqual([]);
    await expect(book.apply([{ kind: 'format', label: 'Highlight', range: 'A1:B1', format: { highlightFormulas: true } }], snapshot)).rejects.toThrow('ExcelApi 1.6');
  });
  it('marks an accepted write unconfirmed if read-back differs or a nearby input changed', async () => {
    const action = { kind: 'values' as const, range: 'A1', cells: [[20]], label: 'Update' };
    const mismatch = host();
    mismatch.target.load.mockImplementation(() => { mismatch.target.values = [[19]]; });
    await expect(new ExcelWorkbook().apply([action], snapshot)).rejects.toThrow('A1 did not match');
    const other = host();
    other.target.load.mockImplementation(() => { other.original.formulas = [[20, '=11']]; });
    await expect(new ExcelWorkbook().apply([action], snapshot)).rejects.toThrow('B1 changed outside');
  });
  it('never queues a write when original cells have changed', async () => {
    const mock = host([[6, 10]]);
    await expect(new ExcelWorkbook().apply([{ label: 'Update', kind: 'values', range: 'A1', cells: [[20]] }], snapshot)).rejects.toThrow('changed since');
    expect(mock.target.values).toEqual([]);
    expect(mock.sync).toHaveBeenCalledTimes(1);
  });
  it('rejects out-of-selection writes before contacting Excel', async () => {
    const mock = host();
    await expect(new ExcelWorkbook().apply([{ label: 'Update', kind: 'values', range: 'Z1', cells: [[20]] }], snapshot)).rejects.toThrow('outside');
    expect(mock.run).not.toHaveBeenCalled();
  });
});

describe('Whole sheet reads and formatting', () => {
  it('reads the active used range independently of the selected cell, preserving offset addresses', async () => {
    const mock = host([[1, 2], [3, 4]], 'C4:D5');
    mock.getSelectedRange.mockImplementation(() => { throw new Error('Must not read a selection'); });
    expect(await new ExcelWorkbook().readSheet()).toMatchObject({ scope: 'sheet', sheetId: 'sheet-id', address: 'C4:D5', values: [[1, 2], [3, 4]] });
    expect(mock.sheet.getUsedRangeOrNullObject).toHaveBeenCalledWith(true);
    expect(mock.getSelectedRange).not.toHaveBeenCalled();
  });
  it('reads an empty sheet as blank A1 and rejects oversized sheets before loading values', async () => {
    const mock = host([['']], 'A1');
    mock.original.isNullObject = true;
    expect(await new ExcelWorkbook().readSheet()).toMatchObject({ scope: 'sheet', address: 'A1', values: [['']] });
    mock.original.isNullObject = false;
    mock.original.cellCount = 20001;
    mock.original.load.mockClear();
    await expect(new ExcelWorkbook().readSheet()).rejects.toThrow('Whole sheet supports 20,000');
    expect(mock.original.load).not.toHaveBeenCalledWith('address,values,formulas');
    mock.original.cellCount = -1; // Office uses -1 when cellCount exceeds a signed 32-bit integer.
    await expect(new ExcelWorkbook().readSheet()).rejects.toThrow('Whole sheet supports 20,000');
  });
  it('applies native fills, fonts, alignment, wrapping and number formats without writing contents', async () => {
    const mock = host();
    const format = { fillColor: '#215B41', fontColor: '#FFFFFF', bold: true, italic: false, fontSize: 12, numberFormat: '#,##0.00', horizontalAlignment: 'right' as const, wrapText: true, autofitColumns: true };
    await new ExcelWorkbook().apply([{ kind: 'format', label: 'Style', range: 'A1', format }], snapshot);
    expect(mock.target.format.fill.color).toBe('#215B41');
    expect(mock.target.format.font).toEqual({ color: '#FFFFFF', bold: true, italic: false, size: 12 });
    expect(mock.target.format.horizontalAlignment).toBe('Right');
    expect(mock.target.format.wrapText).toBe(true);
    expect(mock.target.format.autofitColumns).toHaveBeenCalledOnce();
    expect(mock.target.numberFormat).toEqual([['#,##0.00']]);
    expect(mock.target.values).toEqual([]);
    expect(mock.target.formulas).toEqual([]);
  });
  it('pins sheet proposals to their original worksheet and detects new data before formatting', async () => {
    const mock = host();
    const action = { kind: 'format' as const, label: 'Color', range: 'A1', format: { bold: true } };
    await new ExcelWorkbook().apply([action], { ...snapshot, scope: 'sheet' });
    expect(mock.getItem).toHaveBeenCalledWith('sheet-id');
    expect(mock.getActiveWorksheet).not.toHaveBeenCalled();
    const changed = host([[5, 10, 30]], 'A1:C1');
    await expect(new ExcelWorkbook().apply([action], { ...snapshot, scope: 'sheet' })).rejects.toThrow('changed since');
    expect(changed.target.format.font.bold).toBe(false);
  });
  it('supports new destinations on an empty sheet but refuses an unseen formula even when its value is blank', async () => {
    const mock = host([['']], 'A1');
    const blank = await new ExcelWorkbook().readSheet();
    const destination = cellContents([['']]);
    const originalGet = mock.sheet.getRange.getMockImplementation()!;
    mock.sheet.getRange.mockImplementation((address) => address === 'B1' ? destination : originalGet(address));
    const action = { kind: 'values' as const, label: 'Create', range: 'B1', cells: [['Hello']] };
    await new ExcelWorkbook().apply([action], blank);
    expect(destination.values).toEqual([['Hello']]);
    destination.values = [['']]; destination.formulas = [['=""']];
    await expect(new ExcelWorkbook().apply([action], blank)).rejects.toThrow('no longer empty');
    expect(destination.values).toEqual([['']]);
  });
});

describe('Native Excel charts', () => {
  const values = [['Month', 'Revenue', 'Units'], ['Jan', 120, 3], ['Feb', 200, 5]];
  const source: Selection = { ...snapshot, address: 'A1:C3', values, formulas: values };
  const action: ChartAction = { kind: 'chart', label: 'Chart revenue', range: 'A1:C3', chartType: 'column', title: 'Revenue', categories: 'A2:A3', series: [{ name: 'Revenue', range: 'B2:B3' }] };
  it.each([['column', 'ColumnClustered'], ['bar', 'BarClustered'], ['line', 'Line'], ['pie', 'Pie']] as const)('creates a linked %s chart on the pinned worksheet', async (chartType, nativeType) => {
    const mock = host(values, source.address);
    await new ExcelWorkbook().apply([{ ...action, chartType }], source);
    expect(mock.getItem).toHaveBeenCalledWith(source.sheetId);
    expect(mock.chartAdd).toHaveBeenCalledWith(nativeType, { address: 'B2:B3' }, 'Columns');
    expect(mock.firstSeries.setValues).toHaveBeenCalledWith({ address: 'B2:B3' });
    expect(mock.firstSeries.setXAxisValues).toHaveBeenCalledWith({ address: 'A2:A3' });
    expect(mock.firstSeries.name).toBe('Revenue');
    expect(mock.chart.title).toEqual({ text: 'Revenue', visible: true });
    expect(mock.chart.setPosition).toHaveBeenCalledWith('E1');
    expect(mock.target.values).toEqual([]);
    expect(mock.sync).toHaveBeenCalledTimes(3);
  });
  it('adds extra series and refuses stale charts before creating anything', async () => {
    const mock = host(values, source.address);
    await new ExcelWorkbook().apply([{ ...action, series: [...action.series, { name: 'Units', range: 'C2:C3' }] }], source);
    expect(mock.chart.series.add).toHaveBeenCalledWith('Units');
    expect(mock.nextSeries.setValues).toHaveBeenCalledWith({ address: 'C2:C3' });
    expect(mock.chart.legend.visible).toBe(true);
    const changed = host([values[0], ['Jan', 99, 3], values[2]], source.address);
    await expect(new ExcelWorkbook().apply([action], source)).rejects.toThrow('changed since');
    expect(changed.chartAdd).not.toHaveBeenCalled();
  });
  it('checks Excel chart API support before any workbook mutations', async () => {
    const mock = host(values, source.address);
    mock.supported.mockReturnValue(false);
    await expect(new ExcelWorkbook().apply([action], source)).rejects.toThrow('ExcelApi 1.7');
    expect(mock.run).not.toHaveBeenCalled();
  });
});

describe('Native PivotTables', () => {
  const values = [['Region', 'Quarter', 'Revenue'], ['North', 'Q1', 100], ['South', 'Q1', 80]];
  const source: Selection = { ...snapshot, address: 'C4:E6', values, formulas: values };
  const action: PivotAction = { kind: 'pivot', label: 'Revenue report', range: source.address, rows: ['Region'], columns: ['Quarter'], measures: [{ field: 'Revenue', aggregate: 'average' }] };

  it('creates a fresh report sheet using the pinned source and the requested native hierarchies', async () => {
    const mock = host(values, source.address);
    await new ExcelWorkbook().apply([action], source);
    expect(mock.getItem).toHaveBeenCalledWith(source.sheetId);
    expect(mock.addSheet).toHaveBeenCalledOnce();
    expect(mock.report.pivotTables.add).toHaveBeenCalledWith(expect.stringMatching(/^Pivot_\w+$/), mock.original, { address: 'Report!A1' });
    expect(mock.pivot.rowHierarchies.add).toHaveBeenCalledWith({ name: 'Region' });
    expect(mock.pivot.columnHierarchies.add).toHaveBeenCalledWith({ name: 'Quarter' });
    expect(mock.pivot.dataHierarchies.add).toHaveBeenCalledWith({ name: 'Revenue' });
    expect(mock.dataField.summarizeBy).toBe('Average');
    expect(mock.report.activate).toHaveBeenCalledOnce();
    expect(mock.original.values).toEqual(values);
  });

  it('never adds a worksheet on unsupported hosts or stale data; flags an unconfirmed write after a sync error', async () => {
    const mock = host(values, source.address);
    mock.supported.mockReturnValueOnce(false);
    const book = new ExcelWorkbook();
    await expect(book.apply([action], source)).rejects.toThrow('ExcelApi 1.8');
    await expect(book.apply([action], { ...source, values: [values[0], values[2], values[1]] })).rejects.toThrow('changed since');
    expect(mock.addSheet).not.toHaveBeenCalled();
    mock.sync.mockResolvedValueOnce(undefined).mockRejectedValueOnce(new Error('Excel write failed'));
    await expect(book.apply([action], source)).rejects.toBeInstanceOf(UnconfirmedWrite);
    expect(mock.addSheet).toHaveBeenCalledOnce();
  });
});
