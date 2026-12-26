import { afterEach, describe, expect, it, vi } from 'vitest';
import { ExcelWorkbook } from '../src/workbook';
import { type ChartAction, type Selection } from '../shared/contracts';

afterEach(() => vi.unstubAllGlobals());

function host(values: (string | number)[][] = [[5, 10]], address = 'A1:B1') {
  const target = { values: [] as unknown[][], formulas: [] as unknown[][] };
  const firstSeries = { name: '', setValues: vi.fn(), setXAxisValues: vi.fn() };
  const nextSeries = { name: '', setValues: vi.fn(), setXAxisValues: vi.fn() };
  const chart = { title: { text: '', visible: false }, legend: { visible: false }, width: 0, height: 0, setPosition: vi.fn(), series: { getItemAt: vi.fn(() => firstSeries), add: vi.fn(() => nextSeries) } };
  const chartAdd = vi.fn(() => chart);
  const chartRanges = new Map<string, { address: string }>();
  const sheet = { id: 'sheet-id', name: 'Renamed sales', load: vi.fn(), charts: { add: chartAdd }, getRange: vi.fn((range: string): unknown => {
    if (range === address) return original;
    if (address === 'A1:B1') return target;
    if (!chartRanges.has(range)) chartRanges.set(range, { address: range });
    return chartRanges.get(range);
  }) };
  const original = { address: `'Renamed sales'!${address}`, values, formulas: values, load: vi.fn(), worksheet: sheet };
  const getItem = vi.fn(() => sheet);
  const sync = vi.fn().mockResolvedValue(undefined);
  const run = vi.fn(async (callback: (context: unknown) => Promise<unknown>) => callback({ workbook: { worksheets: { getItem } }, sync }));
  vi.stubGlobal('Excel', { run, ChartType: { columnClustered: 'ColumnClustered', barClustered: 'BarClustered', line: 'Line', pie: 'Pie' }, ChartSeriesBy: { columns: 'Columns' } });
  const supported = vi.fn(() => true);
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: supported } } });
  return { target, getItem, sheet, sync, run, chart, chartAdd, firstSeries, nextSeries, supported };
}
const snapshot: Selection = { sheetId: 'sheet-id', sheetName: 'Sales', address: 'A1:B1', values: [[5, 10]], formulas: [[5, 10]] };

describe('Office.js writes', () => {
  it('uses the pinned worksheet ID, escapes literal formulas and tolerates sheet renaming', async () => {
    const mock = host();
    await new ExcelWorkbook().apply([{ label: 'Literal text', kind: 'values', range: 'A1', cells: [['=not_a_formula']] }], snapshot);
    expect(mock.getItem).toHaveBeenCalledWith('sheet-id');
    expect(mock.sheet.getRange).toHaveBeenCalledWith('A1');
    expect(mock.target.values).toEqual([["'=not_a_formula"]]);
    expect(mock.target.formulas).toEqual([]);
    expect(mock.sync).toHaveBeenCalledTimes(2);
  });
  it('writes intentional formulas through the formula API', async () => {
    const mock = host();
    await new ExcelWorkbook().apply([{ label: 'Formula', kind: 'formulas', range: 'B1', cells: [['=A1*2']] }], snapshot);
    expect(mock.target.formulas).toEqual([['=A1*2']]);
    expect(mock.target.values).toEqual([]);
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
    expect(mock.sync).toHaveBeenCalledTimes(2);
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
