import { type Action, type Cell, type ChartAction, type Matrix, type Selection, MAX_CELLS, columnName, literalCell, parseRange, sameSnapshot, selectionSchema, validateAnswer } from '../shared/contracts';

export interface Workbook {
  mode: 'excel' | 'demo';
  readSelection(): Promise<Selection>;
  apply(actions: Action[], snapshot: Selection): Promise<void>;
  subscribe(callback: () => void): () => void;
}

export const sampleData: Matrix = [
  ['Month', 'Region', 'Product', 'Units', 'Unit price', 'Revenue'],
  ['January', 'North', 'Desk lamp', 42, 45, 1890],
  ['January', 'South', 'Desk lamp', 38, 45, 1710],
  ['February', 'North', 'Desk lamp', 56, 45, 2520],
  ['February', 'South', 'Desk lamp', 47, 45, 2115],
  ['March', 'North', 'Desk lamp', 64, 45, 2880],
  ['March', 'South', 'Desk lamp', 59, 45, 2655],
  ['April', 'North', 'Desk lamp', 72, 45, 3240],
  ['April', 'South', 'Desk lamp', 68, 45, 3060],
];

export class DemoWorkbook implements Workbook {
  mode = 'demo' as const;
  data: Matrix = structuredClone(sampleData);
  formulas: Matrix = structuredClone(sampleData);
  address = 'A1:F9';
  charts: { id: string; action: ChartAction; snapshot: Selection }[] = [];
  listeners = new Set<() => void>();
  private changed() { for (const callback of this.listeners) callback(); }
  subscribe(callback: () => void) { this.listeners.add(callback); return () => { this.listeners.delete(callback); }; }
  select(address: string) {
    const r = parseRange(address);
    if (r.endRow >= 20 || r.endCol >= 6) throw new Error('The sample workbook has cells A1:F20.');
    this.address = `${columnName(r.startCol)}${r.startRow + 1}${r.rows * r.cols === 1 ? '' : `:${columnName(r.endCol)}${r.endRow + 1}`}`;
    this.changed();
  }
  reset() { this.data = structuredClone(sampleData); this.formulas = structuredClone(sampleData); this.charts = []; this.address = 'A1:F9'; this.changed(); }
  async readSelection(): Promise<Selection> {
    const r = parseRange(this.address);
    const slice = (matrix: Matrix) => Array.from({ length: r.rows }, (_, row) => Array.from({ length: r.cols }, (_, col) => matrix[row + r.startRow]?.[col + r.startCol] ?? ''));
    return { sheetId: 'sample-sales', sheetName: 'Sales', address: this.address, values: slice(this.data), formulas: slice(this.formulas) };
  }
  async apply(actions: Action[], snapshot: Selection) {
    validateAnswer({ message: 'Apply', actions }, snapshot);
    // Compare pinned cells, not the user's current selection.
    const currentAddress = this.address;
    this.address = snapshot.address;
    const current = await this.readSelection();
    this.address = currentAddress;
    if (!sameSnapshot(snapshot, current)) throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
    for (const action of actions) {
      if (action.kind === 'chart') {
        this.charts.push({ id: crypto.randomUUID(), action: structuredClone(action), snapshot: structuredClone(snapshot) });
        continue;
      }
      const r = parseRange(action.range);
      action.cells.forEach((row, ri) => row.forEach((value, ci) => {
        const rowIndex = r.startRow + ri;
        const colIndex = r.startCol + ci;
        this.data[rowIndex] ??= Array<Cell>(6).fill('');
        this.formulas[rowIndex] ??= Array<Cell>(6).fill('');
        this.formulas[rowIndex][colIndex] = value;
        const product = action.kind === 'formulas' && typeof value === 'string' ? /^=D(\d+)\*E\1$/i.exec(value) : null;
        this.data[rowIndex][colIndex] = product ? Number(this.data[Number(product[1]) - 1]?.[3] || 0) * Number(this.data[Number(product[1]) - 1]?.[4] || 0) : value;
      }));
    }
    this.changed();
  }
}

function snapshotFromRange(range: Excel.Range, sheet: Excel.Worksheet): Selection {
  return selectionSchema.parse({
    sheetId: sheet.id, sheetName: sheet.name,
    address: range.address.slice(range.address.lastIndexOf('!') + 1),
    values: range.values, formulas: range.formulas,
  });
}

export class ExcelWorkbook implements Workbook {
  mode = 'excel' as const;
  async readSelection(): Promise<Selection> {
    return Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      const sheet = range.worksheet;
      range.load('address,cellCount');
      sheet.load('id,name');
      await context.sync();
      if (range.cellCount > MAX_CELLS || range.cellCount < 1) throw new Error('Select one rectangular range of up to 2,000 cells.');
      range.load('values,formulas');
      await context.sync();
      return snapshotFromRange(range, sheet);
    });
  }
  subscribe(callback: () => void) {
    const handler = () => callback();
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
    return () => { Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler }); };
  }
  async apply(actions: Action[], snapshot: Selection) {
    validateAnswer({ message: 'Apply', actions }, snapshot);
    if (actions.some((action) => action.kind === 'chart') && !Office.context.requirements.isSetSupported('ExcelApi', '1.7')) {
      throw new Error('Creating charts requires ExcelApi 1.7. Update Excel or open the workbook in Excel on the web.');
    }
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(snapshot.sheetId);
      const original = sheet.getRange(snapshot.address);
      sheet.load('id,name');
      original.load('address,values,formulas');
      await context.sync();
      if (!sameSnapshot(snapshot, snapshotFromRange(original, sheet))) throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
      let chartIndex = 0;
      for (const action of actions) {
        if (action.kind === 'chart') {
          const types = { column: Excel.ChartType.columnClustered, bar: Excel.ChartType.barClustered, line: Excel.ChartType.line, pie: Excel.ChartType.pie };
          const chart = sheet.charts.add(types[action.chartType], sheet.getRange(action.series[0].range), Excel.ChartSeriesBy.columns);
          chart.title.text = action.title;
          chart.title.visible = true;
          chart.legend.visible = action.series.length > 1 || action.chartType === 'pie';
          action.series.forEach((series, index) => {
            const target = index === 0 ? chart.series.getItemAt(0) : chart.series.add(series.name);
            target.name = series.name;
            target.setValues(sheet.getRange(series.range));
            target.setXAxisValues(sheet.getRange(action.categories));
          });
          const source = parseRange(action.range);
          chart.setPosition(`${columnName(Math.min(source.endCol + 2, 16375))}${Math.min(source.startRow + chartIndex++ * 18 + 1, 1048557)}`);
          chart.width = 560;
          chart.height = 300;
          continue;
        }
        const target = sheet.getRange(action.range);
        if (action.kind === 'formulas') target.formulas = action.cells;
        else target.values = action.cells.map((row) => row.map(literalCell));
      }
      try { await context.sync(); }
      catch { throw new Error('Excel could not finish these changes. Check the target cells and charts before trying again; some changes may have applied, or the sheet may be protected.'); }
    });
  }
}

let connection: Promise<Workbook> | undefined;

export function connectWorkbook(): Promise<Workbook> {
  // React StrictMode mounts effects twice during development; load Office.js once.
  return connection ??= initializeWorkbook();
}

async function initializeWorkbook(): Promise<Workbook> {
  const excelHost = new URLSearchParams(location.search).get('host') === 'excel';
  if (!excelHost) return new DemoWorkbook();
  return new Promise((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error('Excel did not connect. Open this add-in from Excel’s Home ribbon, or remove ?host=excel for the browser demo.')), 20000);
    const script = document.createElement('script');
    script.src = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
    script.onerror = () => { clearTimeout(timer); reject(new Error('Office.js could not load. Check your internet connection and reopen the add-in.')); };
    script.onload = () => {
      Office.onReady((info) => {
        clearTimeout(timer);
        if (info.host !== Office.HostType.Excel) return reject(new Error('Open this add-in in Microsoft Excel.'));
        if (!Office.context.requirements.isSetSupported('ExcelApi', '1.1')) return reject(new Error('This version of Excel does not support the required add-in APIs.'));
        resolve(new ExcelWorkbook());
      });
    };
    document.head.appendChild(script);
  });
}
