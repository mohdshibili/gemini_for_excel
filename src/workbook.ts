import { type Action, type Cell, type CellFormat, type ChartAction, type Matrix, type Selection, MAX_CELLS, MAX_SHEET_CELLS, columnName, contains, intersects, literalCell, parseRange, sameSnapshot, selectionSchema, sourceSnapshot, validateAnswer } from '../shared/contracts';
import { sampleData } from '../shared/sample-data';
import { checkOtherCells, checkWrittenCells, isCellWrite, summarizeChanges, WriteQueue, type ChangeReport } from './change-report';
export { sampleData } from '../shared/sample-data';

export interface Workbook {
  mode: 'excel' | 'demo';
  readSelection(): Promise<Selection>;
  readSheet(): Promise<Selection>;
  apply(actions: Action[], snapshot: Selection): Promise<ChangeReport>;
  openEditedCopy?(actions: Action[], snapshot: Selection): Promise<ChangeReport>;
  subscribe(callback: () => void): () => void;
}

export class DemoWorkbook implements Workbook {
  private writes = new WriteQueue();
  mode = 'demo' as const;
  data: Matrix = structuredClone(sampleData);
  formulas: Matrix = structuredClone(sampleData);
  address = 'A1:F9';
  charts: { id: string; action: ChartAction; snapshot: Selection }[] = [];
  tables: string[] = [];
  formats = new Map<string, CellFormat>();
  listeners = new Set<() => void>();
  private changed() { for (const callback of this.listeners) callback(); }
  subscribe(callback: () => void) { this.listeners.add(callback); return () => { this.listeners.delete(callback); }; }
  select(address: string) {
    const r = parseRange(address);
    if (r.endRow >= 20 || r.endCol >= 6) throw new Error('The sample workbook has cells A1:F20.');
    this.address = `${columnName(r.startCol)}${r.startRow + 1}${r.rows * r.cols === 1 ? '' : `:${columnName(r.endCol)}${r.endRow + 1}`}`;
    this.changed();
  }
  reset() { this.data = structuredClone(sampleData); this.formulas = structuredClone(sampleData); this.charts = []; this.tables = []; this.formats.clear(); this.address = 'A1:F9'; this.changed(); }
  private snapshot(address: string): Selection {
    const r = parseRange(address);
    const slice = (matrix: Matrix) => Array.from({ length: r.rows }, (_, row) => Array.from({ length: r.cols }, (_, col) => matrix[row + r.startRow]?.[col + r.startCol] ?? ''));
    return { sheetId: 'sample-sales', sheetName: 'Sales', address, values: slice(this.data), formulas: slice(this.formulas) };
  }
  async readSelection(): Promise<Selection> { return this.snapshot(this.address); }
  async readSheet(): Promise<Selection> {
    let top = Infinity, left = Infinity, bottom = 0, right = 0;
    for (const matrix of [this.data, this.formulas]) matrix.forEach((row, ri) => row.forEach((value, ci) => {
      if (value !== '') { top = Math.min(top, ri); left = Math.min(left, ci); bottom = Math.max(bottom, ri); right = Math.max(right, ci); }
    }));
    const address = top === Infinity ? 'A1' : `${columnName(left)}${top + 1}:${columnName(right)}${bottom + 1}`;
    return selectionSchema.parse({ ...this.snapshot(address), scope: 'sheet' });
  }
  apply(actions: Action[], snapshot: Selection) { return this.writes.run(() => this.applyPlan(actions, snapshot)); }
  private async applyPlan(actions: Action[], snapshot: Selection) {
    validateAnswer({ message: 'Apply', actions }, snapshot);
    if (actions.some(action => action.kind === 'pivot')) throw new Error('Open the add-in in Excel to create a native PivotTable. The browser sample only previews the layout.');
    // Compare pinned cells, not the user's current selection.
    const current = snapshot.scope === 'sheet' ? await this.readSheet() : this.snapshot(snapshot.address);
    if (!sameSnapshot(snapshot, current)) throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
    for (const action of actions) {
      const range = parseRange(action.range);
      if (range.endRow >= 20 || range.endCol >= 6) throw new Error('The browser sample supports A1:F20. Open the add-in in Excel for a full-size worksheet.');
      if (action.kind === 'table' && this.tables.some(table => intersects(parseRange(table), range))) throw new Error('An existing table overlaps this destination. Choose empty cells or update the existing table.');
    }
    for (const [index, action] of actions.entries()) {
      if (action.kind === 'pivot') continue; // Preflight above rejects the entire plan in the demo.
      if (action.kind === 'table') { this.tables.push(action.range); continue; }
      if (action.kind === 'chart') {
        this.charts.push({ id: crypto.randomUUID(), action: structuredClone(action), snapshot: sourceSnapshot(snapshot, action.range, actions.slice(0, index)) });
        continue;
      }
      const r = parseRange(action.range);
      if (action.kind === 'format') {
        for (let row = r.startRow; row <= r.endRow; row++) for (let col = r.startCol; col <= r.endCol; col++) {
          const key = `${row}:${col}`;
          this.formats.set(key, { ...this.formats.get(key), ...action.format });
        }
        continue;
      }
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
    for (const action of actions.filter(isCellWrite)) {
      const { values, formulas } = this.snapshot(action.range);
      checkWrittenCells(action, values, formulas);
    }
    checkOtherCells(snapshot, actions, this.snapshot(snapshot.address).formulas);
    this.changed();
    return summarizeChanges(actions, snapshot);
  }
}

function snapshotFromRange(range: Excel.Range, sheet: Excel.Worksheet, scope?: 'sheet'): Selection {
  return selectionSchema.parse({
    ...(scope ? { scope } : {}),
    sheetId: sheet.id, sheetName: sheet.name,
    address: range.address.slice(range.address.lastIndexOf('!') + 1),
    values: range.values, formulas: range.formulas,
  });
}

async function sheetSnapshot(context: Excel.RequestContext, sheet: Excel.Worksheet): Promise<Selection> {
  // valuesOnly avoids a single formatted far-away cell making the context enormous.
  const used = sheet.getUsedRangeOrNullObject(true);
  used.load('address,cellCount');
  sheet.load('id,name');
  await context.sync();
  if (!used.isNullObject && (used.cellCount > MAX_SHEET_CELLS || used.cellCount < 1)) {
    throw new Error(`This sheet’s used range is too large. Whole sheet supports 20,000 cells. Choose Selection and select up to 2,000 cells.`);
  }
  const range = used.isNullObject ? sheet.getRange('A1') : used;
  range.load('address,values,formulas');
  await context.sync();
  return { ...snapshotFromRange(range, sheet, 'sheet'), scope: 'sheet' };
}

function applyFormat(target: Excel.Range, format: CellFormat, address: string) {
  if (format.fillColor !== undefined) target.format.fill.color = format.fillColor;
  if (format.fontColor !== undefined) target.format.font.color = format.fontColor;
  if (format.bold !== undefined) target.format.font.bold = format.bold;
  if (format.italic !== undefined) target.format.font.italic = format.italic;
  if (format.fontSize !== undefined) target.format.font.size = format.fontSize;
  if (format.wrapText !== undefined) target.format.wrapText = format.wrapText;
  if (format.horizontalAlignment !== undefined) {
    const alignment = { left: Excel.HorizontalAlignment.left, center: Excel.HorizontalAlignment.center, right: Excel.HorizontalAlignment.right };
    target.format.horizontalAlignment = alignment[format.horizontalAlignment];
  }
  if (format.numberFormat !== undefined) {
    const range = parseRange(address);
    target.numberFormat = Array.from({ length: range.rows }, () => Array<string>(range.cols).fill(format.numberFormat!));
  }
  if (format.autofitColumns) target.format.autofitColumns();
}

export class ExcelWorkbook implements Workbook {
  mode = 'excel' as const;
  private writes = new WriteQueue();
  private withWriteLock<T>(work: () => Promise<T>): Promise<T> {
    const url = Office.context.document?.url;
    return this.writes.run(async () => url && globalThis.navigator?.locks ? await navigator.locks.request(`gemini-workbook:${url.split(/[?#]/)[0]}`, work) : await work());
  }
  apply(actions: Action[], snapshot: Selection) { return this.withWriteLock(() => this.applyPlan(actions, snapshot)); }
  openEditedCopy(actions: Action[], snapshot: Selection) {
    return this.withWriteLock(async () => {
      validateAnswer({ message: 'Open edited copy', actions }, snapshot);
      const { openEditedWorkbook } = await import('./xlsx-copy');
      // Worksheet IDs survive renames. Resolve the pinned sheet immediately before export.
      const sheetName = await Excel.run(async context => {
        const sheet = context.workbook.worksheets.getItem(snapshot.sheetId);
        sheet.load('name'); await context.sync(); return sheet.name;
      });
      await openEditedWorkbook(actions, { ...snapshot, sheetName });
      return summarizeChanges(actions, snapshot);
    });
  }
  async readSheet(): Promise<Selection> {
    if (!Office.context.requirements.isSetSupported('ExcelApi', '1.4')) throw new Error('Whole sheet requires ExcelApi 1.4. Update Excel or choose Selection.');
    return Excel.run((context) => sheetSnapshot(context, context.workbook.worksheets.getActiveWorksheet()));
  }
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
  private async applyPlan(actions: Action[], snapshot: Selection) {
    validateAnswer({ message: 'Apply', actions }, snapshot);
    if (actions.some((action) => action.kind === 'chart') && !Office.context.requirements.isSetSupported('ExcelApi', '1.7')) {
      throw new Error('Creating charts requires ExcelApi 1.7. Update Excel or open the workbook in Excel on the web.');
    }
    if (actions.some(action => action.kind === 'pivot') && !Office.context.requirements.isSetSupported('ExcelApi', '1.8')) {
      throw new Error('Creating a PivotTable requires ExcelApi 1.8. Update Excel or open the workbook in Excel on the web.');
    }
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(snapshot.sheetId);
      let current: Selection;
      if (snapshot.scope === 'sheet') current = await sheetSnapshot(context, sheet);
      else {
        const original = sheet.getRange(snapshot.address);
        sheet.load('id,name');
        original.load('address,values,formulas');
        await context.sync();
        current = snapshotFromRange(original, sheet);
      }
      if (!sameSnapshot(snapshot, current)) throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
      const newTables = actions.filter(action => action.kind === 'table').map(action => parseRange(action.range));
      if (newTables.length) {
        sheet.tables.load('items');
        await context.sync();
        const existing = sheet.tables.items.map(table => table.getRange().load('address'));
        if (existing.length) {
          await context.sync();
          for (const range of existing) {
            const bounds = parseRange(range.address.slice(range.address.lastIndexOf('!') + 1));
            if (newTables.some(table => intersects(bounds, table))) throw new Error('An existing Excel table overlaps this destination. Choose empty cells or update the existing table. No changes were applied.');
          }
        }
      }
      // A sheet-scoped proposal may create data in previously empty cells. Check those
      // targets too, including formulas returning an empty string, before queuing writes.
      const attached = parseRange(snapshot.address);
      const outside = actions.filter((action) => (action.kind === 'values' || action.kind === 'formulas' || action.kind === 'table') && !contains(attached, parseRange(action.range))).map((action) => {
        const target = sheet.getRange(action.range);
        target.load('values,formulas');
        return { target, bounds: parseRange(action.range) };
      });
      if (outside.length) {
        await context.sync();
        for (const { target, bounds } of outside) for (let row = 0; row < bounds.rows; row++) for (let col = 0; col < bounds.cols; col++) {
          const cell = { startRow: bounds.startRow + row, endRow: bounds.startRow + row, startCol: bounds.startCol + col, endCol: bounds.startCol + col, rows: 1, cols: 1 };
          if (!contains(attached, cell) && (target.values[row][col] !== '' || target.formulas[row][col] !== '')) {
            throw new Error('A destination outside the attached data is no longer empty. Ask again to use the latest sheet.');
          }
        }
      }
      let chartIndex = 0;
      for (const action of actions) {
        if (action.kind === 'pivot') {
          // Excel assigns the new sheet an available name; an expanding report cannot overwrite existing cells.
          const report = context.workbook.worksheets.add();
          const name = `Pivot_${crypto.randomUUID().replaceAll('-', '')}`;
          const pivot = report.pivotTables.add(name, sheet.getRange(action.range), report.getRange('A1'));
          for (const field of action.rows) pivot.rowHierarchies.add(pivot.hierarchies.getItem(field));
          for (const field of action.columns) pivot.columnHierarchies.add(pivot.hierarchies.getItem(field));
          const aggregation = { sum: 'Sum', count: 'Count', average: 'Average', min: 'Min', max: 'Max' } as const;
          for (const measure of action.measures) pivot.dataHierarchies.add(pivot.hierarchies.getItem(measure.field)).summarizeBy = aggregation[measure.aggregate];
          report.activate();
          continue;
        }
        if (action.kind === 'table') { sheet.tables.add(sheet.getRange(action.range), true); continue; }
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
        if (action.kind === 'format') applyFormat(target, action.format, action.range);
        else if (action.kind === 'formulas') target.formulas = action.cells;
        else target.values = action.cells.map((row) => row.map(literalCell));
      }
      try { await context.sync(); }
      catch { throw new UnconfirmedWrite('Excel could not confirm all changes. Check the target cells, tables, charts and any new worksheets before making a new request; some changes may have applied.'); }
      try {
        const reads = actions.filter(isCellWrite).map(action => {
          const range = sheet.getRange(action.range);
          range.load('values,formulas');
          return { action, range };
        });
        const sharedRange = sheet.getRange(snapshot.address);
        sharedRange.load('formulas');
        await context.sync();
        for (const { action, range } of reads) checkWrittenCells(action, range.values, range.formulas);
        checkOtherCells(snapshot, actions, sharedRange.formulas);
      } catch (error) {
        throw new UnconfirmedWrite(`Excel accepted the write, but verification failed. ${error instanceof Error ? error.message : ''} Check the workbook before asking again.`);
      }
    });
    return summarizeChanges(actions, snapshot);
  }
}

export class UnconfirmedWrite extends Error {}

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
