import { type Action, type Cell, type CellFormat, type ChartAction, type Matrix, type Selection, MAX_CELLS, MAX_SHEET_CELLS, columnName, contains, excelLiteral, intersects, parseRange, sameSnapshot, selectionSchema, sourceSnapshot, validateAnswer } from '../shared/contracts';
import { sampleData } from '../shared/sample-data';
import { backupCells, checkOtherCells, checkUndoTarget, checkWrittenCells, isCellWrite, summarizeChanges, WriteQueue, type CellBackup, type ChangeReport } from './change-report';
import { captureExcelUndo, undoInExcel, UnconfirmedWrite } from './excel-undo';
import { formulaHighlightRanges, highlightExcelFormulas, missingFormulaHighlights } from './formula-highlight';
export { UnconfirmedWrite } from './excel-undo';
export { sampleData } from '../shared/sample-data';

export interface Workbook {
  mode: 'excel' | 'demo';
  readSelection(): Promise<Selection>;
  readSheet(): Promise<Selection>;
  readAfterStep(source: Selection, actions: Action[], signal: AbortSignal): Promise<Selection>;
  apply(actions: Action[], snapshot: Selection): Promise<ChangeReport>;
  readonly undoableReport?: ChangeReport;
  forgetUndo(): void;
  undo(report: ChangeReport): Promise<void>;
  openEditedCopy?(actions: Action[], snapshot: Selection): Promise<ChangeReport>;
  subscribe(callback: () => void): () => void;
}

// Only the most recent verified live write in this pane can be undone. A copy does
// not touch this history. The receipt is identity-checked inside the same write lock.
abstract class WorkbookSession {
  private writes = new WriteQueue();
  protected lastEdit?: { report: ChangeReport; sheetId: string; blocks: CellBackup[] };
  get undoableReport() { return this.lastEdit?.report; }
  forgetUndo() { this.lastEdit = undefined; }
  protected invalidateUndoFor(actions: Action[]) {
    // Turning on the visual guide alone cannot change any cell contents.
    const highlightOnly = actions.every(action => action.kind === 'format' && action.format.highlightFormulas && Object.keys(action.format).length === 1);
    if (!highlightOnly) this.forgetUndo();
  }
  protected withWriteLock<T>(work: () => Promise<T>) { return this.writes.run(work); }
  protected abstract applyPlan(actions: Action[], snapshot: Selection, blocks: CellBackup[]): Promise<boolean>;
  protected abstract restoreCells(sheetId: string, blocks: CellBackup[]): Promise<void>;
  apply(actions: Action[], snapshot: Selection) {
    return this.withWriteLock(async () => {
      validateAnswer({ message: 'Apply', actions }, snapshot);
      const blocks = actions.every(isCellWrite) ? backupCells(actions, snapshot) : [];
      const reversible = await this.applyPlan(actions, snapshot, blocks);
      const report = summarizeChanges(actions, snapshot, blocks);
      if (reversible && blocks.length && report.changed) this.lastEdit = { report, sheetId: snapshot.sheetId, blocks };
      return report;
    });
  }
  undo(report: ChangeReport) {
    return this.withWriteLock(async () => {
      const edit = this.lastEdit;
      if (!edit || edit.report !== report) throw new Error('Only the latest applied cell edit in this pane can be undone.');
      try { await this.restoreCells(edit.sheetId, edit.blocks); }
      catch (error) {
        if (error instanceof UnconfirmedWrite) this.lastEdit = undefined;
        throw error;
      }
      this.lastEdit = undefined;
    });
  }
}

const sampleGridLimit = parseRange('A1:T100');

function sampleRange(address: string) {
  const range = parseRange(address);
  if (!contains(sampleGridLimit, range)) throw new Error('The browser sample supports A1:T100. Open the add-in in Excel for a full-size worksheet.');
  return range;
}

export class DemoWorkbook extends WorkbookSession implements Workbook {
  private formulaCells = new Set<string>();
  mode = 'demo' as const;
  data: Matrix = structuredClone(sampleData);
  formulas: Matrix = structuredClone(sampleData);
  address = 'A1:F9';
  visibleRows = 20;
  visibleColumns = 6;
  charts: { id: string; action: ChartAction; snapshot: Selection }[] = [];
  tables: string[] = [];
  formats = new Map<string, CellFormat>();
  listeners = new Set<() => void>();
  private changed() { for (const callback of this.listeners) callback(); }
  subscribe(callback: () => void) { this.listeners.add(callback); return () => { this.listeners.delete(callback); }; }
  private showRange(range: ReturnType<typeof parseRange>) {
    this.visibleRows = Math.max(this.visibleRows, range.endRow + 1);
    this.visibleColumns = Math.max(this.visibleColumns, range.endCol + 1);
  }
  select(address: string) {
    const r = sampleRange(address);
    this.showRange(r);
    this.address = `${columnName(r.startCol)}${r.startRow + 1}${r.rows * r.cols === 1 ? '' : `:${columnName(r.endCol)}${r.endRow + 1}`}`;
    this.changed();
  }
  reset() {
    this.lastEdit = undefined; this.formulaCells.clear();
    this.data = structuredClone(sampleData); this.formulas = structuredClone(sampleData);
    this.charts = []; this.tables = []; this.formats.clear();
    this.address = 'A1:F9'; this.visibleRows = 20; this.visibleColumns = 6; this.changed();
  }
  private snapshot(address: string): Selection {
    const r = parseRange(address);
    const slice = (matrix: Matrix) => Array.from({ length: r.rows }, (_, row) => Array.from({ length: r.cols }, (_, col) => matrix[row + r.startRow]?.[col + r.startCol] ?? ''));
    return { sheetId: 'sample-sales', sheetName: 'Sales', dateSystem: '1900', address, values: slice(this.data), formulas: slice(this.formulas) };
  }
  async readSelection(): Promise<Selection> { return this.snapshot(this.address); }
  async readAfterStep(source: Selection, _actions: Action[], signal: AbortSignal) {
    signal.throwIfAborted();
    return source.scope === 'sheet' ? this.readSheet() : this.snapshot(source.address);
  }
  async readSheet(): Promise<Selection> {
    let top = Infinity, left = Infinity, bottom = 0, right = 0;
    for (const matrix of [this.data, this.formulas]) matrix.forEach((row, ri) => row.forEach((value, ci) => {
      if (value !== '') { top = Math.min(top, ri); left = Math.min(left, ci); bottom = Math.max(bottom, ri); right = Math.max(right, ci); }
    }));
    const address = top === Infinity ? 'A1' : `${columnName(left)}${top + 1}:${columnName(right)}${bottom + 1}`;
    return selectionSchema.parse({ ...this.snapshot(address), scope: 'sheet' });
  }
  private flags(address: string, cells: Matrix) {
    const range = parseRange(address);
    return cells.map((row, r) => row.map((_, c) => this.hasFormula(range.startRow + r, range.startCol + c)));
  }
  hasFormula(row: number, col: number) { return this.formulaCells.has(`${row}:${col}`); }
  private put(row: number, col: number, input: Cell, formula: boolean) {
    this.data[row] ??= Array<Cell>(6).fill('');
    this.formulas[row] ??= Array<Cell>(6).fill('');
    const key = `${row}:${col}`;
    if (formula) this.formulaCells.add(key); else this.formulaCells.delete(key);
    this.formulas[row][col] = input;
    const product = formula && typeof input === 'string' ? /^=D(\d+)\*E\1$/i.exec(input) : null;
    this.data[row][col] = product ? Number(this.data[Number(product[1]) - 1]?.[3] || 0) * Number(this.data[Number(product[1]) - 1]?.[4] || 0) : input;
  }
  protected async restoreCells(_sheetId: string, blocks: CellBackup[]) {
    for (const block of blocks) {
      const current = this.snapshot(block.written.range);
      checkUndoTarget(block, current.values, current.formulas, this.flags(block.written.range, current.formulas));
    }
    for (const block of blocks) {
      const range = parseRange(block.written.range);
      block.formulas.forEach((row, r) => row.forEach((input, c) => this.put(range.startRow + r, range.startCol + c, input, block.wasFormula[r][c])));
    }
    this.changed();
  }
  protected async applyPlan(actions: Action[], snapshot: Selection, blocks: CellBackup[]) {
    if (actions.some(action => action.kind === 'pivot')) throw new Error('Open the add-in in Excel to create a native PivotTable. The browser sample only previews the layout.');
    // Compare pinned cells, not the user's current selection.
    const current = snapshot.scope === 'sheet' ? await this.readSheet() : this.snapshot(snapshot.address);
    if (!sameSnapshot(snapshot, current)) throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
    for (const action of actions) {
      const range = sampleRange(action.range);
      if (action.kind === 'table' && this.tables.some(table => intersects(parseRange(table), range))) throw new Error('An existing table overlaps this destination. Choose empty cells or update the existing table.');
    }
    for (const block of blocks) block.wasFormula = this.flags(block.written.range, block.formulas);
    this.invalidateUndoFor(actions);
    for (const [index, action] of actions.entries()) {
      if (action.kind === 'pivot') continue; // Preflight above rejects the entire plan in the demo.
      const r = parseRange(action.range);
      this.showRange(r);
      if (action.kind === 'table') { this.tables.push(action.range); continue; }
      if (action.kind === 'chart') {
        this.charts.push({ id: crypto.randomUUID(), action: structuredClone(action), snapshot: sourceSnapshot(snapshot, action.range, actions.slice(0, index)) });
        continue;
      }
      if (action.kind === 'format') {
        for (let row = r.startRow; row <= r.endRow; row++) for (let col = r.startCol; col <= r.endCol; col++) {
          const key = `${row}:${col}`;
          this.formats.set(key, { ...this.formats.get(key), ...action.format });
        }
        continue;
      }
      action.cells.forEach((row, ri) => row.forEach((value, ci) => this.put(r.startRow + ri, r.startCol + ci, value, action.kind === 'formulas')));
    }
    for (const action of actions.filter(isCellWrite)) {
      const { values, formulas } = this.snapshot(action.range);
      checkWrittenCells(action, values, formulas);
    }
    checkOtherCells(snapshot, actions, this.snapshot(snapshot.address).formulas);
    this.changed();
    return true;
  }
}

async function loadSnapshot(context: Excel.RequestContext, sheet: Excel.Worksheet, range: Excel.Range, scope?: 'sheet'): Promise<Selection> {
  // Office.js has no workbook date-system property. Probe a known date in the same
  // read batch: DATE(1904,1,1) is 0 in the 1904 system and 1462 in the 1900 system.
  const epoch = Office.context.requirements.isSetSupported('ExcelApi', '1.2') ? context.workbook.functions.date(1904, 1, 1) : undefined;
  epoch?.load('value');
  range.load('address,values,formulas');
  sheet.load('id,name');
  await context.sync();
  return selectionSchema.parse({
    ...(scope ? { scope } : {}),
    dateSystem: epoch?.value === 0 ? '1904' : epoch?.value === 1462 ? '1900' : undefined,
    sheetId: sheet.id, sheetName: sheet.name,
    address: range.address.slice(range.address.lastIndexOf('!') + 1),
    values: range.values, formulas: range.formulas,
  });
}

async function sheetSnapshot(context: Excel.RequestContext, sheet: Excel.Worksheet): Promise<Selection> {
  // valuesOnly avoids a single formatted far-away cell making the context enormous.
  const used = sheet.getUsedRangeOrNullObject(true);
  used.load('address,cellCount');
  await context.sync();
  if (!used.isNullObject && (used.cellCount > MAX_SHEET_CELLS || used.cellCount < 1)) {
    throw new Error(`This sheet’s used range is too large. Whole sheet supports 20,000 cells. Choose Selection and select up to 2,000 cells.`);
  }
  const range = used.isNullObject ? sheet.getRange('A1') : used;
  return loadSnapshot(context, sheet, range, 'sheet');
}

async function pinnedSnapshot(context: Excel.RequestContext, sheet: Excel.Worksheet, source: Selection) {
  if (source.scope === 'sheet') return sheetSnapshot(context, sheet);
  return loadSnapshot(context, sheet, sheet.getRange(source.address));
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

export class ExcelWorkbook extends WorkbookSession implements Workbook {
  mode = 'excel' as const;
  protected withWriteLock<T>(work: () => Promise<T>): Promise<T> {
    const url = Office.context.document?.url;
    return super.withWriteLock(async () => url && globalThis.navigator?.locks ? await navigator.locks.request(`gemini-workbook:${url.split(/[?#]/)[0]}`, work) : await work());
  }
  protected restoreCells(sheetId: string, blocks: CellBackup[]) { return undoInExcel(sheetId, blocks); }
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
  async readAfterStep(source: Selection, actions: Action[], signal: AbortSignal) {
    return Excel.run(async context => {
      signal.throwIfAborted();
      const sheet = context.workbook.worksheets.getItem(source.sheetId);
      if (actions.some(isCellWrite)) {
        const app = context.workbook.application;
        const canReadState = Office.context.requirements.isSetSupported('ExcelApi', '1.9');
        app.load(canReadState ? 'calculationMode,calculationState' : 'calculationMode');
        await context.sync();
        if (app.calculationMode !== 'Automatic') {
          const observed = await pinnedSnapshot(context, sheet, source);
          const hasFormula = observed.formulas.some(row => row.some(cell => typeof cell === 'string' && cell.startsWith('=')));
          if (!hasFormula) return observed;
          throw new Error('Enable automatic calculation in Excel and ask for the remaining work so Gemini can use current formula results.');
        }
        if (canReadState) {
          for (let attempt = 0; app.calculationState !== 'Done'; attempt++) {
            signal.throwIfAborted();
            if (attempt === 10) throw new Error('Excel is still calculating. Ask for the remaining work once calculation finishes.');
            await new Promise(resolve => setTimeout(resolve, 300));
            app.load('calculationState');
            await context.sync();
          }
        }
      }
      signal.throwIfAborted();
      return pinnedSnapshot(context, sheet, source);
    });
  }
  async readSelection(): Promise<Selection> {
    return Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      const sheet = range.worksheet;
      range.load('address,cellCount');
      await context.sync();
      if (range.cellCount > MAX_CELLS || range.cellCount < 1) throw new Error('Select one rectangular range of up to 2,000 cells.');
      return loadSnapshot(context, sheet, range);
    });
  }
  subscribe(callback: () => void) {
    const handler = () => callback();
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
    return () => { Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler }); };
  }
  protected async applyPlan(actions: Action[], snapshot: Selection, blocks: CellBackup[]) {
    if (actions.some((action) => action.kind === 'chart') && !Office.context.requirements.isSetSupported('ExcelApi', '1.7')) {
      throw new Error('Creating charts requires ExcelApi 1.7. Update Excel or open the workbook in Excel on the web.');
    }
    if (actions.some(action => action.kind === 'pivot') && !Office.context.requirements.isSetSupported('ExcelApi', '1.8')) {
      throw new Error('Creating a PivotTable requires ExcelApi 1.8. Update Excel or open the workbook in Excel on the web.');
    }
    const highlightRanges = formulaHighlightRanges(actions);
    const canHighlight = highlightRanges.length > 0 && Office.context.requirements.isSetSupported('ExcelApi', '1.6');
    if (!canHighlight && actions.some(action => action.kind === 'format' && action.format.highlightFormulas)) {
      throw new Error('Formula highlighting requires ExcelApi 1.6. Update Excel or open the workbook in Excel on the web.');
    }
    return Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(snapshot.sheetId);
      const current = await pinnedSnapshot(context, sheet, snapshot);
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
      let reversible = await captureExcelUndo(context, sheet, blocks);
      const highlights = canHighlight ? await missingFormulaHighlights(context, sheet, highlightRanges) : [];
      this.invalidateUndoFor(actions);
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
        else target.values = action.cells.map(row => row.map(excelLiteral));
      }
      for (const address of highlights) highlightExcelFormulas(sheet.getRange(address));
      try { await context.sync(); }
      catch { throw new UnconfirmedWrite('Excel could not confirm all changes. Check the target cells, tables, charts and any new worksheets before making a new request; some changes may have applied.'); }
      try {
        const reads = actions.filter(isCellWrite).map(action => {
          const range = sheet.getRange(action.range);
          range.load(reversible ? 'values,formulas,hasSpill,savedAsArray,valueTypes' : 'values,formulas');
          return { action, range };
        });
        const sharedRange = sheet.getRange(snapshot.address);
        sharedRange.load('formulas');
        await context.sync();
        const formulaChecks: { address: string; flag: Excel.FunctionResult<boolean> }[] = [];
        for (const { action, range } of reads) {
          checkWrittenCells(action, range.values, range.formulas, (r, c, address) => {
            if (!Office.context.requirements.isSetSupported('ExcelApi', '1.2')) throw new Error(`Excel could not confirm that ${address} contains a formula.`);
            const flag = context.workbook.functions.isFormula(range.getCell(r, c));
            flag.load('value');
            formulaChecks.push({ address, flag });
          });
          if (reversible && (range.hasSpill !== false || range.savedAsArray !== false || range.valueTypes.some(row => row.some(type => type === 'RichValue' || type === 'Unknown')))) reversible = false;
        }
        if (formulaChecks.length) {
          await context.sync();
          for (const { address, flag } of formulaChecks) {
            if (flag.value !== true) throw new Error(`Excel did not store a formula in ${address}. Check whether the cell is formatted as Text.`);
          }
        }
        checkOtherCells(snapshot, actions, sharedRange.formulas);
      } catch (error) {
        throw new UnconfirmedWrite(`Excel accepted the write, but verification failed. ${error instanceof Error ? error.message : ''} Check the workbook before asking again.`);
      }
      return reversible;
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
    const timer = window.setTimeout(() => reject(new Error('Excel did not connect. Open this add-in from Excel’s Home ribbon, or try the browser demo below.')), 20000);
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
