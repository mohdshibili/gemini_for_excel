import { z } from 'zod';

export const MAX_CELLS = 2000;
export const MAX_ACTIONS = 8;
export const MAX_AGENT_STEPS = 4;
export const MAX_SHEET_CELLS = 20000;
export const MAX_REQUEST_BYTES = 2 * 1024 * 1024;
export type ContextMode = 'sheet' | 'selection' | 'none';
export const DEFAULT_MODEL = 'gemini-helium';
export const modelIdSchema = z.string().regex(/^gemini-[a-z0-9.-]+$/).max(100);
export const cellSchema = z.union([z.string().max(32767), z.number().finite(), z.boolean()]);
export type Cell = z.infer<typeof cellSchema>;
export type Matrix = Cell[][];

export function parseRange(address: string) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/i.exec(address);
  if (!match) throw new Error('Use a single range such as A1:F12.');
  const col = (name: string) => [...name.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const startRow = Number(match[2]) - 1;
  const startCol = col(match[1]);
  const endRow = Number(match[4] ?? match[2]) - 1;
  const endCol = col(match[3] ?? match[1]);
  if (endRow < startRow || endCol < startCol || endRow >= 1048576 || endCol >= 16384) {
    throw new Error('That range is outside Excel’s worksheet limits.');
  }
  return { startRow, startCol, endRow, endCol, rows: endRow - startRow + 1, cols: endCol - startCol + 1 };
}

export function columnName(index: number): string {
  let result = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) result = String.fromCharCode(65 + (n - 1) % 26) + result;
  return result;
}

export function matrixRange(startCell: string, cells: readonly (readonly unknown[])[]): string {
  const start = parseRange(startCell);
  if (start.rows !== 1 || start.cols !== 1) throw new Error('startCell must be a single local cell address.');
  const height = cells.length, width = cells[0]?.length;
  if (!width || height * width > MAX_CELLS || cells.some(row => row.length !== width)) throw new Error('Write a rectangular matrix of up to 2,000 cells.');
  const first = `${columnName(start.startCol)}${start.startRow + 1}`;
  if (height === 1 && width === 1) return first;
  const address = `${first}:${columnName(start.startCol + width - 1)}${start.startRow + height}`;
  parseRange(address);
  return address;
}

export const rangeSchema = z.string().max(30).refine((s) => {
  try { const r = parseRange(s); return r.rows * r.cols <= MAX_CELLS; } catch { return false; }
}, 'Select one rectangular range of at most 2,000 cells.');
const sheetRangeSchema = z.string().max(30).refine((s) => {
  try { const r = parseRange(s); return r.rows * r.cols <= MAX_SHEET_CELLS; } catch { return false; }
}, 'The sheet context can contain up to 20,000 cells. Use Selection for a larger sheet.');

export const matrixSchema = z.array(z.array(cellSchema).min(1).max(MAX_CELLS)).min(1).max(MAX_CELLS);
const contextMatrixSchema = z.array(z.array(cellSchema).max(MAX_SHEET_CELLS)).min(1).max(MAX_SHEET_CELLS);
export const selectionSchema = z.object({
  scope: z.enum(['selection', 'sheet']).optional(),
  dateSystem: z.enum(['1900', '1904']).optional(),
  sheetId: z.string().min(1).max(200),
  sheetName: z.string().min(1).max(100),
  address: sheetRangeSchema,
  values: contextMatrixSchema,
  formulas: contextMatrixSchema,
}).superRefine((s, ctx) => {
  let r: ReturnType<typeof parseRange>;
  try { r = parseRange(s.address); } catch { return; }
  if (s.scope !== 'sheet' && r.rows * r.cols > MAX_CELLS) {
    ctx.addIssue({ code: 'custom', path: ['address'], message: 'Selection mode supports up to 2,000 cells. Choose Whole sheet for more data.' });
  }
  for (const key of ['values', 'formulas'] as const) {
    if (s[key].length !== r.rows || s[key].some((row) => row.length !== r.cols)) {
      ctx.addIssue({ code: 'custom', path: [key], message: 'Selection dimensions do not match its address.' });
    }
  }
});
export type Selection = z.infer<typeof selectionSchema>;

const cellActionSchema = z.object({
  label: z.string().min(1).max(160),
  range: rangeSchema,
  kind: z.enum(['values', 'formulas']),
  cells: matrixSchema,
}).strict().superRefine((action, ctx) => {
  let range: ReturnType<typeof parseRange>;
  try { range = parseRange(action.range); } catch { return; }
  if (action.cells.length !== range.rows || action.cells.some((row) => row.length !== range.cols)) {
    ctx.addIssue({ code: 'custom', message: 'Proposed cells do not match the target range.' });
  }
  if (action.kind === 'formulas' && action.cells.some((row) => row.some((v) => typeof v !== 'string' || !v.startsWith('=') || v.length < 2 || v.length > 8192))) {
    ctx.addIssue({ code: 'custom', message: 'Formula changes must contain Excel formulas starting with = and at most 8,192 characters.' });
  }
});
export const chartActionSchema = z.object({
  label: z.string().min(1).max(160),
  kind: z.literal('chart'),
  range: rangeSchema,
  chartType: z.enum(['column', 'bar', 'line', 'pie']),
  title: z.string().min(1).max(160),
  categories: rangeSchema,
  series: z.array(z.object({ name: z.string().min(1).max(80), range: rangeSchema }).strict()).min(1).max(6),
}).strict();
export type ChartAction = z.infer<typeof chartActionSchema>;
const colorSchema = z.string().regex(/^#[0-9a-f]{6}$/i);
export const cellFormatSchema = z.object({
  fillColor: colorSchema.optional(),
  fontColor: colorSchema.optional(),
  highlightFormulas: z.literal(true).optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  fontSize: z.number().min(8).max(72).optional(),
  numberFormat: z.string().min(1).max(100).optional(),
  horizontalAlignment: z.enum(['left', 'center', 'right']).optional(),
  wrapText: z.boolean().optional(),
  autofitColumns: z.boolean().optional(),
}).strict().refine((format) => Object.values(format).some((value) => value !== undefined), 'Specify at least one formatting property.');
export type CellFormat = z.infer<typeof cellFormatSchema>;
export const formatActionSchema = z.object({
  kind: z.literal('format'), label: z.string().min(1).max(160), range: sheetRangeSchema, format: cellFormatSchema,
}).strict();
const tableActionSchema = z.object({ kind: z.literal('table'), label: z.string().min(1).max(160), range: rangeSchema }).strict();
const fieldName = z.string().min(1).max(255);
const pivotActionSchema = z.object({
  kind: z.literal('pivot'), label: z.string().min(1).max(160), range: sheetRangeSchema,
  rows: z.array(fieldName).max(8).default([]), columns: z.array(fieldName).max(8).default([]),
  measures: z.array(z.object({ field: fieldName, aggregate: z.enum(['sum', 'count', 'average', 'min', 'max']) }).strict()).min(1).max(6),
}).strict();
export type PivotAction = z.infer<typeof pivotActionSchema>;
export const actionSchema = z.discriminatedUnion('kind', [cellActionSchema, chartActionSchema, formatActionSchema, tableActionSchema, pivotActionSchema]);
export type Action = z.infer<typeof actionSchema>;
const draftSchema = z.object({ language: z.enum(['power-query-m', 'vba']), code: z.string().trim().min(1).max(16000) }).strict();
export const nextStepSchema = z.string().trim().min(1).max(240);
export const answerSchema = z.object({ message: z.string().min(1).max(16000), actions: z.array(actionSchema).max(MAX_ACTIONS), draft: draftSchema.optional(), nextStep: nextStepSchema.optional() }).strict()
  .refine(answer => !answer.draft || !answer.actions.length, 'A code draft is for manual use and cannot include workbook actions.')
  .refine(answer => !answer.nextStep || answer.actions.length > 0, 'A follow-up step needs a worksheet change to observe.');
export type Answer = z.infer<typeof answerSchema>;

function validatePivotLayout(action: PivotAction, [headers, ...records]: Matrix) {
  const fields = [...action.rows, ...action.columns, ...action.measures.map(measure => measure.field)];
  if (fields.some(field => !headers.includes(field))) throw new Error('PivotTable fields must exactly match headers in the source range.');
  if (new Set(fields).size !== fields.length) throw new Error('Use each PivotTable source field only once in this layout.');
  for (const measure of action.measures) {
    const col = headers.indexOf(measure.field);
    if (measure.aggregate !== 'count' && !records.some(row => typeof row[col] === 'number')) throw new Error('A numeric PivotTable measure needs known numbers in its source column. Use count for text.');
  }
}

const agentStepReceipt = z.object({
  operations: z.array(z.object({ kind: z.enum(['values', 'formulas', 'format', 'chart', 'table', 'pivot']), range: sheetRangeSchema, label: z.string().min(1).max(160) }).strict()).min(1).max(MAX_ACTIONS),
  cellsChanged: z.number().int().min(0).max(MAX_ACTIONS * MAX_CELLS),
  nextStep: nextStepSchema,
}).strict();
export type AgentStepReceipt = z.infer<typeof agentStepReceipt>;
export const requestSchema = z.object({
  prompt: z.string().trim().min(1).max(8000),
  model: modelIdSchema.optional(),
  selection: selectionSchema.nullable(),
  history: z.array(z.object({ role: z.enum(['user', 'assistant']), text: z.string().max(16000) })).max(12).default([]),
  agent: z.object({ completed: z.array(agentStepReceipt).max(MAX_AGENT_STEPS - 1) }).strict().optional(),
}).refine(request => !request.agent || request.selection !== null, 'A worksheet agent task needs shared cells.');
export type ChatRequest = z.infer<typeof requestSchema>;

export function checkContinuation(answer: Answer, agent: ChatRequest['agent']) {
  if (answer.nextStep && (!agent || agent.completed.length >= MAX_AGENT_STEPS - 1)) throw new Error('No follow-up steps are available. Return a final plan or explain what remains.');
}

export function contains(outer: ReturnType<typeof parseRange>, inner: ReturnType<typeof parseRange>) {
  return inner.startRow >= outer.startRow && inner.endRow <= outer.endRow && inner.startCol >= outer.startCol && inner.endCol <= outer.endCol;
}

// Materialize only the object's source rectangle, even if it is far from the original data.
// Values already staged in this plan are available; Excel has not calculated new formulas yet.
export function sourceSnapshot(snapshot: Selection, address: string, previous: Action[]): Selection {
  const source = parseRange(address);
  const original = parseRange(snapshot.address);
  const writes = previous.flatMap(action => action.kind === 'values' || action.kind === 'formulas' ? [{ action, bounds: parseRange(action.range) }] : []);
  const values: Matrix = [], formulas: Matrix = [];
  for (let row = source.startRow; row <= source.endRow; row++) {
    const valueRow: Cell[] = [], formulaRow: Cell[] = [];
    for (let col = source.startCol; col <= source.endCol; col++) {
      const write = writes.find(({ bounds }) => row >= bounds.startRow && row <= bounds.endRow && col >= bounds.startCol && col <= bounds.endCol);
      if (write) {
        const cell = write.action.cells[row - write.bounds.startRow][col - write.bounds.startCol];
        valueRow.push(write.action.kind === 'values' ? cell : ''); formulaRow.push(cell);
      } else {
        if (row < original.startRow || row > original.endRow || col < original.startCol || col > original.endCol) throw new Error('The source must be inside the attached data or populated by an earlier write in this plan.');
        const value = snapshot.values[row - original.startRow][col - original.startCol];
        const formula = snapshot.formulas[row - original.startRow][col - original.startCol];
        // Without an Excel calculation engine we cannot predict indirect dependencies.
        const needsRecalc = writes.length > 0 && typeof formula === 'string' && formula.startsWith('=') && formula !== value;
        valueRow.push(needsRecalc ? '' : value);
        formulaRow.push(formula);
      }
    }
    values.push(valueRow); formulas.push(formulaRow);
  }
  return { ...snapshot, address, values, formulas };
}

export function intersects(a: ReturnType<typeof parseRange>, b: ReturnType<typeof parseRange>) {
  return a.startRow <= b.endRow && a.endRow >= b.startRow && a.startCol <= b.endCol && a.endCol >= b.startCol;
}

export function chartData(action: ChartAction, selection: Selection) {
  const source = parseRange(action.range);
  const selected = parseRange(selection.address);
  const categories = parseRange(action.categories);
  if (!contains(selected, source)) throw new Error('Chart data must be inside the attached sheet data or selection.');
  if (!contains(source, categories) || categories.cols !== 1 || categories.rows > 200) {
    throw new Error('Chart categories must be one column of up to 200 cells inside the chart source.');
  }
  const ranges = action.series.map((series) => parseRange(series.range));
  if (ranges.some((range) => !contains(source, range) || range.cols !== 1 || range.startRow !== categories.startRow || range.endRow !== categories.endRow)) {
    throw new Error('Each chart series must be one column aligned with the category rows, inside the chart source.');
  }
  const read = (row: number, col: number) => selection.values[row - selected.startRow][col - selected.startCol];
  const rows = Array.from({ length: categories.rows }, (_, index) => {
    const row = categories.startRow + index;
    const category = read(row, categories.startCol);
    const formula = selection.formulas[row - selected.startRow][categories.startCol - selected.startCol];
    if (category === '' && typeof formula === 'string' && formula.startsWith('=')) throw new Error('Chart labels must have known values. Apply formulas and let Excel calculate them before charting.');
    const values = ranges.map((range) => {
      const value = read(row, range.startCol);
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error('Chart series must contain numbers only. Exclude headers, blanks, and error cells.');
      return value;
    });
    return { category: String(category), values };
  });
  if (action.chartType === 'pie' && (action.series.length !== 1 || rows.some((row) => row.values[0] < 0) || !rows.some((row) => row.values[0] > 0))) {
    throw new Error('A pie chart needs one nonnegative series with at least one positive value.');
  }
  return rows;
}

export function validateAnswer(input: unknown, selection: Selection | null): Answer {
  const answer = answerSchema.parse(input);
  if (answer.actions.length && !selection) throw new Error('Gemini proposed changes without an attached selection or sheet. Choose Whole sheet or Selection and try again.');
  const occupied = new Set<string>();
  const objectRanges: ReturnType<typeof parseRange>[] = [];
  const tableRanges: ReturnType<typeof parseRange>[] = [];
  for (const [index, action] of answer.actions.entries()) {
    const r = parseRange(action.range);
    const s = parseRange(selection!.address);
    if (selection!.scope !== 'sheet' && !contains(s, r)) {
      throw new Error('Gemini proposed changes outside the attached range. Choose Whole sheet or select the intended cells and try again.');
    }
    if (action.kind === 'chart' || action.kind === 'table' || action.kind === 'pivot') {
      const source = sourceSnapshot(selection!, action.range, answer.actions.slice(0, index));
      if (action.kind === 'chart') chartData(action, source);
      else {
        const headers = source.values[0];
        if (r.rows < 2 || headers.some((cell) => typeof cell !== 'string' || !cell.trim() || cell.length > 255) || new Set(headers.map(cell => String(cell).trim().toLowerCase())).size !== r.cols) throw new Error('An Excel table or PivotTable needs unique text headers and at least one data row. Write its headers and rows before creating it.');
        if (action.kind === 'pivot') validatePivotLayout(action, source.values);
        else {
          if (tableRanges.some(other => intersects(r, other))) throw new Error('Excel tables cannot overlap.');
          tableRanges.push(r);
        }
      }
      objectRanges.push(r);
      continue;
    }
    // Formatting can overlap other formatting or data edits; it never changes cell contents.
    if (action.kind === 'format') continue;
    if (objectRanges.some(other => intersects(r, other))) throw new Error('Write source cells first, before creating a table, chart or PivotTable from them.');
    for (let row = r.startRow; row <= r.endRow; row++) for (let col = r.startCol; col <= r.endCol; col++) {
      const key = `${row}:${col}`;
      if (occupied.has(key)) throw new Error('Gemini proposed overlapping changes. Please try again.');
      occupied.add(key);
    }
  }
  return answer;
}

// Preserve strings through Excel's input parser, including dates, IDs with leading
// zeroes and formula-looking text. An empty string must still clear the cell.
export function excelLiteral(value: Cell): Cell {
  return typeof value === 'string' && value !== '' ? `'${value}` : value;
}

// CSV has no cell types: protect formula-like text without prefixing every string in the file.
export function literalCell(value: Cell): Cell {
  return typeof value === 'string' && /^[=+\-@']/.test(value) ? `'${value}` : value;
}

export function sameSnapshot(a: Selection, b: Selection): boolean {
  return a.sheetId === b.sheetId && a.address === b.address && (!a.dateSystem || a.dateSystem === b.dateSystem) && JSON.stringify(a.values) === JSON.stringify(b.values)
    && JSON.stringify(a.formulas) === JSON.stringify(b.formulas);
}
