import { z } from 'zod';
import { dateSerial, type DateSystem } from '../shared/excel-dates';
import { MAX_ACTIONS, MAX_CELLS, cellSchema, columnName, formatActionSchema, matrixRange, parseRange, rangeSchema, validateAnswer, type Action, type Cell, type Matrix, type Selection } from '../shared/contracts';
import type { TableOutput } from './table-output';

const previewLabels = {
  values: 'Write values', formulas: 'Write formulas', format: 'Format cells',
  table: 'Create Excel table', chart: 'Create chart', pivot: 'Create PivotTable',
} satisfies Record<Action['kind'], string>;

// Only the planner sees these tags. Preview, Apply, copy and Undo all receive the
// same ordinary actions, so tagging a formula cannot bypass formula review.
const generatedCell = z.union([cellSchema,
  z.object({ text: z.string().max(32767) }).strict(),
  z.object({ formula: z.string().startsWith('=').min(2).max(8192) }).strict(),
  z.object({ date: z.iso.date().refine(date => date >= '1900-01-01', 'Use an Excel calendar date from 1900 onward.') }).strict(),
]);
const cellsSchema = z.array(z.array(generatedCell).min(1).max(MAX_CELLS)).min(1).max(MAX_CELLS);
type GeneratedCell = z.infer<typeof generatedCell>;
type WriteType = 'values' | 'formulas' | 'date';
type Block = { type: WriteType; start: string; cells: Matrix };
type NumberFormat = { bounds: ReturnType<typeof parseRange>; code: string };

const anchoredWrite = z.object({ kind: z.enum(['values', 'formulas', 'table']), label: z.string(), startCell: z.string().max(30), cells: cellsSchema }).strict();
const rangedWrite = z.object({ kind: z.literal('values'), label: z.string(), range: rangeSchema, cells: cellsSchema }).strict();

function withLabel(action: unknown) {
  if (!action || typeof action !== 'object' || !('kind' in action) || typeof action.kind !== 'string' || !Object.hasOwn(previewLabels, action.kind)) return action;
  const supplied = 'label' in action && typeof action.label === 'string' ? action.label.trim() : '';
  return { ...action, label: supplied && supplied.length <= 160 ? supplied : previewLabels[action.kind as Action['kind']] };
}

function checkTextIntent(cell: string, row: number, col: number, formats: NumberFormat[], problems: Map<string, string>) {
  const formula = cell.startsWith('=');
  if (!formula && !/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:$|[ T])/.test(cell)) return;
  const type = formula ? 'formula' : 'date';
  if (problems.has(type)) return;
  const format = formats.find(({ bounds }) => row >= bounds.startRow && row <= bounds.endRow && col >= bounds.startCol && col <= bounds.endCol);
  if (format?.code === '@') return;
  const address = `${columnName(col)}${row + 1}`;
  problems.set(type, formula ? `${address} contains formula text. Use {"formula":"=..."} for a calculation or {"text":"..."} for literal text.`
    : `${address} is date text. Use {"date":"YYYY-MM-DD"} for a calendar date or {"text":"..."} to keep it as written.`);
}

function decodeCell(cell: GeneratedCell, dateSystem?: DateSystem): { type: WriteType; value: Cell } {
  if (typeof cell !== 'object') return { type: 'values', value: cell };
  if ('text' in cell) return { type: 'values', value: cell.text };
  if ('formula' in cell) return { type: 'formulas', value: cell.formula };
  if (!dateSystem) throw new Error('The workbook date system is unavailable. Explain that fixed dates require reopening the updated add-in on ExcelApi 1.2 or later; do not guess serials or substitute formulas.');
  return { type: 'date', value: dateSerial(cell.date, dateSystem) };
}

function compileGrid(range: string, cells: GeneratedCell[][], label: string, formats: NumberFormat[], dateSystem?: DateSystem): Action[] {
  const origin = parseRange(range);
  if (cells.length !== origin.rows || cells.some(row => row.length !== origin.cols)) throw new Error('Proposed cells do not match the target range.');
  const problems = new Map<string, string>();
  const blocks: Block[] = [];
  let previous = new Map<string, Block>();
  for (const [r, row] of cells.entries()) {
    const current = new Map<string, Block>();
    const sheetRow = origin.startRow + r;
    const typed = row.map((cell, c) => {
      if (typeof cell === 'string') checkTextIntent(cell, sheetRow, origin.startCol + c, formats, problems);
      return decodeCell(cell, dateSystem);
    });
    // Join equal-type row runs into rectangles. Twenty records with the same
    // layout take the same number of operations as one record.
    for (let start = 0; start < typed.length;) {
      const type = typed[start].type;
      let end = start + 1;
      while (end < typed.length && typed[end].type === type) end++;
      const key = `${type}:${start}:${end}`;
      let block = previous.get(key);
      if (!block) {
        block = { type, start: `${columnName(origin.startCol + start)}${sheetRow + 1}`, cells: [] };
        blocks.push(block);
      }
      block.cells.push(typed.slice(start, end).map(cell => cell.value));
      current.set(key, block);
      start = end;
    }
    previous = current;
  }
  if (problems.size) throw new Error([...problems.values()].join(' '));
  const actions: Action[] = [];
  for (const block of blocks) {
    const target = blocks.length === 1 ? range : matrixRange(block.start, block.cells);
    const kind = block.type === 'date' ? 'values' : block.type;
    const defaultLabel = block.type === 'date' ? 'Write dates' : previewLabels[kind];
    actions.push({ kind, label: label === previewLabels.values ? defaultLabel : label, range: target, cells: block.cells });
    if (block.type === 'date') actions.push({ kind: 'format', label: 'Format dates', range: target, format: { numberFormat: 'yyyy-mm-dd', autofitColumns: true } });
  }
  return actions;
}

function expandAction(action: unknown, formats: NumberFormat[], dateSystem?: DateSystem): unknown[] {
  if (!action || typeof action !== 'object' || !('kind' in action)) return [action];
  if ('startCell' in action || (action.kind === 'table' && 'cells' in action)) {
    const { kind, startCell, cells, label } = anchoredWrite.parse(action);
    const range = matrixRange(startCell, cells);
    if (kind === 'formulas') return [{ kind, label, range, cells }];
    const writes = compileGrid(range, cells, kind === 'table' ? previewLabels.values : label, formats, dateSystem);
    return kind === 'table' ? [...writes, { kind, label, range }] : writes;
  }
  if (action.kind !== 'values') return [action];
  const { range, cells, label } = rangedWrite.parse(action);
  return compileGrid(range, cells, label, formats, dateSystem);
}

export function validateGeneratedPlan(input: unknown, snapshot: Selection | null, tableOutput: TableOutput) {
  if (!input || typeof input !== 'object' || !('actions' in input) || !Array.isArray(input.actions)) return validateAnswer(input, snapshot);
  if (input.actions.length > MAX_ACTIONS) throw new Error(`A plan supports at most ${MAX_ACTIONS} operations. Batch rows into one write.`);
  const labeled = input.actions.map(withLabel);
  // Honor older plans that explicitly declared literal text using Excel's Text format.
  const formats: NumberFormat[] = [];
  for (const action of labeled) {
    if (!action || typeof action !== 'object' || !('kind' in action) || action.kind !== 'format') continue;
    const { range, format } = formatActionSchema.parse(action);
    if (format.numberFormat) formats.unshift({ bounds: parseRange(range), code: format.numberFormat.trim() });
  }
  const expanded = labeled.flatMap(action => expandAction(action, formats, snapshot?.dateSystem));
  // Anchored tables have already become independent cell writes plus an object.
  // Drop just the object before applying table-only header and overlap rules.
  const actions = tableOutput === 'excel-table' ? expanded : expanded.filter(action => !(action && typeof action === 'object' && 'kind' in action && action.kind === 'table'));
  if (actions.length > MAX_ACTIONS) throw new Error(`This plan expands to ${actions.length} worksheet operations; at most ${MAX_ACTIONS} are supported. Group cells by type, omit optional styling, or explain which part needs a separate request.`);
  const answer = validateAnswer({ ...input, actions }, snapshot);
  if (actions.length === expanded.length) return answer;
  // An object-only plan has no data to write. A structured formula or later
  // step may depend on that object. Replan instead of offering a broken edit.
  const writes = answer.actions.filter(action => action.kind === 'values' || action.kind === 'formulas');
  const mayReferenceTable = writes.some(action => action.kind === 'formulas'
    && action.cells.some(row => row.some(cell => String(cell).includes('['))));
  if (!writes.length || answer.nextStep || mayReferenceTable) {
    throw new Error('Use ordinary worksheet cells for this request. Supply the requested rows with values or write(), use A1 references for their formulas, and plan any follow-up without creating an Excel Table.');
  }
  return { ...answer, message: 'The proposed data will be written to ordinary worksheet cells.' };
}
