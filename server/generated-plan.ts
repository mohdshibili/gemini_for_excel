import { z } from 'zod';
import { MAX_ACTIONS, columnName, intersects, matrixRange, matrixSchema, parseRange, sourceSnapshot, validateAnswer, type Action, type Selection } from '../shared/contracts';

const previewLabels = {
  values: 'Write values', formulas: 'Write formulas', format: 'Format cells',
  table: 'Create Excel table', chart: 'Create chart', pivot: 'Create PivotTable',
} satisfies Record<Action['kind'], string>;

const anchoredAction = z.object({
  kind: z.enum(['values', 'formulas', 'table']), label: z.string(), startCell: z.string().max(30), cells: matrixSchema,
}).strict();

function expandAction(action: unknown): unknown[] {
  if (!action || typeof action !== 'object' || !('kind' in action) || typeof action.kind !== 'string' || !Object.hasOwn(previewLabels, action.kind)) return [action];

  // Labels are only preview text. Never coerce a malformed range, cell, formula or format.
  const supplied = 'label' in action && typeof action.label === 'string' ? action.label.trim() : '';
  const label = supplied && supplied.length <= 160 ? supplied : previewLabels[action.kind as Action['kind']];
  const labeled = { ...action, label };
  if (!('startCell' in action) && !(action.kind === 'table' && 'cells' in action)) return [labeled];

  const { kind, startCell, cells } = anchoredAction.parse(labeled);
  const range = matrixRange(startCell, cells);
  if (kind === 'table') return [
    { kind: 'values', label: previewLabels.values, range, cells },
    { kind, label, range },
  ];
  return [{ kind, label, range, cells }];
}

// Check only data the plan actually writes into a new table. Wrapping existing
// cells in a table must not require changing their types. An explicit Text format
// is also valid for a table documenting dates or formulas as originally entered.
function checkGeneratedTableTypes(actions: Action[], snapshot: Selection) {
  const formats = actions.flatMap(action => action.kind === 'format' && action.format.numberFormat
    ? [{ bounds: parseRange(action.range), code: action.format.numberFormat }] : []).reverse();
  const problems = new Map<string, string>();
  for (const [index, table] of actions.entries()) {
    if (table.kind !== 'table') continue;
    const bounds = parseRange(table.range), preceding = actions.slice(0, index);
    const headerRange = `${columnName(bounds.startCol)}${bounds.startRow + 1}:${columnName(bounds.endCol)}${bounds.startRow + 1}`;
    const headers = sourceSnapshot(snapshot, headerRange, preceding).values[0];
    for (const write of preceding) {
      if (write.kind !== 'values') continue;
      const target = parseRange(write.range);
      if (!intersects(bounds, target)) continue;
      write.cells.forEach((cells, r) => cells.forEach((value, c) => {
        if (typeof value !== 'string') return;
        const formulaText = value.startsWith('=');
        const dateText = /^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:$|[ T])/.test(value);
        if (!formulaText && !dateText) return;
        const row = target.startRow + r, col = target.startCol + c;
        if (row <= bounds.startRow || row > bounds.endRow || col < bounds.startCol || col > bounds.endCol) return;
        const header = String(headers[col - bounds.startCol]);
        const format = formats.find(({ bounds: f }) => row >= f.startRow && row <= f.endRow && col >= f.startCol && col <= f.endCol)?.code;
        if (format?.trim() === '@') return;
        const address = `${columnName(col)}${row + 1}`;
        if (/\bdate\b/i.test(header) && !problems.has('date')) {
          problems.set('date', `${address} is date text. Use native dates: write =DATE(year,month,day) using a formulas action, or use known numeric Excel date serials. Apply a date numberFormat with autofitColumns.`);
        }
        if (formulaText && (/\b(?:total|subtotal|amount|revenue)\b/i.test(header) || /[0#]/.test(format ?? '')) && !problems.has('formula')) {
          problems.set('formula', `${address} contains formula text. Write numeric totals as numbers, or use a separate formulas action for live calculations.`);
        }
      }));
    }
  }
  if (problems.size) throw new Error(`${[...problems.values()].join(' ')} Only use numberFormat "@" if the user wants literal text. Keep writes nonoverlapping and create the table after writing its data.`);
}

export function validateGeneratedPlan(input: unknown, snapshot: Selection | null) {
  if (!input || typeof input !== 'object' || !('actions' in input) || !Array.isArray(input.actions)) return validateAnswer(input, snapshot);
  if (input.actions.length > MAX_ACTIONS) throw new Error(`A plan supports at most ${MAX_ACTIONS} operations. Batch rows into one write.`);
  const answer = validateAnswer({ ...input, actions: input.actions.flatMap(expandAction) }, snapshot);
  if (snapshot) checkGeneratedTableTypes(answer.actions, snapshot);
  return answer;
}
