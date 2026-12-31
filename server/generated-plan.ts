import { z } from 'zod';
import { MAX_ACTIONS, matrixRange, matrixSchema, validateAnswer, type Action, type Selection } from '../shared/contracts';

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

export function validateGeneratedPlan(input: unknown, snapshot: Selection | null) {
  if (!input || typeof input !== 'object' || !('actions' in input) || !Array.isArray(input.actions)) return validateAnswer(input, snapshot);
  if (input.actions.length > MAX_ACTIONS) throw new Error(`A plan supports at most ${MAX_ACTIONS} operations. Batch rows into one write.`);
  return validateAnswer({ ...input, actions: input.actions.flatMap(expandAction) }, snapshot);
}
