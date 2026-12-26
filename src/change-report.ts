import { columnName, parseRange, type Action, type Cell, type Matrix, type Selection } from '../shared/contracts';

export type CellWrite = Extract<Action, { cells: Matrix }>;
export function isCellWrite(action: Action): action is CellWrite { return action.kind === 'values' || action.kind === 'formulas'; }

export interface ChangeReport {
  checked: number;
  changed: number;
  replacedFormulas: number;
  examples: { address: string; before: Cell; after: Cell }[];
}

// Compare contents, not calculated results: a formula returning 5 is different from a literal 5.
export function summarizeChanges(actions: Action[], snapshot: Selection): ChangeReport {
  const source = parseRange(snapshot.address);
  const report: ChangeReport = { checked: 0, changed: 0, replacedFormulas: 0, examples: [] };
  for (const action of actions.filter(isCellWrite)) {
    const start = parseRange(action.range);
    action.cells.forEach((cells, r) => cells.forEach((after, c) => {
      const row = start.startRow + r, col = start.startCol + c;
      const before = snapshot.formulas[row - source.startRow]?.[col - source.startCol] ?? '';
      const value = snapshot.values[row - source.startRow]?.[col - source.startCol] ?? '';
      const wasFormula = typeof before === 'string' && before.startsWith('=') && before !== value;
      report.checked++;
      if (before === after && wasFormula === (action.kind === 'formulas')) return;
      if (wasFormula && action.kind === 'values') report.replacedFormulas++;
      report.changed++;
      if (report.examples.length < 8) report.examples.push({ address: `${columnName(col)}${row + 1}`, before, after });
    }));
  }
  return report;
}

export function checkWrittenCells(action: CellWrite, values: Matrix, formulas: Matrix): void {
  const start = parseRange(action.range);
  action.cells.forEach((row, r) => row.forEach((expected, c) => {
    const formula = formulas[r]?.[c], value = values[r]?.[c];
    const matches = action.kind === 'formulas' ? formula === expected : value === expected && formula === value;
    if (!matches) throw new Error(`The contents of ${columnName(start.startCol + c)}${start.startRow + r + 1} did not match the proposed ${action.kind === 'formulas' ? 'formula' : 'value'}.`);
  }));
}

// Excel returns the input formula (or the literal for a non-formula cell) in Range.formulas.
// Comparing this matrix allows legitimate recalculations without overlooking replaced inputs.
export function checkOtherCells(snapshot: Selection, actions: Action[], formulas: Matrix) {
  const source = parseRange(snapshot.address), writes = actions.filter(isCellWrite).map(action => parseRange(action.range));
  snapshot.formulas.forEach((cells, r) => cells.forEach((before, c) => {
    const row = source.startRow + r, col = source.startCol + c;
    if (writes.some(range => row >= range.startRow && row <= range.endRow && col >= range.startCol && col <= range.endCol)) return;
    if (before !== formulas[r]?.[c]) throw new Error(`${columnName(col)}${row + 1} changed outside the proposed writes.`);
  }));
}

// Serializes the full check/write/read-back cycle. A failed write must not poison later requests.
export class WriteQueue {
  private tail: Promise<void> = Promise.resolve();
  run<T>(work: () => Promise<T>): Promise<T> {
    const next = this.tail.then(work);
    this.tail = next.then(() => {}, () => {});
    return next;
  }
}
