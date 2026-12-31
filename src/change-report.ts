import { columnName, parseRange, type Action, type Cell, type Matrix, type Selection } from '../shared/contracts';

export type CellWrite = Extract<Action, { cells: Matrix }>;
export function isCellWrite(action: Action): action is CellWrite { return action.kind === 'values' || action.kind === 'formulas'; }

export interface ChangeReport {
  checked: number;
  changed: number;
  replacedFormulas: number;
  possiblyReplacesFormula: boolean;
  changes: { address: string; before: Cell; after: Cell; beforeFormula: boolean; afterFormula: boolean }[];
}

export type CellBackup = { written: CellWrite; values: Matrix; formulas: Matrix; wasFormula: boolean[][] };

export function isFormulaInput(input: Cell, value: Cell) {
  return typeof input === 'string' && input.startsWith('=') && input !== value;
}

// The apply preflight proves destinations outside a whole-sheet snapshot were empty.
export function backupCells(writes: CellWrite[], snapshot: Selection): CellBackup[] {
  const source = parseRange(snapshot.address);
  return writes.map(written => {
    const target = parseRange(written.range);
    const slice = (matrix: Matrix) => written.cells.map((row, r) => row.map((_, c) =>
      matrix[target.startRow - source.startRow + r]?.[target.startCol - source.startCol + c] ?? ''));
    const values = slice(snapshot.values), formulas = slice(snapshot.formulas);
    return { written, values, formulas, wasFormula: formulas.map((row, r) => row.map((v, c) => isFormulaInput(v, values[r][c]))) };
  });
}

// Compare contents, not calculated results: a formula returning 5 is different from a literal 5.
export function summarizeChanges(actions: Action[], snapshot: Selection, backups?: CellBackup[]): ChangeReport {
  const source = parseRange(snapshot.address);
  const report: ChangeReport = { checked: 0, changed: 0, replacedFormulas: 0, possiblyReplacesFormula: false, changes: [] };
  for (const action of actions.filter(isCellWrite)) {
    const start = parseRange(action.range);
    const flags = backups?.find(block => block.written === action)?.wasFormula;
    action.cells.forEach((cells, r) => cells.forEach((after, c) => {
      const row = start.startRow + r, col = start.startCol + c;
      const before = snapshot.formulas[row - source.startRow]?.[col - source.startCol] ?? '';
      const value = snapshot.values[row - source.startRow]?.[col - source.startCol] ?? '';
      const wasFormula = flags?.[r][c] ?? isFormulaInput(before, value);
      // Without native metadata a literal '=A1' and a formula returning its own
      // spelling are indistinguishable. Do not automatically overwrite either.
      if (!flags && action.kind === 'values' && typeof before === 'string' && before.startsWith('=') && before === value) report.possiblyReplacesFormula = true;
      report.checked++;
      if (before === after && wasFormula === (action.kind === 'formulas')) return;
      if (wasFormula && action.kind === 'values') report.replacedFormulas++;
      report.changed++;
      report.changes.push({ address: `${columnName(col)}${row + 1}`, before, after, beforeFormula: wasFormula, afterFormula: action.kind === 'formulas' });
    }));
  }
  return report;
}

export function checkUndoTarget(block: CellBackup, values: Matrix, formulas: Matrix, formulaFlags: boolean[][]) {
  const start = parseRange(block.written.range);
  block.written.cells.forEach((row, r) => row.forEach((expected, c) => {
    const input = formulas[r]?.[c], value = values[r]?.[c];
    if (input === expected && (block.written.kind === 'formulas' ? formulaFlags[r][c] : !formulaFlags[r][c] && value === expected)) return;
    throw new Error(`Cannot undo: ${columnName(start.startCol + c)}${start.startRow + r + 1} has changed since Gemini wrote it. No cells were restored.`);
  }));
}

export function checkWrittenCells(action: CellWrite, values: Matrix, formulas: Matrix, confirmFormula?: (row: number, col: number, address: string) => void): void {
  const start = parseRange(action.range);
  action.cells.forEach((row, r) => row.forEach((expected, c) => {
    const formula = formulas[r]?.[c], value = values[r]?.[c];
    const matches = action.kind === 'formulas' ? formula === expected : value === expected && formula === value;
    const address = `${columnName(start.startCol + c)}${start.startRow + r + 1}`;
    if (!matches) {
      const typeDetail = action.kind === 'values' && typeof value !== typeof expected ? ` Expected ${typeof expected}; Excel returned ${typeof value}.` : '';
      throw new Error(`The contents of ${address} did not match the proposed ${action.kind === 'formulas' ? 'formula' : 'value'}.${typeDetail}`);
    }
    // Range.formulas also echoes literal text. If the result equals the proposed
    // formula's spelling, only Excel's formula metadata can confirm what was stored.
    if (action.kind === 'formulas' && value === expected) confirmFormula?.(r, c, address);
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
