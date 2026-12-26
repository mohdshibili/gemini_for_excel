import { contains, parseRange, type Action, type Selection } from '../shared/contracts';

// Formulas can refer to other workbooks, trigger external calls or spill outside the
// target. Auto-apply only scalar arithmetic and simple aggregates on local A1 cells.
// Other valid formulas remain available in the normal review flow.
export function needsFormulaReview(actions: Action[], snapshot: Selection): boolean {
  const scope = parseRange(snapshot.address);
  const ref = /\$?[A-Z]{1,3}\$?[1-9]\d{0,6}/iy;
  const number = /(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?/iy;
  const aggregate = /(?:SUM|AVERAGE|MIN|MAX|COUNT)\(\s*(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?)\s*\)/iy;
  const local = (address: string) => {
    try { const range = parseRange(address); return snapshot.scope === 'sheet' || contains(scope, range); }
    catch { return false; }
  };
  const canRun = (formula: string) => {
    let needsOperand = true, depth = 0;
    for (let index = 1; index < formula.length;) {
      const token = formula[index];
      if (/\s/.test(token)) { index++; continue; }
      if (needsOperand) {
        if (token === '+' || token === '-') { index++; continue; }
        if (token === '(') { depth++; index++; continue; }
        aggregate.lastIndex = ref.lastIndex = number.lastIndex = index;
        const group = aggregate.exec(formula), cell = ref.exec(formula);
        if (group && local(group[1])) index = aggregate.lastIndex;
        else if (cell && local(cell[0])) index = ref.lastIndex;
        else if (number.exec(formula)) index = number.lastIndex;
        else return false;
        needsOperand = false;
      } else {
        if ('+-*/^'.includes(token)) needsOperand = true;
        else if (token === ')' && depth > 0) depth--;
        else if (token !== '%') return false;
        index++;
      }
    }
    return formula.startsWith('=') && !needsOperand && depth === 0;
  };
  return actions.some(action => action.kind === 'formulas' && action.cells.some(row => row.some(value => !canRun(String(value)))));
}
