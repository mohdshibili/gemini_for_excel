import { contains, parseRange, type Action } from '../shared/contracts';

export const FORMULA_FILL = '#194C40';
export const FORMULA_TEXT = '#FFFFFF';

// Implicit highlighting stays within formula writes. An explicit request can also
// cover existing cells; a larger rule in the same proposal covers smaller targets.
export function formulaHighlightRanges(actions: Action[]): string[] {
  const targets: { address: string; bounds: ReturnType<typeof parseRange> }[] = [];
  for (const action of actions) {
    if (action.kind !== 'formulas' && !(action.kind === 'format' && action.format.highlightFormulas)) continue;
    const address = action.range.replaceAll('$', '').toUpperCase();
    const bounds = parseRange(address);
    if (targets.some(target => contains(target.bounds, bounds))) continue;
    targets.push({ address, bounds });
  }
  return targets.filter(target => !targets.some(other => other !== target && contains(other.bounds, target.bounds))).map(target => target.address);
}

// Conditional formats persist with the workbook, so check Excel, not a pane-local
// cache. A rule merely overlapping a target does not cover the entire target.
export async function missingFormulaHighlights(context: Excel.RequestContext, sheet: Excel.Worksheet, addresses: string[]) {
  if (!addresses.length) return [];
  const targets = addresses.map(address => {
    const formats = sheet.getRange(address).conditionalFormats;
    formats.load('items/type');
    return { address, formats };
  });
  await context.sync();
  const checks = targets.map(({ address, formats }) => {
    const rules = formats.items.filter(item => item.type === 'Custom').map(item => {
      const { rule, format } = item.custom;
      rule.load('formulaR1C1');
      format.fill.load('color');
      format.font.load('color');
      const range = item.getRangeOrNullObject();
      range.load('rowIndex,columnIndex,rowCount,columnCount');
      return { rule, format, range };
    });
    return { address, rules };
  });
  if (checks.some(check => check.rules.length)) await context.sync();
  return checks.filter(({ address, rules }) => {
    const target = parseRange(address);
    return !rules.some(({ rule, format, range }) => !range.isNullObject &&
      /^=?ISFORMULA\(R(?:\[0\])?C(?:\[0\])?\)$/i.test(rule.formulaR1C1) &&
      format.fill.color?.toUpperCase() === FORMULA_FILL && format.font.color?.toUpperCase() === FORMULA_TEXT &&
      range.rowIndex <= target.startRow && range.rowIndex + range.rowCount > target.endRow &&
      range.columnIndex <= target.startCol && range.columnIndex + range.columnCount > target.endCol);
  }).map(check => check.address);
}

export function highlightExcelFormulas(target: Excel.Range) {
  const condition = target.conditionalFormats.add('Custom');
  condition.custom.rule.formulaR1C1 = '=ISFORMULA(RC)';
  condition.custom.format.fill.color = FORMULA_FILL;
  condition.custom.format.font.color = FORMULA_TEXT;
  condition.stopIfTrue = false;
}
