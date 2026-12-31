import { contains, parseRange, type Action } from '../shared/contracts';

export const FORMULA_TEXT = '#216344';
export const LEGACY_FORMULA_FILL = '#194C40';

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

// Read persisted rules before the write batch. Upgrade the old rule itself: a new
// font-only rule on top would still let the old conditional fill show through.
export async function queueFormulaHighlights(context: Excel.RequestContext, sheet: Excel.Worksheet, addresses: string[]) {
  if (!addresses.length) return;
  const targets = addresses.map(address => {
    const formats = sheet.getRange(address).conditionalFormats;
    formats.load('items/type,items/stopIfTrue');
    return { address, formats };
  });
  await context.sync();
  const checks = targets.map(({ address, formats }) => {
    const rules = formats.items.filter(item => item.type === 'Custom' && item.stopIfTrue === false).map(item => {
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
  const missing: string[] = [];
  for (const { address, rules } of checks) {
    const target = parseRange(address);
    let covered = false;
    for (const { rule, format, range } of rules) {
      if (!/^=?(?:_xlfn\.)?ISFORMULA\(R(?:\[0\])?C(?:\[0\])?\)$/i.test(rule.formulaR1C1)) continue;
      const fill = format.fill.color?.toUpperCase(), font = format.font.color?.toUpperCase();
      if (fill === LEGACY_FORMULA_FILL && font === '#FFFFFF') {
        format.fill.clear();
        format.font.color = FORMULA_TEXT;
      } else if (fill || font !== FORMULA_TEXT) continue;
      if (!range.isNullObject && range.rowIndex <= target.startRow && range.rowIndex + range.rowCount > target.endRow &&
          range.columnIndex <= target.startCol && range.columnIndex + range.columnCount > target.endCol) covered = true;
    }
    if (!covered) missing.push(address);
  }
  for (const address of missing) {
    const condition = sheet.getRange(address).conditionalFormats.add('Custom');
    condition.custom.rule.formulaR1C1 = '=ISFORMULA(RC)';
    condition.custom.format.font.color = FORMULA_TEXT;
    condition.stopIfTrue = false;
  }
}
