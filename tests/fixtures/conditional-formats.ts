import { intersects, parseRange } from '../../shared/contracts';

export function conditionalFormatsFixture() {
  function create(address: string, type: string) {
    const bounds = parseRange(address);
    return {
      address, type, stopIfTrue: true,
      custom: { rule: { load() {}, formulaR1C1: '' }, format: { fill: { load() {}, color: '', clear() { this.color = ''; } }, font: { load() {}, color: '' } } },
      getRangeOrNullObject: () => ({ load() {}, isNullObject: false, rowIndex: bounds.startRow, columnIndex: bounds.startCol, rowCount: bounds.rows, columnCount: bounds.cols }),
    };
  }
  const rules: ReturnType<typeof create>[] = [];
  const collection = (address: string) => ({
    load() {}, get items() { return rules.filter(item => intersects(parseRange(item.address), parseRange(address))); },
    add(type: string) { const rule = create(address, type); rules.push(rule); return rule; },
  });
  return { rules, collection };
}
