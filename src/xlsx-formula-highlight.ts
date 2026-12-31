import { columnName, contains, parseRange } from '../shared/contracts';
import { FORMULA_FILL, FORMULA_TEXT } from './formula-highlight';
import { add, children, relationships, relPath, spreadsheet, XlsxPackage } from './xlsx-package';

function differentialStyle(pkg: XlsxPackage, bookPath: string) {
  const rel = children(pkg.xml(relPath(bookPath)), 'Relationship').find(node => node.getAttribute('Type') === `${relationships}/styles`);
  const stylePath = rel ? pkg.related(bookPath, rel.getAttribute('Id')!, 'styles') : pkg.newPart('xl/styles', 'spreadsheetml.styles', `<styleSheet xmlns="${spreadsheet}">
    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
    <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
    <borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>
    <cellXfs count="1"><xf xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  </styleSheet>`);
  if (!rel) pkg.link(bookPath, stylePath, 'styles');
  const styles = pkg.xml(stylePath);
  let dxfs = children(styles, 'dxfs')[0];
  if (!dxfs) {
    const next = Array.from(styles.children).find(el => ['tableStyles', 'colors', 'extLst'].includes(el.localName));
    dxfs = add(styles, 'dxfs'); styles.insertBefore(dxfs, next ?? null);
  }
  const existing = children(dxfs, 'dxf');
  const style = add(dxfs, 'dxf');
  add(add(style, 'font'), 'color', { rgb: `FF${FORMULA_TEXT.slice(1)}` });
  const pattern = add(add(style, 'fill'), 'patternFill');
  // Excel stores the solid highlight of a differential format as bgColor.
  add(pattern, 'bgColor', { rgb: `FF${FORMULA_FILL.slice(1)}` });
  const match = existing.findIndex(item => item.isEqualNode(style));
  if (match >= 0) { style.remove(); return String(match); }
  dxfs.setAttribute('count', String(existing.length + 1));
  pkg.save(stylePath);
  return String(existing.length);
}

function formulaFor(address: string) {
  const { startRow, startCol } = parseRange(address);
  return `_xlfn.ISFORMULA(${columnName(startCol)}${startRow + 1})`;
}

export function highlightCopyFormulas(pkg: XlsxPackage, bookPath: string, sheet: Element, addresses: string[]) {
  if (!addresses.length) return;
  const dxfId = differentialStyle(pkg, bookPath);
  const covered = children(sheet, 'conditionalFormatting').flatMap(group => {
    const refs = (group.getAttribute('sqref') ?? '').trim().split(/\s+/);
    if (!refs[0] || !children(group, 'cfRule').some(rule => rule.getAttribute('type') === 'expression' && rule.getAttribute('dxfId') === dxfId &&
      children(rule, 'formula')[0]?.textContent?.toUpperCase() === formulaFor(refs[0]).toUpperCase())) return [];
    return refs.map(parseRange);
  });
  const missing = addresses.filter(address => !covered.some(range => contains(range, parseRange(address))));
  if (!missing.length) return;
  // Leave existing rules in their original relative order, including x14 rules.
  for (const rule of Array.from(sheet.getElementsByTagNameNS('*', 'cfRule'))) {
    if (rule.hasAttribute('priority')) rule.setAttribute('priority', String(Number(rule.getAttribute('priority')) + missing.length));
  }
  const later = ['conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
  const next = Array.from(sheet.children).find(el => later.includes(el.localName));
  missing.forEach((address, i) => {
    const group = add(sheet, 'conditionalFormatting', { sqref: address });
    sheet.insertBefore(group, next ?? null);
    const rule = add(group, 'cfRule', { type: 'expression', dxfId, priority: String(i + 1) });
    add(rule, 'formula').textContent = formulaFor(address);
  });
}
