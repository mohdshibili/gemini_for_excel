import { columnName, contains, intersects, parseRange } from '../shared/contracts';
import { FORMULA_TEXT, LEGACY_FORMULA_FILL } from './formula-highlight';
import { add, children, relationships, relPath, spreadsheet, XlsxPackage } from './xlsx-package';

function hasOnlyFontColor(style: Element, rgb: string) {
  const font = children(style, 'font')[0];
  return font?.children.length === 1 && children(font, 'color')[0]?.getAttribute('rgb')?.toUpperCase() === rgb;
}

function isLegacyHighlightStyle(style: Element) {
  if (style.children.length !== 2 || !hasOnlyFontColor(style, 'FFFFFFFF')) return false;
  const fill = children(style, 'fill')[0];
  const pattern = fill && children(fill, 'patternFill')[0];
  if (!pattern || pattern.children.length !== 1 || !['', 'solid'].includes(pattern.getAttribute('patternType') ?? '')) return false;
  const color = pattern.children[0];
  return ['fgColor', 'bgColor'].includes(color.localName) && color.getAttribute('rgb')?.toUpperCase() === `FF${LEGACY_FORMULA_FILL.slice(1)}`;
}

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
  const legacyIds = new Set(existing.flatMap((style, i) => isLegacyHighlightStyle(style) ? [String(i)] : []));
  const rgb = `FF${FORMULA_TEXT.slice(1)}`;
  let index = existing.findIndex(style => style.children.length === 1 && hasOnlyFontColor(style, rgb));
  if (index === -1) {
    index = existing.length;
    const style = add(dxfs, 'dxf');
    add(add(style, 'font'), 'color', { rgb });
    dxfs.setAttribute('count', String(index + 1));
    pkg.save(stylePath);
  }
  return { dxfId: String(index), legacyIds };
}

function formulaFor(address: string) {
  const { startRow, startCol } = parseRange(address);
  return `ISFORMULA(${columnName(startCol)}${startRow + 1})`;
}

export function highlightCopyFormulas(pkg: XlsxPackage, bookPath: string, sheet: Element, addresses: string[]) {
  if (!addresses.length) return;
  const { dxfId, legacyIds } = differentialStyle(pkg, bookPath);
  const targets = addresses.map(parseRange);
  const covered = children(sheet, 'conditionalFormatting').flatMap(group => {
    const refs = (group.getAttribute('sqref') ?? '').trim().split(/\s+/);
    const rules = children(group, 'cfRule').filter(rule => {
      const id = rule.getAttribute('dxfId') ?? '';
      return rule.getAttribute('type') === 'expression' && !['1', 'true'].includes(rule.getAttribute('stopIfTrue') ?? '') && (id === dxfId || legacyIds.has(id));
    });
    if (!refs[0] || !rules.length) return [];
    const ranges = refs.map(parseRange);
    if (!ranges.some(range => targets.some(target => intersects(range, target)))) return [];
    const expected = formulaFor(refs[0]);
    const matching = rules.filter(rule => children(rule, 'formula')[0]?.textContent?.trim().replace(/^=?(?:_xlfn\.)?/i, '').toUpperCase() === expected);
    // Repoint only matching rules. Other worksheets or conditions may share the old style.
    for (const rule of matching) rule.setAttribute('dxfId', dxfId);
    return matching.length ? ranges : [];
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
    add(rule, 'formula').textContent = `_xlfn.${formulaFor(address)}`;
  });
}
