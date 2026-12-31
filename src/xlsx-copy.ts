import { columnName, contains, intersects, parseRange, sourceSnapshot, validateAnswer, type Action, type Cell, type Selection } from '../shared/contracts';
import { checkOtherCells, isCellWrite, type CellWrite } from './change-report';
import { needsFormulaReview } from './auto-apply';
import { appendChart } from './xlsx-chart';
import { formulaHighlightRanges } from './formula-highlight';
import { highlightCopyFormulas } from './xlsx-formula-highlight';
import { add, children, MAX_FILE_BYTES, relationships, relPath, spreadsheet, XlsxPackage } from './xlsx-package';

const bookPath = 'xl/workbook.xml';
const stale = 'The workbook contents no longer match this proposal. Ask Gemini again with the latest data.';
const unsupported = 'This range uses an Excel feature that must be edited live. Use Apply changes instead.';
function richText(item?: Element) {
  if (!item) return '';
  const text = Array.from(item.children).map(el => el.localName === 't' ? el.textContent : el.localName === 'r' ? children(el, 't')[0]?.textContent : '').join('');
  return text.replace(/_x([\da-f]{4})_/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));
}
function readCell(node: Element | undefined, strings: Element[]): { value: Cell; formula: Cell } {
  if (!node) return { value: '', formula: '' };
  const raw = children(node, 'v')[0]?.textContent ?? '';
  const type = node.getAttribute('t');
  let value: Cell;
  switch (type) {
    case 'inlineStr': value = richText(children(node, 'is')[0]); break;
    case 's': value = richText(strings[Number(raw)]); break;
    case 'b': value = raw === '1'; break;
    case null: case 'n': value = raw === '' ? '' : Number(raw); break;
    default: value = raw;
  }
  const f = children(node, 'f')[0];
  return { value, formula: f ? `=${f.textContent}` : value };
}

function indexSheet(sheet: Element) {
  const data = children(sheet, 'sheetData')[0];
  if (!data || sheet.namespaceURI !== spreadsheet) throw new Error(unsupported);
  const rows = new Map<number, Element>(), cells = new Map<string, Element>();
  for (const row of children(data, 'row')) {
    if (!row.hasAttribute('r')) throw new Error(unsupported);
    rows.set(Number(row.getAttribute('r')), row);
    for (const cell of children(row, 'c')) {
      if (!cell.hasAttribute('r')) throw new Error(unsupported);
      cells.set(cell.getAttribute('r')!, cell);
    }
  }
  return { data, rows, cells };
}
function writeCell(node: Element, value: Cell, formula: boolean) {
  // Keep the style index and other cell attributes, but never rewrite array/spill metadata.
  if (node.hasAttribute('cm') || node.hasAttribute('vm') || children(node, 'extLst').length) throw new Error(unsupported);
  node.replaceChildren(); node.removeAttribute('t');
  if (formula) add(node, 'f').textContent = String(value).slice(1);
  else if (typeof value === 'string') {
    if (value === '') return;
    node.setAttribute('t', 'inlineStr');
    const t = add(add(node, 'is'), 't');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    t.textContent = value.replace(/_x(?=[\da-f]{4}_)/gi, '_x005F_x').replace(/[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/g, char => `_x${char.charCodeAt(0).toString(16).padStart(4, '0')}_`);
  } else {
    if (typeof value === 'boolean') node.setAttribute('t', 'b');
    add(node, 'v').textContent = typeof value === 'boolean' ? value ? '1' : '0' : String(value);
  }
}

function writeCells(index: ReturnType<typeof indexSheet>, action: CellWrite) {
  const start = parseRange(action.range);
  action.cells.forEach((cells, r) => {
    const rowNumber = start.startRow + r + 1;
    let row = index.rows.get(rowNumber);
    if (!row) {
      const next = Array.from(index.data.children).find(el => Number(el.getAttribute('r')) > rowNumber);
      row = add(index.data, 'row', { r: String(rowNumber) }); index.data.insertBefore(row, next ?? null); index.rows.set(rowNumber, row);
    }
    row.removeAttribute('spans');
    cells.forEach((value, c) => {
      const col = start.startCol + c, address = `${columnName(col)}${rowNumber}`;
      let cell = index.cells.get(address);
      if (!cell) {
        const next = Array.from(row.children).find(el => el.localName !== 'c' || parseRange(el.getAttribute('r')!).startCol > col);
        cell = add(row, 'c', { r: address }); row.insertBefore(cell, next ?? null); index.cells.set(address, cell);
      }
      writeCell(cell, value, action.kind === 'formulas');
    });
  });
}

export function editXlsx(bytes: Uint8Array, actions: Action[], snapshot: Selection): Uint8Array {
  validateAnswer({ message: 'Edit copy', actions }, snapshot);
  if (!actions.length || actions.some(action => !isCellWrite(action) && action.kind !== 'chart') || needsFormulaReview(actions, snapshot)) throw new Error('Use the live workbook for this proposal. Edited copies support values, local arithmetic formulas and charts.');
  const pkg = new XlsxPackage(bytes), book = pkg.xml(bookPath);
  const tab = Array.from(book.getElementsByTagNameNS(spreadsheet, 'sheet')).find(el => el.getAttribute('name') === snapshot.sheetName);
  if (!tab) throw new Error(stale);
  const path = pkg.related(bookPath, tab.getAttributeNS(relationships, 'id')!, 'worksheet');
  const sheet = pkg.xml(path);
  if (children(sheet, 'sheetProtection').length || children(book, 'workbookProtection').length) throw new Error('This workbook or worksheet is protected. Use the live workbook.');
  const sharedRel = children(pkg.xml(relPath(bookPath)), 'Relationship').find(el => el.getAttribute('Type') === `${relationships}/sharedStrings`);
  const sharedPath = sharedRel ? pkg.related(bookPath, sharedRel.getAttribute('Id')!, 'sharedStrings') : null;
  const strings = sharedPath ? children(pkg.xml(sharedPath), 'si') : [];
  const index = indexSheet(sheet), bounds = parseRange(snapshot.address);
  const writes = actions.filter(isCellWrite), targets = writes.map(action => parseRange(action.range));
  // Check the file being edited, including blank cells and destinations beyond the old used range.
  snapshot.values.forEach((row, r) => row.forEach((expected, c) => {
    const actual = readCell(index.cells.get(`${columnName(bounds.startCol + c)}${bounds.startRow + r + 1}`), strings);
    if (actual.value !== expected || actual.formula !== snapshot.formulas[r][c]) throw new Error(stale);
  }));
  for (const [address, node] of index.cells) {
    const cell = parseRange(address);
    if (snapshot.scope === 'sheet' && !contains(bounds, cell) && (children(node, 'f').length || readCell(node, strings).value !== '')) throw new Error(stale);
    const f = children(node, 'f')[0];
    if (f?.hasAttribute('t') && targets.some(target => intersects(target, parseRange(f.getAttribute('ref') ?? address)))) throw new Error(unsupported);
  }
  if (writes.length) {
    const specialRanges = Array.from(sheet.getElementsByTagNameNS(spreadsheet, 'mergeCell'), node => node.getAttribute('ref')!);
    for (const part of Array.from(sheet.getElementsByTagNameNS(spreadsheet, 'tablePart'))) {
      const table = pkg.xml(pkg.related(path, part.getAttributeNS(relationships, 'id')!, 'table'));
      specialRanges.push(table.getAttribute('ref')!);
    }
    if (specialRanges.some(address => targets.some(target => intersects(target, parseRange(address))))) throw new Error(unsupported);
    for (const action of writes) writeCells(index, action);
    highlightCopyFormulas(pkg, bookPath, sheet, formulaHighlightRanges(writes));
    const dimension = children(sheet, 'dimension')[0];
    if (dimension) {
      const ranges = [...targets, parseRange(dimension.getAttribute('ref')!)];
      const left = Math.min(...ranges.map(r => r.startCol)), right = Math.max(...ranges.map(r => r.endCol));
      dimension.setAttribute('ref', `${columnName(left)}${Math.min(...ranges.map(r => r.startRow)) + 1}:${columnName(right)}${Math.max(...ranges.map(r => r.endRow)) + 1}`);
    }
    if (sharedPath) { pkg.xml(sharedPath).removeAttribute('count'); pkg.xml(sharedPath).removeAttribute('uniqueCount'); pkg.save(sharedPath); }
    pkg.removeCalcChain(bookPath);
    const calc = children(book, 'calcPr')[0] ?? add(book, 'calcPr');
    const later = Array.from(book.children).find(el => ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].includes(el.localName));
    if (later) book.insertBefore(calc, later);
    calc.setAttribute('fullCalcOnLoad', '1'); pkg.save(bookPath);
  }
  let chartIndex = 0;
  actions.forEach((action, i) => {
    if (action.kind === 'chart') appendChart(pkg, path, sheet, action, sourceSnapshot(snapshot, action.range, actions.slice(0, i)), chartIndex++);
  });
  pkg.save(path);
  const result = pkg.bytes();
  // Read the serialized file, not the in-memory plan, before handing anything to Excel.
  const output = new XlsxPackage(result), verified = indexSheet(output.xml(path));
  const contents = snapshot.formulas.map((row, r) => row.map((_, c) => readCell(verified.cells.get(`${columnName(bounds.startCol + c)}${bounds.startRow + r + 1}`), strings).formula));
  checkOtherCells(snapshot, actions, contents);
  for (const action of writes) {
    const start = parseRange(action.range);
    action.cells.forEach((row, r) => row.forEach((value, c) => {
      const address = `${columnName(start.startCol + c)}${start.startRow + r + 1}`;
      const node = verified.cells.get(address), actual = readCell(node, strings);
      if (!node || Boolean(children(node, 'f').length) !== (action.kind === 'formulas') || actual.formula !== value) throw new Error(`Could not verify ${address} in the edited copy.`);
    }));
  }
  return result;
}

function officeResult<T>(request: (callback: (result: Office.AsyncResult<T>) => void) => void) {
  return new Promise<T>((resolve, reject) => request(result => result.status === Office.AsyncResultStatus.Succeeded ? resolve(result.value) : reject(new Error(result.error?.message || 'Excel could not export the workbook.'))));
}

export async function openEditedWorkbook(actions: Action[], snapshot: Selection) {
  const file = await officeResult<Office.File>(done => Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, done));
  let bytes: Uint8Array;
  try {
    if (file.size > MAX_FILE_BYTES) throw new Error('Edited copies support files up to 12 MB. Use Apply changes instead.');
    bytes = new Uint8Array(file.size);
    let offset = 0;
    for (let i = 0; i < file.sliceCount; i++) {
      const slice = await officeResult<Office.Slice>(done => file.getSliceAsync(i, done));
      const data = new Uint8Array(slice.data); bytes.set(data, offset); offset += data.length;
    }
    if (offset !== bytes.length) throw new Error('Excel returned an incomplete workbook file.');
  } finally { await officeResult<void>(done => file.closeAsync(done)); }
  const edited = editXlsx(bytes, actions, snapshot);
  const chunks: string[] = [];
  for (let i = 0; i < edited.length; i += 0x8000) chunks.push(String.fromCharCode(...edited.subarray(i, i + 0x8000)));
  await Excel.createWorkbook(btoa(chunks.join('')));
}
